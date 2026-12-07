Attribute VB_Name = "modHotKey"
Option Explicit

Private Const GWL_WNDPROC As Long = (-4)
Private Const WM_HOTKEY As Long = &H312

' Subclassed windows. Several HotKey objects may share one window,
' so each window is reference counted and only un-subclassed by the last user.
Dim HotkeyhWnds As Long
Dim HotkeyhWnd() As Long
Dim OldHotkeyWindowProc() As Long
Dim HotkeyhWndRefs() As Long

' Registered hotkeys.
' HotkeyOwner holds ObjPtr() of the owning HotKey object. This is a weak reference,
' so the owner can terminate normally. The owner removes its hotkeys in Class_Terminate.
Dim HotKeys As Long
Dim HotkeyTrigger() As VBRUN.KeyCodeConstants
Dim HotkeyModifier() As RegisterHotKeyModifiers
Dim HotKeyID() As Long
Dim HotkeyReggedhWnd() As Long
Dim HotkeyOwner() As Long

Dim IdentifierCounter As Long

Private Declare Function RegisterHotKey Lib "user32" (ByVal hWnd As Long, ByVal ID As Long, ByVal fsModifiers As RegisterHotKeyModifiers, ByVal vk As KeyCodeConstants) As Long
Private Declare Function UnRegisterHotKey Lib "user32" Alias "UnregisterHotKey" (ByVal hWnd As Long, ByVal ID As Long) As Long
Private Declare Function CallWindowProc Lib "user32" Alias "CallWindowProcA" (ByVal lpPrevWndFunc As Long, ByVal hWnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function DefWindowProc Lib "user32" Alias "DefWindowProcA" (ByVal hWnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long

Private Declare Function GlobalAddAtom Lib "kernel32" Alias "GlobalAddAtomA" (ByVal lpString As String) As Long
Private Declare Function GlobalDeleteAtom Lib "kernel32" (ByVal nAtom As Long) As Long

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)

Public Function RegisterNewHotKey(hWnd As Long, OwnerPtr As Long, TriggerKey As VBRUN.KeyCodeConstants, ModifierKeys As RegisterHotKeyModifiers) As Boolean
  Dim NewID As Long
  Dim hResult As Boolean
  NewID = 0
  If Not hWnd = 0 Then
    If Not GethWndIndex(hWnd) = 0 Then
      If GetNewUniqueIdentifier(NewID) Then
        If RegisterHotKey(hWnd, NewID, ModifierKeys, TriggerKey) = 0 Then
          hResult = False
        Else
          hResult = True
        End If
      Else
        hResult = False
      End If
    Else
      hResult = False
    End If
  Else
    hResult = False
  End If
  If hResult Then
    AddHotkey hWnd, OwnerPtr, TriggerKey, ModifierKeys, NewID
  Else
    If Not NewID = 0 Then
      ReleaseIdentifier NewID
    End If
  End If
  RegisterNewHotKey = hResult
End Function

Public Function ReleaseHotkey(OwnerPtr As Long, TriggerKey As VBRUN.KeyCodeConstants, ModifierKeys As RegisterHotKeyModifiers) As Boolean
  Dim hIndex As Long
  hIndex = GetHotkeyIndex(OwnerPtr, TriggerKey, ModifierKeys)
  If Not hIndex = 0 Then
    ' If UnregisterHotKey fails, the hotkey is already gone (for example because the
    ' window was destroyed). The record is removed in either case so it can't go stale.
    Call UnRegisterHotKey(HotkeyReggedhWnd(hIndex), HotKeyID(hIndex))
    ReleaseIdentifier HotKeyID(hIndex)
    RemoveHotkey hIndex
    ReleaseHotkey = True
  Else
    ReleaseHotkey = False
  End If
End Function

Private Sub AddHotkey(hWnd As Long, OwnerPtr As Long, TriggerKey As VBRUN.KeyCodeConstants, ModifierKeys As RegisterHotKeyModifiers, ID As Long)
  If (HotKeys Mod 10) = 0 Then
    ReDim Preserve HotkeyTrigger(1 To (HotKeys + 10)) As VBRUN.KeyCodeConstants
    ReDim Preserve HotkeyModifier(1 To (HotKeys + 10)) As RegisterHotKeyModifiers
    ReDim Preserve HotKeyID(1 To (HotKeys + 10)) As Long
    ReDim Preserve HotkeyReggedhWnd(1 To (HotKeys + 10)) As Long
    ReDim Preserve HotkeyOwner(1 To (HotKeys + 10)) As Long
  End If
  HotKeys = (HotKeys + 1)
  HotkeyTrigger(HotKeys) = TriggerKey
  HotkeyModifier(HotKeys) = ModifierKeys
  HotKeyID(HotKeys) = ID
  HotkeyReggedhWnd(HotKeys) = hWnd
  HotkeyOwner(HotKeys) = OwnerPtr
End Sub

Private Sub RemoveHotkey(Index As Long)
  Dim i As Long
  For i = Index To (HotKeys - 1)
    HotkeyTrigger(i) = HotkeyTrigger((i + 1))
    HotkeyModifier(i) = HotkeyModifier((i + 1))
    HotKeyID(i) = HotKeyID((i + 1))
    HotkeyReggedhWnd(i) = HotkeyReggedhWnd((i + 1))
    HotkeyOwner(i) = HotkeyOwner((i + 1))
  Next
  HotkeyTrigger(HotKeys) = 0
  HotkeyModifier(HotKeys) = 0
  HotKeyID(HotKeys) = 0
  HotkeyReggedhWnd(HotKeys) = 0
  HotkeyOwner(HotKeys) = 0
  HotKeys = (HotKeys - 1)
  If (HotKeys Mod 10) = 0 Then
    If HotKeys = 0 Then
      Erase HotkeyTrigger
      Erase HotkeyModifier
      Erase HotKeyID
      Erase HotkeyReggedhWnd
      Erase HotkeyOwner
    Else
      ReDim Preserve HotkeyTrigger(1 To HotKeys) As VBRUN.KeyCodeConstants
      ReDim Preserve HotkeyModifier(1 To HotKeys) As RegisterHotKeyModifiers
      ReDim Preserve HotKeyID(1 To HotKeys) As Long
      ReDim Preserve HotkeyReggedhWnd(1 To HotKeys) As Long
      ReDim Preserve HotkeyOwner(1 To HotKeys) As Long
    End If
  End If
End Sub

Private Function GetHotkeyIndex(OwnerPtr As Long, TriggerKey As VBRUN.KeyCodeConstants, ModifierKeys As RegisterHotKeyModifiers) As Long
  Dim i As Long
  For i = 1 To HotKeys
    If HotkeyOwner(i) = OwnerPtr Then
      If HotkeyTrigger(i) = TriggerKey Then
        If HotkeyModifier(i) = ModifierKeys Then
          GetHotkeyIndex = i
          Exit For
        End If
      End If
    End If
  Next
End Function

Private Function GetHotkeyIndexFromID(hWnd As Long, ID As Long) As Long
  Dim i As Long
  For i = 1 To HotKeys
    If HotKeyID(i) = ID Then
      If HotkeyReggedhWnd(i) = hWnd Then
        GetHotkeyIndexFromID = i
        Exit For
      End If
    End If
  Next
End Function

Private Function GethWndIndex(hWnd As Long) As Long
  Dim i As Long
  For i = 1 To HotkeyhWnds
    If HotkeyhWnd(i) = hWnd Then
      GethWndIndex = i
      Exit For
    End If
  Next
End Function

Public Function IsHotkeyhWndRegistered(hWnd As Long) As Boolean
  IsHotkeyhWndRegistered = Not (GethWndIndex(hWnd) = 0)
End Function

' Subclasses hWnd, or adds a reference if it is already subclassed.
' Every successful call must be matched by one call to UnregisterHotkeyhWnd.
' Returns the window's index, or 0 if the window could not be subclassed.
Public Function RegisterHotkeyhWnd(hWnd As Long) As Long
  Dim hIndex As Long
  Dim OldProc As Long
  hIndex = GethWndIndex(hWnd)
  If Not hIndex = 0 Then
    HotkeyhWndRefs(hIndex) = (HotkeyhWndRefs(hIndex) + 1)
    RegisterHotkeyhWnd = hIndex
    Exit Function
  End If
  OldProc = SetWindowLong(hWnd, GWL_WNDPROC, AddressOf HotKeyWinProc)
  If OldProc = 0 Then
    RegisterHotkeyhWnd = 0
    Exit Function
  End If
  HotkeyhWnds = (HotkeyhWnds + 1)
  ReDim Preserve HotkeyhWnd(1 To HotkeyhWnds) As Long
  ReDim Preserve OldHotkeyWindowProc(1 To HotkeyhWnds) As Long
  ReDim Preserve HotkeyhWndRefs(1 To HotkeyhWnds) As Long
  HotkeyhWnd(HotkeyhWnds) = hWnd
  OldHotkeyWindowProc(HotkeyhWnds) = OldProc
  HotkeyhWndRefs(HotkeyhWnds) = 1
  RegisterHotkeyhWnd = HotkeyhWnds
End Function

' Removes one reference to hWnd. The subclass is removed when the last reference is released.
Public Function UnregisterHotkeyhWnd(hWnd As Long) As Boolean
  Dim i As Long
  Dim hIndex As Long
  hIndex = GethWndIndex(hWnd)
  If Not hIndex = 0 Then
    HotkeyhWndRefs(hIndex) = (HotkeyhWndRefs(hIndex) - 1)
    If HotkeyhWndRefs(hIndex) > 0 Then
      UnregisterHotkeyhWnd = True
      Exit Function
    End If
    Call SetWindowLong(hWnd, GWL_WNDPROC, OldHotkeyWindowProc(hIndex))
    For i = hIndex To (HotkeyhWnds - 1)
      HotkeyhWnd(i) = HotkeyhWnd((i + 1))
      OldHotkeyWindowProc(i) = OldHotkeyWindowProc((i + 1))
      HotkeyhWndRefs(i) = HotkeyhWndRefs((i + 1))
    Next
    HotkeyhWnd(HotkeyhWnds) = 0
    OldHotkeyWindowProc(HotkeyhWnds) = 0
    HotkeyhWndRefs(HotkeyhWnds) = 0
    HotkeyhWnds = (HotkeyhWnds - 1)
    If HotkeyhWnds = 0 Then
      Erase HotkeyhWnd
      Erase OldHotkeyWindowProc
      Erase HotkeyhWndRefs
    Else
      ReDim Preserve HotkeyhWnd(1 To HotkeyhWnds) As Long
      ReDim Preserve OldHotkeyWindowProc(1 To HotkeyhWnds) As Long
      ReDim Preserve HotkeyhWndRefs(1 To HotkeyhWnds) As Long
    End If
    UnregisterHotkeyhWnd = True
  Else
    UnregisterHotkeyhWnd = False
  End If
End Function

Private Sub HotkeyPressed(hWnd As Long, ID As Long)
  Dim hIndex As Long
  Dim Owner As HotKey
  Dim TriggerKey As VBRUN.KeyCodeConstants
  Dim ModifierKeys As RegisterHotKeyModifiers
  hIndex = GetHotkeyIndexFromID(hWnd, ID)
  If Not hIndex = 0 Then
    ' Copy to locals: the event handler may register or unregister hotkeys,
    ' and the arrays must not be locked while that happens.
    TriggerKey = HotkeyTrigger(hIndex)
    ModifierKeys = HotkeyModifier(hIndex)
    Set Owner = HotKeyFromPtr(HotkeyOwner(hIndex))
    Owner.HotKeyPressedNow TriggerKey, ModifierKeys
    Set Owner = Nothing
  End If
End Sub

' Returns a normal (counted) reference from a weak ObjPtr() reference.
Private Function HotKeyFromPtr(ByVal Ptr As Long) As HotKey
  Dim tmpObject As HotKey
  CopyMemory tmpObject, Ptr, 4&
  Set HotKeyFromPtr = tmpObject
  CopyMemory tmpObject, 0&, 4&
End Function

Private Function GetNewUniqueIdentifier(NewID As Long) As Boolean
  Dim nID As Long
  ' The counter makes the atom name unique within this process,
  ' so two hotkeys can never get the same ID.
  IdentifierCounter = (IdentifierCounter + 1)
  nID = (GlobalAddAtom("ube_hotkey" & IdentifierCounter & "_" & Now & Timer) And &HFFFF&)
  If nID = 0 Then
    NewID = 0
    GetNewUniqueIdentifier = False
  Else
    NewID = nID
    GetNewUniqueIdentifier = True
  End If
End Function

Private Sub ReleaseIdentifier(ID As Long)
  Call GlobalDeleteAtom(ID)
End Sub

Public Function HotKeyWinProc(ByVal hWnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
  Dim hIndex As Long
  If uMsg = WM_HOTKEY Then
    If Not GetHotkeyIndexFromID(hWnd, wParam) = 0 Then
      HotkeyPressed hWnd, wParam
      HotKeyWinProc = 0
      Exit Function
    End If
  End If
  hIndex = GethWndIndex(hWnd)
  If Not hIndex = 0 Then
    HotKeyWinProc = CallWindowProc(OldHotkeyWindowProc(hIndex), hWnd, uMsg, wParam, lParam)
  Else
    HotKeyWinProc = DefWindowProc(hWnd, uMsg, wParam, lParam)
  End If
End Function
