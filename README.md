# VB6 HotKey Class

A small event-driven HotKey wrapper for Visual Basic 6.

This project is implemented as a DLL but is intentionally simple:
The code can be copied directly into other VB6 projects and used without external dependencies or runtime modules.
It uses the Windows RegisterHotKey / UnregisterHotKey API and receives WM_HOTKEY messages, exposing a clean VB6-friendly interface.

Key points
- Event-driven: raises a `HotkeyPressed` event when a registered hotkey is pressed.
- Supports multiple hotkeys at once, and several HotKey objects can share one window.
- Hooks one key combined with any of the modifier keys Ctrl / Alt / Shift (Ctrl+Shift by default).
- No external dependencies; can be used either by referencing the compiled DLL or by copying the class and supporting modules into your project.

Lightweight, responsive, and optimized for simplicity.

---

## Requirements

- Visual Basic 6

---

## Design Overview

- Class exposes:
  - Event: `HotkeyPressed(HotKey As HOTKEY_Item)` — invoked when a registered hotkey is pressed.
  - Properties:
    - `hWnd As Long` — owner window handle (must be set to `Form.hWnd` or similar). Changing it unregisters all hotkeys of the object.
    - `HotKeys As Long` — read-only count of currently registered hotkeys.
    - `HotKey(Index) As HOTKEY_Item` — returns the registered hotkey at the given index (1 to `HotKeys`).
      `HotKey(0, KeyCode, SpecialKeys)` looks a hotkey up by its key instead.
  - Functions (all return `True` on success):
    - `RegisterHotKey(KeyCode, Optional SpecialKeys = hkControl Or hkShift)`
    - `UnRegisterHotKey(KeyCode, Optional SpecialKeys = hkControl Or hkShift)`
    - `UnregisterAllHotKeys()`

- Type:
  - `HOTKEY_Item`:
    - `Key As KeyCodeConstants`
    - `Modifier As RegisterHotKeyModifiers`

---

## Modifier constants and key codes

- `RegisterHotKeyModifiers`: `hkAlt` (1), `hkControl` (2), `hkShift` (4). Combine them with `Or`, for example `hkControl Or hkAlt`.
- The key is one of VB6's `KeyCodeConstants`, for example `vbKeyF8` or `vbKeyA`.

## Best practices and tips

- Always set `hWnd` to the form that should own the hotkeys before calling `RegisterHotKey`.
- Unregister hotkeys in `Form_Unload` (or appropriate shutdown path) using `UnregisterAllHotKeys`, or set the object to `Nothing`: that also releases its hotkeys.
- The class does not check the modifiers. A hotkey with no modifier, or only one, takes that key away from every other program while it is registered, so prefer at least two.
- You may register and unregister hotkeys inside the `HotkeyPressed` event.
- The class assigns and manages internal IDs for each registration; you need to call `UnRegisterHotKey` with the same KeyCode and Modifiers.
- If `RegisterHotKey` fails, another application may already hold that global hotkey — handle this gracefully.

---

## License

[MIT License](LICENSE)  
Copyright © Ubehage

---

## Credits

Created by Ubehage  

[GitHub Profile](https://github.com/Ubehage)