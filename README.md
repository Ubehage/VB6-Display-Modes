# VB6 DisplayMode Selector

VB6 class that enumerates and selects monitor display modes (resolution and color depth).

Yes, the name sucks. It is what it is.

This repository contains one DLL exposing two classes:
- DisplayModes — an enumerating class that populates the available display modes automatically when created.
- DisplayMode — a value class representing a single display mode and able to apply itself to the monitor.

Use this when you need to list supported resolutions/color depths or temporarily switch the display mode from VB6.

---

## Limitations

This seems to only work on the first monitor. Other monitors are unaffected.

---

## Interface

### DisplayModes (enumerating class)
Properties
- **Count** (Long, Read-only). Returns the number of available display modes supported by the monitor.
- **DisplayMode(Index)**. Returns a DisplayMode object for the given index.

Functions
- **GetDisplayMode(Width As Long, Height As Long, Bits As Long)**. Returns a DisplayMode object matching the requested Width, Height and Bits if the mode is supported; otherwise returns Nothing.
- **GetCurrentDisplayMode()**. Returns a DisplayMode object describing the current monitor resolution and color depth.

### DisplayMode (represents one mode)
Properties (Read-only)
- **Width** (Long) — Width in pixels
- **Height** (Long) — Height in pixels
- **Bits** (Long) — Color depth in bits
- **Colors** (Long) — Number of colors supported (derived from Bits)

Functions
- **UseThisMode()**. Applies this display mode (changes screen resolution and color depth).

---

## Requirements

- Visual Basic 6.

---

## License

[MIT License](LICENSE)  
Copyright © Ubehage

---

## Credits

Created by Ubehage  

[GitHub Profile](https://github.com/Ubehage)
