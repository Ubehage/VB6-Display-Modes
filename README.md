# VB6 DisplayMode Selector

VB6 class that enumerates and selects monitor display modes (resolution and color depth).

Yes, the name sucks. It is what it is.

This repository contains one DLL exposing four classes:
- Monitors — lists the monitors that are part of the desktop, automatically when created.
- Monitor — one monitor: its name, position, current mode, and its display modes.
- DisplayModes — an enumerating class that populates the available display modes of one monitor automatically when created.
- DisplayMode — a value class representing a single display mode and able to apply itself to its monitor.

Use this when you need to list monitors and their supported resolutions/color depths, or temporarily switch the display mode of a monitor from VB6.

---

## Examples

```vb
' Every monitor and its current mode.
Dim ms As New Monitors
Dim m As Monitor
For Each m In ms
  Debug.Print m.Index, m.DeviceName, m.Width & "x" & m.Height & "x" & m.Bits, IIf(m.IsPrimary, "primary", "")
Next

' The modes of the second monitor, and switching it to 1280x1024 in 32 bits.
Dim dm As DisplayMode
If ms.Count >= 2 Then
  Set dm = ms(2).DisplayModes.GetDisplayMode(1280, 1024, 32)
  If Not dm Is Nothing Then
    If Not dm.UseThisMode Then MsgBox "Windows refused the mode."
  End If
End If

' Without Monitors: DisplayModes works on the primary monitor, as before,
' or on the monitor you name.
Dim modes As New DisplayModes
modes.DeviceName = "\\.\DISPLAY2"
```

---

## Interface

### Monitors (enumerating class)
Properties
- **Count** (Long, Read-only). The number of monitors that are part of the desktop.
- **Monitor(Index)** (default). A Monitor by position (1 to Count) or by device name, for example `ms(2)` or `ms("\\.\DISPLAY2")`. Nothing if there is no such monitor.
- **Primary**. The primary monitor.

Supports `For Each`.

Functions
- **Refresh()**. Lists the monitors again, for example after one was added or removed. This makes new Monitor objects.

### Monitor (represents one monitor)
Properties (Read-only)
- **Index** (Long) — Position in Monitors.
- **DeviceName** (String) — For example `\\.\DISPLAY2`.
- **AdapterName** (String) — The graphics adapter.
- **MonitorName** (String) — The monitor, as Windows names it (often "Generic PnP Monitor").
- **IsPrimary** (Boolean)
- **Left**, **Top** (Long) — Position on the desktop. The primary monitor is at 0, 0.
- **Width**, **Height**, **Bits**, **Frequency** (Long) — The current mode.
- **DisplayModes** — The display modes of this monitor.

Functions
- **Refresh()**. Reads the position and current mode again (for example after a mode change).

### DisplayModes (enumerating class)
Properties
- **Count** (Long, Read-only). Returns the number of available display modes supported by the monitor.
- **DisplayMode(Index)**. Returns a DisplayMode object for the given index.
- **DeviceName** (String). The monitor to work with, for example `\\.\DISPLAY2`. Empty (the default) means the primary monitor. Setting it lists that monitor's modes. An unknown name gives no modes.

Functions
- **GetDisplayMode(Width As Long, Height As Long, Bits As Long)**. Returns a DisplayMode object matching the requested Width, Height and Bits if the mode is supported; otherwise returns Nothing.
- **GetCurrentDisplayMode()**. Returns a DisplayMode object describing the current resolution and color depth of the monitor.
- **Refresh()**. Lists the modes again.

### DisplayMode (represents one mode)
Properties (Read-only)
- **Width** (Long) — Width in pixels
- **Height** (Long) — Height in pixels
- **Bits** (Long) — Color depth in bits
- **Colors** (Double) — Number of colors supported (derived from Bits)
- **DeviceName** (String) — The monitor this mode belongs to (empty: the primary monitor).

Functions
- **UseThisMode() As Boolean**. Applies this display mode to its monitor (changes screen resolution and color depth). Returns True if Windows accepted it. The other monitors are not changed.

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
