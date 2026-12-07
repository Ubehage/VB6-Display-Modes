Attribute VB_Name = "modGlobal"
Option Explicit

Public Const CCDEVICENAME = 32
Public Const CCFORMNAME = 32

Public Const DM_BITSPERPEL = &H40000
Public Const DM_PELSWIDTH = &H80000
Public Const DM_PELSHEIGHT = &H100000
Public Const DM_DISPLAYFLAGS = &H200000

Public Const CDS_FORCE = &H80000000

' EnumDisplaySettings: the current mode instead of a mode number.
Public Const ENUM_CURRENT_SETTINGS As Long = -1

Public Const DISPLAY_DEVICE_ATTACHED_TO_DESKTOP As Long = &H1
Public Const DISPLAY_DEVICE_PRIMARY_DEVICE As Long = &H4
Public Const DISPLAY_DEVICE_MIRRORING_DRIVER As Long = &H8

' DEVMODEA, display version (156 bytes). The size passed in dmSize must be Len(), not LenB():
' Windows gets the ANSI copy, where each fixed-length string takes one byte per character.
Public Type DEVMODE
  dmDeviceName As String * CCDEVICENAME
  dmSpecVersion As Integer
  dmDriverVersion As Integer
  dmSize As Integer
  dmDriverExtra As Integer
  dmFields As Long
  dmPositionX As Long
  dmPositionY As Long
  dmDisplayOrientation As Long
  dmDisplayFixedOutput As Long
  dmColor As Integer
  dmDuplex As Integer
  dmYResolution As Integer
  dmTTOption As Integer
  dmCollate As Integer
  dmFormName As String * CCFORMNAME
  dmLogPixels As Integer
  dmBitsPerPel As Long
  dmPelsWidth As Long
  dmPelsHeight As Long
  dmDisplayFlags As Long
  dmDisplayFrequency As Long
  dmICMMethod As Long
  dmICMIntent As Long
  dmMediaType As Long
  dmDitherType As Long
  dmReserved1 As Long
  dmReserved2 As Long
  dmPanningWidth As Long
  dmPanningHeight As Long
End Type

' DISPLAY_DEVICEA (424 bytes).
Public Type DISPLAY_DEVICE
  cb As Long
  DeviceName As String * 32
  DeviceString As String * 128
  StateFlags As Long
  DeviceID As String * 128
  DeviceKey As String * 128
End Type

' lpszDeviceName: a device name such as "\\.\DISPLAY2", or vbNullString for the main display.
Public Declare Function EnumDisplaySettings Lib "user32" Alias "EnumDisplaySettingsA" (ByVal lpszDeviceName As String, ByVal iModeNum As Long, lpDevMode As DEVMODE) As Long
Public Declare Function EnumDisplayDevices Lib "user32" Alias "EnumDisplayDevicesA" (ByVal lpDevice As String, ByVal iDevNum As Long, lpDisplayDevice As DISPLAY_DEVICE, ByVal dwFlags As Long) As Long
Public Declare Function ChangeDisplaySettingsEx Lib "user32" Alias "ChangeDisplaySettingsExA" (ByVal lpszDeviceName As String, lpDevMode As DEVMODE, ByVal hWnd As Long, ByVal dwFlags As Long, ByVal lParam As Long) As Long

' Changes the mode of a display. DeviceName "" means the main display.
Public Function ChangeDisplayMode(DeviceName As String, Width As Long, Height As Long, Bits As Long) As Boolean
  Dim dMode As DEVMODE
  With dMode
    .dmPelsWidth = Width
    .dmPelsHeight = Height
    .dmBitsPerPel = Bits
    .dmFields = DM_PELSWIDTH Or DM_PELSHEIGHT Or DM_BITSPERPEL
    .dmSize = Len(dMode)
  End With
  ChangeDisplayMode = (ChangeDisplaySettingsEx(DeviceArgument(DeviceName), dMode, 0, CDS_FORCE, 0) = 0)
End Function

' The device name as an API argument: vbNullString (a null pointer) for "", which means the main display.
Public Function DeviceArgument(DeviceName As String) As String
  If Len(DeviceName) = 0 Then
    DeviceArgument = vbNullString
  Else
    DeviceArgument = DeviceName
  End If
End Function

' The text of a fixed-length string field, up to the first null character.
Public Function FixedToString(Text As String) As String
  Dim n As Long
  n = InStr(1, Text, vbNullChar)
  If n = 0 Then
    FixedToString = RTrim$(Text)
  Else
    FixedToString = Left$(Text, (n - 1))
  End If
End Function
