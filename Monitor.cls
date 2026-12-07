VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Monitor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

' One display that is part of the desktop. Made by Monitors.

Dim m_Index As Long
Dim m_DeviceName As String
Dim m_AdapterName As String
Dim m_MonitorName As String
Dim m_IsPrimary As Boolean

Dim m_Left As Long
Dim m_Top As Long
Dim m_Width As Long
Dim m_Height As Long
Dim m_Bits As Long
Dim m_Frequency As Long

Dim m_DisplayModes As DisplayModes

' Position in Monitors (1 to Monitors.Count).
Public Property Get Index() As Long
  Index = m_Index
End Property
' The display's device name, for example "\.\DISPLAY2". Use it for DisplayModes.DeviceName.
Public Property Get DeviceName() As String
  DeviceName = m_DeviceName
End Property
' The graphics adapter, for example "NVIDIA GeForce ...".
Public Property Get AdapterName() As String
  AdapterName = m_AdapterName
End Property
' The monitor, for example "Generic PnP Monitor". Empty if Windows does not say.
Public Property Get MonitorName() As String
  MonitorName = m_MonitorName
End Property
Public Property Get IsPrimary() As Boolean
  IsPrimary = m_IsPrimary
End Property
' Position on the desktop, in pixels. The primary monitor is at 0, 0.
Public Property Get Left() As Long
  Left = m_Left
End Property
Public Property Get Top() As Long
  Top = m_Top
End Property
' The current mode. Call Refresh after a mode change to read it again.
Public Property Get Width() As Long
  Width = m_Width
End Property
Public Property Get Height() As Long
  Height = m_Height
End Property
Public Property Get Bits() As Long
  Bits = m_Bits
End Property
Public Property Get Frequency() As Long
  Frequency = m_Frequency
End Property
' The display modes of this monitor. Made the first time it is used.
Public Property Get DisplayModes() As DisplayModes
  If m_DisplayModes Is Nothing Then
    Set m_DisplayModes = New DisplayModes
    m_DisplayModes.DeviceName = m_DeviceName
  End If
  Set DisplayModes = m_DisplayModes
End Property

' Reads the current position and mode again.
Public Sub Refresh()
  Dim dMode As DEVMODE
  dMode.dmSize = Len(dMode)
  If Not EnumDisplaySettings(DeviceArgument(m_DeviceName), ENUM_CURRENT_SETTINGS, dMode) = 0 Then
    With dMode
      m_Left = .dmPositionX
      m_Top = .dmPositionY
      m_Width = .dmPelsWidth
      m_Height = .dmPelsHeight
      m_Bits = .dmBitsPerPel
      m_Frequency = .dmDisplayFrequency
    End With
  End If
End Sub

Friend Sub Init(Adapter As DISPLAY_DEVICE, New_Index As Long)
  Dim Mon As DISPLAY_DEVICE
  m_Index = New_Index
  m_DeviceName = FixedToString(Adapter.DeviceName)
  m_AdapterName = FixedToString(Adapter.DeviceString)
  m_IsPrimary = Not ((Adapter.StateFlags And DISPLAY_DEVICE_PRIMARY_DEVICE) = 0)
  ' The monitor on this adapter output.
  Mon.cb = Len(Mon)
  If Not EnumDisplayDevices(m_DeviceName, 0, Mon, 0) = 0 Then
    m_MonitorName = FixedToString(Mon.DeviceString)
  End If
  Refresh
End Sub
