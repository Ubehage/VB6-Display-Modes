VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "DisplayModes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Dim m_Count As Long
Dim m_DisplayMode() As DisplayMode

' The display to list the modes of, for example "\.\DISPLAY2" ("" = the main display).
Dim m_DeviceName As String

Public Property Get Count() As Long
  Count = m_Count
End Property
Public Property Get DisplayMode(Index As Long) As DisplayMode
  Set DisplayMode = m_DisplayMode(Index)
End Property
Public Property Get DeviceName() As String
  DeviceName = m_DeviceName
End Property
' Selects the display to work with and lists its modes. "" selects the main display.
' Use Monitors to find the device names (Monitor.DeviceName), or Monitor.DisplayModes directly.
Public Property Let DeviceName(New_DeviceName As String)
  If Not m_DeviceName = New_DeviceName Then
    m_DeviceName = New_DeviceName
    Refresh
  End If
End Property

Public Function GetDisplayMode(Width As Long, Height As Long, Bits As Long) As DisplayMode
  Dim i As Long
  i = GetDisplayModeIndex(Width, Height, Bits)
  If Not i = 0 Then
    Set GetDisplayMode = m_DisplayMode(i)
  End If
End Function

' The mode the display is in now, or Nothing if the display is not found.
Public Function GetCurrentDisplayMode() As DisplayMode
  Dim dMode As DEVMODE
  Dim sWidth As Long
  Dim sHeight As Long
  Dim sBits As Long
  dMode.dmSize = Len(dMode)
  If Not EnumDisplaySettings(DeviceArgument(m_DeviceName), ENUM_CURRENT_SETTINGS, dMode) = 0 Then
    sWidth = dMode.dmPelsWidth
    sHeight = dMode.dmPelsHeight
    sBits = dMode.dmBitsPerPel
    Set GetCurrentDisplayMode = GetDisplayMode(sWidth, sHeight, sBits)
  End If
End Function

Public Sub Refresh()
  Clear
  GetDisplayModes
End Sub

Private Sub Clear()
  m_Count = 0
  Erase m_DisplayMode
End Sub

Private Function GetDisplayModeIndex(Width As Long, Height As Long, Bits As Long) As Long
  Dim i As Long
  For i = 1 To m_Count
    If ((m_DisplayMode(i).Width = Width And m_DisplayMode(i).Height = Height) And m_DisplayMode(i).Bits = Bits) Then
      GetDisplayModeIndex = i
      Exit For
    End If
  Next
End Function

Private Sub AddDisplayMode(Width As Long, Height As Long, Bits As Long)
  If (m_Count Mod 10) = 0 Then
    ReDim Preserve m_DisplayMode(1 To (m_Count + 10)) As DisplayMode
  End If
  m_Count = (m_Count + 1)
  Set m_DisplayMode(m_Count) = New DisplayMode
  With m_DisplayMode(m_Count)
    .DeviceName = m_DeviceName
    .Width = Width
    .Height = Height
    .Bits = Bits
  End With
End Sub

Private Sub GetDisplayModes()
  Dim dMode As DEVMODE
  Dim dM As Long
  dM = 0
  Do
    dMode.dmSize = Len(dMode)
    If EnumDisplaySettings(DeviceArgument(m_DeviceName), dM, dMode) = 0 Then Exit Do
    If dMode.dmBitsPerPel > 4 Then
      AddNewDisplayMode dMode
    End If
    dM = (dM + 1)
  Loop
End Sub

Private Sub AddNewDisplayMode(NewMode As DEVMODE)
  Dim nWidth As Long
  Dim nHeight As Long
  Dim nBits As Long
  With NewMode
    nWidth = .dmPelsWidth
    nHeight = .dmPelsHeight
    nBits = .dmBitsPerPel
  End With
  If Not IsDisplayModeAdded(nWidth, nHeight, nBits) Then
    AddDisplayMode nWidth, nHeight, nBits
  End If
End Sub

Private Function IsDisplayModeAdded(Width As Long, Height As Long, Bits As Long) As Boolean
  IsDisplayModeAdded = Not (GetDisplayModeIndex(Width, Height, Bits) = 0)
End Function

Private Sub Class_Initialize()
  Refresh
End Sub

Private Sub Class_Terminate()
  Clear
End Sub
