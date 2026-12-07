VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Monitors"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

' The displays that are part of the desktop, listed when the object is created.
' Monitors(1), Monitors("\.\DISPLAY2") and For Each all work.

Dim m_Monitors As Collection

Public Property Get Count() As Long
  Count = m_Monitors.Count
End Property

' A monitor by position (1 to Count) or by device name. Nothing if there is no such monitor.
Public Property Get Monitor(Index As Variant) As Monitor
Attribute Monitor.VB_UserMemId = 0
  On Error Resume Next
  Set Monitor = m_Monitors(Index)
  ' Not found: return Nothing without leaving the error in the caller's Err.
  Err.Clear
End Property

' The primary monitor (the one with the taskbar and the desktop at 0, 0).
Public Property Get Primary() As Monitor
  Dim m As Monitor
  For Each m In m_Monitors
    If m.IsPrimary Then
      Set Primary = m
      Exit For
    End If
  Next
End Property

Public Function NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "40"
  Set NewEnum = m_Monitors.[_NewEnum]
End Function

' Lists the monitors again, for example after one was added or removed.
' The Monitor objects are new; ones you still hold keep their old values.
Public Sub Refresh()
  Dim Adapter As DISPLAY_DEVICE
  Dim i As Long
  Dim m As Monitor
  Set m_Monitors = New Collection
  Do
    Adapter.cb = Len(Adapter)
    If EnumDisplayDevices(vbNullString, i, Adapter, 0) = 0 Then Exit Do
    If Not ((Adapter.StateFlags And DISPLAY_DEVICE_ATTACHED_TO_DESKTOP) = 0) Then
      If (Adapter.StateFlags And DISPLAY_DEVICE_MIRRORING_DRIVER) = 0 Then
        Set m = New Monitor
        m.Init Adapter, (m_Monitors.Count + 1)
        m_Monitors.Add m, m.DeviceName
      End If
    End If
    i = (i + 1)
  Loop
End Sub

Private Sub Class_Initialize()
  Refresh
End Sub
