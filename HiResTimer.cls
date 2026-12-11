VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "HiResTimer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' A windowless, high-resolution timer (about 1 ms).
' Works like VB's Timer control: set Interval (ms) and Enabled.
' An Interval of 0 stops the timer. Needs modHiResTimer.bas.

Private m_Slot As Long        ' slot in modHiResTimer while running, else 0
Private m_Enabled As Boolean
Private m_Interval As Long

Private Const defEnabled As Boolean = False
Private Const defInterval As Long = 0

Public Event Timer()

Private Sub Class_Initialize()
   ' Set default values for members
   m_Enabled = defEnabled
   m_Interval = defInterval
End Sub

Private Sub Class_Terminate()
   ' Make sure timer is wiped out.
   StopTimer
End Sub

' ****************************************************
'  Public Properties
' ****************************************************
Public Property Get Enabled() As Boolean
   ' Return cached setting.
   Enabled = m_Enabled
End Property

Public Property Let Enabled(ByVal NewEnabled As Boolean)
   m_Enabled = NewEnabled
   Restart
End Property

Public Property Get Interval() As Long
   Interval = m_Interval
End Property

Public Property Let Interval(ByVal NewInterval As Long)
   If NewInterval >= 0 Then
      m_Interval = NewInterval
      Restart
   End If
End Property

' ****************************************************
'  Internal
' ****************************************************
Friend Sub RaiseTimer()
   ' Called by modHiResTimer on the program's own thread.
   RaiseEvent Timer
End Sub

Private Sub Restart()
   ' Stop the current timer, if running, and start a new one if requested.
   ' An interval of zero implicitly disables the timer.
   StopTimer
   If m_Enabled And m_Interval > 0 Then
      m_Slot = HiResTimerStart(ObjPtr(Me), m_Interval)
   End If
End Sub

Private Sub StopTimer()
   If m_Slot <> 0 Then
      HiResTimerStop m_Slot
      m_Slot = 0
   End If
End Sub
