Attribute VB_Name = "modHiResTimer"
Option Explicit

' High-resolution, windowless timer support for HiResTimer.
'
' All HiResTimers share one multimedia one-shot timer (timeSetEvent, about 1 ms
' resolution), set for whichever HiResTimer is due next. A process can have
' only 16 multimedia timers, so they are not used one per HiResTimer.
'
' The multimedia timer calls back on a system thread, where VB code must not
' run. So the callback is a small machine-code thunk that only posts a
' message to a hidden message-only window owned by this module. The window
' procedure, on the program's own thread, raises the Timer event of every
' HiResTimer that is due and sets the one-shot timer again.
'
' Deadlines are absolute, so ticks do not drift. Like WM_TIMER, ticks do not
' pile up: when the program is too busy, missed ticks are skipped.
'
' If no multimedia timer is available, SetTimer on the hidden window is used
' instead, with the usual 10-16 ms steps.

Private Declare Function timeSetEvent Lib "winmm.dll" (ByVal uDelay As Long, ByVal uResolution As Long, ByVal lpFunction As Long, ByVal dwUser As Long, ByVal uFlags As Long) As Long
Private Declare Function timeKillEvent Lib "winmm.dll" (ByVal uID As Long) As Long
Private Declare Function timeBeginPeriod Lib "winmm.dll" (ByVal uPeriod As Long) As Long
Private Declare Function timeEndPeriod Lib "winmm.dll" (ByVal uPeriod As Long) As Long
Private Declare Function QueryPerformanceCounter Lib "kernel32" (lpPerformanceCount As Currency) As Long
Private Declare Function QueryPerformanceFrequency Lib "kernel32" (lpFrequency As Currency) As Long
Private Declare Function SetTimer Lib "user32" (ByVal hWnd As Long, ByVal nIDEvent As Long, ByVal uElapse As Long, ByVal lpTimerFunc As Long) As Long
Private Declare Function KillTimer Lib "user32" (ByVal hWnd As Long, ByVal nIDEvent As Long) As Long
Private Declare Function CreateWindowEx Lib "user32" Alias "CreateWindowExA" (ByVal dwExStyle As Long, ByVal lpClassName As String, ByVal lpWindowName As String, ByVal dwStyle As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hWndParent As Long, ByVal hMenu As Long, ByVal hInstance As Long, ByVal lpParam As Long) As Long
Private Declare Function PostMessage Lib "user32" Alias "PostMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function DestroyWindow Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function CallWindowProc Lib "user32" Alias "CallWindowProcA" (ByVal lpPrevWndFunc As Long, ByVal hWnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function GetModuleHandle Lib "kernel32" Alias "GetModuleHandleA" (ByVal lpModuleName As String) As Long
Private Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, ByVal lpProcName As String) As Long
Private Declare Function GetTickCount Lib "kernel32" () As Long
Private Declare Function VirtualAlloc Lib "kernel32" (ByVal lpAddress As Long, ByVal dwSize As Long, ByVal flAllocationType As Long, ByVal flProtect As Long) As Long
Private Declare Function FlushInstructionCache Lib "kernel32" (ByVal hProcess As Long, ByVal lpBaseAddress As Long, ByVal dwSize As Long) As Long
Private Declare Function GetCurrentProcess Lib "kernel32" () As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)
Private Declare Function SetProcessInformation Lib "kernel32" (ByVal hProcess As Long, ByVal ProcessInformationClass As Long, ProcessInformation As Any, ByVal ProcessInformationSize As Long) As Long

Private Type PROCESS_POWER_THROTTLING_STATE
   Version As Long
   ControlMask As Long
   StateMask As Long
End Type

Private Type TimerSlot
   Obj As Long          ' ObjPtr of the HiResTimer (uncounted), 0 = slot free
   Interval As Long     ' ms
   NextDue As Double    ' ms, on the NowMs clock
   InEvent As Boolean   ' its Timer event is running
End Type

Private Const TIME_ONESHOT As Long = &H0
Private Const TIME_KILL_SYNCHRONOUS As Long = &H100
Private Const MEM_COMMIT As Long = &H1000
Private Const MEM_RESERVE As Long = &H2000
Private Const PAGE_EXECUTE_READWRITE As Long = &H40
Private Const GWL_WNDPROC As Long = (-4)
Private Const HWND_MESSAGE As Long = (-3)
Private Const WM_TIMER As Long = &H113
Private Const WM_HIRESTIMER As Long = &H81B7&         ' WM_APP + &H1B7
Private Const WM_TIMER_ID As Long = 1
Private Const ProcessPowerThrottling As Long = 4
Private Const PROCESS_POWER_THROTTLING_CURRENT_VERSION As Long = 1
Private Const PROCESS_POWER_THROTTLING_IGNORE_TIMER_RESOLUTION As Long = &H4

Private Const THUNK_SIZE As Long = 64
Private Const FLAG_OFFSET As Long = 60              ' "message posted" flag in the thunk
Private Const MAX_WAIT As Long = 60000              ' longer waits are done in steps
Private Const EARLY As Double = 0.5                 ' ms a tick may come early

Private m_Slots() As TimerSlot
Private m_SlotCount As Long
Private m_Active As Long
Private m_InDispatch As Long
Private m_hWnd As Long
Private m_OldProc As Long

Private m_Inited As Boolean
Private m_PostMessage As Long
Private m_Thunk As Long
Private m_MsPerCount As Double  ' 0 = no performance counter: use GetTickCount

Private m_MMID As Long          ' pending multimedia one-shot, 0 = none
Private m_MMGen As Long         ' identifies the pending one-shot's message
Private m_WMPending As Boolean  ' pending SetTimer fallback
Private m_WakeAt As Double      ' when the pending wake-up is due
Private m_SelfPosted As Boolean ' a wake-up message posted by Reschedule is queued
Private m_LastWasSelf As Boolean

' ****************************************************
'  Called by HiResTimer
' ****************************************************
Public Function HiResTimerStart(ByVal ObjAddr As Long, ByVal Interval As Long) As Long
   ' Starts a timer for the HiResTimer at ObjAddr.
   ' Returns its slot number, or 0 on failure.
   Dim i As Long

   If Not m_Inited Then InitStatics
   If m_hWnd = 0 Then
      If Not CreateMsgWindow() Then Exit Function
   End If

   ' Find a free slot, or add one.
   For i = 1 To m_SlotCount
      If m_Slots(i).Obj = 0 Then Exit For
   Next i
   If i > m_SlotCount Then
      m_SlotCount = m_SlotCount + 1
      ReDim Preserve m_Slots(1 To m_SlotCount)
      i = m_SlotCount
   End If

   m_Slots(i).Obj = ObjAddr
   m_Slots(i).Interval = Interval
   m_Slots(i).NextDue = NowMs() + Interval
   m_Slots(i).InEvent = False

   m_Active = m_Active + 1
   If m_Active = 1 Then Call timeBeginPeriod(1)
   Reschedule
   HiResTimerStart = i
End Function

Public Sub HiResTimerStop(ByVal Slot As Long)
   If Slot < 1 Or Slot > m_SlotCount Then Exit Sub
   If m_Slots(Slot).Obj = 0 Then Exit Sub

   m_Slots(Slot).Obj = 0
   m_Slots(Slot).InEvent = False
   m_Active = m_Active - 1
   If m_Active = 0 Then
      CancelWake
      Call timeEndPeriod(1)
      ReleaseWindowIfIdle
   End If
   ' Otherwise the pending wake-up stays. If it was for this timer, it
   ' finds nothing due and sets the next one.
End Sub

' ****************************************************
'  Scheduling
' ****************************************************
Private Sub Reschedule()
   ' Make sure a wake-up is pending for the earliest due timer.
   Dim i As Long
   Dim Now_ As Double
   Dim Earliest As Double
   Dim Found As Boolean
   Dim Delay As Long

   If m_Active = 0 Then
      CancelWake
      Exit Sub
   End If
   If m_SelfPosted Then Exit Sub  ' a wake-up message is already queued

   For i = 1 To m_SlotCount
      If m_Slots(i).Obj <> 0 And Not m_Slots(i).InEvent Then
         If Not Found Or m_Slots(i).NextDue < Earliest Then
            Earliest = m_Slots(i).NextDue
            Found = True
         End If
      End If
   Next i
   If Not Found Then Exit Sub    ' all running timers are inside their event

   Now_ = NowMs()
   If Earliest - Now_ <= EARLY And Not m_LastWasSelf Then
      ' Already due: a timer that is a little late. Wake up at once instead
      ' of waiting at least 1 ms. Never twice in a row, so that keyboard
      ' and mouse input is not starved.
      CancelWake
      If PostMessage(m_hWnd, WM_HIRESTIMER, 1, 0) <> 0 Then
         m_SelfPosted = True
         Exit Sub
      End If
   End If
   If Earliest - Now_ > MAX_WAIT Then
      Delay = MAX_WAIT
   Else
      Delay = Int(Earliest - Now_ + 0.5)
      If Delay < 1 Then Delay = 1
   End If

   If m_MMID <> 0 Or m_WMPending Then
      ' A wake-up is pending. Keep it if it comes early enough.
      If m_WakeAt <= Now_ + Delay + EARLY Then Exit Sub
      CancelWake
      If m_MMID <> 0 Then Exit Sub   ' it has already fired: its message is on the way
   End If

   If m_Thunk <> 0 Then
      If m_MMGen = &H7FFFFFFF Then m_MMGen = 1 Else m_MMGen = m_MMGen + 1
      WriteThunk m_MMGen
      m_MMID = timeSetEvent(Delay, 1, m_Thunk, 0, TIME_ONESHOT Or TIME_KILL_SYNCHRONOUS)
   End If
   If m_MMID = 0 Then
      m_WMPending = (SetTimer(m_hWnd, WM_TIMER_ID, Delay, 0) <> 0)
   End If
   m_WakeAt = Now_ + Delay
End Sub

Private Sub CancelWake()
   ' Cancel the pending wake-up, unless it has already fired (then its
   ' message is on the way and m_MMID stays set until it arrives).
   If m_MMID <> 0 Then
      If Not ThunkFired() Then
         Call timeKillEvent(m_MMID)
         m_MMID = 0
      End If
   End If
   If m_WMPending Then
      Call KillTimer(m_hWnd, WM_TIMER_ID)
      m_WMPending = False
   End If
End Sub

Private Sub Dispatch()
   ' Raise the Timer event of every timer that is due.
   Dim i As Long
   Dim Now_ As Double
   Dim ObjAddr As Long
   Dim oTimer As HiResTimer

   m_InDispatch = m_InDispatch + 1
   Now_ = NowMs()
   i = 1
   Do While i <= m_SlotCount
      If m_Slots(i).Obj <> 0 And Not m_Slots(i).InEvent Then
         If m_Slots(i).NextDue - Now_ <= EARLY Then
            ' Next deadline. A tick that is a little late may catch up, but
            ' if the program fell a whole interval behind, skip missed ticks.
            m_Slots(i).NextDue = m_Slots(i).NextDue + m_Slots(i).Interval
            If Now_ - m_Slots(i).NextDue >= m_Slots(i).Interval Then m_Slots(i).NextDue = Now_ + m_Slots(i).Interval
            ObjAddr = m_Slots(i).Obj
            m_Slots(i).InEvent = True

            ' Take a counted reference, so the object stays alive even if the
            ' event handler releases the last reference of its own.
            Set oTimer = ObjFromPtr(ObjAddr)
            On Error Resume Next
            oTimer.RaiseTimer
            On Error GoTo 0
            ' The handler may have stopped this timer, or stopped and
            ' started it again (which clears InEvent itself).
            If m_Slots(i).Obj = ObjAddr Then m_Slots(i).InEvent = False
            Set oTimer = Nothing

            Now_ = NowMs()
         End If
      End If
      i = i + 1
   Loop
   m_InDispatch = m_InDispatch - 1

   Reschedule
   ReleaseWindowIfIdle
End Sub

Private Function NowMs() As Double
   Dim c As Currency
   If m_MsPerCount <> 0 Then
      Call QueryPerformanceCounter(c)
      NowMs = c * m_MsPerCount
   Else
      ' Unsigned tick count, so it does not jump when it passes 2^31.
      NowMs = GetTickCount()
      If NowMs < 0 Then NowMs = NowMs + 4294967296#
   End If
End Function

' ****************************************************
'  Hidden window
' ****************************************************
Private Function CreateMsgWindow() As Boolean
   ' A message-only window. Before Windows 2000 HWND_MESSAGE is not
   ' supported, so fall back to an ordinary hidden top-level window.
   m_hWnd = CreateWindowEx(0, "STATIC", "HiResTimer", 0, 0, 0, 0, 0, HWND_MESSAGE, 0, 0, 0)
   If m_hWnd = 0 Then m_hWnd = CreateWindowEx(0, "STATIC", "HiResTimer", 0, 0, 0, 0, 0, 0, 0, 0, 0)
   If m_hWnd = 0 Then Exit Function
   m_OldProc = SetWindowLong(m_hWnd, GWL_WNDPROC, AddressOf WndProc)
   ' Messages queued for the last window are gone with it.
   m_MMID = 0
   m_SelfPosted = False
   m_LastWasSelf = False
   CreateMsgWindow = True
End Function

Private Sub ReleaseWindowIfIdle()
   ' Destroy the window when no timer runs, so that a DLL containing this
   ' code can be unloaded safely. Not while a Timer event is being raised:
   ' the window is then destroyed when the event returns.
   If m_Active = 0 And m_InDispatch = 0 And m_hWnd <> 0 Then
      CancelWake
      Call SetWindowLong(m_hWnd, GWL_WNDPROC, m_OldProc)
      Call DestroyWindow(m_hWnd)
      m_hWnd = 0
      m_OldProc = 0
   End If
End Sub

Private Function WndProc(ByVal hWnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
   Select Case uMsg
      Case WM_HIRESTIMER
         If wParam = 1 Then
            ' Posted by Reschedule.
            m_SelfPosted = False
            m_LastWasSelf = True
         Else
            ' The one-shot has fired. Older messages (from a one-shot that
            ' fired while being cancelled) only cause an extra check.
            If lParam = m_MMGen Then m_MMID = 0
            m_LastWasSelf = False
         End If
         Dispatch
      Case WM_TIMER
         If wParam = WM_TIMER_ID Then
            Call KillTimer(m_hWnd, WM_TIMER_ID)
            m_WMPending = False
            m_LastWasSelf = False
            Dispatch
         End If
      Case Else
         WndProc = CallWindowProc(m_OldProc, hWnd, uMsg, wParam, lParam)
   End Select
End Function

Private Function ObjFromPtr(ByVal ObjAddr As Long) As HiResTimer
   Dim oTemp As HiResTimer
   CopyMemory oTemp, ObjAddr, 4     ' uncounted copy of the pointer
   Set ObjFromPtr = oTemp           ' counted reference (AddRef)
   CopyMemory oTemp, 0&, 4          ' drop the uncounted copy without Release
End Function

' ****************************************************
'  Initialization and thunk
' ****************************************************
Private Sub InitStatics()
   Dim Freq As Currency
   m_Inited = True
   If QueryPerformanceFrequency(Freq) <> 0 Then
      If Freq > 0 Then m_MsPerCount = 1000# / Freq
   End If
   m_PostMessage = GetProcAddress(GetModuleHandle("user32"), "PostMessageA")
   If m_PostMessage <> 0 Then
      ' Never freed: a late callback must always find its code.
      m_Thunk = VirtualAlloc(0, THUNK_SIZE, MEM_COMMIT Or MEM_RESERVE, PAGE_EXECUTE_READWRITE)
   End If
   KeepTimerResolution
End Sub

Private Sub KeepTimerResolution()
   ' Windows 11 stops honoring timeBeginPeriod for a process whose windows
   ' are all invisible (such as this module's hidden window), and timers
   ' fall back to 15.6 ms steps. This asks Windows to keep honoring it.
   ' SetProcessInformation exists from Windows 8 on; older systems always
   ' honor timeBeginPeriod.
   Dim pts As PROCESS_POWER_THROTTLING_STATE
   If GetProcAddress(GetModuleHandle("kernel32"), "SetProcessInformation") = 0 Then Exit Sub
   pts.Version = PROCESS_POWER_THROTTLING_CURRENT_VERSION
   pts.ControlMask = PROCESS_POWER_THROTTLING_IGNORE_TIMER_RESOLUTION
   pts.StateMask = 0   ' 0 = do not ignore the timer resolution
   Call SetProcessInformation(GetCurrentProcess(), ProcessPowerThrottling, pts, Len(pts))
End Sub

Private Function ThunkFired() As Boolean
   Dim Flag As Long
   CopyMemory Flag, ByVal (m_Thunk + FLAG_OFFSET), 4
   ThunkFired = (Flag <> 0)
End Function

Private Sub WriteThunk(ByVal Gen As Long)
   ' Only called when no one-shot is pending.
   '
   ' void CALLBACK TimeProc(UINT uID, UINT uMsg, DWORD_PTR dwUser, DWORD_PTR dw1, DWORD_PTR dw2)
   '
   '  0: B8 01 00 00 00         mov  eax, 1
   '  5: 87 05 [flag]           xchg [flag], eax        ; set "fired", get old value
   ' 11: 85 C0                  test eax, eax
   ' 13: 75 29                  jnz  56                 ; already fired
   ' 15: 68 [gen]               push Gen                ; lParam
   ' 20: 68 00 00 00 00         push 0                  ; wParam
   ' 25: 68 [msg]               push WM_HIRESTIMER
   ' 30: 68 [hwnd]              push hWnd
   ' 35: B8 [PostMessageA]      mov  eax, PostMessageA
   ' 40: FF D0                  call eax
   ' 42: 85 C0                  test eax, eax
   ' 44: 75 0A                  jnz  56
   ' 46: C7 05 [flag] 00000000  mov  [flag], 0          ; post failed
   ' 56: C2 14 00               ret  20
   ' 60: flag (4 bytes)
   Dim b(0 To THUNK_SIZE - 1) As Byte
   Dim Flag As Long

   Flag = m_Thunk + FLAG_OFFSET
   b(0) = &HB8: PutLong b, 1, 1
   b(5) = &H87: b(6) = &H5: PutLong b, 7, Flag
   b(11) = &H85: b(12) = &HC0
   b(13) = &H75: b(14) = &H29
   b(15) = &H68: PutLong b, 16, Gen
   b(20) = &H68: PutLong b, 21, 0
   b(25) = &H68: PutLong b, 26, WM_HIRESTIMER
   b(30) = &H68: PutLong b, 31, m_hWnd
   b(35) = &HB8: PutLong b, 36, m_PostMessage
   b(40) = &HFF: b(41) = &HD0
   b(42) = &H85: b(43) = &HC0
   b(44) = &H75: b(45) = &HA
   b(46) = &HC7: b(47) = &H5: PutLong b, 48, Flag: PutLong b, 52, 0
   b(56) = &HC2: b(57) = &H14: b(58) = &H0
   PutLong b, FLAG_OFFSET, 0

   CopyMemory ByVal m_Thunk, b(0), THUNK_SIZE
   Call FlushInstructionCache(GetCurrentProcess(), m_Thunk, THUNK_SIZE)
End Sub

Private Sub PutLong(b() As Byte, ByVal Offset As Long, ByVal Value As Long)
   CopyMemory b(Offset), Value, 4
End Sub
