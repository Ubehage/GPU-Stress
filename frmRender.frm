VERSION 5.00
Begin VB.Form frmRender
   AutoRedraw      =   0   'False
   BackColor       =   &H00202020&
   BorderStyle     =   5  'Sizable ToolWindow
   Caption         =   "GPU-Stress"
   ClientHeight    =   9000
   ClientLeft      =   60
   ClientTop       =   300
   ClientWidth     =   12000
   ClipControls    =   0   'False
   Icon            =   "frmRender.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   600
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   800
   ShowInTaskbar   =   -1  'True
   StartUpPosition =   0  'Manual
   Begin VB.Timer tmrStart
      Enabled         =   0   'False
      Interval        =   1
      Left            =   120
      Top             =   120
   End
End
Attribute VB_Name = "frmRender"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'The render window of the 3D load. Owns the OpenGL context (modGL) and runs the render loop: draw a frame
'(modLoad3D), swap, wait for the graphics card (glFinish, so the frame time is the real time per frame),
'handle the window's messages, again, until the duration has passed or Esc, the close button or
'StopRender ends it.
'
'Windows resets a graphics card that is busy for about 2 s with one piece of work (TDR). So the load starts
'small and doubles while a frame takes under RAMP_LIMIT_MS (doubling raises a frame's time at most 4
'times: the layers and the loops both double), and is halved whenever a frame takes over GUARD_MS.

Private Const GWL_STYLE As Long = -16
Private Const WS_CAPTION As Long = &HC00000
Private Const WS_THICKFRAME As Long = &H40000
Private Const SWP_NOZORDER As Long = &H4
Private Const SWP_FRAMECHANGED As Long = &H20
Private Const SWP_SHOWWINDOW As Long = &H40
Private Const MONITOR_DEFAULTTONEAREST As Long = &H2

Private Const FPS_PERIOD As Double = 0.5   'Seconds over which the shown frame rate is averaged.
Private Const GUARD_MS As Double = 500     'A frame over this halves the work.
Private Const RAMP_LIMIT_MS As Double = 100 'The warm-up doubles the work while frames stay under this.
Private Const START_WORK As Double = (1# / 64#)
Private Const MIN_WORK As Double = (1# / 1024#)
Private Const SETTLE_FRAMES As Long = 3    'The first frames include setting up (shader compile): not judged.
Private Const GRAPH_SAMPLES As Long = 120
Private Const GRAPH_WIDTH As Long = 240    'Pixels.
Private Const GRAPH_HEIGHT As Long = 60
Private Const OVERLAY_LINE As Long = 16  'Pixels per overlay text line.
Private Const OVERLAY_LINES As Long = 7

Private Type MONITORINFO
  cbSize As Long
  rcMonitor As RECT
  rcWork As RECT
  dwFlags As Long
End Type

Private Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long) As Long
Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function SetWindowPos Lib "user32" (ByVal hWnd As Long, ByVal hWndInsertAfter As Long, ByVal X As Long, ByVal Y As Long, ByVal cX As Long, ByVal cY As Long, ByVal wFlags As Long) As Long
Private Declare Function GetWindowRect Lib "user32" (ByVal hWnd As Long, lpRect As RECT) As Long
Private Declare Function MonitorFromWindow Lib "user32" (ByVal hWnd As Long, ByVal dwFlags As Long) As Long
Private Declare Function GetMonitorInfo Lib "user32" Alias "GetMonitorInfoA" (ByVal hMonitor As Long, lpmi As MONITORINFO) As Long

Dim Settings As LOAD_SETTINGS
Dim ResultText As String    'For the main window's status bar when this window closes.
Dim DemoRes As String       'The demo's resolution as text ("800x600").

Dim Running As Boolean
Dim GLReady As Boolean
Dim IsFullScreen As Boolean
Dim WindowedStyle As Long
Dim WindowedRect As RECT

Dim HasShaderLoops As Boolean  '3D: the layers run the shader loop.
Dim HasSpriteShader As Boolean '2D OpenGL: the graphics card computes the sprites' motion.
Dim GdiMode As Boolean         '2D drawn with GDI: no OpenGL context.
Dim RendererText As String
Dim VSyncOff As Boolean

Dim Work As Double          'Share of the set load that is drawn, MIN_WORK .. 1.
Dim RampDone As Boolean     'The warm-up has ended (full work, too slow to double, or a guard hit).
Dim GuardHits As Long       'Frames over GUARD_MS.
Dim MaxFrameMs As Double    'Longest frame after the first SETTLE_FRAMES.
Dim FrameIndex As Long
Dim EffTriangles As Long    'What the current frame draws.
Dim EffLayers As Long
Dim EffLoops As Long
Dim EffSprites As Long

Dim StartTime As Double
Dim LastFrameEnd As Double
Dim FrameMs As Double
Dim PeriodStart As Double
Dim PeriodFrames As Long
Dim ShownFPS As Double

Dim StatStart As Double     'Statistics count from the end of the warm-up.
Dim StatFrames As Long
Dim StatMin As Double
Dim StatMax As Double
Dim StatPeriods As Long

Dim FrameHistory(GRAPH_SAMPLES - 1) As Double  'Frame times in ms, ring buffer.
Dim HistoryNext As Long
Dim HistoryCount As Long
Dim GraphVertex((GRAPH_SAMPLES * 8) - 1) As Single  '4 corners x, y per bar.
Dim GraphColor((GRAPH_SAMPLES * 12) - 1) As Single  '4 corners r, g, b per bar.
Dim RectData(7) As Single

'Shows the window and starts the render loop (from a timer, so the caller's event returns first).
Friend Sub StartRender(NewSettings As LOAD_SETTINGS)
  ResetRunState
  Settings = NewSettings
  ResultText = "Last run: OpenGL could not be started."
  If Settings.Mode = tmDemo Then
    Me.Caption = GetApplicationName & " - Demo"
    DemoRes = DemoLevelName(Settings.DemoLevel) & " " & Settings.Width & "x" & Settings.Height
  ElseIf Settings.Mode = tm3D Then
    Me.Caption = GetApplicationName & " - 3D load"
  ElseIf Settings.UseGDI = True Then
    Me.Caption = GetApplicationName & " - 2D load (GDI)"
  Else
    Me.Caption = GetApplicationName & " - 2D load (OpenGL)"
  End If
  PlaceWindow
  Me.Show
  SetWindowIcons Me.hWnd, Me.Icon.Handle
  tmrStart.Enabled = True
End Sub

'Unload keeps this form's variables (VB's default instance), so each run starts from a clean state here.
'Without it, the next run kept RampDone = True from the last one and never left START_WORK.
Private Sub ResetRunState()
  Running = False
  IsFullScreen = False  'The window is new: never full screen yet.
  WindowedStyle = 0
  WindowedRect.Left = 0: WindowedRect.Top = 0: WindowedRect.Right = 0: WindowedRect.Bottom = 0
  HasShaderLoops = False
  HasSpriteShader = False
  Work = START_WORK
  RampDone = False
  GuardHits = 0
  MaxFrameMs = 0#
  FrameIndex = 0
  EffTriangles = 0
  EffLayers = 0
  EffLoops = 0
  EffSprites = 0
  FrameMs = 0#
  PeriodFrames = 0
  ShownFPS = 0#
  StatStart = 0#
  StatFrames = 0
  StatMin = 0#
  StatMax = 0#
  StatPeriods = 0
  HistoryNext = 0
  HistoryCount = 0
End Sub

Friend Sub StopRender()
  Running = False
End Sub

'The client area gets the set size (at most the monitor's work area), centered on the monitor.
Private Sub PlaceWindow()
  Dim mi As MONITORINFO, w As Long, h As Long, bw As Long, bh As Long
  mi.cbSize = Len(mi)
  If GetMonitorInfo(MonitorFromWindow(frmMain.hWnd, MONITOR_DEFAULTTONEAREST), mi) = 0 Then Exit Sub
  bw = ((Me.Width \ Screen.TwipsPerPixelX) - Me.ScaleWidth)   'Frame and title bar, pixels.
  bh = ((Me.Height \ Screen.TwipsPerPixelY) - Me.ScaleHeight)
  With mi.rcWork
    w = Settings.Width
    h = Settings.Height
    If ((w + bw) > (.Right - .Left)) Or ((h + bh) > (.Bottom - .Top)) Then
      'The demo needs its whole resolution: too big for a window, it runs full screen.
      If Settings.Mode = tmDemo Then Settings.FullScreen = True
    End If
    If (w + bw) > (.Right - .Left) Then w = ((.Right - .Left) - bw)
    If (h + bh) > (.Bottom - .Top) Then h = ((.Bottom - .Top) - bh)
    Me.Move ((.Left + (((.Right - .Left) - (w + bw)) \ 2)) * Screen.TwipsPerPixelX), _
            ((.Top + (((.Bottom - .Top) - (h + bh)) \ 2)) * Screen.TwipsPerPixelY), _
            ((w + bw) * Screen.TwipsPerPixelX), ((h + bh) * Screen.TwipsPerPixelY)
  End With
End Sub

Private Sub tmrStart_Timer()
  tmrStart.Enabled = False
  If Settings.FullScreen = True Then SetFullScreen True
  DoEvents  'Let the taskbar fetch the new icons before the scene is built (the demo's takes a while).
  If InitScene() = False Then
    MsgBox "OpenGL could not be started on this window.", vbOKOnly Or vbExclamation, GetApplicationName
    Unload Me
    Exit Sub
  End If
  'Once more now that the window answers again: while the demo was being built, the taskbar's request for
  'the icon could time out, and it then kept the old one (owner, 2026-12-06).
  SetWindowIcons Me.hWnd, Me.Icon.Handle
  If MainFormClosing = False Then frmMain.RefreshRunningIcon
  RunLoop
End Sub

'GDI: the sprites' pictures and a back buffer, no OpenGL. Otherwise a context and the test's scene.
Private Function InitScene() As Boolean
  If (Settings.Mode = tm2D) And (Settings.UseGDI = True) Then
    Load2DInitGDI Settings.Sprites, Settings.SpriteSize, Me.hDC
    GdiMode = True
    RendererText = "GDI: AlphaBlend (msimg32), drawn by the CPU"
    VSyncOff = True
    InitScene = True
    Exit Function
  End If
  If GLCreate(Me.hDC) = False Then Exit Function
  GLReady = True
  ClearFPU
  RendererText = GLString(GL_RENDERER) & " (OpenGL " & GLString(GL_VERSION) & ")"
  VSyncOff = GLNoVSync()
  Call GLCreateFont(FONTSIZE_SECONDARY, True)
  GLSetClearColor COLOR_BACKGROUND
  If Settings.Mode = tmDemo Then
    Call GLCreateBigFont(36)
    ShowPreparing
    DemoSetLevel Settings.DemoLevel
    DemoInit
  ElseIf Settings.Mode = tm2D Then
    HasSpriteShader = Load2DInitGL(Settings.Sprites)
  Else
    Init3D
  End If
  InitScene = True
End Function

'One frame with "Preparing the demo..." while VB builds the landscape (a few seconds the first time).
Private Sub ShowPreparing()
  Dim w As Long, h As Long, s As String
  ClearFPU
  w = Me.ScaleWidth
  h = Me.ScaleHeight
  s = "Preparing the demo..."
  Call glViewport(0, 0, w, h)
  Call glClear(GL_COLOR_BUFFER_BIT Or GL_DEPTH_BUFFER_BIT)
  Call glMatrixMode(GL_PROJECTION)
  Call glLoadIdentity
  Call glOrtho(0#, w, h, 0#, -1#, 1#)
  Call glMatrixMode(GL_MODELVIEW)
  Call glLoadIdentity
  GLColor COLOR_TEXT
  GLDrawText CSng((w - GLTextWidth(s)) \ 2), CSng(h \ 2), s
  GLSwap
  Call glFinish
  ClearFPU
End Sub

Private Sub Init3D()
  Dim lightPos(3) As Single, lightDiffuse(3) As Single, ambient(3) As Single
  HasShaderLoops = Load3DInit()
  lightPos(0) = 0.4!: lightPos(1) = 0.6!: lightPos(2) = 1!: lightPos(3) = 0!  'Directional.
  lightDiffuse(0) = 1!: lightDiffuse(1) = 1!: lightDiffuse(2) = 1!: lightDiffuse(3) = 1!
  ambient(0) = 0.25!: ambient(1) = 0.25!: ambient(2) = 0.25!: ambient(3) = 1!
  Call glShadeModel(GL_SMOOTH)
  Call glEnable(GL_DEPTH_TEST)
  Call glEnable(GL_CULL_FACE)
  Call glEnable(GL_NORMALIZE)
  Call glEnable(GL_LIGHT0)
  Call glEnable(GL_COLOR_MATERIAL)
  Call glLightModelfv(GL_LIGHT_MODEL_AMBIENT, ambient(0))
  Call glLightfv(GL_LIGHT0, GL_DIFFUSE, lightDiffuse(0))
  Call glMatrixMode(GL_MODELVIEW)
  Call glLoadIdentity
  Call glLightfv(GL_LIGHT0, GL_POSITION, lightPos(0))  'Fixed in view space.
End Sub

Private Sub RunLoop()
  Running = True
  Work = START_WORK
  StartTime = GetSeconds()
  LastFrameEnd = StartTime
  PeriodStart = StartTime
  Do While Running = True
    RenderFrame
    If Settings.Duration > 0 Then
      If (LastFrameEnd - StartTime) >= Settings.Duration Then Running = False
    End If
    DoEvents
  Loop
  CloseScene
  ResultText = GetResultText()
  SaveResult
  Unload Me
End Sub

'The last run's result, kept with the settings (the test jobs read it there).
Private Sub SaveResult()
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_LASTRESULT, ResultText
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_LASTAVGFPS, Format$(StatAverage(), "0.0")
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_LASTMAXFRAME, Format$(MaxFrameMs, "0.0")
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_LASTWORK, Format$(Work * 100#, "0.0")
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_LASTGUARD, CStr(GuardHits)
  If Settings.Mode = tmDemo Then
    If DemoScenesDone(LastFrameEnd - StartTime) = True Then
      SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_LASTSCORE, CStr(DemoScore())
    Else
      SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_LASTSCORE, "0"
    End If
  End If
End Sub

Private Sub CloseScene()
  If GdiMode = True Then
    Load2DFreeGDI
    GdiMode = False
  End If
  If GLReady = False Then Exit Sub
  Select Case Settings.Mode
    Case tmDemo: DemoFree
    Case tm2D: Load2DFreeGL
    Case Else: Load3DFree
  End Select
  GLDestroy
  GLReady = False
End Sub

Private Sub SetEffectiveWork()
  EffSprites = CLng(Settings.Sprites * Work)
  If EffSprites < 1 Then EffSprites = 1
  EffTriangles = CLng(Settings.Triangles * Work)
  If EffTriangles < 1 Then EffTriangles = 1
  EffLayers = CLng(Settings.Layers * Work)
  If EffLayers < 1 Then EffLayers = 1
  If Settings.Loops > 0 Then
    EffLoops = CLng(Settings.Loops * Work)
    If EffLoops < 1 Then EffLoops = 1
  Else
    EffLoops = 0
  End If
End Sub

Private Sub RenderFrame()
  Dim w As Long, h As Long, t As Double, secs As Single
  w = Me.ScaleWidth
  h = Me.ScaleHeight
  If (w < 1) Or (h < 1) Then Exit Sub
  SetEffectiveWork
  secs = CSng(LastFrameEnd - StartTime)
  If Settings.Mode = tmDemo Then
    DrawDemoFrame w, h
  ElseIf GdiMode = True Then
    Load2DDrawGDI EffSprites, w, h, Settings.SpriteSize, secs
    DrawOverlayGDI w, h
    Load2DPresentGDI Me.hDC
  Else
    Call glViewport(0, 0, w, h)
    Call glClear(GL_COLOR_BUFFER_BIT Or GL_DEPTH_BUFFER_BIT)
    If Settings.Mode = tm2D Then
      Load2DDrawGL EffSprites, w, h, Settings.SpriteSize, secs
    Else
      Load3DDrawLayers EffLayers, EffLoops, secs
      Load3DDrawGeometry EffTriangles, (w / h), secs
    End If
    DrawOverlay w, h
    GLSwap
    Call glFinish
    ClearFPU
  End If
  t = GetSeconds()
  FrameMs = ((t - LastFrameEnd) * 1000#)
  LastFrameEnd = t
  FrameIndex = (FrameIndex + 1)
  AddHistory FrameMs
  JudgeFrame
  CountFrame t
End Sub

'The warm-up and the guard (see the top of this file).
'The demo at its resolution, centered in the window (full screen may be larger). Its work never changes
'(no warm-up, no guard), so scores compare; it ends by itself.
Private Sub DrawDemoFrame(ByVal w As Long, ByVal h As Long)
  Dim vw As Long, vh As Long, t As Double
  vw = Settings.Width
  vh = Settings.Height
  If vw > w Then vw = w
  If vh > h Then vh = h
  t = (LastFrameEnd - StartTime)
  If DemoFinished(t) = True Then Running = False
  Call glViewport(0, 0, w, h)
  Call glClear(GL_COLOR_BUFFER_BIT Or GL_DEPTH_BUFFER_BIT)
  DemoFrame t, ((w - vw) \ 2), ((h - vh) \ 2), vw, vh, ShownFPS, DemoRes
  GLSwap
  Call glFinish
  ClearFPU
End Sub

Private Sub JudgeFrame()
  If FrameIndex <= SETTLE_FRAMES Then Exit Sub
  If FrameMs > MaxFrameMs Then MaxFrameMs = FrameMs
  If Settings.Mode = tmDemo Then
    RampDone = True
    Work = 1#
    Exit Sub
  End If
  If FrameMs > GUARD_MS Then
    GuardHits = (GuardHits + 1)
    Work = (Work / 2#)
    If Work < MIN_WORK Then Work = MIN_WORK
    EndRamp
  ElseIf RampDone = False Then
    If (FrameMs < RAMP_LIMIT_MS) And (Work < 1#) Then
      Work = (Work * 2#)
      If Work > 1# Then Work = 1#
    Else
      EndRamp
    End If
  End If
End Sub

Private Sub EndRamp()
  If RampDone = True Then Exit Sub
  RampDone = True
  StatStart = LastFrameEnd
  StatFrames = 0
  StatPeriods = 0
End Sub

Private Sub CountFrame(ByVal t As Double)
  Dim fps As Double
  If RampDone = True Then StatFrames = (StatFrames + 1)
  PeriodFrames = (PeriodFrames + 1)
  If (t - PeriodStart) >= FPS_PERIOD Then
    ShownFPS = (PeriodFrames / (t - PeriodStart))
    If (RampDone = True) And (PeriodStart >= StatStart) Then
      fps = ShownFPS
      If (StatPeriods = 0) Or (fps < StatMin) Then StatMin = fps
      If (StatPeriods = 0) Or (fps > StatMax) Then StatMax = fps
      StatPeriods = (StatPeriods + 1)
    End If
    PeriodFrames = 0
    PeriodStart = t
  End If
End Sub

Private Function StatAverage() As Double
  If (RampDone = True) And (LastFrameEnd > StatStart) Then StatAverage = (StatFrames / (LastFrameEnd - StatStart))
End Function

Private Sub AddHistory(ByVal Ms As Double)
  FrameHistory(HistoryNext) = Ms
  HistoryNext = ((HistoryNext + 1) Mod GRAPH_SAMPLES)
  If HistoryCount < GRAPH_SAMPLES Then HistoryCount = (HistoryCount + 1)
End Sub

'One line for the main window's status bar.
Private Function GetResultText() As String
  Dim s As String, head As String, i As Long
  If Settings.Mode = tmDemo Then
    If DemoScenesDone(LastFrameEnd - StartTime) = False Then
      GetResultText = "Last run (Demo): stopped before the end, no score."
    Else
      s = ""
      For i = 0 To (DEMO_SCENES - 1)
        If i > 0 Then s = s & " / "
        s = s & Format$(DemoSceneFPS(i), "0.0")
      Next
      GetResultText = "Last run (Demo " & DemoRes & "): score " & Format$(DemoScore(), "#,##0") & " (" & s & " FPS)"
    End If
    Exit Function
  End If
  If Settings.Mode = tm3D Then
    head = "Last run (3D): "
  ElseIf Settings.UseGDI = True Then
    head = "Last run (2D, GDI): "
  Else
    head = "Last run (2D, OpenGL): "
  End If
  If RampDone = False Then
    GetResultText = head & "stopped during the warm-up."
    Exit Function
  ElseIf StatPeriods = 0 Then
    GetResultText = head & "too short for a result."
    Exit Function
  End If
  s = head & Format$(StatAverage(), "0.0") & " FPS (min " & Format$(StatMin, "0.0") & ", max " & Format$(StatMax, "0.0") & ")"
  If Work < 1# Then s = s & ", work " & Format$(Work * 100#, "0.#") & "%"
  GetResultText = s
End Function

Private Function FormatTime(ByVal Seconds As Double) As String
  Dim n As Long
  n = Int(Seconds)
  FormatTime = (n \ 60) & ":" & Format$((n Mod 60), "00")
End Function

Private Function WorkText() As String
  Dim p As String
  p = Format$(Work * 100#, "0.#") & "%"
  If RampDone = False Then
    WorkText = "Warming up: work " & p
  ElseIf GuardHits > 0 Then
    WorkText = "Work " & p & ": lowered, " & GuardHits & IIf(GuardHits = 1, " frame", " frames") & " took over " & GUARD_MS & " ms"
  ElseIf Work < 1# Then
    WorkText = "Work " & p & ": more would make a frame take over " & RAMP_LIMIT_MS & " ms"
  Else
    WorkText = "Work 100%"
  End If
End Function

Private Function ShaderText() As String
  If Settings.Mode = tm2D Then
    If GdiMode = True Then
      ShaderText = "Drawing: GDI on the CPU (no OpenGL)"
    ElseIf HasSpriteShader = True Then
      ShaderText = "Motion: computed by the graphics card (shader)" & IIf(Load2DUsesBuffer(), "   Sprites: in video memory", "   Sprites: from main memory")
    Else
      ShaderText = "Motion: computed by the CPU (no OpenGL 2.0 shaders)"
    End If
    Exit Function
  End If
  If Settings.Loops = 0 Then
    ShaderText = "Shader loops: off"
  ElseIf HasShaderLoops = True Then
    ShaderText = "Shader loops: on"
  Else
    ShaderText = "Shader loops: not available (no OpenGL 2.0 shaders)"
  End If
  If Load3DUsesBuffer() = True Then
    ShaderText = ShaderText & "   Geometry: in video memory"
  Else
    ShaderText = ShaderText & "   Geometry: from main memory"
  End If
End Function

'The overlay's text lines. Builds all text before any OpenGL call (see ClearFPU).
Private Sub BuildOverlayLines(ByVal w As Long, ByVal h As Long, lines() As String)
  Dim s As String
  ClearFPU
  s = "FPS " & Format$(ShownFPS, "0.0") & "   Frame " & Format$(FrameMs, "0.00") & " ms"
  If (RampDone = True) And (StatPeriods > 0) Then
    s = s & "   Average " & Format$(StatAverage(), "0.0") & "  Min " & Format$(StatMin, "0.0") & "  Max " & Format$(StatMax, "0.0")
  End If
  lines(0) = s
  If Settings.Duration > 0 Then
    s = "Time " & FormatTime(LastFrameEnd - StartTime) & " / " & FormatTime(Settings.Duration)
  Else
    s = "Time " & FormatTime(LastFrameEnd - StartTime) & " (until stopped)"
  End If
  lines(1) = s & "   Size " & w & "x" & h & IIf(VSyncOff, "", "   (vsync may limit the FPS)")
  If Settings.Mode = tm2D Then
    lines(2) = "Sprites " & Format$(EffSprites, "#,##0") & "   Sprite size " & Settings.SpriteSize & " px"
  Else
    lines(2) = "Triangles " & Format$(EffTriangles, "#,##0") & "   Layers " & EffLayers & "   Shader loops " & IIf(HasShaderLoops, CStr(EffLoops), "off")
  End If
  lines(3) = WorkText()
  lines(4) = ShaderText()
  lines(5) = RendererText
  lines(6) = "Esc stops, F11 switches full screen"
End Sub

'The figures in the top left corner and the frame time graph in the bottom left, in pixel coordinates.
Private Sub DrawOverlay(ByVal w As Long, ByVal h As Long)
  Dim lines(OVERLAY_LINES - 1) As String, i As Long
  BuildOverlayLines w, h, lines
  Call glDisable(GL_DEPTH_TEST)
  Call glDisable(GL_LIGHTING)
  Call glMatrixMode(GL_PROJECTION)
  Call glLoadIdentity
  Call glOrtho(0#, w, h, 0#, -1#, 1#)  'Y grows downwards, as on the screen.
  Call glMatrixMode(GL_MODELVIEW)
  Call glLoadIdentity
  DrawRect 0, 0, 640, ((OVERLAY_LINE * OVERLAY_LINES) + 10), COLOR_BACKGROUND, 0.8!
  GLColor COLOR_TEXT
  For i = 0 To (OVERLAY_LINES - 1)
    GLDrawText 8!, (18 + (i * OVERLAY_LINE)), lines(i)
  Next
  DrawGraph 8, (h - (GRAPH_HEIGHT + 8))
  Call glEnable(GL_DEPTH_TEST)
End Sub

'The same overlay drawn with GDI into the back buffer (the GDI mode has no OpenGL).
Private Sub DrawOverlayGDI(ByVal w As Long, ByVal h As Long)
  Dim lines(OVERLAY_LINES - 1) As String, i As Long, X As Long, Y As Long, topMs As Double
  Dim k As Long, v As Double, barW As Double, barLeft As Long, barRight As Long
  BuildOverlayLines w, h, lines
  Load2DGdiRect 0, 0, 640, ((OVERLAY_LINE * OVERLAY_LINES) + 10), COLOR_BACKGROUND
  For i = 0 To (OVERLAY_LINES - 1)
    Load2DGdiText 8, (6 + (i * OVERLAY_LINE)), lines(i), COLOR_TEXT
  Next
  X = 8
  Y = (h - (GRAPH_HEIGHT + 8))
  Load2DGdiRect (X - 2), (Y - 18), (X + GRAPH_WIDTH + 2), (Y + GRAPH_HEIGHT + 2), COLOR_BACKGROUND
  Load2DGdiRect X, Y, (X + GRAPH_WIDTH), (Y + GRAPH_HEIGHT), COLOR_CONTROLS
  If HistoryCount = 0 Then Exit Sub
  topMs = GraphTop()
  Load2DGdiText X, (Y - 17), "Frame time, top " & Format$(topMs, "0") & " ms", COLOR_TEXT
  barW = (GRAPH_WIDTH / GRAPH_SAMPLES)
  For i = 0 To (HistoryCount - 1)
    If HistoryCount < GRAPH_SAMPLES Then k = i Else k = ((HistoryNext + i) Mod GRAPH_SAMPLES)
    v = FrameHistory(k)
    barLeft = (X + Int(i * barW))
    barRight = (X + Int((i + 1) * barW))
    If barRight <= barLeft Then barRight = (barLeft + 1)
    Load2DGdiRect barLeft, CLng((Y + GRAPH_HEIGHT) - ((v / topMs) * GRAPH_HEIGHT)), barRight, (Y + GRAPH_HEIGHT), GetLoadColor(v / GUARD_MS)
  Next
End Sub

'Top of the frame time graph in ms: the longest frame shown plus 10%, at least 22 ms.
Private Function GraphTop() As Double
  Dim i As Long, topMs As Double
  topMs = 20#
  For i = 0 To (HistoryCount - 1)
    If FrameHistory(i) > topMs Then topMs = FrameHistory(i)
  Next
  GraphTop = (topMs * 1.1)
End Function

'A filled rectangle in overlay coordinates.
Private Sub DrawRect(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Color As Long, ByVal Alpha As Single)
  RectData(0) = X1: RectData(1) = Y1
  RectData(2) = X1: RectData(3) = Y2
  RectData(4) = X2: RectData(5) = Y2
  RectData(6) = X2: RectData(7) = Y1
  If Alpha < 1! Then
    Call glEnable(GL_BLEND)
    Call glBlendFunc(GL_SRC_ALPHA, GL_ONE_MINUS_SRC_ALPHA)
  End If
  Call glDisable(GL_CULL_FACE)
  Call glColor4f(ColorPart(Color, 0), ColorPart(Color, 1), ColorPart(Color, 2), Alpha)
  Call glEnableClientState(GL_VERTEX_ARRAY)
  Call glVertexPointer(2, GL_FLOAT, 0, RectData(0))
  Call glDrawArrays(GL_QUADS, 0, 4)
  Call glDisableClientState(GL_VERTEX_ARRAY)
  Call glEnable(GL_CULL_FACE)
  Call glDisable(GL_BLEND)
End Sub

'The last GRAPH_SAMPLES frame times as bars, oldest left, each in the load color of its share of GUARD_MS.
Private Sub DrawGraph(ByVal X As Long, ByVal Y As Long)
  Dim i As Long, k As Long, n As Long, topMs As Double, v As Double, barW As Single, bx As Single, by As Single, s As String
  Dim c As Long, j As Long
  DrawRect (X - 2), (Y - 18), (X + GRAPH_WIDTH + 2), (Y + GRAPH_HEIGHT + 2), COLOR_BACKGROUND, 0.8!
  DrawRect X, Y, (X + GRAPH_WIDTH), (Y + GRAPH_HEIGHT), COLOR_CONTROLS, 1!
  If HistoryCount = 0 Then Exit Sub
  ClearFPU
  topMs = GraphTop()
  s = "Frame time, top " & Format$(topMs, "0") & " ms"
  GLColor COLOR_TEXT
  GLDrawText CSng(X), CSng(Y - 5), s
  ClearFPU
  barW = (GRAPH_WIDTH / GRAPH_SAMPLES)
  n = 0
  For i = 0 To (HistoryCount - 1)
    'Oldest first: the ring starts at HistoryNext once it is full.
    If HistoryCount < GRAPH_SAMPLES Then k = i Else k = ((HistoryNext + i) Mod GRAPH_SAMPLES)
    v = FrameHistory(k)
    bx = (X + (i * barW))
    by = CSng((Y + GRAPH_HEIGHT) - ((v / topMs) * GRAPH_HEIGHT))
    GraphVertex(n * 8) = bx: GraphVertex((n * 8) + 1) = (Y + GRAPH_HEIGHT)
    GraphVertex((n * 8) + 2) = (bx + barW): GraphVertex((n * 8) + 3) = (Y + GRAPH_HEIGHT)
    GraphVertex((n * 8) + 4) = (bx + barW): GraphVertex((n * 8) + 5) = by
    GraphVertex((n * 8) + 6) = bx: GraphVertex((n * 8) + 7) = by
    c = GetLoadColor(v / GUARD_MS)
    For j = 0 To 3
      GraphColor((n * 12) + (j * 3)) = ColorPart(c, 0)
      GraphColor((n * 12) + (j * 3) + 1) = ColorPart(c, 1)
      GraphColor((n * 12) + (j * 3) + 2) = ColorPart(c, 2)
    Next
    n = (n + 1)
  Next
  Call glDisable(GL_CULL_FACE)
  Call glEnableClientState(GL_VERTEX_ARRAY)
  Call glEnableClientState(GL_COLOR_ARRAY)
  Call glVertexPointer(2, GL_FLOAT, 0, GraphVertex(0))
  Call glColorPointer(3, GL_FLOAT, 0, GraphColor(0))
  Call glDrawArrays(GL_QUADS, 0, (n * 4))
  Call glDisableClientState(GL_COLOR_ARRAY)
  Call glDisableClientState(GL_VERTEX_ARRAY)
  Call glEnable(GL_CULL_FACE)
End Sub

'Full screen is a window without frame over the whole monitor; the display mode stays as it is.
Private Sub SetFullScreen(ByVal FullScreen As Boolean)
  Dim mi As MONITORINFO
  If FullScreen = IsFullScreen Then Exit Sub
  If FullScreen = True Then
    WindowedStyle = GetWindowLong(Me.hWnd, GWL_STYLE)
    Call GetWindowRect(Me.hWnd, WindowedRect)
    mi.cbSize = Len(mi)
    If GetMonitorInfo(MonitorFromWindow(Me.hWnd, MONITOR_DEFAULTTONEAREST), mi) = 0 Then Exit Sub
    Call SetWindowLong(Me.hWnd, GWL_STYLE, (WindowedStyle And (Not (WS_CAPTION Or WS_THICKFRAME))))
    With mi.rcMonitor
      Call SetWindowPos(Me.hWnd, 0, .Left, .Top, (.Right - .Left), (.Bottom - .Top), (SWP_NOZORDER Or SWP_FRAMECHANGED Or SWP_SHOWWINDOW))
    End With
    'Not topmost: a frameless window over the whole monitor hides the taskbar while it is active, and
    'Alt+Tab must be able to bring other windows in front of it.
  Else
    Call SetWindowLong(Me.hWnd, GWL_STYLE, WindowedStyle)
    With WindowedRect
      Call SetWindowPos(Me.hWnd, 0, .Left, .Top, (.Right - .Left), (.Bottom - .Top), (SWP_NOZORDER Or SWP_FRAMECHANGED Or SWP_SHOWWINDOW))
    End With
  End If
  IsFullScreen = FullScreen
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
  Select Case KeyCode
    Case vbKeyEscape
      Running = False
    Case vbKeyF11
      SetFullScreen Not IsFullScreen
  End Select
  KeyCode = 0
End Sub

Private Sub Form_Load()
  RenderFormLoaded = True
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  'While the loop runs, closing only ends the loop; the loop then unloads the window.
  If Running = True Then
    Running = False
    Cancel = True
  End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
  tmrStart.Enabled = False
  CloseScene
  RenderFormLoaded = False
  If MainFormClosing = False Then frmMain.RenderEnded ResultText
End Sub
