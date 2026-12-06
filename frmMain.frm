VERSION 5.00
Begin VB.Form frmMain
   BackColor       =   &H00202020&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "GPU-Stress"
   ClientHeight    =   6015
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   6180
   Icon            =   "frmMain.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6015
   ScaleWidth      =   6180
   ShowInTaskbar   =   -1  'True
   StartUpPosition =   3  'Windows Default
   Begin GPU_Stress.StatusBar Status1
      Align           =   2  'Align Bottom
      Height          =   315
      Left            =   0
      TabIndex        =   18
      Top             =   5700
      Width           =   6180
      _ExtentX        =   10901
      _ExtentY        =   556
   End
   Begin GPU_Stress.Button cmdStart
      Height          =   795
      Left            =   1740
      TabIndex        =   17
      Top             =   4800
      Width           =   2700
      _ExtentX        =   4763
      _ExtentY        =   1402
      Caption         =   "Start"
      BackColor       =   4539862
      HoverColor      =   6513642
      PressedColor    =   3223992
      ForeColor       =   15395579
      DisabledBackColor=   6776730
      DisabledTextColor=   11053264
      ButtonStyle     =   1
      FontName        =   "Consolas"
      FontSize        =   11.25
      FontBold        =   -1  'True
   End
   Begin GPU_Stress.Frame frmLoad
      Height          =   3255
      Left            =   45
      TabIndex        =   3
      Top             =   1320
      Width           =   6060
      _ExtentX        =   10689
      _ExtentY        =   5741
      Caption         =   "3D load"
      Begin GPU_Stress.RadioButton optPreset
         Height          =   630
         Index           =   0
         Left            =   105
         TabIndex        =   4
         Top             =   405
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   1111
         Caption         =   "Light"
      End
      Begin GPU_Stress.RadioButton optPreset
         Height          =   630
         Index           =   1
         Left            =   1260
         TabIndex        =   5
         Top             =   405
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   1111
         Caption         =   "Medium"
      End
      Begin GPU_Stress.RadioButton optPreset
         Height          =   630
         Index           =   2
         Left            =   2415
         TabIndex        =   6
         Top             =   405
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   1111
         Caption         =   "Heavy"
      End
      Begin GPU_Stress.RadioButton optPreset
         Height          =   630
         Index           =   3
         Left            =   3570
         TabIndex        =   7
         Top             =   405
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   1111
         Caption         =   "Max"
      End
      Begin GPU_Stress.RadioButton optPreset
         Height          =   630
         Index           =   4
         Left            =   4725
         TabIndex        =   8
         Top             =   405
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   1111
         Caption         =   "Custom"
      End
      Begin VB.TextBox txtValue
         Appearance      =   0  'Flat
         BackColor       =   &H00202020&
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   315
         Index           =   0
         Left            =   2520
         MaxLength       =   9
         TabIndex        =   9
         Top             =   1200
         Width           =   1500
      End
      Begin VB.TextBox txtValue
         Appearance      =   0  'Flat
         BackColor       =   &H00202020&
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   315
         Index           =   1
         Left            =   2520
         MaxLength       =   9
         TabIndex        =   10
         Top             =   1590
         Width           =   900
      End
      Begin VB.TextBox txtValue
         Appearance      =   0  'Flat
         BackColor       =   &H00202020&
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   315
         Index           =   2
         Left            =   2520
         MaxLength       =   9
         TabIndex        =   11
         Top             =   1980
         Width           =   1200
      End
      Begin VB.TextBox txtValue
         Appearance      =   0  'Flat
         BackColor       =   &H00202020&
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   315
         Index           =   3
         Left            =   2520
         MaxLength       =   9
         TabIndex        =   12
         Top             =   2370
         Width           =   900
      End
      Begin VB.TextBox txtValue
         Appearance      =   0  'Flat
         BackColor       =   &H00202020&
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   315
         Index           =   4
         Left            =   3720
         MaxLength       =   9
         TabIndex        =   13
         Top             =   2370
         Width           =   900
      End
      Begin VB.TextBox txtValue
         Appearance      =   0  'Flat
         BackColor       =   &H00202020&
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   315
         Index           =   5
         Left            =   2520
         MaxLength       =   9
         TabIndex        =   14
         Top             =   2760
         Width           =   1200
      End
      Begin VB.Label lblValue
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Triangles per frame:"
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   210
         Index           =   0
         Left            =   105
         TabIndex        =   19
         Top             =   1245
         Width           =   2100
      End
      Begin VB.Label lblValue
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fill layers:"
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   210
         Index           =   1
         Left            =   105
         TabIndex        =   20
         Top             =   1635
         Width           =   1260
      End
      Begin VB.Label lblValue
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Shader loops per pixel:"
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   210
         Index           =   2
         Left            =   105
         TabIndex        =   21
         Top             =   2025
         Width           =   2415
      End
      Begin VB.Label lblValue
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Window size:"
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   210
         Index           =   3
         Left            =   105
         TabIndex        =   22
         Top             =   2415
         Width           =   1260
      End
      Begin VB.Label lblValue
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "x"
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   210
         Index           =   4
         Left            =   3510
         TabIndex        =   23
         Top             =   2415
         Width           =   105
      End
      Begin VB.Label lblValue
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Duration (seconds):"
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   210
         Index           =   5
         Left            =   105
         TabIndex        =   24
         Top             =   2805
         Width           =   1995
      End
      Begin GPU_Stress.CheckBox chkGDI
         Height          =   300
         Left            =   105
         TabIndex        =   30
         Top             =   2370
         Width           =   3255
         _ExtentX        =   5741
         _ExtentY        =   529
         Caption         =   "Draw with GDI (CPU)"
      End
      Begin VB.TextBox txtValue
         Appearance      =   0  'Flat
         BackColor       =   &H00202020&
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   315
         Index           =   6
         Left            =   2520
         MaxLength       =   9
         TabIndex        =   28
         Top             =   1200
         Width           =   1500
      End
      Begin VB.TextBox txtValue
         Appearance      =   0  'Flat
         BackColor       =   &H00202020&
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   315
         Index           =   7
         Left            =   2520
         MaxLength       =   9
         TabIndex        =   29
         Top             =   1590
         Width           =   900
      End
      Begin VB.Label lblValue
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sprites per frame:"
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   210
         Index           =   6
         Left            =   105
         TabIndex        =   31
         Top             =   1245
         Width           =   1890
      End
      Begin VB.Label lblValue
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sprite size (pixels):"
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   210
         Index           =   7
         Left            =   105
         TabIndex        =   32
         Top             =   1635
         Width           =   2100
      End
      Begin VB.Label lblNote
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "0 = until stopped"
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   210
         Left            =   3840
         TabIndex        =   25
         Top             =   2805
         Width           =   1785
      End
   End
   Begin GPU_Stress.Frame frmTest
      Height          =   1095
      Left            =   45
      TabIndex        =   26
      Top             =   1320
      Width           =   6060
      _ExtentX        =   10689
      _ExtentY        =   1931
      Caption         =   "Test"
      Begin GPU_Stress.RadioButton optTest
         Height          =   630
         Index           =   0
         Left            =   105
         TabIndex        =   27
         Top             =   405
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   1111
         Caption         =   "3D"
      End
      Begin GPU_Stress.RadioButton optTest
         Height          =   630
         Index           =   1
         Left            =   1260
         TabIndex        =   33
         Top             =   405
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   1111
         Caption         =   "2D"
      End
      Begin GPU_Stress.RadioButton optTest
         Height          =   630
         Index           =   2
         Left            =   2415
         TabIndex        =   34
         Top             =   405
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   1111
         Caption         =   "Demo"
      End
   End
   Begin GPU_Stress.Frame frmDemoLevel
      Height          =   1095
      Left            =   45
      TabIndex        =   40
      Top             =   4320
      Width           =   6060
      _ExtentX        =   10689
      _ExtentY        =   1931
      Caption         =   "Demo level"
      Begin GPU_Stress.RadioButton optLevel
         Height          =   630
         Index           =   0
         Left            =   105
         TabIndex        =   41
         Top             =   405
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   1111
         Caption         =   "Light"
      End
      Begin GPU_Stress.RadioButton optLevel
         Height          =   630
         Index           =   1
         Left            =   1260
         TabIndex        =   42
         Top             =   405
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   1111
         Caption         =   "Medium"
      End
      Begin GPU_Stress.RadioButton optLevel
         Height          =   630
         Index           =   2
         Left            =   2415
         TabIndex        =   43
         Top             =   405
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   1111
         Caption         =   "Heavy"
      End
      Begin GPU_Stress.RadioButton optLevel
         Height          =   630
         Index           =   3
         Left            =   3570
         TabIndex        =   44
         Top             =   405
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   1111
         Caption         =   "Extreme"
      End
   End
   Begin GPU_Stress.Frame frmDemo
      Height          =   1695
      Left            =   45
      TabIndex        =   35
      Top             =   2520
      Width           =   6060
      _ExtentX        =   10689
      _ExtentY        =   2990
      Caption         =   "Demo"
      Begin GPU_Stress.RadioButton optRes
         Height          =   630
         Index           =   0
         Left            =   105
         TabIndex        =   36
         Top             =   405
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   1111
         Caption         =   "800x600"
      End
      Begin GPU_Stress.RadioButton optRes
         Height          =   630
         Index           =   1
         Left            =   1860
         TabIndex        =   37
         Top             =   405
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   1111
         Caption         =   "1280x720"
      End
      Begin GPU_Stress.RadioButton optRes
         Height          =   630
         Index           =   2
         Left            =   3615
         TabIndex        =   38
         Top             =   405
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   1111
         Caption         =   "1920x1080"
      End
      Begin VB.Label lblDemoNote
         BackStyle       =   0  'Transparent
         Caption         =   "About 75 seconds: three scenes, then the score. Scores compare at the same level and resolution."
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   420
         Left            =   105
         TabIndex        =   39
         Top             =   1140
         Width           =   5700
         WordWrap        =   -1  'True
      End
   End
   Begin GPU_Stress.Frame frmOptions
      Height          =   1215
      Left            =   45
      TabIndex        =   0
      Top             =   45
      Width           =   6060
      _ExtentX        =   10689
      _ExtentY        =   2143
      Caption         =   "Options"
      Begin GPU_Stress.CheckBox chkOnTop
         Height          =   300
         Left            =   105
         TabIndex        =   1
         Top             =   405
         Width           =   3255
         _ExtentX        =   5741
         _ExtentY        =   529
         Caption         =   "Keep this window on top"
      End
      Begin GPU_Stress.CheckBox chkFullScreen
         Height          =   300
         Left            =   105
         TabIndex        =   2
         Top             =   810
         Width           =   3255
         _ExtentX        =   5741
         _ExtentY        =   529
         Caption         =   "Full screen"
      End
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const STATUS_READY As String = "Choose a test and a load, then press Start."
Private Const STATUS_RUNNING As String = "The load is running. Esc stops it."

Dim o_OnTop As Boolean
Dim o_FullScreen As Boolean
Dim o_UseGDI As Boolean
Dim o_Mode As Test_Mode
Dim o_DemoRes As Long
Dim o_DemoLevel As Long
Dim o_Preset(TEST_MODE_COUNT - 1) As Load_Preset
Dim o_Values(LOAD_VALUE_COUNT - 1) As Long

Dim IsMoving As Boolean  'MoveObjects is resizing the window (which calls Form_Resize again).
Dim IconIdle As StdPicture  'The program's icon (the graphics card), kept while a test shows another.

Friend Sub SetForm()
  SetInitialValues
  Me.Caption = GetApplicationName
  MoveObjects
  Me.Show
  Set IconIdle = Me.Icon
  ShowRunningIcon False
  WindowOnTop Me.hWnd, o_OnTop
End Sub

'The graphics card (A) while idle; the card on fire (D, the render window's icon) while a test runs. Set
'on the window and on VB's hidden owner window, so the taskbar button and Alt+Tab change too.
Private Sub ShowRunningIcon(ByVal IsRunning As Boolean)
  If IsRunning = True Then Set Me.Icon = frmRender.Icon Else Set Me.Icon = IconIdle
  SetWindowIcons Me.hWnd, Me.Icon.Handle
End Sub

'Called by frmRender when its scene is ready: sends the running icon again (see frmRender.tmrStart_Timer).
Friend Sub RefreshRunningIcon()
  SetWindowIcons Me.hWnd, Me.Icon.Handle
End Sub

'Called by frmRender when its window closes, with a line about the run.
Friend Sub RenderEnded(ResultText As String)
  ShowRunningIcon False
  cmdStart.Enabled = True
  If ResultText = "" Then Status1.Text = STATUS_READY Else Status1.Text = ResultText
End Sub

Private Function Px(ByVal n As Long) As Long
  Px = (Screen.TwipsPerPixelX * n)
End Function

Private Function Py(ByVal n As Long) As Long
  Py = (Screen.TwipsPerPixelY * n)
End Function

'True for the load values of a test (the values a preset sets).
Private Function IsLoadValueOf(ByVal Index As Load_Value, ByVal Mode As Test_Mode) As Boolean
  If Mode = tm3D Then
    IsLoadValueOf = ((Index = lvTriangles) Or (Index = lvLayers) Or (Index = lvLoops))
  ElseIf Mode = tm2D Then
    IsLoadValueOf = ((Index = lvSprites) Or (Index = lvSpriteSize))
  End If
End Function

'Places every control from the controls' own sizes, and sizes the window to its content (Design.md,
'section 4). Only the rows of the chosen test are shown. Called from Form_Resize.
Private Sub MoveObjects()
  Dim w As Long, h As Long, i As Long, labelW As Long, boxLeft As Long, rowTop As Long, radioW As Long
  Dim rightMost As Long
  If IsMoving = True Then Exit Sub
  IsMoving = True
  On Error GoTo MoveError 'We don't check for invalid values or if the window is too small.
                          'We just ignore any errors and move on.
  'Options.
  chkOnTop.Move Px(7), Py(27)
  chkFullScreen.Move chkOnTop.Left, ((chkOnTop.Top + chkOnTop.Height) + Py(7))

  'The load: which rows show, and the label column.
  For i = 0 To (LOAD_VALUE_COUNT - 1)
    txtValue(i).Height = Py(21)
    If IsLoadValueOf(i, tm3D) Or IsLoadValueOf(i, tm2D) Then
      txtValue(i).Visible = IsLoadValueOf(i, o_Mode)
      lblValue(i).Visible = txtValue(i).Visible
    End If
    If (i <> lvHeight) And (lblValue(i).Visible = True) Then If LabelWidth(i) > labelW Then labelW = LabelWidth(i)
  Next
  chkGDI.Visible = (o_Mode = tm2D)
  txtValue(lvTriangles).Width = Px(100)
  txtValue(lvLayers).Width = Px(60)
  txtValue(lvLoops).Width = Px(80)
  txtValue(lvSprites).Width = Px(100)
  txtValue(lvSpriteSize).Width = Px(60)
  txtValue(lvWidth).Width = Px(60)
  txtValue(lvHeight).Width = Px(60)
  txtValue(lvDuration).Width = Px(80)
  boxLeft = ((Px(7) + labelW) + Px(5))
  rowTop = (Py(27) + Py(56))  'Below the preset row.
  If o_Mode = tm3D Then
    PlaceRow lvTriangles, boxLeft, rowTop
    PlaceRow lvLayers, boxLeft, ((txtValue(lvTriangles).Top + txtValue(lvTriangles).Height) + Py(6))
    PlaceRow lvLoops, boxLeft, ((txtValue(lvLayers).Top + txtValue(lvLayers).Height) + Py(6))
    rowTop = ((txtValue(lvLoops).Top + txtValue(lvLoops).Height) + Py(6))
    rightMost = (txtValue(lvTriangles).Left + txtValue(lvTriangles).Width)
  Else
    PlaceRow lvSprites, boxLeft, rowTop
    PlaceRow lvSpriteSize, boxLeft, ((txtValue(lvSprites).Top + txtValue(lvSprites).Height) + Py(6))
    chkGDI.Move Px(7), ((txtValue(lvSpriteSize).Top + txtValue(lvSpriteSize).Height) + Py(7))
    rowTop = ((chkGDI.Top + chkGDI.Height) + Py(7))
    rightMost = (txtValue(lvSprites).Left + txtValue(lvSprites).Width)
    If (chkGDI.Left + chkGDI.Width) > rightMost Then rightMost = (chkGDI.Left + chkGDI.Width)
  End If
  PlaceRow lvWidth, boxLeft, rowTop
  lblValue(lvHeight).Move ((txtValue(lvWidth).Left + txtValue(lvWidth).Width) + Px(5)), lblValue(lvWidth).Top
  txtValue(lvHeight).Move ((lblValue(lvHeight).Left + lblValue(lvHeight).Width) + Px(5)), txtValue(lvWidth).Top
  PlaceRow lvDuration, boxLeft, ((txtValue(lvWidth).Top + txtValue(lvWidth).Height) + Py(6))
  lblNote.Move ((txtValue(lvDuration).Left + txtValue(lvDuration).Width) + Px(7)), (txtValue(lvDuration).Top + ((txtValue(lvDuration).Height - lblNote.Height) \ 2))
  If (txtValue(lvHeight).Left + txtValue(lvHeight).Width) > rightMost Then rightMost = (txtValue(lvHeight).Left + txtValue(lvHeight).Width)
  If (lblNote.Left + lblNote.Width) > rightMost Then rightMost = (lblNote.Left + lblNote.Width)

  'Every frame gets the same width: the widest content, at least room for five presets.
  w = (rightMost + Px(7))
  If w < ((chkOnTop.Left * 2) + chkOnTop.Width) Then w = ((chkOnTop.Left * 2) + chkOnTop.Width)
  If w < Px(400) Then w = Px(400)
  radioW = ((w - Px(14)) \ 5)
  For i = 0 To 4
    optPreset(i).Move (Px(7) + (i * radioW)), Py(27), radioW
  Next
  radioW = ((w - Px(14)) \ TEST_MODE_COUNT)
  For i = 0 To (TEST_MODE_COUNT - 1)
    optTest(i).Move (Px(7) + (i * radioW)), Py(27), radioW
  Next
  frmOptions.Move Px(3), Py(3), w, ((chkFullScreen.Top + chkFullScreen.Height) + Py(10))
  frmTest.Move Px(3), ((frmOptions.Top + frmOptions.Height) + Py(7)), w, ((optTest(0).Top + optTest(0).Height) + Py(7))
  frmLoad.Move Px(3), ((frmTest.Top + frmTest.Height) + Py(7)), w, ((txtValue(lvDuration).Top + txtValue(lvDuration).Height) + Py(10))
  'The demo's frame takes the load frame's place.
  radioW = ((w - Px(14)) \ DEMO_RES_COUNT)
  For i = 0 To (DEMO_RES_COUNT - 1)
    optRes(i).Move (Px(7) + (i * radioW)), Py(27), radioW
  Next
  lblDemoNote.Move Px(7), ((optRes(0).Top + optRes(0).Height) + Py(7)), (w - Px(14))
  lblDemoNote.Height = (Me.TextHeight("A") * 2)
  frmDemo.Move frmLoad.Left, frmLoad.Top, w, ((lblDemoNote.Top + lblDemoNote.Height) + Py(10))
  radioW = ((w - Px(14)) \ DEMO_LEVELS)
  For i = 0 To (DEMO_LEVELS - 1)
    optLevel(i).Move (Px(7) + (i * radioW)), Py(27), radioW
  Next
  frmDemoLevel.Move frmDemo.Left, ((frmDemo.Top + frmDemo.Height) + Py(7)), w, ((optLevel(0).Top + optLevel(0).Height) + Py(7))
  frmLoad.Visible = (o_Mode <> tmDemo)
  frmDemo.Visible = (o_Mode = tmDemo)
  frmDemoLevel.Visible = (o_Mode = tmDemo)
  cmdStart.Move 0, 0, Px(180), Py(53)
  If o_Mode = tmDemo Then
    cmdStart.Move (frmDemoLevel.Left + ((frmDemoLevel.Width - cmdStart.Width) \ 2)), ((frmDemoLevel.Top + frmDemoLevel.Height) + Py(10))
  Else
    cmdStart.Move (frmLoad.Left + ((frmLoad.Width - cmdStart.Width) \ 2)), ((frmLoad.Top + frmLoad.Height) + Py(10))
  End If
  w = (frmOptions.Width + (frmOptions.Left * 2))
  h = (((cmdStart.Top + cmdStart.Height) + Py(10)) + Status1.Height)
  Me.Width = ((Me.Width - Me.ScaleWidth) + w)
  Me.Height = ((Me.Height - Me.ScaleHeight) + h)
  On Error GoTo 0 'Don't forget to reset the error handler.
  IsMoving = False
  Exit Sub
MoveError:
  Resume Next
End Sub

'Width of a value label's text (the label's own width was not always updated to its caption).
Private Function LabelWidth(ByVal Index As Load_Value) As Long
  Me.FontName = lblValue(Index).FontName
  Me.FontSize = lblValue(Index).FontSize
  Me.FontBold = lblValue(Index).FontBold
  LabelWidth = Me.TextWidth(lblValue(Index).Caption)
End Function

'A label and its box on one row, the label centered on the box.
Private Sub PlaceRow(ByVal Index As Load_Value, ByVal nLeft As Long, ByVal nTop As Long)
  txtValue(Index).Move nLeft, nTop
  lblValue(Index).Move Px(7), (nTop + ((txtValue(Index).Height - lblValue(Index).Height) \ 2))
End Sub

Private Sub SetInitialValues()
  Dim i As Long
  LoadUISettings
  ChangedByCode = True
  chkOnTop.Value = IIf(o_OnTop, vbChecked, vbUnchecked)
  chkFullScreen.Value = IIf(o_FullScreen, vbChecked, vbUnchecked)
  chkGDI.Value = IIf(o_UseGDI, vbChecked, vbUnchecked)
  For i = 0 To (LOAD_VALUE_COUNT - 1)
    txtValue(i).Text = CStr(o_Values(i))
  Next
  optTest(o_Mode).Value = True
  ChangedByCode = False
  ShowMode
  Status1.Text = STATUS_READY
End Sub

'The load frame's title and preset for the chosen test (MoveObjects shows its rows), or the demo's
'resolution.
Private Sub ShowMode()
  If o_Mode = tmDemo Then
    optRes(o_DemoRes).Value = True
    optLevel(o_DemoLevel).Value = True
    Exit Sub
  End If
  If o_Mode = tm3D Then frmLoad.Caption = "3D load" Else frmLoad.Caption = "2D load"
  optPreset(o_Preset(o_Mode)).Value = True
End Sub

Private Sub LoadUISettings()
  Dim i As Long
  o_OnTop = GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_ONTOP, False)
  o_FullScreen = GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_FULLSCREEN, False)
  o_UseGDI = GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_GDI, False)
  o_Mode = Val(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_MODE, CStr(tm3D)))
  If (o_Mode < tm3D) Or (o_Mode > tmDemo) Then o_Mode = tm3D
  o_DemoRes = Val(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_DEMORES, "0"))
  If (o_DemoRes < 0) Or (o_DemoRes >= DEMO_RES_COUNT) Then o_DemoRes = 0
  o_DemoLevel = Val(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_DEMOLEVEL, "1"))
  If (o_DemoLevel < 0) Or (o_DemoLevel >= DEMO_LEVELS) Then o_DemoLevel = 1
  For i = 0 To (TEST_MODE_COUNT - 1)
    o_Preset(i) = Val(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_PRESET & i, CStr(lpLight)))
    If (o_Preset(i) < lpLight) Or (o_Preset(i) > lpCustom) Then o_Preset(i) = lpLight
  Next
  For i = 0 To (LOAD_VALUE_COUNT - 1)
    o_Values(i) = ClampValue(Val(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_VALUE & i, CStr(LoadValueDefault(i)))), i)
  Next
  Me.Move GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_LEFT, Me.Left), GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_TOP, Me.Top)
End Sub

Private Sub SaveUISettings()
  Dim i As Long
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_ONTOP, (chkOnTop.Value = vbChecked)
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_FULLSCREEN, (chkFullScreen.Value = vbChecked)
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_GDI, (chkGDI.Value = vbChecked)
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_MODE, CStr(o_Mode)
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_DEMORES, CStr(o_DemoRes)
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_DEMOLEVEL, CStr(o_DemoLevel)
  For i = 0 To (TEST_MODE_COUNT - 1)
    SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_PRESET & i, CStr(o_Preset(i))
  Next
  For i = 0 To (LOAD_VALUE_COUNT - 1)
    SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_VALUE & i, CStr(ReadValue(i))
  Next
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_LEFT, Me.Left
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_TOP, Me.Top
End Sub

'The value in a box, within its limits; an empty box counts as the lowest value.
Private Function ReadValue(ByVal Index As Load_Value) As Long
  ReadValue = ClampValue(Val(txtValue(Index).Text), Index)
End Function

'Reads every box, writes back values that were out of range, and returns the settings for a run.
Private Function GetLoadSettings() As LOAD_SETTINGS
  Dim i As Long, v As Long, s As LOAD_SETTINGS
  ChangedByCode = True
  For i = 0 To (LOAD_VALUE_COUNT - 1)
    v = ReadValue(i)
    If txtValue(i).Text <> CStr(v) Then txtValue(i).Text = CStr(v)
    o_Values(i) = v
  Next
  ChangedByCode = False
  With s
    .Mode = o_Mode
    .Triangles = o_Values(lvTriangles)
    .Layers = o_Values(lvLayers)
    .Loops = o_Values(lvLoops)
    .Sprites = o_Values(lvSprites)
    .SpriteSize = o_Values(lvSpriteSize)
    .UseGDI = (chkGDI.Value = vbChecked)
    .Width = o_Values(lvWidth)
    .Height = o_Values(lvHeight)
    .Duration = o_Values(lvDuration)
    .FullScreen = (chkFullScreen.Value = vbChecked)
    If o_Mode = tmDemo Then
      DemoResolution o_DemoRes, .Width, .Height
      .DemoLevel = o_DemoLevel
      .Duration = 0  'The demo ends by itself.
    End If
  End With
  GetLoadSettings = s
End Function

Private Sub chkOnTop_Click()
  o_OnTop = (chkOnTop.Value = vbChecked)
  WindowOnTop Me.hWnd, o_OnTop
End Sub

Private Sub cmdStart_Click()
  Dim s As LOAD_SETTINGS
  If RenderFormLoaded = True Then Exit Sub
  s = GetLoadSettings()
  SaveUISettings
  cmdStart.Enabled = False
  Status1.Text = STATUS_RUNNING
  frmRender.StartRender s
  ShowRunningIcon True
End Sub

'A preset fills in the chosen test's load values; Custom keeps what is there.
Private Sub optPreset_Click(Index As Integer)
  Dim i As Long
  o_Preset(o_Mode) = Index
  If Index = lpCustom Then Exit Sub
  ChangedByCode = True
  For i = 0 To (LOAD_VALUE_COUNT - 1)
    If IsLoadValueOf(i, o_Mode) = True Then txtValue(i).Text = CStr(PresetValue(Index, i))
  Next
  ChangedByCode = False
End Sub

Private Sub optRes_Click(Index As Integer)
  o_DemoRes = Index
End Sub

Private Sub optLevel_Click(Index As Integer)
  o_DemoLevel = Index
End Sub

Private Sub optTest_Click(Index As Integer)
  o_Mode = Index
  ShowMode
  MoveObjects
End Sub

'Typing in a load value makes the choice Custom.
Private Sub txtValue_Change(Index As Integer)
  If ChangedByCode = True Then Exit Sub
  If IsLoadValueOf(Index, o_Mode) = False Then Exit Sub
  If o_Preset(o_Mode) <> lpCustom Then
    o_Preset(o_Mode) = lpCustom
    optPreset(lpCustom).Value = True
  End If
End Sub

Private Sub txtValue_GotFocus(Index As Integer)
  With txtValue(Index)
    .SelStart = 0
    .SelLength = Len(.Text)
  End With
End Sub

Private Sub txtValue_KeyPress(Index As Integer, KeyAscii As Integer)
  If KeyAscii = vbKeyBack Then Exit Sub
  If (KeyAscii < 48 Or KeyAscii > 57) Then KeyAscii = 0
End Sub

Private Sub Form_Resize()
  MoveObjects
End Sub

Private Sub Form_Unload(Cancel As Integer)
  MainFormClosing = True
  If RenderFormLoaded = True Then frmRender.StopRender
  SaveUISettings
End Sub
