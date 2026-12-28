Attribute VB_Name = "modMain"
Option Explicit

Global Const SETTINGS_APPNAME As String = "UbesGPUStress"
Global Const SETTINGS_SECTION As String = "Settings"
Global Const SETTINGS_ONTOP As String = "OnTop"
Global Const SETTINGS_FULLSCREEN As String = "FullScreen"
Global Const SETTINGS_LEFT As String = "WindowLeft"
Global Const SETTINGS_TOP As String = "WindowTop"

Global Const APP_NAME As String = "Ubehage's GPU-Stress (v%vma.%vmi.%vre)"

Global Const FONT_MAIN As String = "Segoe UI"     'headings
Global Const FONT_SECONDARY As String = "Consolas" 'everything else
Global Const FONTSIZE_MAIN As Integer = 11
Global Const FONTSIZE_SECONDARY As Integer = 9

'The PowerTools palette (Design.md, section 1), unchanged.
Global Const COLOR_BACKGROUND As Long = 2105376             '#202020  window and frame background
Global Const COLOR_CONTROLS As Long = 2763306               '#2A2A2A  buttons, boxes, empty part of bars, menus
Global Const COLOR_BUTTON_HOVER As Long = 3684408           '#383838
Global Const COLOR_BUTTON_PRESSED As Long = 3289650         '#323232
Global Const COLOR_BACKGROUND_DISABLED As Long = 5263440    '#505050

Global Const COLOR_TEXT As Long = 14737632                  '#E0E0E0  all normal text
Global Const COLOR_TEXT_HOVER As Long = 15790320            '#F0F0F0
Global Const COLOR_TEXT_DISABLED As Long = 7895160          '#787878
Global Const COLOR_TEXT_ONGREEN As Long = 15463654          '#E6F4EB
Global Const COLOR_TEXT_ONRED As Long = 15395579            '#FBEAEA
Global Const COLOR_TEXT_DISABLED_ONGREEN As Long = 12571832 '#B8D4BF
Global Const COLOR_TEXT_DISABLED_ONRED As Long = 11053264   '#D0A8A8

Global Const COLOR_GREEN As Long = 5023791                  '#2FA84C
Global Const COLOR_GREEN_HOVER As Long = 6339651            '#43BC60
Global Const COLOR_GREEN_PRESSED As Long = 4033061          '#258A3D
Global Const COLOR_GREEN_DISABLED As Long = 6455130         '#5A7F62
Global Const COLOR_YELLOW As Long = 4965861                 '#E5C54B
Global Const COLOR_YELLOW_HOVER As Long = 6673645           '#EDD465
Global Const COLOR_YELLOW_PRESSED As Long = 3710156         '#CC9C38
Global Const COLOR_YELLOW_DISABLED As Long = 7112080        '#90856C
Global Const COLOR_RED As Long = 4539862                    '#D64545
Global Const COLOR_RED_HOVER As Long = 6513642              '#EA6363
Global Const COLOR_RED_PRESSED As Long = 3223992            '#B83131
Global Const COLOR_RED_DISABLED As Long = 6776730           '#9A6767
Global Const COLOR_OUTLINE As Long = 3815994                '#3A3A3A  frames, button edges
Global Const COLOR_OUTLINE_LIGHT As Long = 7368816          '#707070  bar edges, hover edges, separators

'--- 3D load settings ---

Global Const SETTINGS_PRESET As String = "Preset"  'Followed by the test: Preset0 (3D), Preset1 (2D).
Global Const SETTINGS_VALUE As String = "Value"  'Followed by the value's index: Value0 .. Value7.
Global Const SETTINGS_MODE As String = "Test"
Global Const SETTINGS_GDI As String = "DrawWithGDI"
Global Const SETTINGS_DEMORES As String = "DemoResolution"
Global Const SETTINGS_DEMOLEVEL As String = "DemoLevel"
Global Const SETTINGS_LASTSCORE As String = "LastDemoScore"
Global Const SETTINGS_LASTRESULT As String = "LastResult"
Global Const SETTINGS_LASTAVGFPS As String = "LastAvgFps"
Global Const SETTINGS_LASTMAXFRAME As String = "LastMaxFrameMs"
Global Const SETTINGS_LASTWORK As String = "LastWorkPercent"
Global Const SETTINGS_LASTGUARD As String = "LastGuardHits"

'The values of the loads, by their boxes in the settings window. Size and duration are shared.
Public Enum Load_Value
  lvTriangles = 0
  lvLayers = 1
  lvLoops = 2
  lvWidth = 3
  lvHeight = 4
  lvDuration = 5
  lvSprites = 6
  lvSpriteSize = 7
End Enum
Global Const LOAD_VALUE_COUNT As Long = 8

Public Enum Test_Mode
  tm3D = 0
  tm2D = 1
  tmDemo = 2
End Enum
Global Const TEST_MODE_COUNT As Long = 3

'The demo renders at one of these sizes, so that scores can be compared.
Global Const DEMO_RES_COUNT As Long = 3

Public Enum Load_Preset
  lpLight = 0
  lpMedium = 1
  lpHeavy = 2
  lpMax = 3
  lpCustom = 4
End Enum

Public Type LOAD_SETTINGS
  Mode As Test_Mode
  Triangles As Long  'Per frame.
  Layers As Long     'Full-screen blended layers per frame, at least 1.
  Loops As Long      'Shader loop iterations per pixel of each layer, 0 = none.
  Width As Long      'Window client size in pixels (windowed only); for the demo its resolution.
  Height As Long
  Duration As Long   'Seconds, 0 = until stopped.
  Sprites As Long     'Per frame (2D).
  SpriteSize As Long  'Pixels (2D); each sprite is 0.5 to 1.5 times this.
  UseGDI As Boolean   'The 2D load drawn by the CPU with GDI instead of OpenGL.
  DemoLevel As Long   'Demo: 0 Light .. 3 Extreme.
  FullScreen As Boolean
End Type

Global ChangedByCode As Boolean  'Set while code changes a control's value, so its Click event is not raised.
Global RenderFormLoaded As Boolean  'frmRender is loaded (asking the form itself would load it).
Global MainFormClosing As Boolean   'frmMain is unloading: frmRender must not call it (that would load it again).

Private Declare Function LoadLibrary Lib "kernel32" Alias "LoadLibraryA" (ByVal lpLibFileName As String) As Long

'Width and height of demo resolution Index (0 = 800x600, 1 = 1280x720, 2 = 1920x1080).
Public Sub DemoResolution(ByVal Index As Long, w As Long, h As Long)
  Select Case Index
    Case 1: w = 1280: h = 720
    Case 2: w = 1920: h = 1080
    Case Else: w = 800: h = 600
  End Select
End Sub

Public Function LoadValueMin(ByVal Index As Load_Value) As Long
  Select Case Index
    Case lvTriangles: LoadValueMin = 1
    Case lvLayers: LoadValueMin = 1
    Case lvLoops: LoadValueMin = 0
    Case lvWidth: LoadValueMin = 320
    Case lvHeight: LoadValueMin = 240
    Case lvDuration: LoadValueMin = 0
    Case lvSprites: LoadValueMin = 1
    Case lvSpriteSize: LoadValueMin = 4
  End Select
End Function

Public Function LoadValueMax(ByVal Index As Load_Value) As Long
  Select Case Index
    Case lvTriangles: LoadValueMax = 50000000
    Case lvLayers: LoadValueMax = 256
    Case lvLoops: LoadValueMax = 100000
    Case lvWidth: LoadValueMax = 7680
    Case lvHeight: LoadValueMax = 4320
    Case lvDuration: LoadValueMax = 86400
    Case lvSprites: LoadValueMax = SPRITE_MAX
    Case lvSpriteSize: LoadValueMax = 256
  End Select
End Function

'Default of every value; for the load values the Light preset.
Public Function LoadValueDefault(ByVal Index As Load_Value) As Long
  Select Case Index
    Case lvWidth: LoadValueDefault = 1280
    Case lvHeight: LoadValueDefault = 720
    Case lvDuration: LoadValueDefault = 60
    Case Else: LoadValueDefault = PresetValue(lpLight, Index)
  End Select
End Function

'The presets set the load values of a test (3D: triangles, layers, loops; 2D: sprites, sprite size); window
'size and duration stay as they are.
Public Function PresetValue(ByVal Preset As Load_Preset, ByVal Index As Load_Value) As Long
  If (Preset < lpLight) Or (Preset > lpMax) Then Exit Function
  Select Case Index
    Case lvTriangles: PresetValue = Choose((Preset + 1), 200000, 2000000, 8000000, 25000000)
    Case lvLayers: PresetValue = Choose((Preset + 1), 4, 16, 32, 64)
    Case lvLoops: PresetValue = Choose((Preset + 1), 0, 20, 100, 400)
    Case lvSprites: PresetValue = Choose((Preset + 1), 2000, 20000, 80000, 200000)
    Case lvSpriteSize: PresetValue = Choose((Preset + 1), 32, 48, 64, 96)
  End Select
End Function

Public Function ClampValue(ByVal Value As Double, ByVal Index As Load_Value) As Long
  If Value < LoadValueMin(Index) Then Value = LoadValueMin(Index)
  If Value > LoadValueMax(Index) Then Value = LoadValueMax(Index)
  ClampValue = CLng(Value)
End Function


Sub Main()
  'The common-controls standard of every PowerTool (VB6.md): keep comctl32.dll loaded until the process ends,
  'so that it cannot unload while the windows still use it when the program closes. Never freed.
  Call LoadLibrary("comctl32.dll")
  Call InitCommonControls
  Load frmMain
  frmMain.SetForm
End Sub

'Load color of a share of the maximum (Design.md): green below 70%, yellow from 70%, red from 90%.
Public Function GetLoadColor(ByVal Share As Double) As Long
  If Share >= 0.9 Then
    GetLoadColor = COLOR_RED
  ElseIf Share >= 0.7 Then
    GetLoadColor = COLOR_YELLOW
  Else
    GetLoadColor = COLOR_GREEN
  End If
End Function

Public Function GetApplicationName() As String
  GetApplicationName = Replace$(Replace$(Replace$(APP_NAME, "%vma", CStr(App.Major)), "%vmi", CStr(App.Minor)), "%vre", CStr(App.Revision))
End Function
