Attribute VB_Name = "modDemo"
Option Explicit

'The demo (T2.1): a self-running sequence with a score. Everything is made by this code: the landscape
'(fractal noise), the hall, the meshes, the particles and the texts; no files, nothing copied.
'
'  Title card (TITLE_SECONDS), then three scenes of SCENE_SECONDS each, each fading in and out:
'   1. Valley flight: a camera flies down a valley of a generated landscape (130,050 triangles, fog).
'   2. Hall of lights: six moving colored lights in a hall with columns and a floating torus; the floor
'      mirrors everything.
'    3. Particle storm: a turning vortex of particles (300,000 moved by the graphics card with shaders,
'      8,000 moved by the CPU without).
'  End card with the score (END_SECONDS, or until Esc).
'
'The score is 100 times the geometric mean of the three scenes' frames per second. Animation follows the
'clock, not the frame count, so every run shows the same pictures at the same times.

Global Const DEMO_SCENES As Long = 3
Global Const DEMO_LEVELS As Long = 4
Private Const TITLE_SECONDS As Double = 5
Private Const SCENE_SECONDS As Double = 22
Private Const END_SECONDS As Double = 12
Private Const FADE_SECONDS As Double = 0.8
Private Const PI As Double = 3.14159265358979
Private Const DEG As Double = (180# / 3.14159265358979)

Private Const FLOATS_PER_VERTEX As Long = 9   'x, y, z, normal x, y, z, r, g, b.
Private Const VERTEX_BYTES As Long = (FLOATS_PER_VERTEX * 4)

Private Const TERRAIN_N As Long = 256         'Height samples per side.
Private Const TERRAIN_CELL As Double = 2      'Units between samples.
Private Const NOISE_N As Long = 256

Private Const STORM_GPU As Long = 300000      'Particles moved by the vertex shader.
Private Const STORM_CPU As Long = 8000        'Particles moved by VB (no shaders).
Private Const STORM_FLOATS As Long = 11       'corner x, y, a0, r0 | y start, speed, size | r, g, b, a.
Private Const STORM_BYTES As Long = (STORM_FLOATS * 4)
Private Const HALL_LIGHTS As Long = 6
Private Const DOT_TEX As Long = 64

Private Const STORM_VERTEX_SHADER As String = _
  "uniform float uTime;" & vbLf & _
  "uniform float uSize;" & vbLf & _
  "varying vec2 vUV;" & vbLf & _
  "varying vec4 vColor;" & vbLf & _
  "void main() {" & vbLf & _
  "  float y = mod(gl_Normal.x + (uTime * gl_Normal.y * 3.0), 40.0) - 20.0;" & vbLf & _
  "  float funnel = 0.35 + (((y + 20.0) / 40.0) * 1.3);" & vbLf & _
  "  float r = gl_Vertex.w * funnel * (0.85 + (0.15 * sin((uTime * 1.3) + (gl_Vertex.z * 5.0))));" & vbLf & _
  "  float a = gl_Vertex.z + ((uTime * gl_Normal.y * 2.0) / (0.6 + (r * 0.08)));" & vbLf & _
  "  vec4 c = gl_ModelViewMatrix * vec4(cos(a) * r, y, sin(a) * r, 1.0);" & vbLf & _
  "  c.xy += gl_Vertex.xy * gl_Normal.z * uSize;" & vbLf & _
  "  gl_Position = gl_ProjectionMatrix * c;" & vbLf & _
  "  vUV = gl_Vertex.xy + vec2(0.5);" & vbLf & _
  "  vColor = gl_Color;" & vbLf & _
  "}"
Private Const STORM_FRAGMENT_SHADER As String = _
  "uniform sampler2D uTex;" & vbLf & _
  "varying vec2 vUV;" & vbLf & _
  "varying vec4 vColor;" & vbLf & _
  "void main() {" & vbLf & _
  "  gl_FragColor = texture2D(uTex, vUV) * vColor;" & vbLf & _
  "}"

'Per-pixel light for the landscape: the sun (uSun, in eye space), surface detail from 5 octaves of noise
'computed per pixel, and fog (the same distances and background color as the fixed pipeline's). Only
'with shaders; otherwise the fixed pipeline lights the vertices. The shaders get their lights as uniforms,
'computed by VB: the VM's driver did not pass the fixed pipeline's light state (gl_LightSource) to them.
Private Const LIT_VERTEX_SHADER As String = _
  "varying vec3 vPos;" & vbLf & _
  "varying vec3 vNormal;" & vbLf & _
  "varying vec4 vColor;" & vbLf & _
  "varying vec2 vWorld;" & vbLf & _
  "void main() {" & vbLf & _
  "  vPos = vec3(gl_ModelViewMatrix * gl_Vertex);" & vbLf & _
  "  vNormal = gl_NormalMatrix * gl_Normal;" & vbLf & _
  "  vColor = gl_Color;" & vbLf & _
  "  vWorld = gl_Vertex.xz;" & vbLf & _
  "  gl_Position = ftransform();" & vbLf & _
  "}"
'In two parts: VB allows only 24 line continuations in one statement.
Private Const VALLEY_FRAGMENT_SHADER As String = _
  "varying vec3 vPos;" & vbLf & _
  "varying vec3 vNormal;" & vbLf & _
  "varying vec4 vColor;" & vbLf & _
  "varying vec2 vWorld;" & vbLf & _
  "uniform vec4 uSun;" & vbLf & _
  "uniform int uOctaves;" & vbLf & _
  "uniform int uLoops;" & vbLf & _
  "float hash(vec2 p) { return fract(sin(dot(p, vec2(12.9898, 78.233))) * 43758.5453); }" & vbLf & _
  "float noise(vec2 p) {" & vbLf & _
  "  vec2 i = floor(p);" & vbLf & _
  "  vec2 f = fract(p);" & vbLf & _
  "  f = f * f * (3.0 - (2.0 * f));" & vbLf & _
  "  return mix(mix(hash(i), hash(i + vec2(1.0, 0.0)), f.x), mix(hash(i + vec2(0.0, 1.0)), hash(i + vec2(1.0, 1.0)), f.x), f.y);" & vbLf & _
  "}"
Private Const VALLEY_FRAGMENT_SHADER_MAIN As String = _
  "void main() {" & vbLf & _
  "  vec3 n = normalize(vNormal);" & vbLf & _
  "  vec3 l = normalize(uSun.xyz);" & vbLf & _
  "  float d = 0.0;" & vbLf & _
  "  float a = 0.5;" & vbLf & _
  "  vec2 p = vWorld * 0.35;" & vbLf & _
  "  for (int i = 0; i < uOctaves; i++) { d += noise(p) * a; p *= 2.03; a *= 0.5; }" & vbLf & _
  "  vec3 c = vColor.rgb * (0.3 + (0.85 * max(dot(n, l), 0.0))) * (0.7 + (0.6 * d));" & vbLf & _
  "  vec2 q = vWorld * 0.05;" & vbLf & _
  "  float e = 0.0;" & vbLf & _
  "  for (int k = 0; k < uLoops; k++) { q = vec2((q.x * 0.999) + sin(q.y), (q.y * 0.999) + cos(q.x)); e += q.x * 0.001; }" & vbLf & _
  "  c *= 1.0 + (0.04 * sin(e));" & vbLf & _
  "  float f = clamp((length(vPos) - 70.0) / 230.0, 0.0, 1.0);" & vbLf & _
  "  gl_FragColor = vec4(mix(c, vec3(0.1255), f), 1.0);" & vbLf & _
  "}"
Private Type DEMO_MESH
  Buffer As Long      'Buffer object, 0 = drawn from Data.
  Vertices As Long
  Filled As Long      'Vertices written so far while building.
  Data() As Single
End Type

Private Enum Demo_Stage
  dsTitle = 0
  dsValley = 1
  dsHall = 2
  dsStorm = 3
  dsEnd = 4
  dsDone = 5
End Enum

Dim Terrain As DEMO_MESH
Dim HallFloor As DEMO_MESH
Dim HallWalls As DEMO_MESH
Dim HallColumns As DEMO_MESH
Dim HallTorus As DEMO_MESH
Dim Heights() As Single            'Terrain heights, TERRAIN_N x TERRAIN_N.
Dim NoiseTab(NOISE_N - 1, NOISE_N - 1) As Single

Dim DotTexture As Long
Dim ValleyProgram As Long          '0 = fixed pipeline.
Dim ValleyLocSun As Long
Dim ValleyLocOctaves As Long
Dim ValleyLocLoops As Long
Dim StormLocSize As Long
Dim StormProgram As Long
Dim StormLocTime As Long
Dim StormBuffer As Long
Dim StormData() As Single          'Shader data, kept only without buffer objects.
Dim StormCount As Long
Dim StormA0() As Single            'Without shaders: the particles' own values, and the arrays VB fills.
Dim StormR0() As Single
Dim StormY0() As Single
Dim StormSpeed() As Single
Dim StormSize() As Single
Dim StormPos() As Single
Dim StormUV() As Single
Dim StormCol() As Single

Dim SceneFrames(DEMO_SCENES - 1) As Long
Dim LevelNow As Long               '0 Light .. 3 Extreme (DemoSetLevel).
Dim ToriCount As Long              'The level's extra tori in the hall, and where they are.
Dim ToriX() As Single
Dim ToriY() As Single
Dim ToriZ() As Single
Dim ToriSpin() As Single
Dim LastStage As Demo_Stage
Dim Built As Boolean

'Camera of the current frame (degrees for OpenGL; the vectors for billboards).
Dim CamX As Double, CamY As Double, CamZ As Double
Dim CamYaw As Double, CamPitch As Double     'Radians.
Dim RightX As Double, RightY As Double, RightZ As Double
Dim UpX As Double, UpY As Double, UpZ As Double

'--- Timeline ---

Public Function DemoTotalSeconds() As Double
  DemoTotalSeconds = (TITLE_SECONDS + (DEMO_SCENES * SCENE_SECONDS) + END_SECONDS)
End Function

Private Function StageAt(ByVal t As Double) As Demo_Stage
  If t < TITLE_SECONDS Then
    StageAt = dsTitle
  ElseIf t < (TITLE_SECONDS + (DEMO_SCENES * SCENE_SECONDS)) Then
    StageAt = (dsValley + Int((t - TITLE_SECONDS) / SCENE_SECONDS))
  ElseIf t < DemoTotalSeconds() Then
    StageAt = dsEnd
  Else
    StageAt = dsDone
  End If
End Function

'Seconds since the stage at t began.
Private Function StageTime(ByVal t As Double, ByVal Stage As Demo_Stage) As Double
  Select Case Stage
    Case dsTitle: StageTime = t
    Case dsEnd, dsDone: StageTime = (t - (TITLE_SECONDS + (DEMO_SCENES * SCENE_SECONDS)))
    Case Else: StageTime = ((t - TITLE_SECONDS) - ((Stage - dsValley) * SCENE_SECONDS))
  End Select
End Function

Public Function DemoSceneName(ByVal Scene As Long) As String
  Select Case Scene
    Case 0: DemoSceneName = "Valley flight"
    Case 1: DemoSceneName = "Hall of lights"
    Case Else: DemoSceneName = "Particle storm"
  End Select
End Function

'True once the scenes have all run (the end card may still show).
Public Function DemoScenesDone(ByVal t As Double) As Boolean
  DemoScenesDone = (t >= (TITLE_SECONDS + (DEMO_SCENES * SCENE_SECONDS)))
End Function

Public Function DemoFinished(ByVal t As Double) As Boolean
  DemoFinished = (t >= DemoTotalSeconds())
End Function

Public Function DemoSceneFPS(ByVal Scene As Long) As Double
  DemoSceneFPS = (SceneFrames(Scene) / SCENE_SECONDS)
End Function

Public Function DemoScore() As Long
  Dim i As Long, p As Double
  p = 1#
  For i = 0 To (DEMO_SCENES - 1)
    If SceneFrames(i) = 0 Then Exit Function
    p = (p * DemoSceneFPS(i))
  Next
  DemoScore = CLng(100# * (p ^ (1# / DEMO_SCENES)))
End Function

'--- Levels ---
'Light shows how many frames the card can put out at all; Extreme is meant to be too much for any card.
'Each level makes all three scenes heavier: the landscape's per-pixel work, extra lit tori in the hall,
'and more and larger particles in the storm (the same particles drawn again at other times).

Public Sub DemoSetLevel(ByVal Level As Long)
  Dim k As Long, a As Double
  If (Level < 0) Or (Level >= DEMO_LEVELS) Then Level = 1
  LevelNow = Level
  ClearFPU
  ToriCount = Choose((Level + 1), 0, 8, 32, 96)
  If ToriCount > 0 Then
    ReDim ToriX(ToriCount - 1): ReDim ToriY(ToriCount - 1): ReDim ToriZ(ToriCount - 1): ReDim ToriSpin(ToriCount - 1)
    For k = 0 To (ToriCount - 1)
      a = ((k / ToriCount) * 2# * PI)
      ToriX(k) = CSng(Cos(a) * (11# + (3# * Sin(k * 1.7))))
      ToriZ(k) = CSng(Sin(a) * (11# + (3# * Sin(k * 1.7))))
      ToriY(k) = CSng(1.8 + ((k Mod 5) * 2.2))
      ToriSpin(k) = CSng(0.6 + ((k Mod 4) * 0.35))
    Next
  End If
End Sub

Public Function DemoLevelName(ByVal Level As Long) As String
  Select Case Level
    Case 0: DemoLevelName = "Light"
    Case 2: DemoLevelName = "Heavy"
    Case 3: DemoLevelName = "Extreme"
    Case Else: DemoLevelName = "Medium"
  End Select
End Function

Private Function LevelOctaves() As Long
  LevelOctaves = Choose((LevelNow + 1), 2, 5, 8, 12)
End Function

Private Function LevelLoops() As Long
  LevelLoops = Choose((LevelNow + 1), 0, 0, 300, 2000)
End Function

Private Function LevelStormPasses() As Long
  LevelStormPasses = Choose((LevelNow + 1), 1, 1, 4, 16)
End Function

Private Function LevelStormCount() As Long
  LevelStormCount = Choose((LevelNow + 1), 100000, STORM_GPU, STORM_GPU, STORM_GPU)
  If LevelStormCount > StormCount Then LevelStormCount = StormCount
End Function

Private Function LevelStormSize() As Single
  LevelStormSize = Choose((LevelNow + 1), 0.8!, 1!, 1.6!, 2.5!)
End Function

'Passes of glowing dust (the storm's particles, smaller) circling the torus in the hall.
Private Function LevelHallDust() As Long
  LevelHallDust = Choose((LevelNow + 1), 0, 0, 2, 8)
End Function

'--- Building ---

'Makes every mesh, the texture and the particles. Takes a few seconds the first time (VB computes the
'landscape). Needs a current context.
Public Sub DemoInit()
  Dim i As Long
  ClearFPU
  For i = 0 To (DEMO_SCENES - 1)
    SceneFrames(i) = 0
  Next
  LastStage = dsTitle
  If Built = False Then
    MakeNoise
    BuildTerrain
    BuildHall
    Built = True
  End If
  UploadMesh Terrain
  UploadMesh HallFloor
  UploadMesh HallWalls
  UploadMesh HallColumns
  UploadMesh HallTorus
  ClearFPU
  MakeDotTexture
  ClearFPU
  If GLHasShaders() = True Then
    StormProgram = GLCompileProgram(STORM_VERTEX_SHADER, STORM_FRAGMENT_SHADER)
    If StormProgram <> 0 Then
      StormLocTime = GLUniformLocation(StormProgram, "uTime")
      StormLocSize = GLUniformLocation(StormProgram, "uSize")
    End If
    ValleyProgram = GLCompileProgram(LIT_VERTEX_SHADER, VALLEY_FRAGMENT_SHADER & VALLEY_FRAGMENT_SHADER_MAIN)
    If ValleyProgram <> 0 Then
      ValleyLocSun = GLUniformLocation(ValleyProgram, "uSun")
      ValleyLocOctaves = GLUniformLocation(ValleyProgram, "uOctaves")
      ValleyLocLoops = GLUniformLocation(ValleyProgram, "uLoops")
    End If
  End If
  ClearFPU
  BuildStorm
End Sub

Public Sub DemoFree()
  GLUseProgram 0
  GLDeleteProgram StormProgram
  StormProgram = 0
  GLDeleteProgram ValleyProgram
  ValleyProgram = 0
  GLBindBuffer 0
  GLDeleteBuffer StormBuffer
  StormBuffer = 0
  FreeMesh Terrain
  FreeMesh HallFloor
  FreeMesh HallWalls
  FreeMesh HallColumns
  FreeMesh HallTorus
  If DotTexture <> 0 Then Call glDeleteTextures(1, DotTexture)
  DotTexture = 0
End Sub

Public Function DemoUsesShaders() As Boolean
  DemoUsesShaders = (StormProgram <> 0)
End Function

Public Function DemoParticles() As Long
  DemoParticles = StormCount
End Function

Private Sub BeginMesh(m As DEMO_MESH, ByVal Vertices As Long)
  m.Vertices = Vertices
  m.Filled = 0
  ReDim m.Data((Vertices * FLOATS_PER_VERTEX) - 1)
End Sub

Private Sub PutVertex(m As DEMO_MESH, ByVal X As Double, ByVal Y As Double, ByVal Z As Double, ByVal nrmX As Double, ByVal nrmY As Double, ByVal nrmZ As Double, ByVal Color As Long)
  Dim k As Long
  k = (m.Filled * FLOATS_PER_VERTEX)
  m.Data(k) = X: m.Data(k + 1) = Y: m.Data(k + 2) = Z
  m.Data(k + 3) = nrmX: m.Data(k + 4) = nrmY: m.Data(k + 5) = nrmZ
  m.Data(k + 6) = ColorPart(Color, 0): m.Data(k + 7) = ColorPart(Color, 1): m.Data(k + 8) = ColorPart(Color, 2)
  m.Filled = (m.Filled + 1)
End Sub

'Keeps the data in main memory as well: the meshes are built once per program run and uploaded per run.
Private Sub UploadMesh(m As DEMO_MESH)
  m.Buffer = GLCreateBuffer(VarPtr(m.Data(0)), (m.Vertices * VERTEX_BYTES))
  GLBindBuffer 0
End Sub

Private Sub FreeMesh(m As DEMO_MESH)
  GLDeleteBuffer m.Buffer
  m.Buffer = 0
End Sub

'Lit triangles; with OwnColors the vertex colors, otherwise the color set before (glColor4f).
Private Sub DrawMesh(m As DEMO_MESH, ByVal OwnColors As Boolean, Optional ByVal Strips As Long = 1)
  Dim s As Long, chunk As Long, n As Long
  If m.Vertices = 0 Then Exit Sub
  Call glEnableClientState(GL_VERTEX_ARRAY)
  Call glEnableClientState(GL_NORMAL_ARRAY)
  If OwnColors = True Then Call glEnableClientState(GL_COLOR_ARRAY)
  If m.Buffer <> 0 Then
    GLBindBuffer m.Buffer
    Call glVertexPointerAt(3, GL_FLOAT, VERTEX_BYTES, 0)
    Call glNormalPointerAt(GL_FLOAT, VERTEX_BYTES, 12)
    If OwnColors = True Then Call glColorPointerAt(3, GL_FLOAT, VERTEX_BYTES, 24)
  Else
    Call glVertexPointer(3, GL_FLOAT, VERTEX_BYTES, m.Data(0))
    Call glNormalPointer(GL_FLOAT, VERTEX_BYTES, m.Data(3))
    If OwnColors = True Then Call glColorPointer(3, GL_FLOAT, VERTEX_BYTES, m.Data(6))
  End If
  If Strips <= 1 Then
    Call glDrawArrays(GL_TRIANGLES, 0, m.Vertices)
  Else
    'In parts: each part is a draw call of its own, so no single one runs long (TDR).
    chunk = (((m.Vertices \ 3) \ Strips) * 3)
    For s = 0 To (Strips - 1)
      If s = (Strips - 1) Then n = (m.Vertices - (s * chunk)) Else n = chunk
      Call glDrawArrays(GL_TRIANGLES, (s * chunk), n)
    Next
  End If
  If m.Buffer <> 0 Then GLBindBuffer 0
  If OwnColors = True Then Call glDisableClientState(GL_COLOR_ARRAY)
  Call glDisableClientState(GL_NORMAL_ARRAY)
  Call glDisableClientState(GL_VERTEX_ARRAY)
  ClearFPU
End Sub

'--- Landscape ---

Private Sub MakeNoise()
  Dim i As Long, j As Long
  Call Rnd(-1)
  Randomize 11
  For i = 0 To (NOISE_N - 1)
    For j = 0 To (NOISE_N - 1)
      NoiseTab(i, j) = Rnd
    Next
  Next
End Sub

'Smooth value noise, 0..1, repeating every NOISE_N.
Private Function Noise(ByVal X As Double, ByVal Y As Double) As Double
  Dim ix As Long, iy As Long, fx As Double, fy As Double, ia0 As Long, ja0 As Long, ia1 As Long, ja1 As Long
  Dim a As Double, b As Double
  ix = Int(X)
  iy = Int(Y)
  fx = (X - ix)
  fy = (Y - iy)
  fx = ((fx * fx) * (3# - (2# * fx)))
  fy = ((fy * fy) * (3# - (2# * fy)))
  ia0 = (ix And (NOISE_N - 1))
  ja0 = (iy And (NOISE_N - 1))
  ia1 = ((ia0 + 1) And (NOISE_N - 1))
  ja1 = ((ja0 + 1) And (NOISE_N - 1))
  a = (NoiseTab(ia0, ja0) + ((NoiseTab(ia1, ja0) - NoiseTab(ia0, ja0)) * fx))
  b = (NoiseTab(ia0, ja1) + ((NoiseTab(ia1, ja1) - NoiseTab(ia0, ja1)) * fx))
  Noise = (a + ((b - a) * fy))
End Function

'The valley's middle at depth Z.
Private Function ValleyX(ByVal Z As Double) As Double
  ValleyX = ((30# * Sin(Z * 0.011)) + (14# * Sin((Z * 0.027) + 1#)))
End Function

Private Function TerrainX(ByVal i As Long) As Double
  TerrainX = ((i - ((TERRAIN_N - 1) / 2#)) * TERRAIN_CELL)
End Function

Private Function TerrainZ(ByVal j As Long) As Double
  TerrainZ = -(j * TERRAIN_CELL)
End Function

'Height of the landscape at (X, Z), between the samples.
Private Function GroundHeight(ByVal X As Double, ByVal Z As Double) As Double
  Dim fi As Double, fj As Double, i As Long, j As Long, ti As Double, tj As Double, a As Double, b As Double
  fi = ((X / TERRAIN_CELL) + ((TERRAIN_N - 1) / 2#))
  fj = (-Z / TERRAIN_CELL)
  If fi < 0# Then fi = 0#
  If fj < 0# Then fj = 0#
  If fi > (TERRAIN_N - 1.001) Then fi = (TERRAIN_N - 1.001)
  If fj > (TERRAIN_N - 1.001) Then fj = (TERRAIN_N - 1.001)
  i = Int(fi)
  j = Int(fj)
  ti = (fi - i)
  tj = (fj - j)
  a = (Heights(i, j) + ((Heights(i + 1, j) - Heights(i, j)) * ti))
  b = (Heights(i, j + 1) + ((Heights(i + 1, j + 1) - Heights(i, j + 1)) * ti))
  GroundHeight = (a + ((b - a) * tj))
End Function

Private Sub BuildTerrain()
  Dim i As Long, j As Long, o As Long, f As Double, amp As Double, h As Double, d As Double
  Dim xw As Double, zw As Double
  ReDim Heights(TERRAIN_N - 1, TERRAIN_N - 1)
  For i = 0 To (TERRAIN_N - 1)
    For j = 0 To (TERRAIN_N - 1)
      h = 0#
      f = (1# / 32#)
      amp = 1#
      For o = 1 To 5
        h = (h + (Noise((i * f), (j * f)) * amp))
        f = (f * 2#)
        amp = (amp * 0.5)
      Next
      xw = TerrainX(i)
      zw = TerrainZ(j)
      d = ((xw - ValleyX(zw)) / 34#)
      'Mountains away from the valley, a soft floor along it.
      h = ((h * 46#) * (0.25 + (0.75 * (1# - Exp(-(d * d))))))
      h = (h - (14# * Exp(-((d * 1.5) * (d * 1.5)))))
      Heights(i, j) = CSng(h)
    Next
  Next
  BeginMesh Terrain, ((TERRAIN_N - 1) * (TERRAIN_N - 1) * 6)
  For i = 0 To (TERRAIN_N - 2)
    For j = 0 To (TERRAIN_N - 2)
      'Counterclockwise seen from above (z runs opposite to j).
      PutTerrainVertex i, j
      PutTerrainVertex (i + 1), j
      PutTerrainVertex (i + 1), (j + 1)
      PutTerrainVertex i, j
      PutTerrainVertex (i + 1), (j + 1)
      PutTerrainVertex i, (j + 1)
    Next
  Next
End Sub

'One landscape sample: normal from the neighbours, color from height and steepness (palette only).
Private Sub PutTerrainVertex(ByVal i As Long, ByVal j As Long)
  Dim hl As Double, hr As Double, hd As Double, hu As Double, nrmX As Double, nrmY As Double, nrmZ As Double
  Dim l As Double, h As Double, c As Long
  hl = Heights(IIf(i > 0, i - 1, i), j)
  hr = Heights(IIf(i < (TERRAIN_N - 1), i + 1, i), j)
  hd = Heights(i, IIf(j > 0, j - 1, j))
  hu = Heights(i, IIf(j < (TERRAIN_N - 1), j + 1, j))
  nrmX = (hl - hr)
  nrmY = (2# * TERRAIN_CELL)
  nrmZ = (hu - hd)   'Z runs opposite to j.
  l = Sqr((nrmX * nrmX) + (nrmY * nrmY) + (nrmZ * nrmZ))
  nrmX = (nrmX / l)
  nrmY = (nrmY / l)
  nrmZ = (nrmZ / l)
  h = Heights(i, j)
  If h > 30# Then
    c = COLOR_TEXT
  ElseIf nrmY < 0.75 Then
    c = COLOR_OUTLINE_LIGHT
  ElseIf h > 12# Then
    c = COLOR_GREEN
  Else
    c = COLOR_GREEN_PRESSED
  End If
  PutVertex Terrain, TerrainX(i), h, TerrainZ(j), nrmX, nrmY, nrmZ, c
End Sub

'--- Hall ---

Private Sub BuildHall()
  Dim k As Long, a As Double
  'Floor: 60 x 60 at y = 0, fine enough for the lights to make pools on it.
  BeginMesh HallFloor, (96& * 96& * 6&)
  AddGrid HallFloor, 96, 96, 0, -30#, 0#, -30#, 60#, 0#, 0#, 0#, 0#, 60#, COLOR_OUTLINE_LIGHT
  'Four walls, 16 high, facing in.
  BeginMesh HallWalls, (4& * 48& * 16& * 6&)
  AddGrid HallWalls, 48, 16, 0, 30#, 0#, -30#, -60#, 0#, 0#, 0#, 16#, 0#, COLOR_OUTLINE
  AddGrid HallWalls, 48, 16, 0, -30#, 0#, 30#, 60#, 0#, 0#, 0#, 16#, 0#, COLOR_OUTLINE
  AddGrid HallWalls, 48, 16, 0, 30#, 0#, 30#, 0#, 0#, -60#, 0#, 16#, 0#, COLOR_OUTLINE
  AddGrid HallWalls, 48, 16, 0, -30#, 0#, -30#, 0#, 0#, 60#, 0#, 16#, 0#, COLOR_OUTLINE
  'Eight columns on a ring.
  BeginMesh HallColumns, (8& * 32& * 24& * 6&)
  For k = 0 To 7
    a = ((k / 8#) * 2# * PI)
    AddCylinder HallColumns, (18# * Cos(a)), (18# * Sin(a)), 1.4, 16#, 32, 24
  Next
  'The torus, centered at the origin (placed when drawn).
  BeginMesh HallTorus, (96& * 48& * 6&)
  AddTorus HallTorus, 4#, 1.3, 96, 48
End Sub

'A flat grid of Nu x Nv cells from corner (X0, Y0, Z0) along edges U and V. Its front (counterclockwise
'side) and normal are V x U (normalized), flipped by Flip <> 0.
Private Sub AddGrid(m As DEMO_MESH, ByVal Nu As Long, ByVal Nv As Long, ByVal Flip As Long, ByVal X0 As Double, ByVal Y0 As Double, ByVal Z0 As Double, ByVal ux As Double, ByVal uy As Double, ByVal uz As Double, ByVal vx As Double, ByVal vy As Double, ByVal vz As Double, ByVal Color As Long)
  Dim i As Long, j As Long, nrmX As Double, nrmY As Double, nrmZ As Double, l As Double
  nrmX = ((vy * uz) - (vz * uy))
  nrmY = ((vz * ux) - (vx * uz))
  nrmZ = ((vx * uy) - (vy * ux))
  l = Sqr((nrmX * nrmX) + (nrmY * nrmY) + (nrmZ * nrmZ))
  nrmX = (nrmX / l): nrmY = (nrmY / l): nrmZ = (nrmZ / l)
  If Flip <> 0 Then nrmX = -nrmX: nrmY = -nrmY: nrmZ = -nrmZ
  For i = 0 To (Nu - 1)
    For j = 0 To (Nv - 1)
      PutGridPoint m, i, j, Nu, Nv, X0, Y0, Z0, ux, uy, uz, vx, vy, vz, nrmX, nrmY, nrmZ, Color
      PutGridPoint m, (i + 1), (j + 1), Nu, Nv, X0, Y0, Z0, ux, uy, uz, vx, vy, vz, nrmX, nrmY, nrmZ, Color
      PutGridPoint m, (i + 1), j, Nu, Nv, X0, Y0, Z0, ux, uy, uz, vx, vy, vz, nrmX, nrmY, nrmZ, Color
      PutGridPoint m, i, j, Nu, Nv, X0, Y0, Z0, ux, uy, uz, vx, vy, vz, nrmX, nrmY, nrmZ, Color
      PutGridPoint m, i, (j + 1), Nu, Nv, X0, Y0, Z0, ux, uy, uz, vx, vy, vz, nrmX, nrmY, nrmZ, Color
      PutGridPoint m, (i + 1), (j + 1), Nu, Nv, X0, Y0, Z0, ux, uy, uz, vx, vy, vz, nrmX, nrmY, nrmZ, Color
    Next
  Next
End Sub

Private Sub PutGridPoint(m As DEMO_MESH, ByVal i As Long, ByVal j As Long, ByVal Nu As Long, ByVal Nv As Long, ByVal X0 As Double, ByVal Y0 As Double, ByVal Z0 As Double, ByVal ux As Double, ByVal uy As Double, ByVal uz As Double, ByVal vx As Double, ByVal vy As Double, ByVal vz As Double, ByVal nrmX As Double, ByVal nrmY As Double, ByVal nrmZ As Double, ByVal Color As Long)
  Dim s As Double, t As Double
  s = (i / Nu)
  t = (j / Nv)
  PutVertex m, (X0 + (ux * s) + (vx * t)), (Y0 + (uy * s) + (vy * t)), (Z0 + (uz * s) + (vz * t)), nrmX, nrmY, nrmZ, Color
End Sub

'An upright cylinder (no caps) at (colX, colZ) from y = 0 to Height.
Private Sub AddCylinder(m As DEMO_MESH, ByVal colX As Double, ByVal colZ As Double, ByVal Radius As Double, ByVal Height As Double, ByVal Segs As Long, ByVal Rings As Long)
  Dim i As Long, j As Long
  For i = 0 To (Segs - 1)
    For j = 0 To (Rings - 1)
      PutCylPoint m, i, j, Segs, Rings, colX, colZ, Radius, Height
      PutCylPoint m, (i + 1), (j + 1), Segs, Rings, colX, colZ, Radius, Height
      PutCylPoint m, i, (j + 1), Segs, Rings, colX, colZ, Radius, Height
      PutCylPoint m, i, j, Segs, Rings, colX, colZ, Radius, Height
      PutCylPoint m, (i + 1), j, Segs, Rings, colX, colZ, Radius, Height
      PutCylPoint m, (i + 1), (j + 1), Segs, Rings, colX, colZ, Radius, Height
    Next
  Next
End Sub

Private Sub PutCylPoint(m As DEMO_MESH, ByVal i As Long, ByVal j As Long, ByVal Segs As Long, ByVal Rings As Long, ByVal colX As Double, ByVal colZ As Double, ByVal Radius As Double, ByVal Height As Double)
  Dim a As Double
  a = ((i / Segs) * 2# * PI)
  PutVertex m, (colX + (Cos(a) * Radius)), ((j / Rings) * Height), (colZ - (Sin(a) * Radius)), Cos(a), 0#, -Sin(a), COLOR_TEXT
End Sub

Private Sub AddTorus(m As DEMO_MESH, ByVal R1 As Double, ByVal R2 As Double, ByVal Nu As Long, ByVal Nv As Long)
  Dim i As Long, j As Long
  For i = 0 To (Nu - 1)
    For j = 0 To (Nv - 1)
      PutTorusPoint m, i, j, Nu, Nv, R1, R2
      PutTorusPoint m, (i + 1), j, Nu, Nv, R1, R2
      PutTorusPoint m, (i + 1), (j + 1), Nu, Nv, R1, R2
      PutTorusPoint m, i, j, Nu, Nv, R1, R2
      PutTorusPoint m, (i + 1), (j + 1), Nu, Nv, R1, R2
      PutTorusPoint m, i, (j + 1), Nu, Nv, R1, R2
    Next
  Next
End Sub

Private Sub PutTorusPoint(m As DEMO_MESH, ByVal i As Long, ByVal j As Long, ByVal Nu As Long, ByVal Nv As Long, ByVal R1 As Double, ByVal R2 As Double)
  Dim a As Double, b As Double
  a = ((i / Nu) * 2# * PI)
  b = ((j / Nv) * 2# * PI)
  PutVertex m, (Cos(a) * (R1 + (R2 * Cos(b)))), (Sin(a) * (R1 + (R2 * Cos(b)))), (R2 * Sin(b)), (Cos(a) * Cos(b)), (Sin(a) * Cos(b)), Sin(b), COLOR_TEXT
End Sub

'--- Particles ---

Private Sub MakeDotTexture()
  Dim b() As Byte, i As Long, j As Long, k As Long, u As Double, v As Double, d As Double, a As Double
  ReDim b((DOT_TEX * DOT_TEX * 4) - 1)
  For j = 0 To (DOT_TEX - 1)
    For i = 0 To (DOT_TEX - 1)
      u = ((((i + 0.5) / DOT_TEX) * 2#) - 1#)
      v = ((((j + 0.5) / DOT_TEX) * 2#) - 1#)
      d = Sqr((u * u) + (v * v))
      a = 0#
      If d < 1# Then a = ((1# - d) * (1# - d))
      k = (((j * DOT_TEX) + i) * 4)
      b(k) = 255: b(k + 1) = 255: b(k + 2) = 255
      b(k + 3) = CByte(a * 255#)
    Next
  Next
  Call glGenTextures(1, DotTexture)
  Call glBindTexture(GL_TEXTURE_2D, DotTexture)
  Call glTexParameteri(GL_TEXTURE_2D, GL_TEXTURE_MIN_FILTER, GL_LINEAR)
  Call glTexParameteri(GL_TEXTURE_2D, GL_TEXTURE_MAG_FILTER, GL_LINEAR)
  Call glTexImage2D(GL_TEXTURE_2D, 0, GL_RGBA, DOT_TEX, DOT_TEX, 0, GL_RGBA, GL_UNSIGNED_BYTE, b(0))
  Call glBindTexture(GL_TEXTURE_2D, 0)
End Sub

Private Function StormColor(ByVal i As Long) As Long
  Select Case (i Mod 6)
    Case 0, 1: StormColor = COLOR_YELLOW
    Case 2: StormColor = COLOR_RED
    Case 3: StormColor = COLOR_GREEN
    Case 4: StormColor = COLOR_TEXT
    Case Else: StormColor = COLOR_YELLOW_PRESSED
  End Select
End Function

'With shaders: all particles' values in a buffer, moved by the vertex shader. Without: fewer particles,
'moved by VB every frame (StormCpuUpdate).
Private Sub BuildStorm()
  Dim i As Long, j As Long, k As Long, c As Long, a0 As Single, r0 As Single, yStart As Single, sp As Single, sz As Single
  Call Rnd(-1)
  Randomize 23
  If StormProgram <> 0 Then
    StormCount = STORM_GPU
    ReDim StormData((StormCount * 4 * STORM_FLOATS) - 1)
    For i = 0 To (StormCount - 1)
      a0 = CSng(Rnd * 2# * PI)
      r0 = CSng(2# + (Rnd * 14#))
      yStart = CSng(Rnd * 40#)
      sp = CSng(0.3 + (Rnd * 0.9))
      sz = CSng(0.25 + (Rnd * 0.5))
      c = StormColor(i)
      For j = 0 To 3
        k = (((i * 4) + j) * STORM_FLOATS)
        StormData(k) = IIf((j = 1) Or (j = 2), 0.5!, -0.5!)
        StormData(k + 1) = IIf(j >= 2, 0.5!, -0.5!)
        StormData(k + 2) = a0
        StormData(k + 3) = r0
        StormData(k + 4) = yStart
        StormData(k + 5) = sp
        StormData(k + 6) = sz
        StormData(k + 7) = ColorPart(c, 0)
        StormData(k + 8) = ColorPart(c, 1)
        StormData(k + 9) = ColorPart(c, 2)
        StormData(k + 10) = 0.45!
      Next
    Next
    StormBuffer = GLCreateBuffer(VarPtr(StormData(0)), ((UBound(StormData) + 1) * 4))
    GLBindBuffer 0
    If StormBuffer <> 0 Then Erase StormData
  Else
    StormCount = STORM_CPU
    ReDim StormA0(StormCount - 1): ReDim StormR0(StormCount - 1): ReDim StormY0(StormCount - 1)
    ReDim StormSpeed(StormCount - 1): ReDim StormSize(StormCount - 1)
    ReDim StormPos((StormCount * 12) - 1)
    ReDim StormUV((StormCount * 8) - 1)
    ReDim StormCol((StormCount * 16) - 1)
    For i = 0 To (StormCount - 1)
      StormA0(i) = CSng(Rnd * 2# * PI)
      StormR0(i) = CSng(2# + (Rnd * 14#))
      StormY0(i) = CSng(Rnd * 40#)
      StormSpeed(i) = CSng(0.3 + (Rnd * 0.9))
      StormSize(i) = CSng(0.15 + (Rnd * 0.35))
      c = StormColor(i)
      For j = 0 To 3
        StormUV((i * 8) + (j * 2)) = IIf((j = 1) Or (j = 2), 1!, 0!)
        StormUV((i * 8) + (j * 2) + 1) = IIf(j >= 2, 1!, 0!)
        StormCol((i * 16) + (j * 4)) = ColorPart(c, 0)
        StormCol((i * 16) + (j * 4) + 1) = ColorPart(c, 1)
        StormCol((i * 16) + (j * 4) + 2) = ColorPart(c, 2)
        StormCol((i * 16) + (j * 4) + 3) = 0.45!
      Next
    Next
  End If
End Sub

'The same motion as the vertex shader, for the particles VB moves; billboards from the camera vectors.
Private Sub StormCpuUpdate(ByVal tNow As Double)
  Dim i As Long, j As Long, k As Long, py As Double, funnel As Double, r As Double, a As Double
  Dim px As Double, pz As Double, cx As Double, cy As Double, s As Double
  For i = 0 To (StormCount - 1)
    py = (StormY0(i) + (tNow * StormSpeed(i) * 3#))
    py = ((py - (40# * Int(py / 40#))) - 20#)
    funnel = (0.35 + (((py + 20#) / 40#) * 1.3))
    r = (StormR0(i) * funnel * (0.85 + (0.15 * Sin((tNow * 1.3) + (StormA0(i) * 5#)))))
    a = (StormA0(i) + ((tNow * StormSpeed(i) * 2#) / (0.6 + (r * 0.08))))
    px = (Cos(a) * r)
    pz = (Sin(a) * r)
    s = StormSize(i)
    For j = 0 To 3
      cx = (IIf((j = 1) Or (j = 2), 0.5, -0.5) * s)
      cy = (IIf(j >= 2, 0.5, -0.5) * s)
      k = ((i * 12) + (j * 3))
      StormPos(k) = CSng(px + (RightX * cx) + (UpX * cy))
      StormPos(k + 1) = CSng(py + (RightY * cx) + (UpY * cy))
      StormPos(k + 2) = CSng(pz + (RightZ * cx) + (UpZ * cy))
    Next
  Next
End Sub

'--- Camera ---

'Position and direction (yaw around y, pitch up), radians; also the right and up vectors.
Private Sub SetCameraValues(ByVal X As Double, ByVal Y As Double, ByVal Z As Double, ByVal Yaw As Double, ByVal Pitch As Double)
  CamX = X: CamY = Y: CamZ = Z
  CamYaw = Yaw: CamPitch = Pitch
  RightX = Cos(Yaw): RightY = 0#: RightZ = -Sin(Yaw)
  UpX = (Sin(Pitch) * Sin(Yaw)): UpY = Cos(Pitch): UpZ = (Sin(Pitch) * Cos(Yaw))
End Sub

'A world point (IsPoint) or direction in the current camera's eye space, as ApplyCamera's view sets it:
'turned by -yaw around y, then by -pitch around x, after moving the camera to the origin.
Private Sub ToEye(ByVal X As Double, ByVal Y As Double, ByVal Z As Double, ByVal IsPoint As Boolean, ex As Single, ey As Single, ez As Single)
  Dim ax As Double, az As Double, by As Double, bz As Double
  If IsPoint = True Then
    X = (X - CamX): Y = (Y - CamY): Z = (Z - CamZ)
  End If
  ax = ((X * Cos(-CamYaw)) + (Z * Sin(-CamYaw)))
  az = ((-X * Sin(-CamYaw)) + (Z * Cos(-CamYaw)))
  by = ((Y * Cos(-CamPitch)) - (az * Sin(-CamPitch)))
  bz = ((Y * Sin(-CamPitch)) + (az * Cos(-CamPitch)))
  ex = CSng(ax): ey = CSng(by): ez = CSng(bz)
End Sub

'The camera looks from (X, Y, Z) at (Tx, Ty, Tz).
Private Sub LookAt(ByVal X As Double, ByVal Y As Double, ByVal Z As Double, ByVal Tx As Double, ByVal Ty As Double, ByVal Tz As Double)
  Dim dx As Double, dy As Double, dz As Double
  dx = (Tx - X): dy = (Ty - Y): dz = (Tz - Z)
  SetCameraValues X, Y, Z, Atan2(-dx, -dz), Atan2(dy, Sqr((dx * dx) + (dz * dz)))
End Sub

'Projection and view for the current camera (OpenGL calls: do the math before).
Private Sub ApplyCamera(ByVal Aspect As Double, ByVal Near As Double, ByVal Far As Double)
  Dim fYaw As Single, fPitch As Single, X As Single, Y As Single, Z As Single
  ClearFPU
  fYaw = CSng(CamYaw * DEG)
  fPitch = CSng(CamPitch * DEG)
  X = CSng(CamX): Y = CSng(CamY): Z = CSng(CamZ)
  Call glMatrixMode(GL_PROJECTION)
  Call glLoadIdentity
  Call glFrustum(-(Near * 0.6 * Aspect), (Near * 0.6 * Aspect), -(Near * 0.6), (Near * 0.6), Near, Far)
  Call glMatrixMode(GL_MODELVIEW)
  Call glLoadIdentity
  Call glRotatef(-fPitch, 1!, 0!, 0!)
  Call glRotatef(-fYaw, 0!, 1!, 0!)
  Call glTranslatef(-X, -Y, -Z)
  ClearFPU
End Sub

Private Function Atan2(ByVal Y As Double, ByVal X As Double) As Double
  If X > 0# Then
    Atan2 = Atn(Y / X)
  ElseIf X < 0# Then
    If Y >= 0# Then Atan2 = (Atn(Y / X) + PI) Else Atan2 = (Atn(Y / X) - PI)
  Else
    If Y >= 0# Then Atan2 = (PI / 2#) Else Atan2 = -(PI / 2#)
  End If
End Function

'--- Frames ---

'Draws the demo at tNow seconds into the viewport (viewX, viewY, viewW, viewH) of the window. ShownRate is the frame rate to
'show in the corner. Counts the frame for its scene.
Public Sub DemoFrame(ByVal tNow As Double, ByVal viewX As Long, ByVal viewY As Long, ByVal viewW As Long, ByVal viewH As Long, ByVal ShownRate As Double, Resolution As String)
  Dim curStage As Demo_Stage, sTime As Double, fade As Single, viewAspect As Double
  ClearFPU
  curStage = StageAt(tNow)
  sTime = StageTime(tNow, curStage)
  viewAspect = (viewW / viewH)
  If (curStage >= dsValley) And (curStage <= dsStorm) Then SceneFrames(curStage - dsValley) = (SceneFrames(curStage - dsValley) + 1)
  fade = StageFade(curStage, sTime)
  Call glViewport(viewX, viewY, viewW, viewH)
  Select Case curStage
    Case dsValley: DrawValley sTime, viewAspect
    Case dsHall: DrawHall sTime, viewAspect
    Case dsStorm: DrawStorm sTime, viewAspect
  End Select
  ClearFPU
  Select Case curStage
    Case dsTitle: DrawTitle viewW, viewH, Resolution
    Case dsEnd, dsDone: DrawEndCard viewW, viewH, Resolution
  End Select
  ClearFPU
  If fade > 0! Then DrawFade viewW, viewH, fade
  ClearFPU
  If (curStage >= dsValley) And (curStage <= dsStorm) Then DrawHud viewW, viewH, curStage, tNow, ShownRate
End Sub

'0 (clear) .. 1 (background color) at the start and end of a stage.
Private Function StageFade(ByVal Stage As Demo_Stage, ByVal sTime As Double) As Single
  Dim length As Double, f As Double
  Select Case Stage
    Case dsTitle: length = TITLE_SECONDS
    Case dsEnd, dsDone: length = END_SECONDS
    Case Else: length = SCENE_SECONDS
  End Select
  If sTime < FADE_SECONDS Then
    f = (1# - (sTime / FADE_SECONDS))
  ElseIf (Stage <> dsEnd) And (sTime > (length - FADE_SECONDS)) Then
    f = ((sTime - (length - FADE_SECONDS)) / FADE_SECONDS)
  End If
  If f < 0# Then f = 0#
  If f > 1# Then f = 1#
  StageFade = CSng(f)
End Function

Private Sub Begin2D(ByVal viewW As Long, ByVal viewH As Long)
  Call glDisable(GL_DEPTH_TEST)
  Call glDisable(GL_LIGHTING)
  Call glDisable(GL_FOG)
  Call glDisable(GL_CULL_FACE)
  Call glMatrixMode(GL_PROJECTION)
  Call glLoadIdentity
  Call glOrtho(0#, viewW, viewH, 0#, -1#, 1#)
  Call glMatrixMode(GL_MODELVIEW)
  Call glLoadIdentity
  ClearFPU
End Sub

Private Sub DrawQuad2D(ByVal X1 As Single, ByVal Y1 As Single, ByVal X2 As Single, ByVal Y2 As Single, ByVal Color As Long, ByVal Alpha As Single)
  Dim q(7) As Single
  q(0) = X1: q(1) = Y1: q(2) = X1: q(3) = Y2: q(4) = X2: q(5) = Y2: q(6) = X2: q(7) = Y1
  Call glEnable(GL_BLEND)
  Call glBlendFunc(GL_SRC_ALPHA, GL_ONE_MINUS_SRC_ALPHA)
  Call glColor4f(ColorPart(Color, 0), ColorPart(Color, 1), ColorPart(Color, 2), Alpha)
  Call glEnableClientState(GL_VERTEX_ARRAY)
  Call glVertexPointer(2, GL_FLOAT, 0, q(0))
  Call glDrawArrays(GL_QUADS, 0, 4)
  Call glDisableClientState(GL_VERTEX_ARRAY)
  Call glDisable(GL_BLEND)
  ClearFPU
End Sub

Private Sub DrawFade(ByVal viewW As Long, ByVal viewH As Long, ByVal Amount As Single)
  Begin2D viewW, viewH
  DrawQuad2D 0!, 0!, CSng(viewW), CSng(viewH), COLOR_BACKGROUND, Amount
End Sub

'Text centered on a line; Big for the title font.
Private Sub CenterText(ByVal viewW As Long, ByVal Y As Single, Text As String, ByVal Big As Boolean, ByVal Color As Long)
  Dim w As Long
  If Big = True Then w = GLBigTextWidth(Text) Else w = GLTextWidth(Text)
  GLColor Color
  If Big = True Then
    GLDrawBigText CSng((viewW - w) \ 2), Y, Text
  Else
    GLDrawText CSng((viewW - w) \ 2), Y, Text
  End If
End Sub

Private Sub DrawTitle(ByVal viewW As Long, ByVal viewH As Long, Resolution As String)
  Dim cy As Single
  ClearFPU
  cy = CSng(viewH \ 2)
  Call glClear(GL_COLOR_BUFFER_BIT Or GL_DEPTH_BUFFER_BIT)
  Begin2D viewW, viewH
  DrawQuad2D CSng((viewW \ 2) - 160), (cy + 14!), CSng((viewW \ 2) + 160), (cy + 17!), COLOR_GREEN, 1!
  CenterText viewW, cy, "GPU-Stress", True, COLOR_TEXT
  CenterText viewW, (cy + 44!), "Demo  -  three scenes, one score  -  " & Resolution, False, COLOR_TEXT
  CenterText viewW, (cy + 62!), "Esc stops", False, COLOR_OUTLINE_LIGHT
End Sub

Private Sub DrawEndCard(ByVal viewW As Long, ByVal viewH As Long, Resolution As String)
  Dim cy As Single, i As Long, s As String, score As Long
  ClearFPU
  score = DemoScore()
  cy = CSng((viewH \ 2) - 40)
  s = Format$(score, "#,##0")
  Call glClear(GL_COLOR_BUFFER_BIT Or GL_DEPTH_BUFFER_BIT)
  Begin2D viewW, viewH
  CenterText viewW, (cy - 40!), "Score  -  " & Resolution, False, COLOR_TEXT
  CenterText viewW, cy, s, True, COLOR_GREEN
  DrawQuad2D CSng((viewW \ 2) - 160), (cy + 14!), CSng((viewW \ 2) + 160), (cy + 17!), COLOR_GREEN, 1!
  For i = 0 To (DEMO_SCENES - 1)
    ClearFPU
    s = DemoSceneName(i) & Space$(16 - Len(DemoSceneName(i))) & Format$(DemoSceneFPS(i), "0.0") & " FPS"
    CenterText viewW, (cy + 50! + (i * 18!)), s, False, COLOR_TEXT
  Next
  CenterText viewW, (cy + 50! + (DEMO_SCENES * 18!) + 22!), "Esc closes", False, COLOR_OUTLINE_LIGHT
End Sub

Private Sub DrawHud(ByVal viewW As Long, ByVal viewH As Long, ByVal Stage As Demo_Stage, ByVal tNow As Double, ByVal ShownRate As Double)
  Dim s As String, n As Long, total As Long
  ClearFPU
  n = Int(tNow)
  total = Int(DemoTotalSeconds() - END_SECONDS)
  s = DemoSceneName(Stage - dsValley) & "   FPS " & Format$(ShownRate, "0.0") & "   " & (n \ 60) & ":" & Format$((n Mod 60), "00") & " / " & (total \ 60) & ":" & Format$((total Mod 60), "00")
  Begin2D viewW, viewH
  DrawQuad2D 0!, 0!, CSng(GLTextWidth(s) + 16), 24!, COLOR_BACKGROUND, 0.75!
  GLColor COLOR_TEXT
  GLDrawText 8!, 17!, s
End Sub

'--- Scene 1: valley flight ---

Private Sub DrawValley(ByVal sTime As Double, ByVal Aspect As Double)
  Dim pz As Double, px As Double, py As Double, dx As Double, p As Double
  ClearFPU
  Dim fogColor(3) As Single, lightDir(3) As Single, white(3) As Single
  p = (sTime / SCENE_SECONDS)
  pz = (-20# - (440# * p))
  px = ValleyX(pz)
  dx = (ValleyX(pz - 4#) - px)
  py = GroundHeight(px, pz)
  If GroundHeight(px, (pz - 12#)) > py Then py = GroundHeight(px, (pz - 12#))
  py = (py + 10#)
  SetCameraValues px, py, pz, Atan2(-dx, 4#), -0.16
  Dim sunX As Single, sunY As Single, sunZ As Single
  ToEye 0.5, 0.8, -0.3, False, sunX, sunY, sunZ
  fogColor(0) = ColorPart(COLOR_BACKGROUND, 0): fogColor(1) = ColorPart(COLOR_BACKGROUND, 1): fogColor(2) = ColorPart(COLOR_BACKGROUND, 2): fogColor(3) = 1!
  lightDir(0) = 0.5!: lightDir(1) = 0.8!: lightDir(2) = -0.3!: lightDir(3) = 0!
  white(0) = 1!: white(1) = 1!: white(2) = 0.95!: white(3) = 1!
  Call glClear(GL_COLOR_BUFFER_BIT Or GL_DEPTH_BUFFER_BIT)
  ApplyCamera Aspect, 0.5, 600#
  Call glLightfv(GL_LIGHT0, GL_POSITION, lightDir(0))
  Call glLightfv(GL_LIGHT0, GL_DIFFUSE, white(0))
  Call glEnable(GL_LIGHT0)
  Call glEnable(GL_LIGHTING)
  Call glEnable(GL_COLOR_MATERIAL)
  Call glEnable(GL_DEPTH_TEST)
  Call glEnable(GL_CULL_FACE)
  Call glFogi(GL_FOG_MODE, GL_LINEAR)
  Call glFogf(GL_FOG_START, 70!)
  Call glFogf(GL_FOG_END, 300!)
  Call glFogfv(GL_FOG_COLOR, fogColor(0))
  Call glEnable(GL_FOG)
  If ValleyProgram <> 0 Then
    GLUseProgram ValleyProgram
    GLUniformVec4 ValleyLocSun, sunX, sunY, sunZ, 0!
    GLUniformInt ValleyLocOctaves, LevelOctaves()
    GLUniformInt ValleyLocLoops, LevelLoops()
  End If
  DrawMesh Terrain, True, 8
  If ValleyProgram <> 0 Then GLUseProgram 0
  Call glDisable(GL_FOG)
  Call glDisable(GL_LIGHTING)
End Sub

'--- Scene 2: hall of lights ---

Private Function HallLightColor(ByVal i As Long) As Long
  Select Case i
    Case 0, 4: HallLightColor = COLOR_GREEN
    Case 1, 5: HallLightColor = COLOR_YELLOW
    Case 2: HallLightColor = COLOR_RED
    Case Else: HallLightColor = COLOR_TEXT
  End Select
End Function

Private Sub DrawHall(ByVal sTime As Double, ByVal Aspect As Double)
  Dim i As Long, a As Double, lx(HALL_LIGHTS - 1) As Single, ly(HALL_LIGHTS - 1) As Single, lz(HALL_LIGHTS - 1) As Single
  Dim phi As Double, rad As Double, ch As Double, spinDeg As Single, ambient(3) As Single, dustTm As Single
  ClearFPU
  'All math first.
  For i = 0 To (HALL_LIGHTS - 1)
    a = ((sTime * (0.35 + (i * 0.07))) + ((i / HALL_LIGHTS) * 2# * PI))
    lx(i) = CSng(Cos(a) * (9# + (4# * Sin((sTime * 0.4) + i))))
    lz(i) = CSng(Sin(a) * (9# + (4# * Sin((sTime * 0.4) + i))))
    ly(i) = CSng(3.5 + (2.5 * Sin((sTime * 0.9) + (i * 1.7))))
  Next
  phi = (0.6 + (sTime * 0.2))
  rad = (25# - (4# * Sin(sTime * 0.3)))
  ch = (7# + (3# * Sin(sTime * 0.5)))
  LookAt (rad * Sin(phi)), ch, (rad * Cos(phi)), 0#, 4#, 0#
  spinDeg = CSng(sTime * 35#)
  dustTm = CSng(sTime)
  ambient(0) = 0.06!: ambient(1) = 0.06!: ambient(2) = 0.06!: ambient(3) = 1!
  Call glClear(GL_COLOR_BUFFER_BIT Or GL_DEPTH_BUFFER_BIT)
  ApplyCamera Aspect, 0.5, 200#
  Call glLightModelfv(GL_LIGHT_MODEL_AMBIENT, ambient(0))
  Call glEnable(GL_LIGHTING)
  Call glEnable(GL_COLOR_MATERIAL)
  Call glEnable(GL_DEPTH_TEST)
  Call glEnable(GL_CULL_FACE)
  For i = 0 To (HALL_LIGHTS - 1)
    SetHallLight i, HallLightColor(i)
    Call glEnable(GL_LIGHT0 + i)
  Next
  'The mirror image under the floor first: everything scaled by -1 in y, lights included.
  Call glPushMatrix
  Call glScalef(1!, -1!, 1!)
  Call glFrontFace(GL_CW)
  PlaceHallLights lx, ly, lz
  DrawHallObjects spinDeg
  Call glFrontFace(GL_CCW)
  Call glPopMatrix
  PlaceHallLights lx, ly, lz
  'The floor, partly see-through, over its mirror image.
  Call glEnable(GL_BLEND)
  Call glBlendFunc(GL_SRC_ALPHA, GL_ONE_MINUS_SRC_ALPHA)
  Call glColor4f(ColorPart(COLOR_OUTLINE_LIGHT, 0), ColorPart(COLOR_OUTLINE_LIGHT, 1), ColorPart(COLOR_OUTLINE_LIGHT, 2), 0.72!)
  DrawMesh HallFloor, False
  Call glDisable(GL_BLEND)
  DrawHallObjects spinDeg
  For i = 0 To (HALL_LIGHTS - 1)
    Call glDisable(GL_LIGHT0 + i)
  Next
  Call glDisable(GL_LIGHTING)
  ClearFPU
  DrawLightOrbs lx, ly, lz
  If (StormProgram <> 0) And (LevelHallDust() > 0) Then
    'Seen through the columns: depth tested, but not written.
    Call glDepthMask(0)
    Call glPushMatrix
    Call glTranslatef(0!, 6.5!, 0!)
    Call glScalef(0.55!, 0.3!, 0.55!)
    DrawShaderParticles dustTm, LevelHallDust(), LevelStormCount(), 0.6!
    Call glPopMatrix
    Call glDepthMask(1)
  End If
  ambient(0) = 0.25!: ambient(1) = 0.25!: ambient(2) = 0.25!
  Call glLightModelfv(GL_LIGHT_MODEL_AMBIENT, ambient(0))
End Sub

Private Sub SetHallLight(ByVal i As Long, ByVal Color As Long)
  Dim c(3) As Single, zero(3) As Single
  c(0) = ColorPart(Color, 0): c(1) = ColorPart(Color, 1): c(2) = ColorPart(Color, 2): c(3) = 1!
  Call glLightfv(GL_LIGHT0 + i, GL_DIFFUSE, c(0))
  Call glLightfv(GL_LIGHT0 + i, GL_AMBIENT, zero(0))
  Call glLightf(GL_LIGHT0 + i, GL_CONSTANT_ATTENUATION, 0.2!)
  Call glLightf(GL_LIGHT0 + i, GL_LINEAR_ATTENUATION, 0.06!)
  Call glLightf(GL_LIGHT0 + i, GL_QUADRATIC_ATTENUATION, 0.01!)
End Sub

Private Sub PlaceHallLights(lx() As Single, ly() As Single, lz() As Single)
  Dim i As Long, p(3) As Single
  For i = 0 To (HALL_LIGHTS - 1)
    p(0) = lx(i): p(1) = ly(i): p(2) = lz(i): p(3) = 1!
    Call glLightfv(GL_LIGHT0 + i, GL_POSITION, p(0))
  Next
End Sub

Private Sub DrawHallObjects(ByVal spinDeg As Single)
  Dim k As Long
  DrawMesh HallWalls, True
  DrawMesh HallColumns, True
  Call glPushMatrix
  Call glTranslatef(0!, 6.5!, 0!)
  Call glRotatef(spinDeg, 0.3!, 1!, 0.2!)
  DrawMesh HallTorus, True
  Call glPopMatrix
  'The level's extra tori around the hall (positions made by DemoSetLevel).
  For k = 0 To (ToriCount - 1)
    Call glPushMatrix
    Call glTranslatef(ToriX(k), ToriY(k), ToriZ(k))
    Call glRotatef((spinDeg * ToriSpin(k)), 0.2!, 1!, 0.4!)
    Call glScalef(0.32!, 0.32!, 0.32!)
    DrawMesh HallTorus, True
    Call glPopMatrix
  Next
End Sub

'Glowing dots where the lights are, facing the camera, added to what is behind them.
Private Sub DrawLightOrbs(lx() As Single, ly() As Single, lz() As Single)
  Dim pos(HALL_LIGHTS * 12 - 1) As Single, uv(HALL_LIGHTS * 8 - 1) As Single, col(HALL_LIGHTS * 16 - 1) As Single
  Dim i As Long, j As Long, k As Long, cx As Double, cy As Double, c As Long
  For i = 0 To (HALL_LIGHTS - 1)
    c = HallLightColor(i)
    For j = 0 To 3
      cx = (IIf((j = 1) Or (j = 2), 1.4, -1.4))
      cy = (IIf(j >= 2, 1.4, -1.4))
      k = ((i * 12) + (j * 3))
      pos(k) = CSng(lx(i) + (RightX * cx) + (UpX * cy))
      pos(k + 1) = CSng(ly(i) + (RightY * cx) + (UpY * cy))
      pos(k + 2) = CSng(lz(i) + (RightZ * cx) + (UpZ * cy))
      uv((i * 8) + (j * 2)) = IIf((j = 1) Or (j = 2), 1!, 0!)
      uv((i * 8) + (j * 2) + 1) = IIf(j >= 2, 1!, 0!)
      col((i * 16) + (j * 4)) = ColorPart(c, 0)
      col((i * 16) + (j * 4) + 1) = ColorPart(c, 1)
      col((i * 16) + (j * 4) + 2) = ColorPart(c, 2)
      col((i * 16) + (j * 4) + 3) = 1!
    Next
  Next
  DrawBillboards HALL_LIGHTS, pos, uv, col
End Sub

Private Sub DrawBillboards(ByVal Count As Long, pos() As Single, uv() As Single, col() As Single)
  Call glDisable(GL_CULL_FACE)
  Call glDepthMask(0)
  Call glEnable(GL_BLEND)
  Call glBlendFunc(GL_SRC_ALPHA, GL_ONE)
  Call glEnable(GL_TEXTURE_2D)
  Call glBindTexture(GL_TEXTURE_2D, DotTexture)
  Call glEnableClientState(GL_VERTEX_ARRAY)
  Call glEnableClientState(GL_TEXTURE_COORD_ARRAY)
  Call glEnableClientState(GL_COLOR_ARRAY)
  Call glVertexPointer(3, GL_FLOAT, 0, pos(0))
  Call glTexCoordPointer(2, GL_FLOAT, 0, uv(0))
  Call glColorPointer(4, GL_FLOAT, 0, col(0))
  Call glDrawArrays(GL_QUADS, 0, (Count * 4))
  Call glDisableClientState(GL_COLOR_ARRAY)
  Call glDisableClientState(GL_TEXTURE_COORD_ARRAY)
  Call glDisableClientState(GL_VERTEX_ARRAY)
  Call glBindTexture(GL_TEXTURE_2D, 0)
  Call glDisable(GL_TEXTURE_2D)
  Call glDisable(GL_BLEND)
  Call glDepthMask(1)
  Call glEnable(GL_CULL_FACE)
End Sub

'--- Scene 3: particle storm ---

Private Sub DrawStorm(ByVal sTime As Double, ByVal Aspect As Double)
  Dim phi As Double, ch As Double, tm As Single
  ClearFPU
  phi = (sTime * 0.18)
  ch = (8# + (7# * Sin(sTime * 0.35)))
  LookAt (46# * Sin(phi)), ch, (46# * Cos(phi)), 0#, 0#, 0#
  tm = CSng(sTime)
  If StormProgram = 0 Then StormCpuUpdate sTime
  Call glClear(GL_COLOR_BUFFER_BIT Or GL_DEPTH_BUFFER_BIT)
  ApplyCamera Aspect, 0.5, 300#
  Call glDisable(GL_LIGHTING)
  Call glDisable(GL_DEPTH_TEST)
  If StormProgram <> 0 Then
    DrawShaderParticles tm, LevelStormPasses(), LevelStormCount(), LevelStormSize()
  Else
    DrawBillboards StormCount, StormPos, StormUV, StormCol
  End If
  Call glEnable(GL_DEPTH_TEST)
End Sub

'The shader particles (StormProgram): Passes times the first Count particles, each pass at another time so
'they land elsewhere, Size times their own size. Additive; the caller sets depth testing.
Private Sub DrawShaderParticles(ByVal tm As Single, ByVal Passes As Long, ByVal Count As Long, ByVal Size As Single)
  Dim pass As Long
  Call glDisable(GL_CULL_FACE)
  Call glEnable(GL_BLEND)
  Call glBlendFunc(GL_SRC_ALPHA, GL_ONE)
  Call glEnable(GL_TEXTURE_2D)
  Call glBindTexture(GL_TEXTURE_2D, DotTexture)
  GLUseProgram StormProgram
  GLUniformFloat StormLocSize, Size
  Call glEnableClientState(GL_VERTEX_ARRAY)
  Call glEnableClientState(GL_NORMAL_ARRAY)
  Call glEnableClientState(GL_COLOR_ARRAY)
  If StormBuffer <> 0 Then
    GLBindBuffer StormBuffer
    Call glVertexPointerAt(4, GL_FLOAT, STORM_BYTES, 0)
    Call glNormalPointerAt(GL_FLOAT, STORM_BYTES, 16)
    Call glColorPointerAt(4, GL_FLOAT, STORM_BYTES, 28)
  Else
    Call glVertexPointer(4, GL_FLOAT, STORM_BYTES, StormData(0))
    Call glNormalPointer(GL_FLOAT, STORM_BYTES, StormData(4))
    Call glColorPointer(4, GL_FLOAT, STORM_BYTES, StormData(7))
  End If
  For pass = 0 To (Passes - 1)
    GLUniformFloat StormLocTime, (tm + (pass * 7.31!))
    Call glDrawArrays(GL_QUADS, 0, (Count * 4))
  Next
  If StormBuffer <> 0 Then GLBindBuffer 0
  Call glDisableClientState(GL_COLOR_ARRAY)
  Call glDisableClientState(GL_NORMAL_ARRAY)
  Call glDisableClientState(GL_VERTEX_ARRAY)
  GLUseProgram 0
  Call glBindTexture(GL_TEXTURE_2D, 0)
  Call glDisable(GL_TEXTURE_2D)
  Call glDisable(GL_BLEND)
  Call glEnable(GL_CULL_FACE)
  ClearFPU
End Sub
