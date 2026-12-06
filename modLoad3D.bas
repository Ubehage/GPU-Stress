Attribute VB_Name = "modLoad3D"
Option Explicit

'The 3D load (T1.1). Three kinds of work, each set on its own:
' - Geometry: a torus of MESH_TRIANGLES triangles, kept in a buffer object (OpenGL 1.5) when the driver has
'   them, drawn as many lit instances as the triangle count needs (the last one partly).
' - Fill: full-screen layers drawn on top of each other with blending (every layer touches every pixel).
' - Shader: in each layer, a loop of sin/cos math per pixel (OpenGL 2.0); without shaders the layers are
'   plain colors.
'Everything is made in code; nothing is loaded from files.

Private Const MESH_U As Long = 256   'Segments around the ring.
Private Const MESH_V As Long = 128   'Segments around the tube.
Global Const MESH_TRIANGLES As Long = 65536  'MESH_U * MESH_V * 2
Private Const FLOATS_PER_VERTEX As Long = 6  'x, y, z, then the normal.
Private Const VERTEX_BYTES As Long = (FLOATS_PER_VERTEX * 4)
Private Const RING_RADIUS As Single = 1!
Private Const TUBE_RADIUS As Single = 0.35!
Private Const PI As Double = 3.14159265358979
Private Const LAYER_ALPHA As Single = 0.07!

Private Const LAYER_VERTEX_SHADER As String = _
  "void main() {" & vbLf & _
  "  gl_Position = ftransform();" & vbLf & _
  "}"
Private Const LAYER_FRAGMENT_SHADER As String = _
  "uniform int uLoops;" & vbLf & _
  "uniform float uTime;" & vbLf & _
  "uniform vec4 uTint;" & vbLf & _
  "void main() {" & vbLf & _
  "  vec2 p = gl_FragCoord.xy * 0.004;" & vbLf & _
  "  float a = 0.0;" & vbLf & _
  "  for (int i = 0; i < uLoops; i++) {" & vbLf & _
  "    p = vec2((p.x * 0.999) + sin(p.y + uTime), (p.y * 0.999) + cos(p.x - uTime));" & vbLf & _
  "    a += p.x * 0.001;" & vbLf & _
  "  }" & vbLf & _
  "  float v = 0.6 + (0.4 * sin(a + p.y + uTime));" & vbLf & _
  "  gl_FragColor = vec4(uTint.rgb * v, uTint.a);" & vbLf & _
  "}"

Dim MeshData() As Single
Dim MeshBuilt As Boolean
Dim MeshBuffer As Long      'Buffer object with MeshData, 0 = draw from MeshData itself.
Dim LayerProgram As Long    '0 = no shader loops.
Dim LocLoops As Long
Dim LocTime As Long
Dim LocTint As Long
Dim QuadData(7) As Single   'The full-screen layer: 4 corners x, y in 0..1.

'Palette colors the instances and layers cycle through.
Private Function PaletteColor(ByVal Index As Long) As Long
  Select Case (Index Mod 5)
    Case 0: PaletteColor = COLOR_GREEN
    Case 1: PaletteColor = COLOR_YELLOW
    Case 2: PaletteColor = COLOR_RED
    Case 3: PaletteColor = COLOR_TEXT
    Case Else: PaletteColor = COLOR_OUTLINE_LIGHT
  End Select
End Function

'Makes the mesh, its buffer and the layer shader. Needs a current context. Returns True when the shader
'loops can run.
Public Function Load3DInit() As Boolean
  ClearFPU
  If MeshBuilt = False Then BuildMesh
  QuadData(0) = 0!: QuadData(1) = 0!
  QuadData(2) = 1!: QuadData(3) = 0!
  QuadData(4) = 1!: QuadData(5) = 1!
  QuadData(6) = 0!: QuadData(7) = 1!
  MeshBuffer = GLCreateBuffer(VarPtr(MeshData(0)), ((UBound(MeshData) + 1) * 4))
  GLBindBuffer 0
  If GLHasShaders() = True Then
    LayerProgram = GLCompileProgram(LAYER_VERTEX_SHADER, LAYER_FRAGMENT_SHADER)
    If LayerProgram <> 0 Then
      LocLoops = GLUniformLocation(LayerProgram, "uLoops")
      LocTime = GLUniformLocation(LayerProgram, "uTime")
      LocTint = GLUniformLocation(LayerProgram, "uTint")
    End If
  End If
  Load3DInit = (LayerProgram <> 0)
End Function

'Frees what Load3DInit made in the context (the mesh array stays for the next run).
Public Sub Load3DFree()
  GLUseProgram 0
  GLDeleteProgram LayerProgram
  LayerProgram = 0
  GLBindBuffer 0
  GLDeleteBuffer MeshBuffer
  MeshBuffer = 0
End Sub

Public Function Load3DUsesBuffer() As Boolean
  Load3DUsesBuffer = (MeshBuffer <> 0)
End Function

'The torus as separate triangles (no index buffer), each vertex with its normal.
Private Sub BuildMesh()
  Dim px() As Single, nx() As Single, u As Long, v As Long, k As Long, i As Long
  Dim a As Double, b As Double, c As Long
  ReDim px(((MESH_U + 1) * (MESH_V + 1) * 3) - 1)
  ReDim nx(UBound(px))
  For u = 0 To MESH_U
    a = ((u / MESH_U) * 2# * PI)
    For v = 0 To MESH_V
      b = ((v / MESH_V) * 2# * PI)
      k = (((u * (MESH_V + 1)) + v) * 3)
      nx(k) = CSng(Cos(a) * Cos(b))
      nx(k + 1) = CSng(Sin(a) * Cos(b))
      nx(k + 2) = CSng(Sin(b))
      px(k) = CSng(Cos(a) * (RING_RADIUS + (TUBE_RADIUS * Cos(b))))
      px(k + 1) = CSng(Sin(a) * (RING_RADIUS + (TUBE_RADIUS * Cos(b))))
      px(k + 2) = CSng(TUBE_RADIUS * Sin(b))
    Next
  Next
  ReDim MeshData((MESH_TRIANGLES * 3 * FLOATS_PER_VERTEX) - 1)
  c = 0
  For u = 0 To (MESH_U - 1)
    For v = 0 To (MESH_V - 1)
      'Two triangles per grid cell, counterclockwise seen from outside.
      AddMeshVertex px, nx, u, v, c
      AddMeshVertex px, nx, (u + 1), v, c
      AddMeshVertex px, nx, (u + 1), (v + 1), c
      AddMeshVertex px, nx, u, v, c
      AddMeshVertex px, nx, (u + 1), (v + 1), c
      AddMeshVertex px, nx, u, (v + 1), c
    Next
  Next
  MeshBuilt = True
End Sub

Private Sub AddMeshVertex(px() As Single, nx() As Single, ByVal u As Long, ByVal v As Long, c As Long)
  Dim k As Long, i As Long
  k = (((u * (MESH_V + 1)) + v) * 3)
  For i = 0 To 2
    MeshData(c + i) = px(k + i)
    MeshData(c + 3 + i) = nx(k + i)
  Next
  c = (c + FLOATS_PER_VERTEX)
End Sub

'Layers full-screen layers, blended; with Loops > 0 and a shader, each pixel of each layer runs the loop.
'Draws no depth (the geometry comes after).
Public Sub Load3DDrawLayers(ByVal Layers As Long, ByVal Loops As Long, ByVal Seconds As Single)
  Dim i As Long, c As Long, useShader As Boolean
  If Layers < 1 Then Exit Sub
  ClearFPU
  Call glDisable(GL_DEPTH_TEST)
  Call glDisable(GL_LIGHTING)
  Call glDisable(GL_CULL_FACE)
  Call glEnable(GL_BLEND)
  Call glBlendFunc(GL_SRC_ALPHA, GL_ONE_MINUS_SRC_ALPHA)
  Call glMatrixMode(GL_PROJECTION)
  Call glLoadIdentity
  Call glOrtho(0#, 1#, 0#, 1#, -1#, 1#)
  Call glMatrixMode(GL_MODELVIEW)
  Call glLoadIdentity
  useShader = ((Loops > 0) And (LayerProgram <> 0))
  If useShader = True Then
    GLUseProgram LayerProgram
    GLUniformInt LocLoops, Loops
    GLUniformFloat LocTime, Seconds
  End If
  Call glEnableClientState(GL_VERTEX_ARRAY)
  Call glVertexPointer(2, GL_FLOAT, 0, QuadData(0))
  For i = 0 To (Layers - 1)
    c = PaletteColor(i)
    If useShader = True Then
      GLUniformVec4 LocTint, ColorPart(c, 0), ColorPart(c, 1), ColorPart(c, 2), LAYER_ALPHA
    Else
      Call glColor4f(ColorPart(c, 0), ColorPart(c, 1), ColorPart(c, 2), LAYER_ALPHA)
    End If
    Call glDrawArrays(GL_QUADS, 0, 4)
  Next
  Call glDisableClientState(GL_VERTEX_ARRAY)
  If useShader = True Then GLUseProgram 0
  Call glDisable(GL_BLEND)
  Call glEnable(GL_CULL_FACE)
  Call glEnable(GL_DEPTH_TEST)
End Sub

'Triangles triangles of lit tori, spread over a sphere that turns with Seconds. Aspect = width / height.
Public Sub Load3DDrawGeometry(ByVal Triangles As Long, ByVal Aspect As Double, ByVal Seconds As Single)
  Dim n As Long, i As Long, remaining As Long, cnt As Long, c As Long
  Dim yy As Double, r As Double, phi As Double, s As Single
  If Triangles < 1 Then Exit Sub
  ClearFPU
  n = (((Triangles - 1) \ MESH_TRIANGLES) + 1)
  Call glMatrixMode(GL_PROJECTION)
  Call glLoadIdentity
  Call glFrustum(-(0.1 * Aspect), (0.1 * Aspect), -0.1, 0.1, 0.2, 100#)
  Call glMatrixMode(GL_MODELVIEW)
  Call glLoadIdentity
  Call glTranslatef(0!, 0!, -4.5!)
  Call glRotatef((Seconds * 20!), 0!, 1!, 0!)
  Call glRotatef((Seconds * 7!), 1!, 0!, 0!)
  Call glEnable(GL_LIGHTING)
  Call glEnableClientState(GL_VERTEX_ARRAY)
  Call glEnableClientState(GL_NORMAL_ARRAY)
  If MeshBuffer <> 0 Then
    GLBindBuffer MeshBuffer
    Call glVertexPointerAt(3, GL_FLOAT, VERTEX_BYTES, 0)
    Call glNormalPointerAt(GL_FLOAT, VERTEX_BYTES, 12)
  Else
    Call glVertexPointer(3, GL_FLOAT, VERTEX_BYTES, MeshData(0))
    Call glNormalPointer(GL_FLOAT, VERTEX_BYTES, MeshData(3))
  End If
  'Instances on a sphere (golden spiral), smaller the more there are.
  s = CSng(1.1 / (n ^ (1# / 3#)))
  If s > 0.9! Then s = 0.9!
  remaining = Triangles
  For i = 0 To (n - 1)
    ClearFPU  'The previous instance's OpenGL calls (see ClearFPU).
    Call glPushMatrix
    If n > 1 Then
      yy = (1# - ((2# * (i + 0.5)) / n))
      r = Sqr(1# - (yy * yy))
      phi = (i * 2.39996323)
      Call glTranslatef(CSng(Cos(phi) * r * 1.6), CSng(yy * 1.6), CSng(Sin(phi) * r * 1.6))
    End If
    Call glRotatef(((Seconds * 40!) + (i * 37!)), 1!, 0.5!, 0.2!)
    Call glScalef(s, s, s)
    c = PaletteColor(i)
    Call glColor3f(ColorPart(c, 0), ColorPart(c, 1), ColorPart(c, 2))
    cnt = remaining
    If cnt > MESH_TRIANGLES Then cnt = MESH_TRIANGLES
    Call glDrawArrays(GL_TRIANGLES, 0, (cnt * 3))
    remaining = (remaining - cnt)
    Call glPopMatrix
  Next
  If MeshBuffer <> 0 Then GLBindBuffer 0
  Call glDisableClientState(GL_NORMAL_ARRAY)
  Call glDisableClientState(GL_VERTEX_ARRAY)
  Call glDisable(GL_LIGHTING)
End Sub

'Red (0), green (1) or blue (2) of a VB color, 0..1.
Public Function ColorPart(ByVal Color As Long, ByVal Part As Long) As Single
  Select Case Part
    Case 0: ColorPart = ((Color And &HFF&) / 255!)
    Case 1: ColorPart = (((Color \ &H100&) And &HFF&) / 255!)
    Case Else: ColorPart = (((Color \ &H10000) And &HFF&) / 255!)
  End Select
End Function
