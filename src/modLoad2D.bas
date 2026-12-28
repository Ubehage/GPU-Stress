Attribute VB_Name = "modLoad2D"
Option Explicit

'The 2D load (T1.2): many moving, turning, see-through sprites, made in code (no image files). Four
'shapes (soft dot, ring, star, diamond) in the palette colors. Every sprite moves in a straight line and
'comes back on the other side of the window.
'
'Three ways to draw the same picture:
' - OpenGL with shaders: the sprites' data lies in video memory once; the graphics card computes every
'   position from the time each frame (the vertex shader). The CPU only sends the time.
' - OpenGL without shaders: VB computes the positions every frame and sends them (CPU-heavy).
' - GDI: the CPU draws every sprite with AlphaBlend (msimg32) from pictures turned in advance, to compare
'   drawing by the CPU with drawing by the graphics card. No OpenGL at all.

Global Const SPRITE_MAX As Long = 200000
Private Const SHAPES As Long = 4
Private Const COLORS As Long = 5
Private Const GDI_ANGLES As Long = 16       'Pre-turned pictures per shape for GDI.
Private Const TEX_CELL As Long = 64         'Pixels per shape in the texture.
Private Const SPRITE_ALPHA As Single = 0.85!
Private Const MARGIN_FACTOR As Single = 1.1! 'A sprite leaves the window completely before it comes back.
Private Const FRAME_SPAN As Single = 1.42!  'A GDI picture covers the shape's square turned (sqr 2).
Private Const PI As Double = 3.14159265358979
Private Const FLOATS_PER_VERTEX As Long = 15
Private Const VERTEX_BYTES As Long = (FLOATS_PER_VERTEX * 4)

Private Const SPRITE_VERTEX_SHADER As String = _
  "uniform vec4 uParams;" & vbLf & _
  "varying vec2 vUV;" & vbLf & _
  "varying vec4 vColor;" & vbLf & _
  "void main() {" & vbLf & _
  "  float s = uParams.z * gl_MultiTexCoord0.z;" & vbLf & _
  "  float m = uParams.z * 1.1;" & vbLf & _
  "  vec2 range = uParams.xy + vec2(2.0 * m);" & vbLf & _
  "  vec2 p = mod((gl_Vertex.zw * range) + (gl_Normal.xy * uParams.w), range) - vec2(m);" & vbLf & _
  "  float a = gl_MultiTexCoord0.w + (gl_Normal.z * uParams.w);" & vbLf & _
  "  vec2 c = gl_Vertex.xy * s;" & vbLf & _
  "  vec2 r = vec2((c.x * cos(a)) - (c.y * sin(a)), (c.x * sin(a)) + (c.y * cos(a)));" & vbLf & _
  "  gl_Position = gl_ModelViewProjectionMatrix * vec4(p + r, 0.0, 1.0);" & vbLf & _
  "  vUV = gl_MultiTexCoord0.xy;" & vbLf & _
  "  vColor = gl_Color;" & vbLf & _
  "}"
Private Const SPRITE_FRAGMENT_SHADER As String = _
  "uniform sampler2D uTex;" & vbLf & _
  "varying vec2 vUV;" & vbLf & _
  "varying vec4 vColor;" & vbLf & _
  "void main() {" & vbLf & _
  "  gl_FragColor = texture2D(uTex, vUV) * vColor;" & vbLf & _
  "}"

Private Type BITMAPINFOHEADER
  biSize As Long
  biWidth As Long
  biHeight As Long
  biPlanes As Integer
  biBitCount As Integer
  biCompression As Long
  biSizeImage As Long
  biXPelsPerMeter As Long
  biYPelsPerMeter As Long
  biClrUsed As Long
  biClrImportant As Long
End Type

Private Type GDI_RECT
  Left As Long
  Top As Long
  Right As Long
  Bottom As Long
End Type

Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function DeleteDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function CreateDIBSection Lib "gdi32" (ByVal hDC As Long, pbmi As BITMAPINFOHEADER, ByVal iUsage As Long, ppvBits As Long, ByVal hSection As Long, ByVal dwOffset As Long) As Long
Private Declare Function SelectObject Lib "gdi32" (ByVal hDC As Long, ByVal hObject As Long) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
Private Declare Function BitBlt Lib "gdi32" (ByVal hDestDC As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hSrcDC As Long, ByVal xSrc As Long, ByVal ySrc As Long, ByVal dwRop As Long) As Long
Private Declare Function AlphaBlend Lib "msimg32" (ByVal hDestDC As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hSrcDC As Long, ByVal xSrc As Long, ByVal ySrc As Long, ByVal nSrcWidth As Long, ByVal nSrcHeight As Long, ByVal lBlendFunction As Long) As Long
Private Declare Function CreateSolidBrush Lib "gdi32" (ByVal crColor As Long) As Long
Private Declare Function FillRect Lib "user32" (ByVal hDC As Long, lpRect As GDI_RECT, ByVal hBrush As Long) As Long
Private Declare Function GdiFlush Lib "gdi32" () As Long
Private Declare Function SetBkMode Lib "gdi32" (ByVal hDC As Long, ByVal nBkMode As Long) As Long
Private Declare Function SetTextColor Lib "gdi32" (ByVal hDC As Long, ByVal crColor As Long) As Long
Private Declare Function TextOut Lib "gdi32" Alias "TextOutA" (ByVal hDC As Long, ByVal X As Long, ByVal Y As Long, ByVal lpString As String, ByVal nCount As Long) As Long
Private Declare Function CreateFont Lib "gdi32" Alias "CreateFontA" (ByVal nHeight As Long, ByVal nWidth As Long, ByVal nEscapement As Long, ByVal nOrientation As Long, ByVal fnWeight As Long, ByVal fdwItalic As Long, ByVal fdwUnderline As Long, ByVal fdwStrikeOut As Long, ByVal fdwCharSet As Long, ByVal fdwOutputPrecision As Long, ByVal fdwClipPrecision As Long, ByVal fdwQuality As Long, ByVal fdwPitchAndFamily As Long, ByVal lpszFace As String) As Long
Private Declare Function GetDeviceCaps Lib "gdi32" (ByVal hDC As Long, ByVal nIndex As Long) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As Long, Source As Any, ByVal Length As Long)

Private Const SRCCOPY As Long = &HCC0020
Private Const BLEND_PERPIXEL As Long = &H1FF0000  'BLENDFUNCTION: AC_SRC_OVER, 255 constant alpha, AC_SRC_ALPHA.
Private Const TRANSPARENT_BK As Long = 1
Private Const LOGPIXELSY As Long = 90

'Sprite data (made once per run, the same every run).
Dim SpriteCount As Long
Dim SpStartX() As Single   '0..1 of the range a sprite travels across.
Dim SpStartY() As Single
Dim SpVelX() As Single     'Pixels per second.
Dim SpVelY() As Single
Dim SpRot() As Single      'Radians per second.
Dim SpPhase() As Single    'Radians.
Dim SpSizeF() As Single    '0.5 .. 1.5 of the set size.
Dim SpShape() As Long
Dim SpColor() As Long

'OpenGL.
Dim TexId As Long
Dim SpriteBuffer As Long       'Buffer object with the shader data, 0 = from VertexData.
Dim VertexData() As Single     'Shader data (kept only without buffer objects).
Dim SpriteProgram As Long
Dim LocParams As Long
Dim CpuPos() As Single         'Without shaders: corners computed every frame.
Dim CpuUV() As Single
Dim CpuCol() As Single

'GDI.
Dim AtlasDC As Long
Dim AtlasBmp As Long
Dim AtlasOld As Long
Dim FrameSize As Long          'Pixels per pre-turned picture.
Dim BackDC As Long
Dim BackBmp As Long
Dim BackOld As Long
Dim BackW As Long
Dim BackH As Long
Dim BackBrush As Long
Dim TextFont As Long
Dim TextFontOld As Long

'--- Sprite data ---

Private Function PaletteColor(ByVal Index As Long) As Long
  Select Case (Index Mod COLORS)
    Case 0: PaletteColor = COLOR_GREEN
    Case 1: PaletteColor = COLOR_YELLOW
    Case 2: PaletteColor = COLOR_RED
    Case 3: PaletteColor = COLOR_TEXT
    Case Else: PaletteColor = COLOR_OUTLINE_LIGHT
  End Select
End Function

'Count sprites with random but repeatable motion (the same seed every run, so runs compare).
Private Sub MakeSprites(ByVal Count As Long)
  Dim i As Long, speed As Double, direction As Double
  SpriteCount = Count
  ReDim SpStartX(Count - 1): ReDim SpStartY(Count - 1)
  ReDim SpVelX(Count - 1): ReDim SpVelY(Count - 1)
  ReDim SpRot(Count - 1): ReDim SpPhase(Count - 1): ReDim SpSizeF(Count - 1)
  ReDim SpShape(Count - 1): ReDim SpColor(Count - 1)
  Call Rnd(-1)
  Randomize 7
  For i = 0 To (Count - 1)
    SpStartX(i) = Rnd
    SpStartY(i) = Rnd
    speed = (40# + (Rnd * 220#))
    direction = (Rnd * 2# * PI)
    SpVelX(i) = CSng(Cos(direction) * speed)
    SpVelY(i) = CSng(Sin(direction) * speed)
    SpRot(i) = CSng(((Rnd * 2#) - 1#) * 2.5)
    SpPhase(i) = CSng(Rnd * 2# * PI)
    SpSizeF(i) = CSng(0.5 + Rnd)
    SpShape(i) = Int(Rnd * SHAPES)
    SpColor(i) = Int(Rnd * COLORS)
  Next
End Sub

'Coverage 0..1 of a shape at (fU, fV), both -1..1 across the shape's square.
Private Function ShapeAlpha(ByVal Shape As Long, ByVal fU As Double, ByVal fV As Double) As Double
  Dim d As Double, a As Double, theta As Double, rs As Double
  d = Sqr((fU * fU) + (fV * fV))
  Select Case Shape
    Case 0  'Soft dot.
      If d < 1# Then a = ((1# - d) * (1# - d))
    Case 1  'Ring.
      a = (1# - (Abs(d - 0.68) / 0.2))
    Case 2  'Five-pointed star.
      theta = Atan2(fV, fU)
      rs = (0.38 + (0.55 * (((1# + Cos(5# * theta)) / 2#) ^ 3)))
      a = ((rs - d) * 12#)
    Case Else  'Diamond.
      a = ((0.85 - (Abs(fU) + Abs(fV))) * 12#)
  End Select
  If a < 0# Then a = 0#
  If a > 1# Then a = 1#
  ShapeAlpha = a
End Function

Private Function Atan2(ByVal Y As Double, ByVal X As Double) As Double
  If X > 0# Then
    Atan2 = Atn(Y / X)
  ElseIf X < 0# Then
    If Y >= 0# Then Atan2 = (Atn(Y / X) + PI) Else Atan2 = (Atn(Y / X) - PI)
  Else
    If Y >= 0# Then Atan2 = (PI / 2#) Else Atan2 = -(PI / 2#)
  End If
End Function

'Where sprite i is at Seconds in a w x h window with sprite size Size: center and angle.
Private Sub SpritePlace(ByVal i As Long, ByVal w As Long, ByVal h As Long, ByVal Size As Single, ByVal Seconds As Single, cx As Single, cy As Single, angle As Single)
  Dim m As Double, rx As Double, ry As Double, v As Double
  m = (Size * MARGIN_FACTOR)
  rx = (w + (2# * m))
  ry = (h + (2# * m))
  v = ((SpStartX(i) * rx) + (SpVelX(i) * Seconds))
  v = (v - (rx * Int(v / rx)))
  cx = CSng(v - m)
  v = ((SpStartY(i) * ry) + (SpVelY(i) * Seconds))
  v = (v - (ry * Int(v / ry)))
  cy = CSng(v - m)
  angle = (SpPhase(i) + (SpRot(i) * Seconds))
End Sub

'--- OpenGL ---

'Makes the sprites, the texture, and either the shader data (in a buffer when possible) or the arrays the
'CPU fills every frame. Needs a current context. Returns True when the graphics card computes the motion.
Public Function Load2DInitGL(ByVal Count As Long) As Boolean
  ClearFPU
  MakeSprites Count
  MakeTexture
  ClearFPU
  If GLHasShaders() = True Then
    SpriteProgram = GLCompileProgram(SPRITE_VERTEX_SHADER, SPRITE_FRAGMENT_SHADER)
    If SpriteProgram <> 0 Then LocParams = GLUniformLocation(SpriteProgram, "uParams")
  End If
  ClearFPU
  If SpriteProgram <> 0 Then
    BuildVertexData
    SpriteBuffer = GLCreateBuffer(VarPtr(VertexData(0)), ((UBound(VertexData) + 1) * 4))
    GLBindBuffer 0
    If SpriteBuffer <> 0 Then Erase VertexData
  Else
    BuildCpuArrays
  End If
  Load2DInitGL = (SpriteProgram <> 0)
End Function

Public Sub Load2DFreeGL()
  GLUseProgram 0
  GLDeleteProgram SpriteProgram
  SpriteProgram = 0
  GLBindBuffer 0
  GLDeleteBuffer SpriteBuffer
  SpriteBuffer = 0
  If TexId <> 0 Then Call glDeleteTextures(1, TexId)
  TexId = 0
  Erase VertexData
  Erase CpuPos
  Erase CpuUV
  Erase CpuCol
End Sub

Public Function Load2DUsesBuffer() As Boolean
  Load2DUsesBuffer = (SpriteBuffer <> 0)
End Function

'The four shapes side by side, white with the shape in the alpha channel; the vertex color tints them.
Private Sub MakeTexture()
  Dim b() As Byte, s As Long, pxi As Long, pyi As Long, k As Long, a As Double
  ReDim b((TEX_CELL * SHAPES * TEX_CELL * 4) - 1)
  For s = 0 To (SHAPES - 1)
    For pyi = 0 To (TEX_CELL - 1)
      For pxi = 0 To (TEX_CELL - 1)
        a = ShapeAlpha(s, ((((pxi + 0.5) / TEX_CELL) * 2#) - 1#), ((((pyi + 0.5) / TEX_CELL) * 2#) - 1#))
        k = (((pyi * TEX_CELL * SHAPES) + (s * TEX_CELL) + pxi) * 4)
        b(k) = 255: b(k + 1) = 255: b(k + 2) = 255
        b(k + 3) = CByte(a * 255#)
      Next
    Next
  Next
  Call glGenTextures(1, TexId)
  Call glBindTexture(GL_TEXTURE_2D, TexId)
  Call glTexParameteri(GL_TEXTURE_2D, GL_TEXTURE_MIN_FILTER, GL_LINEAR)
  Call glTexParameteri(GL_TEXTURE_2D, GL_TEXTURE_MAG_FILTER, GL_LINEAR)
  Call glTexImage2D(GL_TEXTURE_2D, 0, GL_RGBA, (TEX_CELL * SHAPES), TEX_CELL, 0, GL_RGBA, GL_UNSIGNED_BYTE, b(0))
  Call glBindTexture(GL_TEXTURE_2D, 0)
End Sub

'Per vertex (15 floats): corner x, y, start x, y | velocity x, y, turn speed | u, v, size factor, phase |
'r, g, b, a. The vertex shader reads them as gl_Vertex, gl_Normal, gl_MultiTexCoord0 and gl_Color.
Private Sub BuildVertexData()
  Dim i As Long, j As Long, k As Long, c As Long, u0 As Single
  ReDim VertexData((SpriteCount * 4 * FLOATS_PER_VERTEX) - 1)
  For i = 0 To (SpriteCount - 1)
    c = PaletteColor(SpColor(i))
    u0 = (SpShape(i) / SHAPES)
    For j = 0 To 3
      k = (((i * 4) + j) * FLOATS_PER_VERTEX)
      VertexData(k) = CornerX(j)
      VertexData(k + 1) = CornerY(j)
      VertexData(k + 2) = SpStartX(i)
      VertexData(k + 3) = SpStartY(i)
      VertexData(k + 4) = SpVelX(i)
      VertexData(k + 5) = SpVelY(i)
      VertexData(k + 6) = SpRot(i)
      VertexData(k + 7) = (u0 + ((CornerX(j) + 0.5!) / SHAPES))
      VertexData(k + 8) = (CornerY(j) + 0.5!)
      VertexData(k + 9) = SpSizeF(i)
      VertexData(k + 10) = SpPhase(i)
      VertexData(k + 11) = ColorPart(c, 0)
      VertexData(k + 12) = ColorPart(c, 1)
      VertexData(k + 13) = ColorPart(c, 2)
      VertexData(k + 14) = SPRITE_ALPHA
    Next
  Next
End Sub

'Texture coordinates and colors once; positions every frame (UpdateCpuPositions).
Private Sub BuildCpuArrays()
  Dim i As Long, j As Long, c As Long, u0 As Single
  ReDim CpuPos((SpriteCount * 8) - 1)
  ReDim CpuUV((SpriteCount * 8) - 1)
  ReDim CpuCol((SpriteCount * 16) - 1)
  For i = 0 To (SpriteCount - 1)
    c = PaletteColor(SpColor(i))
    u0 = (SpShape(i) / SHAPES)
    For j = 0 To 3
      CpuUV((i * 8) + (j * 2)) = (u0 + ((CornerX(j) + 0.5!) / SHAPES))
      CpuUV((i * 8) + (j * 2) + 1) = (CornerY(j) + 0.5!)
      CpuCol((i * 16) + (j * 4)) = ColorPart(c, 0)
      CpuCol((i * 16) + (j * 4) + 1) = ColorPart(c, 1)
      CpuCol((i * 16) + (j * 4) + 2) = ColorPart(c, 2)
      CpuCol((i * 16) + (j * 4) + 3) = SPRITE_ALPHA
    Next
  Next
End Sub

Private Function CornerX(ByVal j As Long) As Single
  If (j = 1) Or (j = 2) Then CornerX = 0.5! Else CornerX = -0.5!
End Function

Private Function CornerY(ByVal j As Long) As Single
  If j >= 2 Then CornerY = 0.5! Else CornerY = -0.5!
End Function

Private Sub UpdateCpuPositions(ByVal Count As Long, ByVal w As Long, ByVal h As Long, ByVal Size As Single, ByVal Seconds As Single)
  Dim i As Long, j As Long, k As Long, cx As Single, cy As Single, angle As Single, s As Single
  Dim ca As Single, sa As Single, ox As Single, oy As Single
  For i = 0 To (Count - 1)
    SpritePlace i, w, h, Size, Seconds, cx, cy, angle
    s = (Size * SpSizeF(i))
    ca = Cos(angle)
    sa = Sin(angle)
    For j = 0 To 3
      ox = (CornerX(j) * s)
      oy = (CornerY(j) * s)
      k = ((i * 8) + (j * 2))
      CpuPos(k) = (cx + ((ox * ca) - (oy * sa)))
      CpuPos(k + 1) = (cy + ((ox * sa) + (oy * ca)))
    Next
  Next
End Sub

'Draws the first Count sprites of size Size in a w x h window at Seconds.
Public Sub Load2DDrawGL(ByVal Count As Long, ByVal w As Long, ByVal h As Long, ByVal Size As Single, ByVal Seconds As Single)
  Dim fw As Single, fh As Single
  If Count > SpriteCount Then Count = SpriteCount
  If Count < 1 Then Exit Sub
  ClearFPU
  fw = CSng(w)
  fh = CSng(h)
  If SpriteProgram = 0 Then UpdateCpuPositions Count, w, h, Size, Seconds  'VB math before the OpenGL calls.
  Call glDisable(GL_DEPTH_TEST)
  Call glDisable(GL_LIGHTING)
  Call glDisable(GL_CULL_FACE)
  Call glEnable(GL_BLEND)
  Call glBlendFunc(GL_SRC_ALPHA, GL_ONE_MINUS_SRC_ALPHA)
  Call glEnable(GL_TEXTURE_2D)
  Call glBindTexture(GL_TEXTURE_2D, TexId)
  Call glMatrixMode(GL_PROJECTION)
  Call glLoadIdentity
  Call glOrtho(0#, w, h, 0#, -1#, 1#)
  Call glMatrixMode(GL_MODELVIEW)
  Call glLoadIdentity
  Call glEnableClientState(GL_VERTEX_ARRAY)
  Call glEnableClientState(GL_TEXTURE_COORD_ARRAY)
  Call glEnableClientState(GL_COLOR_ARRAY)
  If SpriteProgram <> 0 Then
    Call glEnableClientState(GL_NORMAL_ARRAY)
    GLUseProgram SpriteProgram
    GLUniformVec4 LocParams, fw, fh, Size, Seconds
    If SpriteBuffer <> 0 Then
      GLBindBuffer SpriteBuffer
      Call glVertexPointerAt(4, GL_FLOAT, VERTEX_BYTES, 0)
      Call glNormalPointerAt(GL_FLOAT, VERTEX_BYTES, 16)
      Call glTexCoordPointerAt(4, GL_FLOAT, VERTEX_BYTES, 28)
      Call glColorPointerAt(4, GL_FLOAT, VERTEX_BYTES, 44)
    Else
      Call glVertexPointer(4, GL_FLOAT, VERTEX_BYTES, VertexData(0))
      Call glNormalPointer(GL_FLOAT, VERTEX_BYTES, VertexData(4))
      Call glTexCoordPointer(4, GL_FLOAT, VERTEX_BYTES, VertexData(7))
      Call glColorPointer(4, GL_FLOAT, VERTEX_BYTES, VertexData(11))
    End If
    Call glDrawArrays(GL_QUADS, 0, (Count * 4))
    If SpriteBuffer <> 0 Then GLBindBuffer 0
    GLUseProgram 0
    Call glDisableClientState(GL_NORMAL_ARRAY)
  Else
    Call glVertexPointer(2, GL_FLOAT, 0, CpuPos(0))
    Call glTexCoordPointer(2, GL_FLOAT, 0, CpuUV(0))
    Call glColorPointer(4, GL_FLOAT, 0, CpuCol(0))
    Call glDrawArrays(GL_QUADS, 0, (Count * 4))
  End If
  Call glDisableClientState(GL_COLOR_ARRAY)
  Call glDisableClientState(GL_TEXTURE_COORD_ARRAY)
  Call glDisableClientState(GL_VERTEX_ARRAY)
  Call glBindTexture(GL_TEXTURE_2D, 0)
  Call glDisable(GL_TEXTURE_2D)
  Call glDisable(GL_BLEND)
  Call glEnable(GL_CULL_FACE)
  Call glEnable(GL_DEPTH_TEST)
End Sub

'--- GDI ---

'Makes the sprites and the pre-turned pictures (premultiplied 32-bit, for AlphaBlend) for sprites of
'size Size. hDC is the window's DC (for the font size).
Public Sub Load2DInitGDI(ByVal Count As Long, ByVal Size As Single, ByVal hDC As Long)
  MakeSprites Count
  MakeAtlas Size
  BackBrush = CreateSolidBrush(COLOR_BACKGROUND)
  TextFont = CreateFont(-((FONTSIZE_SECONDARY * GetDeviceCaps(hDC, LOGPIXELSY)) \ 72), 0, 0, 0, 700, 0, 0, 0, 0, 0, 0, 0, 0, FONT_SECONDARY)
End Sub

Public Sub Load2DFreeGDI()
  FreeBack
  If AtlasDC <> 0 Then
    Call SelectObject(AtlasDC, AtlasOld)
    Call DeleteObject(AtlasBmp)
    Call DeleteDC(AtlasDC)
  End If
  AtlasDC = 0
  AtlasBmp = 0
  If BackBrush <> 0 Then Call DeleteObject(BackBrush)
  BackBrush = 0
  If TextFont <> 0 Then Call DeleteObject(TextFont)
  TextFont = 0
End Sub

Private Sub FreeBack()
  If BackDC = 0 Then Exit Sub
  Call SelectObject(BackDC, TextFontOld)
  Call SelectObject(BackDC, BackOld)
  Call DeleteObject(BackBmp)
  Call DeleteDC(BackDC)
  BackDC = 0
  BackBmp = 0
  BackW = 0
  BackH = 0
End Sub

'A 32-bit top-down DIB section selected into a new memory DC. Returns the DC; Bmp, Old and pBits are set.
Private Function MakeDIB(ByVal w As Long, ByVal h As Long, Bmp As Long, Old As Long, pBits As Long) As Long
  Dim bi As BITMAPINFOHEADER, dc As Long
  With bi
    .biSize = Len(bi)
    .biWidth = w
    .biHeight = -h
    .biPlanes = 1
    .biBitCount = 32
  End With
  dc = CreateCompatibleDC(0)
  If dc = 0 Then Exit Function
  Bmp = CreateDIBSection(dc, bi, 0, pBits, 0, 0)
  If Bmp = 0 Then
    Call DeleteDC(dc)
    Exit Function
  End If
  Old = SelectObject(dc, Bmp)
  MakeDIB = dc
End Function

'Columns: GDI_ANGLES turns; rows: every shape in every color.
Private Sub MakeAtlas(ByVal Size As Single)
  Dim bits As Long, px() As Long, cover() As Byte, s As Long, an As Long, c As Long, col As Long
  Dim pxi As Long, pyi As Long, a As Double, u As Double, v As Double, rot As Double, ca As Double, sa As Double
  Dim aw As Long, ah As Long, k As Long, rr As Long, gg As Long, bb As Long, al As Long, row As Long
  FrameSize = CLng((Size * 1.5 * FRAME_SPAN) + 2)
  If FrameSize > 192 Then FrameSize = 192
  If FrameSize < 8 Then FrameSize = 8
  aw = (FrameSize * GDI_ANGLES)
  ah = (FrameSize * SHAPES * COLORS)
  AtlasDC = MakeDIB(aw, ah, AtlasBmp, AtlasOld, bits)
  If AtlasDC = 0 Then Exit Sub
  ReDim px((aw * ah) - 1)
  ReDim cover((FrameSize * FrameSize) - 1)
  For s = 0 To (SHAPES - 1)
    For an = 0 To (GDI_ANGLES - 1)
      'The shape's coverage once per turn; the colors reuse it.
      rot = -((an / GDI_ANGLES) * 2# * PI)
      ca = Cos(rot)
      sa = Sin(rot)
      For pyi = 0 To (FrameSize - 1)
        For pxi = 0 To (FrameSize - 1)
          u = ((((pxi + 0.5) / FrameSize) * 2#) - 1#) * FRAME_SPAN
          v = ((((pyi + 0.5) / FrameSize) * 2#) - 1#) * FRAME_SPAN
          a = ShapeAlpha(s, ((u * ca) - (v * sa)), ((u * sa) + (v * ca)))
          cover((pyi * FrameSize) + pxi) = CByte(a * SPRITE_ALPHA * 255#)
        Next
      Next
      For c = 0 To (COLORS - 1)
        col = PaletteColor(c)
        row = (((s * COLORS) + c) * FrameSize)
        For pyi = 0 To (FrameSize - 1)
          For pxi = 0 To (FrameSize - 1)
            al = cover((pyi * FrameSize) + pxi)
            If al > 0 Then
              rr = (((col And &HFF&) * al) \ 255)
              gg = ((((col \ &H100&) And &HFF&) * al) \ 255)
              bb = ((((col \ &H10000) And &HFF&) * al) \ 255)
              k = (((row + pyi) * aw) + (an * FrameSize) + pxi)
              'Premultiplied BGRA; the alpha byte is the top byte of the Long.
              If al >= 128 Then
                px(k) = (((al - 256) * &H1000000) Or (rr * &H10000) Or (gg * &H100&) Or bb)
              Else
                px(k) = ((al * &H1000000) Or (rr * &H10000) Or (gg * &H100&) Or bb)
              End If
            End If
          Next
        Next
      Next
    Next
  Next
  Call CopyMemory(bits, px(0), (aw * ah * 4))
End Sub

'Draws the first Count sprites into the back buffer (made or remade at w x h); the overlay comes next
'(Load2DGdiText/Rect), then Load2DPresentGDI.
Public Sub Load2DDrawGDI(ByVal Count As Long, ByVal w As Long, ByVal h As Long, ByVal Size As Single, ByVal Seconds As Single)
  Dim i As Long, cx As Single, cy As Single, angle As Single, an As Long, ds As Long, r As GDI_RECT, bits As Long
  Dim t As Double
  If (BackW <> w) Or (BackH <> h) Then
    FreeBack
    BackDC = MakeDIB(w, h, BackBmp, BackOld, bits)
    If BackDC = 0 Then Exit Sub
    BackW = w
    BackH = h
    TextFontOld = SelectObject(BackDC, TextFont)
    Call SetBkMode(BackDC, TRANSPARENT_BK)
  End If
  r.Right = w
  r.Bottom = h
  Call FillRect(BackDC, r, BackBrush)
  If AtlasDC = 0 Then Exit Sub
  If Count > SpriteCount Then Count = SpriteCount
  For i = 0 To (Count - 1)
    SpritePlace i, w, h, Size, Seconds, cx, cy, angle
    t = (angle / (2# * PI))
    an = CLng((t - Int(t)) * GDI_ANGLES) Mod GDI_ANGLES
    ds = CLng(Size * SpSizeF(i) * FRAME_SPAN)
    If ds < 1 Then ds = 1
    Call AlphaBlend(BackDC, CLng(cx - (ds / 2)), CLng(cy - (ds / 2)), ds, ds, AtlasDC, (an * FrameSize), (((SpShape(i) * COLORS) + SpColor(i)) * FrameSize), FrameSize, FrameSize, BLEND_PERPIXEL)
  Next
End Sub

Public Sub Load2DGdiText(ByVal X As Long, ByVal Y As Long, Text As String, ByVal Color As Long)
  If BackDC = 0 Then Exit Sub
  Call SetTextColor(BackDC, Color)
  Call TextOut(BackDC, X, Y, Text, Len(Text))
End Sub

'A filled rectangle (X2, Y2 exclusive) in one of the palette colors.
Public Sub Load2DGdiRect(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Color As Long)
  Dim r As GDI_RECT, br As Long
  If BackDC = 0 Then Exit Sub
  r.Left = X1: r.Top = Y1: r.Right = X2: r.Bottom = Y2
  br = CreateSolidBrush(Color)
  Call FillRect(BackDC, r, br)
  Call DeleteObject(br)
End Sub

'Copies the back buffer to the window and waits until GDI has drawn it.
Public Sub Load2DPresentGDI(ByVal hDC As Long)
  If BackDC = 0 Then Exit Sub
  Call BitBlt(hDC, 0, 0, BackW, BackH, BackDC, 0, 0, SRCCOPY)
  Call GdiFlush
End Sub
