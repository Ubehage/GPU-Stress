Attribute VB_Name = "modGL"
Option Explicit

'OpenGL from VB6 without a type library.
'
'OpenGL 1.1 (opengl32.dll, every Windows since 95) is called through plain Declares: its functions are
'stdcall exports. Everything newer (shaders, OpenGL 2.0) exists only as function pointers that
'wglGetProcAddress returns while a context is current; GLCall calls such a pointer through DispCallFunc
'(oleaut32.dll). When the driver has no OpenGL 2.0 (Windows' own "GDI Generic" renderer, a VM without
'3D), the pointers stay 0 and the tool runs with the fixed-function pipeline only.

'--- Constants ---

Global Const GL_COLOR_BUFFER_BIT As Long = &H4000&
Global Const GL_DEPTH_BUFFER_BIT As Long = &H100&
Global Const GL_DEPTH_TEST As Long = &HB71&
Global Const GL_CULL_FACE As Long = &HB44&
Global Const GL_LIGHTING As Long = &HB50&
Global Const GL_LIGHT0 As Long = &H4000&
Global Const GL_COLOR_MATERIAL As Long = &HB57&
Global Const GL_NORMALIZE As Long = &HBA1&
Global Const GL_AMBIENT As Long = &H1200&
Global Const GL_DIFFUSE As Long = &H1201&
Global Const GL_POSITION As Long = &H1203&
Global Const GL_LIGHT_MODEL_AMBIENT As Long = &HB53&
Global Const GL_PROJECTION As Long = &H1701&
Global Const GL_MODELVIEW As Long = &H1700&
Global Const GL_TRIANGLES As Long = &H4&
Global Const GL_QUADS As Long = &H7&
Global Const GL_BLEND As Long = &HBE2&
Global Const GL_SRC_ALPHA As Long = &H302&
Global Const GL_ONE_MINUS_SRC_ALPHA As Long = &H303&
Global Const GL_ONE As Long = &H1&
Global Const GL_FOG As Long = &HB60&
Global Const GL_FOG_START As Long = &HB63&
Global Const GL_FOG_END As Long = &HB64&
Global Const GL_FOG_MODE As Long = &HB65&
Global Const GL_FOG_COLOR As Long = &HB66&
Global Const GL_CONSTANT_ATTENUATION As Long = &H1207&
Global Const GL_LINEAR_ATTENUATION As Long = &H1208&
Global Const GL_QUADRATIC_ATTENUATION As Long = &H1209&
Global Const GL_SPECULAR As Long = &H1202&
Global Const GL_CW As Long = &H900&
Global Const GL_CCW As Long = &H901&
Global Const GL_SMOOTH As Long = &H1D01&
Global Const GL_UNSIGNED_BYTE As Long = &H1401&
Global Const GL_FLOAT As Long = &H1406&
Global Const GL_VERTEX_ARRAY As Long = &H8074&
Global Const GL_NORMAL_ARRAY As Long = &H8075&
Global Const GL_COLOR_ARRAY As Long = &H8076&
Global Const GL_TEXTURE_COORD_ARRAY As Long = &H8078&
Global Const GL_TEXTURE_2D As Long = &HDE1&
Global Const GL_RGBA As Long = &H1908&
Global Const GL_TEXTURE_MAG_FILTER As Long = &H2800&
Global Const GL_TEXTURE_MIN_FILTER As Long = &H2801&
Global Const GL_LINEAR As Long = &H2601&
Global Const GL_VENDOR As Long = &H1F00&
Global Const GL_RENDERER As Long = &H1F01&
Global Const GL_VERSION As Long = &H1F02&

Private Const GL_FRAGMENT_SHADER As Long = &H8B30&
Private Const GL_VERTEX_SHADER As Long = &H8B31&
Private Const GL_COMPILE_STATUS As Long = &H8B81&
Private Const GL_LINK_STATUS As Long = &H8B82&
Private Const GL_INFO_LOG_LENGTH As Long = &H8B84&
Private Const GL_ARRAY_BUFFER As Long = &H8892&
Private Const GL_STATIC_DRAW As Long = &H88E4&

Private Const PFD_DOUBLEBUFFER As Long = &H1&
Private Const PFD_DRAW_TO_WINDOW As Long = &H4&
Private Const PFD_SUPPORT_OPENGL As Long = &H20&
Private Const PFD_TYPE_RGBA As Byte = 0
Private Const PFD_MAIN_PLANE As Byte = 0

Private Const CC_STDCALL As Long = 4

Private Const WS_POPUP As Long = &H80000000

Private Const FW_BOLD As Long = 700
Private Const LOGPIXELSY As Long = 90

Private Const FONT_LIST_COUNT As Long = 256

'--- Types ---

Private Type PIXELFORMATDESCRIPTOR
  nSize As Integer
  nVersion As Integer
  dwFlags As Long
  iPixelType As Byte
  cColorBits As Byte
  cRedBits As Byte
  cRedShift As Byte
  cGreenBits As Byte
  cGreenShift As Byte
  cBlueBits As Byte
  cBlueShift As Byte
  cAlphaBits As Byte
  cAlphaShift As Byte
  cAccumBits As Byte
  cAccumRedBits As Byte
  cAccumGreenBits As Byte
  cAccumBlueBits As Byte
  cAccumAlphaBits As Byte
  cDepthBits As Byte
  cStencilBits As Byte
  cAuxBuffers As Byte
  iLayerType As Byte
  bReserved As Byte
  dwLayerMask As Long
  dwVisibleMask As Long
  dwDamageMask As Long
End Type

'--- OpenGL 1.1 ---

'Parameter names avoid lowercase forms of VB names (left, top, name...): the IDE gives an identifier
'one spelling in the whole project and would rename Me.Left and the like.
Public Declare Sub glClear Lib "opengl32" (ByVal nMask As Long)
Public Declare Sub glClearColor Lib "opengl32" (ByVal fRed As Single, ByVal fGreen As Single, ByVal fBlue As Single, ByVal fAlpha As Single)
Public Declare Sub glViewport Lib "opengl32" (ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long)
Public Declare Sub glMatrixMode Lib "opengl32" (ByVal nMode As Long)
Public Declare Sub glLoadIdentity Lib "opengl32" ()
Public Declare Sub glPushMatrix Lib "opengl32" ()
Public Declare Sub glPopMatrix Lib "opengl32" ()
Public Declare Sub glFrustum Lib "opengl32" (ByVal dLeft As Double, ByVal dRight As Double, ByVal dBottom As Double, ByVal dTop As Double, ByVal dNear As Double, ByVal dFar As Double)
Public Declare Sub glOrtho Lib "opengl32" (ByVal dLeft As Double, ByVal dRight As Double, ByVal dBottom As Double, ByVal dTop As Double, ByVal dNear As Double, ByVal dFar As Double)
Public Declare Sub glTranslatef Lib "opengl32" (ByVal X As Single, ByVal Y As Single, ByVal Z As Single)
Public Declare Sub glRotatef Lib "opengl32" (ByVal fAngle As Single, ByVal X As Single, ByVal Y As Single, ByVal Z As Single)
'Geometry goes through vertex arrays (OpenGL 1.1), never glBegin/glVertex: on the VM's driver (VirtualBox
'SVGA3D, Mesa 24) glBegin/glVertex3f calls from VB6 drew nothing, while the same vertices in an array did.
'One call per batch is also what a load test needs (one call per vertex would load the CPU, not the GPU).
Public Declare Sub glEnableClientState Lib "opengl32" (ByVal nArray As Long)
Public Declare Sub glDisableClientState Lib "opengl32" (ByVal nArray As Long)
Public Declare Sub glVertexPointer Lib "opengl32" (ByVal nSize As Long, ByVal nType As Long, ByVal nStride As Long, fPointer As Single)
Public Declare Sub glNormalPointer Lib "opengl32" (ByVal nType As Long, ByVal nStride As Long, fPointer As Single)
Public Declare Sub glColorPointer Lib "opengl32" (ByVal nSize As Long, ByVal nType As Long, ByVal nStride As Long, fPointer As Single)
'The same two with a byte offset into the bound buffer object instead of an array (GLCreateBuffer).
Public Declare Sub glVertexPointerAt Lib "opengl32" Alias "glVertexPointer" (ByVal nSize As Long, ByVal nType As Long, ByVal nStride As Long, ByVal nOffset As Long)
Public Declare Sub glNormalPointerAt Lib "opengl32" Alias "glNormalPointer" (ByVal nType As Long, ByVal nStride As Long, ByVal nOffset As Long)
Public Declare Sub glColorPointerAt Lib "opengl32" Alias "glColorPointer" (ByVal nSize As Long, ByVal nType As Long, ByVal nStride As Long, ByVal nOffset As Long)
Public Declare Sub glTexCoordPointer Lib "opengl32" (ByVal nSize As Long, ByVal nType As Long, ByVal nStride As Long, fPointer As Single)
Public Declare Sub glTexCoordPointerAt Lib "opengl32" Alias "glTexCoordPointer" (ByVal nSize As Long, ByVal nType As Long, ByVal nStride As Long, ByVal nOffset As Long)
Public Declare Sub glGenTextures Lib "opengl32" (ByVal nCount As Long, nTextures As Long)
Public Declare Sub glDeleteTextures Lib "opengl32" (ByVal nCount As Long, nTextures As Long)
Public Declare Sub glBindTexture Lib "opengl32" (ByVal nTarget As Long, ByVal nTexture As Long)
Public Declare Sub glTexParameteri Lib "opengl32" (ByVal nTarget As Long, ByVal nParam As Long, ByVal nValue As Long)
Public Declare Sub glTexImage2D Lib "opengl32" (ByVal nTarget As Long, ByVal nLevel As Long, ByVal nInternalFormat As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal nBorder As Long, ByVal nFormat As Long, ByVal nType As Long, bPixels As Byte)
Public Declare Sub glDrawArrays Lib "opengl32" (ByVal nMode As Long, ByVal nFirst As Long, ByVal nCount As Long)
Public Declare Sub glColor3f Lib "opengl32" (ByVal fRed As Single, ByVal fGreen As Single, ByVal fBlue As Single)
Public Declare Sub glColor4f Lib "opengl32" (ByVal fRed As Single, ByVal fGreen As Single, ByVal fBlue As Single, ByVal fAlpha As Single)
Public Declare Sub glScalef Lib "opengl32" (ByVal X As Single, ByVal Y As Single, ByVal Z As Single)
Public Declare Sub glBlendFunc Lib "opengl32" (ByVal nSource As Long, ByVal nDestination As Long)
Public Declare Sub glFogi Lib "opengl32" (ByVal nParam As Long, ByVal nValue As Long)
Public Declare Sub glFogf Lib "opengl32" (ByVal nParam As Long, ByVal fValue As Single)
Public Declare Sub glFogfv Lib "opengl32" (ByVal nParam As Long, fParams As Single)
Public Declare Sub glLightf Lib "opengl32" (ByVal nLight As Long, ByVal nParam As Long, ByVal fValue As Single)
Public Declare Sub glFrontFace Lib "opengl32" (ByVal nMode As Long)
Public Declare Sub glDepthMask Lib "opengl32" (ByVal nFlag As Long)
Public Declare Sub glEnable Lib "opengl32" (ByVal nCap As Long)
Public Declare Sub glDisable Lib "opengl32" (ByVal nCap As Long)
Public Declare Sub glShadeModel Lib "opengl32" (ByVal nMode As Long)
Public Declare Sub glLightfv Lib "opengl32" (ByVal nLight As Long, ByVal nParam As Long, fParams As Single)
Public Declare Sub glLightModelfv Lib "opengl32" (ByVal nParam As Long, fParams As Single)
Public Declare Sub glRasterPos2f Lib "opengl32" (ByVal X As Single, ByVal Y As Single)
Public Declare Sub glFinish Lib "opengl32" ()
Private Declare Function glGetString Lib "opengl32" (ByVal nStringId As Long) As Long
Private Declare Function glGenLists Lib "opengl32" (ByVal nRange As Long) As Long
Private Declare Sub glDeleteLists Lib "opengl32" (ByVal nList As Long, ByVal nRange As Long)
Private Declare Sub glListBase Lib "opengl32" (ByVal nBase As Long)
Private Declare Sub glCallLists Lib "opengl32" (ByVal nCount As Long, ByVal nListType As Long, bLists As Byte)

'--- WGL and GDI ---

Private Declare Function wglCreateContext Lib "opengl32" (ByVal hDC As Long) As Long
Private Declare Function wglMakeCurrent Lib "opengl32" (ByVal hDC As Long, ByVal hGLRC As Long) As Long
Private Declare Function wglDeleteContext Lib "opengl32" (ByVal hGLRC As Long) As Long
Private Declare Function wglGetProcAddress Lib "opengl32" (ByVal lpszProc As String) As Long
Private Declare Function wglUseFontBitmaps Lib "opengl32" Alias "wglUseFontBitmapsA" (ByVal hDC As Long, ByVal nFirst As Long, ByVal nCount As Long, ByVal nListBase As Long) As Long
Private Declare Function ChoosePixelFormat Lib "gdi32" (ByVal hDC As Long, pfd As PIXELFORMATDESCRIPTOR) As Long
Private Declare Function SetPixelFormat Lib "gdi32" (ByVal hDC As Long, ByVal iPixelFormat As Long, pfd As PIXELFORMATDESCRIPTOR) As Long
Private Declare Function SwapBuffers Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function CreateFont Lib "gdi32" Alias "CreateFontA" (ByVal nHeight As Long, ByVal nWidth As Long, ByVal nEscapement As Long, ByVal nOrientation As Long, ByVal fnWeight As Long, ByVal fdwItalic As Long, ByVal fdwUnderline As Long, ByVal fdwStrikeOut As Long, ByVal fdwCharSet As Long, ByVal fdwOutputPrecision As Long, ByVal fdwClipPrecision As Long, ByVal fdwQuality As Long, ByVal fdwPitchAndFamily As Long, ByVal lpszFace As String) As Long
Private Declare Function CreateWindowEx Lib "user32" Alias "CreateWindowExA" (ByVal dwExStyle As Long, ByVal lpClassName As String, ByVal lpWindowName As String, ByVal dwStyle As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hWndParent As Long, ByVal hMenu As Long, ByVal hInstance As Long, ByVal lpParam As Long) As Long
Private Declare Function DestroyWindow Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function GetDC Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function ReleaseDC Lib "user32" (ByVal hWnd As Long, ByVal hDC As Long) As Long
Private Declare Function SelectObject Lib "gdi32" (ByVal hDC As Long, ByVal hObject As Long) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
Private Declare Function GetCharWidth32 Lib "gdi32" Alias "GetCharWidth32A" (ByVal hDC As Long, ByVal iFirstChar As Long, ByVal iLastChar As Long, lpBuffer As Long) As Long
Private Declare Function GetDeviceCaps Lib "gdi32" (ByVal hDC As Long, ByVal nIndex As Long) As Long

Private Declare Function lstrlenA Lib "kernel32" (ByVal lpString As Long) As Long
Private Declare Function lstrcpyA Lib "kernel32" (ByVal lpString1 As String, ByVal lpString2 As Long) As Long

Private Declare Function DispCallFunc Lib "oleaut32" (ByVal pvInstance As Long, ByVal oVft As Long, ByVal cc As Long, ByVal vtReturn As Integer, ByVal cActuals As Long, prgvt As Integer, prgpvarg As Long, pvargResult As Variant) As Long

Private Declare Function QueryPerformanceCounter Lib "kernel32" (lpPerformanceCount As Currency) As Long
Private Declare Function QueryPerformanceFrequency Lib "kernel32" (lpFrequency As Currency) As Long

Private Declare Function ClearFP Lib "msvcrt" Alias "_clearfp" () As Long

'--- State ---

Dim hRC As Long         'The rendering context.
Dim hContextDC As Long  'The window DC the context draws on.
Dim FontListBase As Long
Dim SmallCharWidth As Long
Dim BigFontBase As Long
Dim BigCharWidth(255) As Long

'OpenGL 2.0 function pointers, 0 when the driver does not have them.
Dim pCreateShader As Long
Dim pShaderSource As Long
Dim pCompileShader As Long
Dim pGetShaderiv As Long
Dim pGetShaderInfoLog As Long
Dim pDeleteShader As Long
Dim pCreateProgram As Long
Dim pAttachShader As Long
Dim pLinkProgram As Long
Dim pGetProgramiv As Long
Dim pGetProgramInfoLog As Long
Dim pUseProgram As Long
Dim pDeleteProgram As Long
Dim pGetUniformLocation As Long
Dim pUniform1i As Long
Dim pUniform1f As Long
Dim pUniform4f As Long
Dim pSwapInterval As Long  'wglSwapIntervalEXT, to switch off waiting for the screen's refresh.

'OpenGL 1.5 buffer objects (geometry kept in the graphics card's memory), 0 when missing.
Dim pGenBuffers As Long
Dim pBindBuffer As Long
Dim pBufferData As Long
Dim pDeleteBuffers As Long

Global GLShaderLog As String  'The compiler's or linker's message after a failed CompileProgram.

'--- Context ---

'Sets a pixel format on the window's DC and makes a new context current on it. The DC must stay valid as
'long as the context lives (a VB form's own DC does). Returns False if any step fails.
Public Function GLCreate(ByVal hDC As Long) As Boolean
  Dim pfd As PIXELFORMATDESCRIPTOR, iFormat As Long
  PrimeDriver
  SetPixelFormatWanted pfd
  iFormat = ChoosePixelFormat(hDC, pfd)
  If iFormat = 0 Then Exit Function
  If SetPixelFormat(hDC, iFormat, pfd) = 0 Then Exit Function
  hRC = wglCreateContext(hDC)
  If hRC = 0 Then Exit Function
  If wglMakeCurrent(hDC, hRC) = 0 Then
    Call wglDeleteContext(hRC)
    hRC = 0
    Exit Function
  End If
  hContextDC = hDC
  LoadFunctions
  GLCreate = True
End Function

Private Sub SetPixelFormatWanted(pfd As PIXELFORMATDESCRIPTOR)
  With pfd
    .nSize = Len(pfd)
    .nVersion = 1
    .dwFlags = (PFD_DRAW_TO_WINDOW Or PFD_SUPPORT_OPENGL Or PFD_DOUBLEBUFFER)
    .iPixelType = PFD_TYPE_RGBA
    .cColorBits = 32
    .cDepthBits = 24
    .iLayerType = PFD_MAIN_PLANE
  End With
End Sub

'The first context of a process failed on the VM's driver (wglCreateContext: ERROR_INVALID_PIXEL_FORMAT
'after a successful SetPixelFormat) and every later one worked. So the driver is loaded once first, with
'a context on a hidden window of its own (a window's pixel format can be set only once).
Private Sub PrimeDriver()
  Static Primed As Boolean
  Dim hWnd As Long, hDC As Long, pfd As PIXELFORMATDESCRIPTOR, iFormat As Long, h As Long
  If Primed = True Then Exit Sub
  Primed = True
  hWnd = CreateWindowEx(0, "STATIC", "", WS_POPUP, 0, 0, 1, 1, 0, 0, App.hInstance, 0)
  If hWnd = 0 Then Exit Sub
  hDC = GetDC(hWnd)
  If hDC <> 0 Then
    SetPixelFormatWanted pfd
    iFormat = ChoosePixelFormat(hDC, pfd)
    If iFormat <> 0 Then
      If SetPixelFormat(hDC, iFormat, pfd) <> 0 Then
        h = wglCreateContext(hDC)
        If h <> 0 Then Call wglDeleteContext(h)
      End If
    End If
    Call ReleaseDC(hWnd, hDC)
  End If
  Call DestroyWindow(hWnd)
End Sub

Public Sub GLDestroy()
  If hRC = 0 Then Exit Sub
  If FontListBase <> 0 Then
    Call glDeleteLists(FontListBase, FONT_LIST_COUNT)
    FontListBase = 0
  End If
  If BigFontBase <> 0 Then
    Call glDeleteLists(BigFontBase, FONT_LIST_COUNT)
    BigFontBase = 0
  End If
  Call wglMakeCurrent(0, 0)
  Call wglDeleteContext(hRC)
  hRC = 0
  hContextDC = 0
  ClearFunctions
End Sub

Public Sub GLSwap()
  If hContextDC <> 0 Then Call SwapBuffers(hContextDC)
  ClearFPU
End Sub

'Text of glGetString (vendor, renderer, version).
Public Function GLString(ByVal StringId As Long) As String
  Dim p As Long, n As Long, s As String
  p = glGetString(StringId)
  If p = 0 Then Exit Function
  n = lstrlenA(p)
  If n = 0 Then Exit Function
  s = String$(n, vbNullChar)
  Call lstrcpyA(s, p)
  GLString = s
End Function

'Asks the driver not to wait for the screen's refresh, so the frame rate is not capped. Returns False if
'the driver cannot do that (then it may still wait).
Public Function GLNoVSync() As Boolean
  If pSwapInterval = 0 Then Exit Function
  GLNoVSync = (GLCall(pSwapInterval, 0&) <> 0)
End Function

'--- Function pointers ---

Private Sub LoadFunctions()
  pCreateShader = GetProc("glCreateShader")
  pShaderSource = GetProc("glShaderSource")
  pCompileShader = GetProc("glCompileShader")
  pGetShaderiv = GetProc("glGetShaderiv")
  pGetShaderInfoLog = GetProc("glGetShaderInfoLog")
  pDeleteShader = GetProc("glDeleteShader")
  pCreateProgram = GetProc("glCreateProgram")
  pAttachShader = GetProc("glAttachShader")
  pLinkProgram = GetProc("glLinkProgram")
  pGetProgramiv = GetProc("glGetProgramiv")
  pGetProgramInfoLog = GetProc("glGetProgramInfoLog")
  pUseProgram = GetProc("glUseProgram")
  pDeleteProgram = GetProc("glDeleteProgram")
  pGetUniformLocation = GetProc("glGetUniformLocation")
  pUniform1i = GetProc("glUniform1i")
  pUniform1f = GetProc("glUniform1f")
  pUniform4f = GetProc("glUniform4f")
  pSwapInterval = GetProc("wglSwapIntervalEXT")
  pGenBuffers = GetProc("glGenBuffers")
  pBindBuffer = GetProc("glBindBuffer")
  pBufferData = GetProc("glBufferData")
  pDeleteBuffers = GetProc("glDeleteBuffers")
End Sub

Private Sub ClearFunctions()
  pCreateShader = 0
  pShaderSource = 0
  pCompileShader = 0
  pGetShaderiv = 0
  pGetShaderInfoLog = 0
  pDeleteShader = 0
  pCreateProgram = 0
  pAttachShader = 0
  pLinkProgram = 0
  pGetProgramiv = 0
  pGetProgramInfoLog = 0
  pUseProgram = 0
  pDeleteProgram = 0
  pGetUniformLocation = 0
  pUniform1i = 0
  pUniform1f = 0
  pUniform4f = 0
  pSwapInterval = 0
  pGenBuffers = 0
  pBindBuffer = 0
  pBufferData = 0
  pDeleteBuffers = 0
End Sub

'wglGetProcAddress returns 0 for a missing function, but some drivers return 1, 2, 3 or -1 instead.
Private Function GetProc(ProcName As String) As Long
  Dim p As Long
  p = wglGetProcAddress(ProcName)
  Select Case p
    Case -1, 0, 1, 2, 3
      p = 0
  End Select
  GetProc = p
End Function

'Calls a stdcall function pointer. Every argument is passed as a 32-bit Long (handles, enums, pointers),
'except Singles, which stay 32-bit floats. Returns the function's 32-bit result (meaningless for a Sub).
Public Function GLCall(ByVal FuncPtr As Long, ParamArray Args() As Variant) As Long
  Dim n As Long, i As Long, vt() As Integer, pv() As Long, v() As Variant, r As Variant
  If FuncPtr = 0 Then Exit Function
  n = ((UBound(Args) - LBound(Args)) + 1)
  If n > 0 Then
    ReDim vt(n - 1)
    ReDim pv(n - 1)
    ReDim v(n - 1)
    For i = 0 To (n - 1)
      If VarType(Args(LBound(Args) + i)) = vbSingle Then
        v(i) = CSng(Args(LBound(Args) + i))
      Else
        v(i) = CLng(Args(LBound(Args) + i))
      End If
      vt(i) = VarType(v(i))
      pv(i) = VarPtr(v(i))
    Next
  Else
    ReDim vt(0)
    ReDim pv(0)
  End If
  If DispCallFunc(0, FuncPtr, CC_STDCALL, vbLong, n, vt(0), pv(0), r) = 0 Then GLCall = CLng(r)
End Function

'--- Shaders ---

'True when the driver has every function a shader program needs (OpenGL 2.0).
Public Function GLHasShaders() As Boolean
  GLHasShaders = ((pCreateShader <> 0) And (pShaderSource <> 0) And (pCompileShader <> 0) And (pGetShaderiv <> 0) And _
                  (pDeleteShader <> 0) And (pCreateProgram <> 0) And (pAttachShader <> 0) And (pLinkProgram <> 0) And _
                  (pGetProgramiv <> 0) And (pUseProgram <> 0) And (pDeleteProgram <> 0))
End Function

'Compiles and links a vertex and a fragment shader. Returns the program, or 0 (then GLShaderLog says why).
Public Function GLCompileProgram(VertexSource As String, FragmentSource As String) As Long
  Dim vs As Long, fs As Long, prog As Long, ok As Long
  GLShaderLog = ""
  If GLHasShaders() = False Then
    GLShaderLog = "No OpenGL 2.0 shader functions."
    Exit Function
  End If
  vs = CompileShader(GL_VERTEX_SHADER, VertexSource)
  If vs = 0 Then Exit Function
  fs = CompileShader(GL_FRAGMENT_SHADER, FragmentSource)
  If fs = 0 Then
    Call GLCall(pDeleteShader, vs)
    Exit Function
  End If
  prog = GLCall(pCreateProgram)
  If prog <> 0 Then
    Call GLCall(pAttachShader, prog, vs)
    Call GLCall(pAttachShader, prog, fs)
    Call GLCall(pLinkProgram, prog)
    Call GLCall(pGetProgramiv, prog, GL_LINK_STATUS, VarPtr(ok))
    If ok = 0 Then
      GLShaderLog = GetInfoLog(prog, pGetProgramiv, pGetProgramInfoLog)
      Call GLCall(pDeleteProgram, prog)
      prog = 0
    End If
  Else
    GLShaderLog = "glCreateProgram failed."
  End If
  'The program keeps the compiled code; the shader objects are freed with it.
  Call GLCall(pDeleteShader, vs)
  Call GLCall(pDeleteShader, fs)
  GLCompileProgram = prog
End Function

Public Sub GLUseProgram(ByVal Program As Long)
  If pUseProgram <> 0 Then Call GLCall(pUseProgram, Program)
End Sub

Public Sub GLDeleteProgram(ByVal Program As Long)
  If (Program <> 0) And (pDeleteProgram <> 0) Then Call GLCall(pDeleteProgram, Program)
End Sub

'Location of a uniform variable of a linked program, -1 if it has none of that name.
Public Function GLUniformLocation(ByVal Program As Long, UniformName As String) As Long
  Dim b() As Byte
  GLUniformLocation = -1
  If (pGetUniformLocation = 0) Or (Program = 0) Then Exit Function
  b = StrConv(UniformName & vbNullChar, vbFromUnicode)
  GLUniformLocation = GLCall(pGetUniformLocation, Program, VarPtr(b(0)))
End Function

'The uniform setters work on the program in use (GLUseProgram).
Public Sub GLUniformInt(ByVal Location As Long, ByVal Value As Long)
  If (pUniform1i <> 0) And (Location >= 0) Then Call GLCall(pUniform1i, Location, Value)
End Sub

Public Sub GLUniformFloat(ByVal Location As Long, ByVal Value As Single)
  If (pUniform1f <> 0) And (Location >= 0) Then Call GLCall(pUniform1f, Location, Value)
End Sub

Public Sub GLUniformVec4(ByVal Location As Long, ByVal fRed As Single, ByVal fGreen As Single, ByVal fBlue As Single, ByVal fAlpha As Single)
  If (pUniform4f <> 0) And (Location >= 0) Then Call GLCall(pUniform4f, Location, fRed, fGreen, fBlue, fAlpha)
End Sub

'--- Buffer objects ---

Public Function GLHasBuffers() As Boolean
  GLHasBuffers = ((pGenBuffers <> 0) And (pBindBuffer <> 0) And (pBufferData <> 0) And (pDeleteBuffers <> 0))
End Function

'Copies Bytes bytes from DataPtr into a new buffer object in the graphics card's memory. Returns its name
'(0 if buffers are missing or it failed). The buffer is left bound.
Public Function GLCreateBuffer(ByVal DataPtr As Long, ByVal Bytes As Long) As Long
  Dim id As Long
  If GLHasBuffers() = False Then Exit Function
  Call GLCall(pGenBuffers, 1&, VarPtr(id))
  If id = 0 Then Exit Function
  Call GLCall(pBindBuffer, GL_ARRAY_BUFFER, id)
  Call GLCall(pBufferData, GL_ARRAY_BUFFER, Bytes, DataPtr, GL_STATIC_DRAW)
  GLCreateBuffer = id
End Function

'Binds a buffer for the ...PointerAt calls; 0 unbinds (the pointer calls then take arrays again).
Public Sub GLBindBuffer(ByVal Buffer As Long)
  If pBindBuffer <> 0 Then Call GLCall(pBindBuffer, GL_ARRAY_BUFFER, Buffer)
End Sub

Public Sub GLDeleteBuffer(ByVal Buffer As Long)
  If (Buffer <> 0) And (pDeleteBuffers <> 0) Then Call GLCall(pDeleteBuffers, 1&, VarPtr(Buffer))
End Sub

Private Function CompileShader(ByVal ShaderType As Long, Source As String) As Long
  Dim sh As Long, b() As Byte, p As Long, ok As Long
  sh = GLCall(pCreateShader, ShaderType)
  If sh = 0 Then
    GLShaderLog = "glCreateShader failed."
    Exit Function
  End If
  b = StrConv(Source & vbNullChar, vbFromUnicode)
  p = VarPtr(b(0))
  Call GLCall(pShaderSource, sh, 1&, VarPtr(p), 0&)  'One string, ending in a zero byte.
  Call GLCall(pCompileShader, sh)
  Call GLCall(pGetShaderiv, sh, GL_COMPILE_STATUS, VarPtr(ok))
  If ok = 0 Then
    GLShaderLog = GetInfoLog(sh, pGetShaderiv, pGetShaderInfoLog)
    Call GLCall(pDeleteShader, sh)
    Exit Function
  End If
  CompileShader = sh
End Function

'The info log of a shader (glGetShaderiv/glGetShaderInfoLog) or a program (glGetProgramiv/...).
Private Function GetInfoLog(ByVal Obj As Long, ByVal pGetIv As Long, ByVal pGetLog As Long) As String
  Dim n As Long, written As Long, b() As Byte
  If pGetLog = 0 Then Exit Function
  Call GLCall(pGetIv, Obj, GL_INFO_LOG_LENGTH, VarPtr(n))
  If n <= 1 Then Exit Function
  ReDim b(n - 1)
  Call GLCall(pGetLog, Obj, n, VarPtr(written), VarPtr(b(0)))
  If written <= 0 Then Exit Function
  ReDim Preserve b(written - 1)
  GetInfoLog = Trim$(Replace$(Replace$(StrConv(b, vbUnicode), vbCr, " "), vbLf, " "))
End Function

'--- Text ---

'Makes display lists with the glyphs of a Consolas font (one list per ANSI character). Returns False
'if the driver cannot.
Public Function GLCreateFont(ByVal PointSize As Long, ByVal Bold As Boolean) As Boolean
  Dim hFont As Long, hOld As Long, h As Long, w As Long, ok As Long
  If (hRC = 0) Or (FontListBase <> 0) Then Exit Function
  h = -((PointSize * GetDeviceCaps(hContextDC, LOGPIXELSY)) \ 72)
  If Bold = True Then w = FW_BOLD
  hFont = CreateFont(h, 0, 0, 0, w, 0, 0, 0, 0, 0, 0, 0, 0, FONT_SECONDARY)
  If hFont = 0 Then Exit Function
  hOld = SelectObject(hContextDC, hFont)
  Call GetCharWidth32(hContextDC, 48, 48, SmallCharWidth)
  FontListBase = glGenLists(FONT_LIST_COUNT)
  If FontListBase <> 0 Then
    ok = wglUseFontBitmaps(hContextDC, 0, FONT_LIST_COUNT, FontListBase)
    If ok = 0 Then ok = wglUseFontBitmaps(hContextDC, 0, FONT_LIST_COUNT, FontListBase) 'The first call fails on some drivers.
    If ok = 0 Then
      Call glDeleteLists(FontListBase, FONT_LIST_COUNT)
      FontListBase = 0
    End If
  End If
  Call SelectObject(hContextDC, hOld)
  Call DeleteObject(hFont)
  ClearFPU
  GLCreateFont = (FontListBase <> 0)
End Function

'Draws Text with the font from GLCreateFont, its baseline at (X, Y) in the current projection, in the
'color set before (glColor3f).
Public Sub GLDrawText(ByVal X As Single, ByVal Y As Single, Text As String)
  Dim b() As Byte
  If (FontListBase = 0) Or (Len(Text) = 0) Then Exit Sub
  b = StrConv(Text, vbFromUnicode)
  Call glRasterPos2f(X, Y)
  Call glListBase(FontListBase)
  Call glCallLists((UBound(b) + 1), GL_UNSIGNED_BYTE, b(0))
  ClearFPU
End Sub

'A second, large font (Segoe UI bold) for title cards. Keeps each character's width for GLBigTextWidth.
Public Function GLCreateBigFont(ByVal PointSize As Long) As Boolean
  Dim hFont As Long, hOld As Long, h As Long, ok As Long
  If (hRC = 0) Or (BigFontBase <> 0) Then Exit Function
  h = -((PointSize * GetDeviceCaps(hContextDC, LOGPIXELSY)) \ 72)
  hFont = CreateFont(h, 0, 0, 0, FW_BOLD, 0, 0, 0, 0, 0, 0, 4, 0, FONT_MAIN)  'Quality 4: antialiased.
  If hFont = 0 Then Exit Function
  hOld = SelectObject(hContextDC, hFont)
  Call GetCharWidth32(hContextDC, 0, (FONT_LIST_COUNT - 1), BigCharWidth(0))
  BigFontBase = glGenLists(FONT_LIST_COUNT)
  If BigFontBase <> 0 Then
    ok = wglUseFontBitmaps(hContextDC, 0, FONT_LIST_COUNT, BigFontBase)
    If ok = 0 Then ok = wglUseFontBitmaps(hContextDC, 0, FONT_LIST_COUNT, BigFontBase)
    If ok = 0 Then
      Call glDeleteLists(BigFontBase, FONT_LIST_COUNT)
      BigFontBase = 0
    End If
  End If
  Call SelectObject(hContextDC, hOld)
  Call DeleteObject(hFont)
  ClearFPU
  GLCreateBigFont = (BigFontBase <> 0)
End Function

Public Sub GLDrawBigText(ByVal X As Single, ByVal Y As Single, Text As String)
  Dim b() As Byte
  If (BigFontBase = 0) Or (Len(Text) = 0) Then Exit Sub
  b = StrConv(Text, vbFromUnicode)
  Call glRasterPos2f(X, Y)
  Call glListBase(BigFontBase)
  Call glCallLists((UBound(b) + 1), GL_UNSIGNED_BYTE, b(0))
  ClearFPU
End Sub

'Width of Text in pixels in the large font.
Public Function GLBigTextWidth(Text As String) As Long
  Dim b() As Byte, i As Long, w As Long
  If Len(Text) = 0 Then Exit Function
  b = StrConv(Text, vbFromUnicode)
  For i = 0 To UBound(b)
    w = (w + BigCharWidth(b(i)))
  Next
  GLBigTextWidth = w
End Function

'Width of Text in pixels in the small font (Consolas: every character has the width of "0").
Public Function GLTextWidth(Text As String) As Long
  GLTextWidth = (Len(Text) * SmallCharWidth)
End Function

'--- Colors and time ---

'Sets the current color from a VB color (&H00BBGGRR).
Public Sub GLColor(ByVal Color As Long)
  Call glColor3f(((Color And &HFF&) / 255!), (((Color \ &H100&) And &HFF&) / 255!), (((Color \ &H10000) And &HFF&) / 255!))
  ClearFPU
End Sub

Public Sub GLSetClearColor(ByVal Color As Long)
  Call glClearColor(((Color And &HFF&) / 255!), (((Color \ &H100&) And &HFF&) / 255!), (((Color \ &H10000) And &HFF&) / 255!), 1!)
End Sub

'Seconds since an arbitrary start, from the performance counter.
'Clears the floating-point exception flags. OpenGL drivers leave them set, and some of VB's math functions
'(^, Sqr, Sin, Cos, CLng...) then stop with "Overflow" even though their own result is fine. Call this
'after OpenGL calls and before VB float math.
Public Sub ClearFPU()
  Call ClearFP
End Sub

Public Function GetSeconds() As Double
  Static f As Currency
  Dim c As Currency
  If f = 0 Then Call QueryPerformanceFrequency(f)
  Call QueryPerformanceCounter(c)
  If f <> 0 Then GetSeconds = (CDbl(c) / CDbl(f))
End Function
