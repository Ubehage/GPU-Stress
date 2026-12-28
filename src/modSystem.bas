Attribute VB_Name = "modSystem"
Option Explicit

'Windows API used by the window and the controls. Taken from CPU-Stress modSystem.bas (only the parts
'this tool needs).

Private Const HWND_NOTOPMOST  As Long = -2
Private Const HWND_TOPMOST  As Long = -1
Private Const SWP_NOMOVE  As Long = &H2
Private Const SWP_NOSIZE  As Long = &H1
Private Const SWP_SETWINDOWPOS  As Long = SWP_NOSIZE Or SWP_NOMOVE

Private Const ICC_WIN95_CLASSES  As Long = &HFF

Public Type POINTAPI
  X As Long
  Y As Long
End Type

Public Type RECT
  Left As Long
  Top As Long
  Right As Long
  Bottom As Long
End Type

Public Type Circle_Pos  'RadioButton.ctl (from ShutdownTimer-v2 modSystem.bas).
  X As Long
  Y As Long
  Radius As Long
End Type

Private Type tagINITCOMMONCONTROLSEX
  dwSize As Long
  dwICC As Long
End Type

Private Declare Function SetWindowPos Lib "user32.dll" (ByVal hWnd As Long, ByVal hWndInsertAfter As Long, ByVal X As Long, ByVal Y As Long, ByVal cX As Long, ByVal cY As Long, ByVal wFlags As Long) As Long
Private Declare Sub InitCommonControls9x Lib "comctl32" Alias "InitCommonControls" ()
Private Declare Function InitCommonControlsEx Lib "comctl32" (lpInitCtrls As tagINITCOMMONCONTROLSEX) As Long

Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function GetWindow Lib "user32" (ByVal hWnd As Long, ByVal wCmd As Long) As Long

Public Declare Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
Public Declare Function SetCapture Lib "user32" (ByVal hWnd As Long) As Long
Public Declare Function ReleaseCapture Lib "user32" () As Long

Public Declare Function WindowFromPoint Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long
Public Declare Function ClientToScreen Lib "user32" (ByVal hWnd As Long, lpPoint As POINTAPI) As Long
Public Declare Function GetClientRect Lib "user32" (ByVal hWnd As Long, lpRect As RECT) As Long

Public Sub WindowOnTop(hWnd As Long, OnTop As Boolean)
  Dim wFlags As Long
  If OnTop Then
    wFlags = HWND_TOPMOST
  Else
    wFlags = HWND_NOTOPMOST
  End If
  Call SetWindowPos(hWnd, wFlags, 0&, 0&, 0&, 0&, SWP_SETWINDOWPOS)
End Sub

'Gives a window and its owner (VB's hidden application window) the icon hIcon, small and large: the title
'bar, the taskbar button and Alt+Tab all follow it.
Public Sub SetWindowIcons(ByVal hWnd As Long, ByVal hIcon As Long)
  Const WM_SETICON As Long = &H80
  Const GW_OWNER As Long = 4
  Dim owner As Long
  Call SendMessage(hWnd, WM_SETICON, 0, hIcon)
  Call SendMessage(hWnd, WM_SETICON, 1, hIcon)
  owner = GetWindow(hWnd, GW_OWNER)
  If owner <> 0 Then
    Call SendMessage(owner, WM_SETICON, 0, hIcon)
    Call SendMessage(owner, WM_SETICON, 1, hIcon)
  End If
End Sub

Public Function InitCommonControls() As Boolean
  Dim icc As tagINITCOMMONCONTROLSEX
  On Error GoTo OldCC
  With icc
    .dwSize = Len(icc)
    .dwICC = ICC_WIN95_CLASSES
  End With
  InitCommonControls = (InitCommonControlsEx(icc) <> 0)
ExitNow:
  On Error GoTo 0
  Exit Function
OldCC:
  InitCommonControls9x
  Resume ExitNow
End Function

Public Function IsPointInRect(pRect As RECT, pPoint As POINTAPI) As Boolean
  With pRect
    If (pPoint.X >= .Left And pPoint.X <= .Right) Then
      If (pPoint.Y >= .Top And pPoint.Y <= .Bottom) Then IsPointInRect = True
    End If
  End With
End Function
