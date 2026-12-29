VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ToolPane"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The tools, the size of the brush and how shapes are drawn.
Option Explicit

Public Event Picked(ByVal Key As String)
Private WithEvents mBox As PictureBox
Private mHot As Long
Private Const TOOL_KEYS As String = "select move pencil eraser fill pick line rect circle text hot"
Private Const TOOL_NAMES As String = "Select (S)|Move (M)|Pencil (P)|Eraser (E)|Fill (F)|Pick a colour (I)|Line (L)|Rectangle (R)|Ellipse (O)|Text (T)|Set the hotspot (H)"

Public Sub Start(ByVal Box As PictureBox)
    Set mBox = Box
    mHot = -1
End Sub

Private Function LastTool() As Long
    LastTool = 9
    If Not Doc Is Nothing Then If Doc.Kind <> docIcon Then LastTool = 10
End Function

' Where thing Index stands: 0 to 10 the tools, 20 to 23 the sizes, 30 to 32 the ways of shapes.
Private Sub PlaceOf(ByVal Index As Long, ByRef X As Long, ByRef Y As Long, ByRef W As Long, ByRef H As Long)
    Dim low As Long
    low = Dp(6) + (LastTool \ 2 + 1) * Dp(33) + Dp(8)
    Select Case Index
    Case Is < 20: X = Dp(6) + (Index And 1) * Dp(33): Y = Dp(6) + (Index \ 2) * Dp(33): W = Dp(32): H = Dp(32)
    Case Is < 30: X = Dp(6) + (Index - 20) * Dp(16): Y = low + Dp(20): W = Dp(16): H = Dp(24)
    Case Else: X = Dp(6): Y = low + Dp(76) + (Index - 30) * Dp(23): W = Dp(65): H = Dp(22)
    End Select
End Sub

Private Function ThingAt(ByVal X As Long, ByVal Y As Long) As Long
    Dim k As Long, x0 As Long, y0 As Long, w As Long, h As Long
    ThingAt = -1
    For k = 0 To 32
        If k <= LastTool Or (k >= 20 And k <= 23) Or k >= 30 Then
            PlaceOf k, x0, y0, w, h
            If X >= x0 And X < x0 + w And Y >= y0 And Y < y0 + h Then ThingAt = k: Exit Function
        End If
    Next
End Function

Public Sub Draw()
    Dim k As Long, x As Long, y As Long, w As Long, h As Long, keys() As String, d As Long
    keys = Split(TOOL_KEYS, " ")
    Fill mBox, 0, 0, mBox.ScaleWidth, mBox.ScaleHeight, cFace
    Fill mBox, mBox.ScaleWidth - 1, 0, mBox.ScaleWidth, mBox.ScaleHeight, cEdge
    For k = 0 To LastTool
        PlaceOf k, x, y, w, h
        Cell k, keys(k) = Tool, x, y, w, h
        DrawIcon mBox, keys(k), x + Dp(7), y + Dp(7), -1
    Next
    PlaceOf 20, x, y, w, h
    Write1 mBox, Dp(6), y - Dp(18), "Size", cSoft
    For k = 1 To 4
        PlaceOf 19 + k, x, y, w, h
        Cell 19 + k, k = BrushSize, x, y, w, h
        d = Dp(2 * k + 1)
        Fill mBox, x + (w - d) \ 2, y + (h - d) \ 2, x + (w - d) \ 2 + d, y + (h - d) \ 2 + d, cInk
    Next
    PlaceOf 30, x, y, w, h
    Write1 mBox, Dp(6), y - Dp(18), "Shapes", cSoft
    For k = 0 To 2
        PlaceOf 30 + k, x, y, w, h
        Cell 30 + k, k = ShapeMode, x, y, w, h
        Write1 mBox, x + Dp(6), y + (h - mBox.TextHeight("A")) \ 2, Choose(k + 1, "Outline", "Filled", "Both"), cInk
    Next
    mBox.Refresh
End Sub

Private Sub Cell(ByVal Index As Long, ByVal Chosen As Boolean, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long)
    If Chosen Then
        Fill mBox, X, Y, X + W, Y + H, cChosen
        Edge mBox, X, Y, X + W, Y + H, cNavy
    ElseIf Index = mHot Then
        Fill mBox, X, Y, X + W, Y + H, cHover
    End If
End Sub

Private Sub mBox_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim k As Long
    On Error GoTo Fault
    k = ThingAt(X, Y)
    If k < 0 Or Button <> 1 Then Exit Sub
    If k < 20 Then
        RaiseEvent Picked(Split(TOOL_KEYS, " ")(k))
    ElseIf k < 30 Then
        BrushSize = k - 19: Draw
    Else
        ShapeMode = k - 30: Draw
    End If
    Exit Sub
Fault:
    Oops "ToolPane.MouseDown"
End Sub

Private Sub mBox_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim k As Long
    On Error GoTo Fault
    k = ThingAt(X, Y)
    If k = mHot Then Exit Sub
    mHot = k
    If k >= 0 And k < 20 Then
        mBox.ToolTipText = Split(TOOL_NAMES, "|")(k)
    ElseIf k >= 20 And k < 30 Then
        mBox.ToolTipText = IIf(k = 20, "1 pixel", k - 19 & " pixels")
    Else
        mBox.ToolTipText = ""
    End If
    Draw
    Exit Sub
Fault:
    Oops "ToolPane.MouseMove"
End Sub

Private Sub mBox_MouseLeave()
    mHot = -1
    Draw
End Sub

Public Function NameOf(ByVal Key As String) As String
    Dim k As Long, s As String
    For k = 0 To 10
        If Split(TOOL_KEYS, " ")(k) = Key Then s = Split(TOOL_NAMES, "|")(k): NameOf = Left$(s, InStr(s, " (") - 1)
    Next
End Function
