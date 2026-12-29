VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DrawPane"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The enlarged image and the tools that draw on it.
' A selection that was moved floats: mHole is the image without it, mFloat the part itself. The image of the document is always the two together,
' so that every other pane and a save see what the user sees.
Option Explicit

Public Event Edited()                                     ' the dots of the image changed
Public Event Moved(ByVal X As Long, ByVal Y As Long, ByVal Inside As Boolean)
Public Event ColorPicked(ByVal Button As Long, ByVal C As Long)
Public Event TextAsked(ByVal X As Long, ByVal Y As Long)
Public Event ViewChanged()

Private WithEvents mBox As PictureBox
Private WithEvents mAcross As HScrollBar
Private WithEvents mDown As VScrollBar
Private mZoom As Long            ' 0: as large as fits
Private mCell As Long            ' how wide a dot is now
Private mLeft As Long, mTop As Long                       ' where the image begins in the box
Private mSetting As Boolean      ' the scroll bars are set by the program
Private mHeld As Long            ' the button that draws, 0 for none
Private mFromX As Long, mFromY As Long, mLastX As Long, mLastY As Long
Private mBase As PicImage        ' the image before the shape that is dragged
Private mSel As Boolean, mSelX As Long, mSelY As Long, mSelW As Long, mSelH As Long
Private mFloat As PicImage, mHole As PicImage
Private mMoving As Boolean, mWhole As Boolean, mLifted As Boolean, mSelFromX As Long, mSelFromY As Long
Private mPanX As Long, mPanY As Long

Public Sub Start(ByVal Box As PictureBox, ByVal Across As HScrollBar, ByVal Down As VScrollBar)
    Set mBox = Box: Set mAcross = Across: Set mDown = Down
End Sub

' ---------------------------------------------------------------- the view

Public Property Get Cell() As Long
    Cell = mCell
End Property

Private Function FitCell() As Long
    Dim i As PicImage, a As Long, b As Long
    Set i = Doc.Img
    a = (mBox.ScaleWidth - Dp(24)) \ i.W: b = (mBox.ScaleHeight - Dp(24)) \ i.H
    FitCell = IIf(a < b, a, b)
    If FitCell < 1 Then FitCell = 1
    If FitCell > 64 Then FitCell = 64
End Function

Public Sub Zoom(ByVal By As Long)
    If Doc Is Nothing Then Exit Sub
    If By = 0 Then
        mZoom = 0
    Else
        mZoom = mCell + By * IIf(mCell >= 16, 4, IIf(mCell >= 8, 2, 1))
        If mZoom < 1 Then mZoom = 1
        If mZoom > 64 Then mZoom = 64
    End If
    Draw
    RaiseEvent ViewChanged
End Sub

Public Sub ResetView()
    mZoom = 0
End Sub

' The scroll bars, and where the image stands.
Private Sub Place()
    Dim n As Long, i As PicImage
    Set i = Doc.Img
    mCell = IIf(mZoom = 0, FitCell, mZoom)
    Do While mCell > 1 And IIf(i.W > i.H, i.W, i.H) * mCell > 30000: mCell = mCell - 1: Loop      ' (a scroll bar goes to 32767)
    mSetting = True
    n = i.W * mCell + Dp(24) - mBox.ScaleWidth
    mAcross.Visible = n > 0
    If n > 0 Then
        mAcross.Max = n: mAcross.LargeChange = mBox.ScaleWidth \ 2 + 1: mAcross.SmallChange = mCell
        mLeft = Dp(12) - mAcross.Value
    Else
        mAcross.Max = 0
        mLeft = (mBox.ScaleWidth - i.W * mCell) \ 2
    End If
    n = i.H * mCell + Dp(24) - mBox.ScaleHeight
    mDown.Visible = n > 0
    If n > 0 Then
        mDown.Max = n: mDown.LargeChange = mBox.ScaleHeight \ 2 + 1: mDown.SmallChange = mCell
        mTop = Dp(12) - mDown.Value
    Else
        mDown.Max = 0
        mTop = (mBox.ScaleHeight - i.H * mCell) \ 2
    End If
    mSetting = False
End Sub

Public Sub Draw()
    Dim b() As Long, w As Long, h As Long, x As Long, y As Long, k As Long, c0 As Long, c1 As Long, i As PicImage, q As Long, x1 As Long, y1 As Long, g As Long, g0 As Long, f As Long
    w = mBox.ScaleWidth: h = mBox.ScaleHeight
    If w < 1 Or h < 1 Then Exit Sub
    If Doc Is Nothing Then
        mAcross.Visible = False: mDown.Visible = False
        Fill mBox, 0, 0, w, h, cDesk
        WriteMid mBox, 0, 0, w, h, "Open an icon or a cursor, or make a new one.", cSoft
        mBox.Refresh
        Exit Sub
    End If
    Place
    Set i = Doc.Img
    ReDim b(0 To w * h - 1)
    c0 = DotOf(cDesk)
    For k = 0 To w * h - 1: b(k) = c0: Next
    x1 = mLeft + i.W * mCell: y1 = mTop + i.H * mCell
    q = mCell \ 2: If q < 4 Then q = 4
    c0 = DotOf(cCheck1): c1 = DotOf(cCheck2)
    For y = IIf(mTop < 0, 0, mTop) To IIf(y1 > h, h, y1) - 1
        For x = IIf(mLeft < 0, 0, mLeft) To IIf(x1 > w, w, x1) - 1
            If ((((x - mLeft) \ q) + ((y - mTop) \ q)) And 1) = 0 Then b(y * w + x) = c0 Else b(y * w + x) = c1
        Next
    Next
    If GhostOn And Doc.Now1.Count > 1 Then
        f = Doc.FrameAt - 1: If f < 0 Then f = Doc.Now1.Count - 1
        If Doc.ImgOf(f).W = i.W And Doc.ImgOf(f).H = i.H Then Doc.ImgOf(f).RenderTo b, w, h, mLeft, mTop, mCell, 77
    End If
    i.RenderTo b, w, h, mLeft, mTop, mCell, 255
    If GridOn And mCell >= 5 Then
        g = DotOf(cGrid): g0 = IIf(IsDark, 51, 71)
        For k = 1 To i.W - 1
            x = mLeft + k * mCell
            If x >= 0 And x < w Then
                For y = IIf(mTop < 0, 0, mTop) To IIf(y1 > h, h, y1) - 1: b(y * w + x) = Mix(g, g0, b(y * w + x)): Next
            End If
        Next
        For k = 1 To i.H - 1
            y = mTop + k * mCell
            If y >= 0 And y < h Then
                For x = IIf(mLeft < 0, 0, mLeft) To IIf(x1 > w, w, x1) - 1: b(y * w + x) = Mix(g, g0, b(y * w + x)): Next
            End If
        Next
    End If
    ShowDots mBox, 0, 0, w, h, b
    mBox.Line (mLeft - 1, mTop - 1)-(x1, y1), cSoft, B
    If Doc.Kind <> docIcon Then ShowHot i
    If mSel Then ShowSelection
    mBox.Refresh
End Sub

Private Sub ShowHot(ByVal I As PicImage)
    Dim x As Long, y As Long, c As Long, k As Long, d As Long, long1 As Long
    x = mLeft + I.HotX * mCell: y = mTop + I.HotY * mCell
    c = mCell: If c < 5 Then c = 5
    long1 = IIf(c > Dp(14), Dp(14), c)
    For k = 0 To 1
        d = IIf(k = 0, 2, 1)
        Edge mBox, x - d, y - d, x + mCell + d, y + mCell + d, IIf(k = 0, vbWhite, RGB(216, 38, 28))
        Fill mBox, x + mCell + Dp(4), y + mCell \ 2 - d, x + mCell + Dp(4) + long1, y + mCell \ 2 + d, IIf(k = 0, vbWhite, RGB(216, 38, 28))
        Fill mBox, x + mCell \ 2 - d, y + mCell + Dp(4), x + mCell \ 2 + d, y + mCell + Dp(4) + long1, IIf(k = 0, vbWhite, RGB(216, 38, 28))
    Next
End Sub

Private Sub ShowSelection()
    Dim x1 As Long, y1 As Long, x2 As Long, y2 As Long, k As Long
    x1 = mLeft + mSelX * mCell - 1: y1 = mTop + mSelY * mCell - 1
    x2 = x1 + mSelW * mCell + 1: y2 = y1 + mSelH * mCell + 1
    For k = x1 To x2
        mBox.PSet (k, y1), IIf(((k \ 4) And 1) = 0, vbBlack, vbWhite): mBox.PSet (k, y2), IIf(((k \ 4) And 1) = 0, vbBlack, vbWhite)
    Next
    For k = y1 To y2
        mBox.PSet (x1, k), IIf(((k \ 4) And 1) = 0, vbBlack, vbWhite): mBox.PSet (x2, k), IIf(((k \ 4) And 1) = 0, vbBlack, vbWhite)
    Next
End Sub

Private Sub mAcross_Change()
    If Not mSetting Then Draw
End Sub

Private Sub mAcross_Scroll()
    If Not mSetting Then Draw
End Sub

Private Sub mDown_Change()
    If Not mSetting Then Draw
End Sub

Private Sub mDown_Scroll()
    If Not mSetting Then Draw
End Sub

Private Sub Slide(ByVal Bar As Object, ByVal Value As Long)
    If Not Bar.Visible Then Exit Sub
    If Value < 0 Then Value = 0
    If Value > Bar.Max Then Value = Bar.Max
    Bar.Value = Value
End Sub

Private Sub mBox_MouseWheel(Button As Integer, Shift As Integer, X As Single, Y As Single, Delta As Single)
    On Error GoTo Fault
    If Doc Is Nothing Or mHeld <> 0 Then Exit Sub
    If (Shift And vbCtrlMask) <> 0 Then
        Zoom Sgn(Delta)
    ElseIf (Shift And vbShiftMask) <> 0 Then
        Slide mAcross, mAcross.Value - Sgn(Delta) * Dp(60)
    Else
        Slide mDown, mDown.Value - Sgn(Delta) * Dp(60)
    End If
    Exit Sub
Fault:
    Oops "DrawPane.MouseWheel"
End Sub

' ---------------------------------------------------------------- the selection

Public Property Get HasSelection() As Boolean
    HasSelection = mSel
End Property

' Call this whenever another image comes, or the image changes from outside.
Public Sub DropSelection()
    mSel = False: mMoving = False: mHeld = 0
    Set mFloat = Nothing: Set mHole = Nothing: Set mBase = Nothing
End Sub

Public Sub SelectAll()
    DropSelection
    mSel = True: mSelX = 0: mSelY = 0: mSelW = Doc.Img.W: mSelH = Doc.Img.H
    Draw
End Sub

' What is selected, or the whole image.
Public Function Selected() As PicImage
    If Not mFloat Is Nothing Then
        Set Selected = mFloat.Clone
    ElseIf mSel Then
        Set Selected = Doc.Img.Part(mSelX, mSelY, mSelW, mSelH)
    Else
        Set Selected = Doc.Img.Clone
    End If
End Function

Public Sub EraseSelected()
    Dim h As PicImage, i As PicImage
    Set h = mHole
    Doc.Keep
    If Not h Is Nothing Then
        Set i = h.Clone
        i.HotX = Doc.Img.HotX: i.HotY = Doc.Img.HotY
        Set Doc.Img = i
    ElseIf mSel Then
        Doc.Own.Wipe mSelX, mSelY, mSelW, mSelH
    Else
        Doc.Own.Wipe 0, 0, Doc.Img.W, Doc.Img.H
    End If
    DropSelection
    RaiseEvent Edited
End Sub

' Lays Part on the image as a selection that can be moved.
Public Sub Paste(ByVal Part As PicImage, ByVal X As Long, ByVal Y As Long)
    Dim p As PicImage, most As Long
    Set p = Part
    most = IIf(Doc.Img.W > Doc.Img.H, Doc.Img.W, Doc.Img.H)
    If p.W > Doc.Img.W Or p.H > Doc.Img.H Then Set p = p.Fitted(most)
    DropSelection
    Doc.Keep
    Set mHole = Doc.Img
    Set mFloat = p
    mSel = True: mSelX = X: mSelY = Y: mSelW = p.W: mSelH = p.H
    Together
End Sub

' The image from the hole and what floats over it.
Private Sub Together()
    Dim i As PicImage
    Set i = mHole.Clone
    i.HotX = Doc.Img.HotX: i.HotY = Doc.Img.HotY
    i.Lay mFloat, mSelX, mSelY
    Set Doc.Img = i
    RaiseEvent Edited
End Sub

' Takes the selection out of the image, the first time it is moved.
Private Sub Lift()
    Doc.Keep
    If Not mFloat Is Nothing Then Exit Sub
    Set mFloat = Doc.Img.Part(mSelX, mSelY, mSelW, mSelH)
    Set mHole = Doc.Img.Clone
    mHole.Wipe mSelX, mSelY, mSelW, mSelH
End Sub

Public Sub Nudge(ByVal Dx As Long, ByVal Dy As Long)
    Dim all As Boolean
    all = Not mSel
    If all Then SelectAll
    Lift
    mSelX = mSelX + Dx: mSelY = mSelY + Dy
    Together
End Sub

' ---------------------------------------------------------------- the mouse

Private Function At(ByVal V As Single, ByVal From As Long) As Long
    At = Int((V - From) / mCell)
End Function

Private Function InImage(ByVal X As Long, ByVal Y As Long) As Boolean
    InImage = X >= 0 And Y >= 0 And X < Doc.Img.W And Y < Doc.Img.H
End Function

Private Sub mBox_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim i As Long, j As Long
    On Error GoTo Fault
    If Doc Is Nothing Or mHeld <> 0 Then Exit Sub
    If Button = 4 Then mHeld = 4: mPanX = X + mAcross.Value: mPanY = Y + mDown.Value: Exit Sub
    If Button <> 1 And Button <> 2 Then Exit Sub
    i = At(X, mLeft): j = At(Y, mTop)
    mFromX = i: mFromY = j: mLastX = i: mLastY = j
    Select Case Tool
    Case "select"
        mHeld = Button
        If mSel And i >= mSelX And j >= mSelY And i < mSelX + mSelW And j < mSelY + mSelH Then
            BeginMove False
        Else
            DropSelection
            mHeld = Button
            Draw
        End If
    Case "move"
        mHeld = Button
        BeginMove Not mSel
    Case "pencil", "eraser"
        DropSelection
        mHeld = Button
        Doc.Keep
        Stroke Doc.Own, i, j, i, j, InkNow
        RaiseEvent Edited
    Case "fill"
        If InImage(i, j) Then DropSelection: Pour i, j, IIf(Button = 2, Back, Fore)
    Case "pick"
        If InImage(i, j) Then mHeld = Button: RaiseEvent ColorPicked(Button, Doc.Img.Dot(i, j))
    Case "line", "rect", "circle"
        DropSelection
        mHeld = Button
        Doc.Keep
        Set mBase = Doc.Img
        Shape i, j
    Case "text"
        If InImage(i, j) Then RaiseEvent TextAsked(i, j)
    Case "hot"
        If InImage(i, j) And Doc.Kind <> docIcon Then
            mHeld = Button
            Doc.Keep
            Doc.PointAt i, j
            RaiseEvent Edited
        End If
    End Select
    Exit Sub
Fault:
    Oops "DrawPane.MouseDown"
End Sub

Private Sub BeginMove(ByVal Whole As Boolean)
    mWhole = Whole
    If Whole Then mSel = True: mSelX = 0: mSelY = 0: mSelW = Doc.Img.W: mSelH = Doc.Img.H
    mMoving = True: mLifted = False
    mSelFromX = mSelX: mSelFromY = mSelY
End Sub

Private Sub mBox_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim i As Long, j As Long, a As Long, b As Long, c As Long, d As Long
    On Error GoTo Fault
    If Doc Is Nothing Then Exit Sub
    If mCell = 0 Then Exit Sub
    If mHeld = 4 Then Slide mAcross, mPanX - X: Slide mDown, mPanY - Y: Exit Sub
    i = At(X, mLeft): j = At(Y, mTop)
    ShowPointer i, j
    RaiseEvent Moved(i, j, InImage(i, j))
    If mHeld = 0 Or (i = mLastX And j = mLastY) Then Exit Sub
    If mMoving Then
        If Not mLifted Then mLifted = True: Lift
        mSelX = mSelFromX + i - mFromX: mSelY = mSelFromY + j - mFromY
        Together
    Else
        Select Case Tool
        Case "select"
            a = Between(mFromX, 0, Doc.Img.W - 1): b = Between(mFromY, 0, Doc.Img.H - 1)
            c = Between(i, 0, Doc.Img.W - 1): d = Between(j, 0, Doc.Img.H - 1)
            mSel = True
            mSelX = IIf(a < c, a, c): mSelY = IIf(b < d, b, d): mSelW = Abs(a - c) + 1: mSelH = Abs(b - d) + 1
            Draw
        Case "pencil", "eraser"
            Stroke Doc.Img, mLastX, mLastY, i, j, InkNow
            RaiseEvent Edited
        Case "pick"
            If InImage(i, j) Then RaiseEvent ColorPicked(mHeld, Doc.Img.Dot(i, j))
        Case "line", "rect", "circle"
            If (Shift And vbShiftMask) <> 0 Then Straighten i, j
            Shape i, j
        Case "hot"
            If InImage(i, j) Then Doc.PointAt i, j: RaiseEvent Edited
        End Select
    End If
    mLastX = i: mLastY = j
    Exit Sub
Fault:
    Oops "DrawPane.MouseMove"
End Sub

Private Sub mBox_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error GoTo Fault
    If mHeld = 0 Or Button <> mHeld Then Exit Sub
    mHeld = 0
    Set mBase = Nothing
    If mMoving Then
        mMoving = False
        If mWhole Then DropSelection: Draw
    End If
    Exit Sub
Fault:
    Oops "DrawPane.MouseUp"
End Sub

Private Sub mBox_MouseLeave()
    RaiseEvent Moved(0, 0, False)
End Sub

Private Sub ShowPointer(ByVal X As Long, ByVal Y As Long)
    Dim p As Long
    p = vbCrosshair
    If Tool = "move" Then p = vbSizeAll
    If Tool = "select" And mSel And X >= mSelX And Y >= mSelY And X < mSelX + mSelW And Y < mSelY + mSelH Then p = vbSizeAll
    If mBox.MousePointer <> p Then mBox.MousePointer = p
End Sub

Private Function Between(ByVal V As Long, ByVal Least As Long, ByVal Most As Long) As Long
    Between = V
    If V < Least Then Between = Least
    If V > Most Then Between = Most
End Function

' With Shift: squares, circles and lines at 45 degrees.
Private Sub Straighten(ByRef X As Long, ByRef Y As Long)
    Dim a As Long, b As Long, m As Long
    a = X - mFromX: b = Y - mFromY
    m = IIf(Abs(a) > Abs(b), Abs(a), Abs(b))
    If Tool = "line" Then
        If Abs(b) * 2 < Abs(a) Then Y = mFromY: Exit Sub
        If Abs(a) * 2 < Abs(b) Then X = mFromX: Exit Sub
    End If
    X = mFromX + IIf(a < 0, -m, m): Y = mFromY + IIf(b < 0, -m, m)
End Sub

' ---------------------------------------------------------------- drawing

Private Function InkNow() As Long
    If Tool = "eraser" Then InkNow = 0 Else InkNow = IIf(mHeld = 2, Back, Fore)
End Function

Private Sub Stamp(ByVal I As PicImage, ByVal X As Long, ByVal Y As Long, ByVal C As Long)
    Dim a As Long, b As Long, o As Long
    o = (BrushSize - 1) \ 2
    For b = 0 To BrushSize - 1
        For a = 0 To BrushSize - 1: I.Dot(X - o + a, Y - o + b) = C: Next
    Next
End Sub

Private Sub Stroke(ByVal I As PicImage, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal C As Long)
    Dim dx As Long, dy As Long, e As Long, e2 As Long, x As Long, y As Long
    dx = Abs(X2 - X1): dy = -Abs(Y2 - Y1): e = dx + dy
    x = X1: y = Y1
    Do
        Stamp I, x, y, C
        If x = X2 And y = Y2 Then Exit Do
        e2 = 2 * e
        If e2 >= dy Then e = e + dy: x = x + Sgn(X2 - X1)
        If e2 <= dx Then e = e + dx: y = y + Sgn(Y2 - Y1)
    Loop
End Sub

' The shape from where the button went down to X, Y, on a new copy of the image as it was.
Private Sub Shape(ByVal X As Long, ByVal Y As Long)
    Dim i As PicImage, ink As Long, inner As Long, a As Long, b As Long, c As Long, d As Long, p As Long, q As Long, rim As Boolean
    ink = IIf(mHeld = 2, Back, Fore): inner = IIf(mHeld = 2, Fore, Back)
    Set i = mBase.Clone
    If Tool = "line" Then
        Stroke i, mFromX, mFromY, X, Y, ink
    Else
        a = IIf(X < mFromX, X, mFromX): c = IIf(X < mFromX, mFromX, X)
        b = IIf(Y < mFromY, Y, mFromY): d = IIf(Y < mFromY, mFromY, Y)
        For q = IIf(b < 0, 0, b) To IIf(d >= i.H, i.H - 1, d)
            For p = IIf(a < 0, 0, a) To IIf(c >= i.W, i.W - 1, c)
                If Within(p, q, a, b, c, d) Then
                    rim = Not Within(p, q, a + BrushSize, b + BrushSize, c - BrushSize, d - BrushSize)
                    If Not rim And Tool = "circle" Then rim = Not (Within(p - 1, q, a, b, c, d) And Within(p + 1, q, a, b, c, d) And Within(p, q - 1, a, b, c, d) And Within(p, q + 1, a, b, c, d))
                    If ShapeMode = 1 Or rim Then
                        i.Dot(p, q) = ink
                    ElseIf ShapeMode = 2 Then
                        i.Dot(p, q) = inner
                    End If
                End If
            Next
        Next
    End If
    Set Doc.Img = i
    RaiseEvent Edited
End Sub

' Whether a dot lies in the rectangle or the ellipse from A, B to C, D.
Private Function Within(ByVal X As Long, ByVal Y As Long, ByVal A As Long, ByVal B As Long, ByVal C As Long, ByVal D As Long) As Boolean
    Dim u As Double, v As Double
    If X < A Or X > C Or Y < B Or Y > D Then Exit Function
    If Tool = "rect" Then Within = True: Exit Function
    u = (2 * X - A - C) / (C - A + 1): v = (2 * Y - B - D) / (D - B + 1)
    Within = u * u + v * v <= 1
End Function

' Fills the dots of one colour that touch each other.
Private Sub Pour(ByVal X As Long, ByVal Y As Long, ByVal C As Long)
    Dim i As PicImage, old As Long, stack() As Long, n As Long, p As Long, q As Long, k As Long, a As Long, b As Long
    old = Doc.Img.Dot(X, Y)
    If old = C Then Exit Sub
    Doc.Keep
    Set i = Doc.Own
    ReDim stack(0 To i.W * i.H)
    i.Dot(X, Y) = C
    stack(0) = Y * i.W + X: n = 1
    Do While n > 0
        n = n - 1
        p = stack(n) Mod i.W: q = stack(n) \ i.W
        For k = 0 To 3
            a = p + Choose(k + 1, 1, -1, 0, 0): b = q + Choose(k + 1, 0, 0, 1, -1)
            If a >= 0 And b >= 0 And a < i.W And b < i.H Then
                If i.Dot(a, b) = old Then i.Dot(a, b) = C: stack(n) = b * i.W + a: n = n + 1
            End If
        Next
    Loop
    RaiseEvent Edited
End Sub
