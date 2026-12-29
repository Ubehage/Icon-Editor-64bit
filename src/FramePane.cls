VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FramePane"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The frames of an animated cursor, and the bar above them. The time stands in a text box of the window, at TimeX.
Option Explicit

Public Event Picked(ByVal Index As Long)
Public Event Asked(ByVal Key As String)
Public TimeX As Long
Public Playing As Boolean
Private WithEvents mBox As PictureBox
Private mLeft As Long, mHot As Long           ' mHot: a frame, or -2 and below for the buttons
Private mX1(0 To 5) As Long, mX2(0 To 5) As Long
Private Const KEYS As String = "play ghost addframe copyframe removeframe"

Public Sub Start(ByVal Box As PictureBox)
    Set mBox = Box
    mHot = -1
End Sub

Public Property Get BarHigh() As Long
    BarHigh = Dp(33)
End Property

Public Sub Follow()
    Dim x As Long
    x = Doc.FrameAt * Dp(60)
    If x < mLeft Then mLeft = x
    If x + Dp(68) - mLeft > mBox.ScaleWidth Then mLeft = x + Dp(68) - mBox.ScaleWidth
    If mLeft < 0 Then mLeft = 0
End Sub

Public Sub Draw()
    Dim k As Long, x As Long, w As Long, c As Long, s As String, n As Long, wide As Long, all As Long, tight As Boolean
    If Doc Is Nothing Then Exit Sub
    w = mBox.ScaleWidth
    tight = w < Dp(580)              ' no room for all the words
    n = Doc.Now1.Count
    Fill mBox, 0, 0, w, mBox.ScaleHeight, cPaper
    Fill mBox, 0, 0, w, BarHigh, cFace
    Fill mBox, 0, 0, w, 1, cEdge
    Fill mBox, 0, BarHigh - 1, w, BarHigh, cEdge
    mX1(0) = Dp(6): mX2(0) = Dp(68)
    ' the icon and the word are drawn after the button itself
    Button1 mBox, mX1(0), Dp(5), mX2(0), Dp(28), "", IIf(mHot = -2, 1, 0)
    If Playing Then Fill mBox, Dp(14), Dp(12), Dp(23), Dp(21), IconTint(3) Else DrawIcon mBox, "run", Dp(9), Dp(7), -1
    Write1 mBox, Dp(30), (BarHigh - mBox.TextHeight("A")) \ 2, IIf(Playing, "Stop", "Play"), cInk
    s = "Frame " & Doc.FrameAt + 1 & " of " & n
    If Not tight Then Write1 mBox, Dp(76), (BarHigh - mBox.TextHeight("A")) \ 2, s, cInk
    x = Dp(76) + mBox.TextWidth("Frame 000 of 000") + Dp(4)
    If tight Then x = Dp(76)
    Write1 mBox, x, (BarHigh - mBox.TextHeight("A")) \ 2, "Time", cInk
    TimeX = x + mBox.TextWidth("Time") + Dp(6)
    Edge mBox, TimeX - Dp(3), Dp(5), TimeX + Dp(35), Dp(28), cEdge
    Fill mBox, TimeX - Dp(3) + 1, Dp(5) + 1, TimeX + Dp(35) - 1, Dp(28) - 1, cPaper
    If Not tight Then Write1 mBox, TimeX + Dp(41), (BarHigh - mBox.TextHeight("A")) \ 2, "/ 60 s", cInk
    x = w - Dp(6)
    For k = 4 To 1 Step -1
        s = Choose(k, IIf(tight, "Previous", "Previous frame"), "Add", "Copy", "Remove")
        wide = mBox.TextWidth(s) + Dp(16)
        mX2(k) = x: mX1(k) = x - wide
        c = IIf(mHot = -2 - k, 1, 0)
        If k = 1 And GhostOn Then c = 2
        If k = 4 And n < 2 Then c = 3
        Button1 mBox, mX1(k), Dp(5), mX2(k), Dp(28), s, c
        x = x - wide - Dp(5)
    Next
    For k = 0 To n - 1
        x = Dp(4) + k * Dp(60) - mLeft
        If x > -Dp(60) And x < w Then
            c = cPaper
            If k = Doc.FrameAt Then c = cChosen Else If k = mHot Then c = cHover
            Fill mBox, x, BarHigh + Dp(4), x + Dp(58), BarHigh + Dp(74), c
            If k = Doc.FrameAt Then Edge mBox, x, BarHigh + Dp(4), x + Dp(58), BarHigh + Dp(74), cNavy
            ShowImage mBox, x, BarHigh + Dp(5), x + Dp(58), BarHigh + Dp(55), Doc.ImgOf(k), Dp(48), c
            WriteMid mBox, x, BarHigh + Dp(56), x + Dp(58), BarHigh + Dp(74), CStr(k + 1), cInk
        End If
    Next
    ' where the view is, when not all frames fit
    all = n * Dp(60) + Dp(8)
    If all > w Then Fill mBox, CDbl(mLeft) * w / all, BarHigh + Dp(79), CDbl(mLeft + w) * w / all, BarHigh + Dp(85), cThumb
    mBox.Refresh
End Sub

Private Function ThingAt(ByVal X As Long, ByVal Y As Long) As Long
    Dim k As Long
    ThingAt = -1
    If Doc Is Nothing Or X < 0 Or X >= mBox.ScaleWidth Then Exit Function
    If Y >= Dp(5) And Y < Dp(28) Then
        For k = 0 To 4
            If X >= mX1(k) And X < mX2(k) Then ThingAt = -2 - k
        Next
    ElseIf Y >= BarHigh + Dp(4) And Y < BarHigh + Dp(75) And X >= Dp(4) Then
        ThingAt = (X - Dp(4) + mLeft) \ Dp(60)
        If ThingAt >= Doc.Now1.Count Then ThingAt = -1
    End If
End Function

Private Sub Slide(ByVal X As Long)
    Dim all As Long
    all = Doc.Now1.Count * Dp(60) + Dp(8)
    mLeft = X
    If mLeft > all - mBox.ScaleWidth Then mLeft = all - mBox.ScaleWidth
    If mLeft < 0 Then mLeft = 0
    Draw
End Sub

Private Sub mBox_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim k As Long
    On Error GoTo Fault
    k = ThingAt(X, Y)
    If Button = 1 And k >= 0 Then RaiseEvent Picked(k): Exit Sub
    If Button = 1 And k = -1 And Y > BarHigh + Dp(76) Then Slide CDbl(X) * (Doc.Now1.Count * Dp(60) + Dp(8)) / mBox.ScaleWidth - mBox.ScaleWidth \ 2
    Exit Sub
Fault:
    Oops "FramePane.MouseDown"
End Sub

Private Sub mBox_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim k As Long
    On Error GoTo Fault
    k = ThingAt(X, Y)
    If Button = 1 And k < -1 Then RaiseEvent Asked(Split(KEYS, " ")(-2 - k))
    Exit Sub
Fault:
    Oops "FramePane.MouseUp"
End Sub

Private Sub mBox_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim k As Long
    On Error GoTo Fault
    If Button = 1 And Y > BarHigh + Dp(76) And Doc.Now1.Count * Dp(60) + Dp(8) > mBox.ScaleWidth Then Slide CDbl(X) * (Doc.Now1.Count * Dp(60) + Dp(8)) / mBox.ScaleWidth - mBox.ScaleWidth \ 2: Exit Sub
    k = ThingAt(X, Y)
    If k <> mHot Then mHot = k: Draw
    Exit Sub
Fault:
    Oops "FramePane.MouseMove"
End Sub

Private Sub mBox_MouseLeave()
    mHot = -1
    Draw
End Sub

Private Sub mBox_MouseWheel(Button As Integer, Shift As Integer, X As Single, Y As Single, Delta As Single)
    If Not Doc Is Nothing Then Slide mLeft - Sgn(Delta) * Dp(60)
End Sub
