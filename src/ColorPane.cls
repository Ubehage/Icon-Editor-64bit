VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ColorPane"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The two colours, the four sliders and the ready colours. The number of the colour stands in a text box of the window.
Option Explicit

Public Event Changed()
Private WithEvents mBox As PictureBox
Private mHeld As Long            ' the slider that is dragged, 0 to 3
Private mReady(0 To 59) As Long

Public Sub Start(ByVal Box As PictureBox)
    Dim k As Long, r As Long
    Set mBox = Box
    mHeld = -1
    For k = 0 To 11
        r = k * 255 \ 11
        mReady(k) = Argb(255, r, r, r)
        For r = 1 To 4: mReady(r * 12 + k) = HueOf(k * 30, Choose(r, 0.28, 0.45, 0.62, 0.82)): Next
    Next
End Sub

Private Function HueOf(ByVal Hue As Double, ByVal Light As Double) As Long
    HueOf = Argb(255, PartOf(0, Hue, Light), PartOf(8, Hue, Light), PartOf(4, Hue, Light))
End Function

Private Function PartOf(ByVal N As Double, ByVal Hue As Double, ByVal Light As Double) As Long
    Dim k As Double, v As Double
    k = N + Hue / 30
    If k >= 12 Then k = k - 12
    v = IIf(k - 3 < 9 - k, k - 3, 9 - k)
    If v > 1 Then v = 1
    If v < -1 Then v = -1
    PartOf = Int(255 * (Light - 0.8 * IIf(Light < 0.5, Light, 1 - Light) * v) + 0.5)
End Function

Private Function PartNow(ByVal Index As Long) As Long
    PartNow = Choose(Index + 1, RedOf(Fore), GreenOf(Fore), BlueOf(Fore), AlphaOf(Fore))
End Function

' Fore with slider Index at V.
Private Function With1(ByVal Index As Long, ByVal V As Long) As Long
    With1 = Argb(IIf(Index = 3, V, AlphaOf(Fore)), IIf(Index = 0, V, RedOf(Fore)), IIf(Index = 1, V, GreenOf(Fore)), IIf(Index = 2, V, BlueOf(Fore)))
End Function

Private Function BarX() As Long
    BarX = Dp(60)
End Function

Private Function BarWide() As Long
    BarWide = mBox.ScaleWidth - Dp(60) - Dp(40)
End Function

Public Sub Draw()
    Dim k As Long, x As Long, y As Long, w As Long, c As Long
    Fill mBox, 0, 0, mBox.ScaleWidth, mBox.ScaleHeight, cPaper
    Heading mBox, 0, "Colour"
    Swatch Dp(27), Dp(45), Back
    Swatch Dp(8), Dp(32), Fore
    Edge mBox, Dp(68), Dp(32), Dp(150), Dp(54), cEdge
    Write1 mBox, Dp(68), Dp(58), "Left and right button", cSoft
    w = BarWide
    For k = 0 To 3
        y = Dp(84) + k * Dp(22)
        Write1 mBox, Dp(8), y + (Dp(22) - mBox.TextHeight("A")) \ 2, Choose(k + 1, "Red", "Green", "Blue", "Opacity"), cInk
        For x = 0 To w - 1
            c = With1(k, x * 255 \ (w - 1))
            If k = 3 Then
                c = Mix(c, AlphaOf(c), DotOf(IIf(((x \ Dp(5)) And 1) = 0, cCheck1, cCheck2)))
            End If
            mBox.Line (BarX + x, y + Dp(6))-(BarX + x, y + Dp(16)), ScreenOf(c)
        Next
        Edge mBox, BarX - 1, y + Dp(6) - 1, BarX + w + 1, y + Dp(16) + 1, cEdge
        x = BarX + PartNow(k) * (w - 1) \ 255
        Fill mBox, x - Dp(3), y + Dp(2), x + Dp(4), y + Dp(20), cInk
        Fill mBox, x - Dp(1), y + Dp(4), x + Dp(2), y + Dp(18), cPaper
        Write1 mBox, mBox.ScaleWidth - Dp(8) - mBox.TextWidth(CStr(PartNow(k))), y + (Dp(22) - mBox.TextHeight("A")) \ 2, CStr(PartNow(k)), cInk
    Next
    For k = 0 To 59
        ReadyAt k, x, y
        Fill mBox, x, y, x + Dp(18), y + Dp(18), ScreenOf(mReady(k))
        Edge mBox, x, y, x + Dp(18), y + Dp(18), cEdge
    Next
    mBox.Refresh
End Sub

Private Sub ReadyAt(ByVal Index As Long, ByRef X As Long, ByRef Y As Long)
    X = Dp(8) + (Index Mod 12) * (mBox.ScaleWidth - Dp(16)) \ 12
    Y = Dp(182) + (Index \ 12) * Dp(19)
End Sub

Private Sub Swatch(ByVal X As Long, ByVal Y As Long, ByVal C As Long)
    Dim i As Long, j As Long, s As Long
    s = Dp(8)
    For j = 0 To 3
        For i = 0 To 3
            Fill mBox, X + i * s, Y + j * s, X + i * s + s, Y + j * s + s, ScreenOf(Mix(C, AlphaOf(C), DotOf(IIf(((i + j) And 1) = 0, cCheck1, cCheck2))))
        Next
    Next
    Edge mBox, X - 1, Y - 1, X + 4 * s + 1, Y + 4 * s + 1, cSoft
End Sub

Private Sub Slide(ByVal X As Long)
    Dim v As Long
    v = (X - BarX) * 255 \ (BarWide - 1)
    If v < 0 Then v = 0
    If v > 255 Then v = 255
    Fore = With1(mHeld, v)
    RaiseEvent Changed
End Sub

Private Sub mBox_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim k As Long, i As Long, j As Long
    On Error GoTo Fault
    If Y >= Dp(84) And Y < Dp(172) And Button = 1 And X >= BarX - Dp(4) And X < BarX + BarWide + Dp(4) Then
        mHeld = (Y - Dp(84)) \ Dp(22)
        Slide X
        Exit Sub
    End If
    If Y >= Dp(32) And Y < Dp(77) And X >= Dp(8) And X < Dp(60) Then      ' a click on them exchanges the two
        k = Fore: Fore = Back: Back = k
        RaiseEvent Changed
        Exit Sub
    End If
    For k = 0 To 59
        ReadyAt k, i, j
        If X >= i And X < i + Dp(18) And Y >= j And Y < j + Dp(18) Then
            If Button = 2 Then Back = mReady(k) Else Fore = mReady(k)
            RaiseEvent Changed
            Exit Sub
        End If
    Next
    Exit Sub
Fault:
    Oops "ColorPane.MouseDown"
End Sub

Private Sub mBox_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error GoTo Fault
    If mHeld >= 0 And Button = 1 Then Slide X: Exit Sub
    If Y >= Dp(182) Then
        mBox.ToolTipText = "Left button: draws with the left. Right button: draws with the right."
    ElseIf Y < Dp(77) And X < Dp(60) Then
        mBox.ToolTipText = "Click to exchange the two colours"
    Else
        mBox.ToolTipText = ""
    End If
    Exit Sub
Fault:
    Oops "ColorPane.MouseMove"
End Sub

Private Sub mBox_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    mHeld = -1
End Sub
