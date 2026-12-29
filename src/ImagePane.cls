VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ImagePane"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The images of the file, one for each size.
Option Explicit

Public Event Picked(ByVal Index As Long)
Public Event Asked(ByVal Key As String)
Private WithEvents mBox As PictureBox
Private mTop As Long             ' how far the list is scrolled
Private mHot As Long             ' an image, or -2 and -3 for the buttons

Public Sub Start(ByVal Box As PictureBox)
    Set mBox = Box
    mHot = -1
End Sub

Private Function ListEnd() As Long
    ListEnd = mBox.ScaleHeight - Dp(35)
End Function

' Brings the chosen image into view.
Public Sub Follow()
    Dim y As Long
    If Doc Is Nothing Then mTop = 0: Exit Sub
    y = Doc.SizeAt * Dp(56)
    If y < mTop Then mTop = y
    If y + Dp(56) - mTop > ListEnd - Dp(28) Then mTop = y + Dp(56) - (ListEnd - Dp(28))
    If mTop < 0 Then mTop = 0
End Sub

Public Sub Draw()
    Dim k As Long, y As Long, i As PicImage, c As Long, w As Long, s As String
    w = mBox.ScaleWidth
    Fill mBox, 0, 0, w, mBox.ScaleHeight, cPaper
    If Not Doc Is Nothing Then
        For k = 0 To Doc.Frame1.Count - 1
            y = Dp(28) + k * Dp(56) - mTop
            If y > -Dp(56) And y < ListEnd Then
                Set i = Doc.Frame1.Img(k)
                c = cPaper
                If k = Doc.SizeAt Then c = cChosen Else If k = mHot Then c = cHover
                Fill mBox, Dp(4), y, w - Dp(5), y + Dp(55), c
                If k = Doc.SizeAt Then Edge mBox, Dp(4), y, w - Dp(5), y + Dp(55), cNavy
                ShowImage mBox, Dp(9), y + Dp(3), Dp(57), y + Dp(51), i, Dp(48), c
                Write1 mBox, Dp(66), y + Dp(11), i.W & " x " & i.H, cInk
                s = DepthText(i.Depth)
                If i.Depth = 32 And i.W >= 256 And Doc.Kind = docIcon Then s = "PNG"
                Write1 mBox, Dp(66), y + Dp(27), s, cSoft
            End If
        Next
    End If
    Heading mBox, 0, "Images"
    Fill mBox, 0, ListEnd, w, mBox.ScaleHeight, cFace
    Fill mBox, 0, ListEnd, w, ListEnd + 1, cEdge
    k = 3
    If Not Doc Is Nothing Then k = 0
    Button1 mBox, Dp(4), ListEnd + Dp(5), w \ 2 - Dp(2), ListEnd + Dp(31), "Add...", IIf(k = 0 And mHot = -2, 1, k)
    If k = 0 Then If Doc.Frame1.Count < 2 Then k = 3
    Button1 mBox, w \ 2 + Dp(1), ListEnd + Dp(5), w - Dp(5), ListEnd + Dp(31), "Remove", IIf(k = 0 And mHot = -3, 1, k)
    Fill mBox, w - 1, 0, w, mBox.ScaleHeight, cEdge
    mBox.Refresh
End Sub

Private Function ThingAt(ByVal X As Long, ByVal Y As Long) As Long
    ThingAt = -1
    If Doc Is Nothing Or X < 0 Or X >= mBox.ScaleWidth Or Y < 0 Or Y >= mBox.ScaleHeight Then Exit Function
    If Y >= ListEnd + Dp(5) Then
        ThingAt = IIf(X < mBox.ScaleWidth \ 2, -2, -3)
    ElseIf Y >= Dp(28) And Y < ListEnd Then
        ThingAt = (Y - Dp(28) + mTop) \ Dp(56)
        If ThingAt >= Doc.Frame1.Count Then ThingAt = -1
    End If
End Function

Private Sub mBox_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim k As Long
    On Error GoTo Fault
    k = ThingAt(X, Y)
    If Button = 1 And k >= 0 Then RaiseEvent Picked(k)
    Exit Sub
Fault:
    Oops "ImagePane.MouseDown"
End Sub

Private Sub mBox_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error GoTo Fault
    If Button <> 1 Then Exit Sub
    Select Case ThingAt(X, Y)
    Case -2: RaiseEvent Asked("addsize")
    Case -3: If Doc.Frame1.Count > 1 Then RaiseEvent Asked("removesize")
    End Select
    Exit Sub
Fault:
    Oops "ImagePane.MouseUp"
End Sub

Private Sub mBox_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim k As Long
    k = ThingAt(X, Y)
    If k <> mHot Then mHot = k: Draw
End Sub

Private Sub mBox_MouseLeave()
    mHot = -1
    Draw
End Sub

Private Sub mBox_MouseWheel(Button As Integer, Shift As Integer, X As Single, Y As Single, Delta As Single)
    Dim most As Long
    If Doc Is Nothing Then Exit Sub
    most = Doc.Frame1.Count * Dp(56) - (ListEnd - Dp(28))
    mTop = mTop - Sgn(Delta) * Dp(56)
    If mTop > most Then mTop = most
    If mTop < 0 Then mTop = 0
    Draw
End Sub
