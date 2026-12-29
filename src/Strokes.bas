Attribute VB_Name = "Strokes"
' Drawing on the picture boxes that the panes are made of. All places are in points of the screen.
Option Explicit

#If Linux Then
#Else
Private Declare PtrSafe Function SetDIBitsToDevice Lib "gdi32" (ByVal hDC As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, _
    ByVal FromX As Long, ByVal FromY As Long, ByVal First As Long, ByVal Lines As Long, ByVal Bits As LongPtr, ByVal Info As LongPtr, ByVal Usage As Long) As Long
#End If

Public Sub Fill(ByVal P As PictureBox, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Color As Long)
    If X2 > X1 And Y2 > Y1 Then P.Line (X1, Y1)-(X2 - 1, Y2 - 1), Color, BF
End Sub

Public Sub Edge(ByVal P As PictureBox, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Color As Long)
    P.Line (X1, Y1)-(X2 - 1, Y2 - 1), Color, B
End Sub

Public Sub Write1(ByVal P As PictureBox, ByVal X As Long, ByVal Y As Long, ByVal Text As String, ByVal Color As Long)
    P.CurrentX = X: P.CurrentY = Y
    P.ForeColor = Color
    P.Print Text;
End Sub

Public Sub WriteMid(ByVal P As PictureBox, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Text As String, ByVal Color As Long)
    Write1 P, X1 + (X2 - X1 - P.TextWidth(Text)) \ 2, Y1 + (Y2 - Y1 - P.TextHeight("A")) \ 2, Text, Color
End Sub

Public Function Fitting(ByVal P As PictureBox, ByVal Text As String, ByVal Wide As Long) As String
    Dim n As Long
    Fitting = Text
    If P.TextWidth(Text) <= Wide Then Exit Function
    For n = Len(Text) - 1 To 1 Step -1
        If P.TextWidth(Left$(Text, n) & "...") <= Wide Then Fitting = Left$(Text, n) & "...": Exit Function
    Next
    Fitting = ""
End Function

' The heading of a pane; gives where what comes after it begins.
Public Function Heading(ByVal P As PictureBox, ByVal Y As Long, ByVal Text As String) As Long
    Fill P, 0, Y, P.ScaleWidth, Y + Dp(24), cHeading
    P.FontBold = True
    Write1 P, Dp(8), Y + (Dp(24) - P.TextHeight("A")) \ 2, Text, cInk
    P.FontBold = False
    Heading = Y + Dp(24)
End Function

' A button with a text. Look: 0 usual, 1 the mouse is on it, 2 chosen, 3 not possible now.
Public Sub Button1(ByVal P As PictureBox, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Text As String, ByVal Look As Long)
    Fill P, X1, Y1, X2, Y2, Choose(Look + 1, cPaper, cHover, cChosen, cFace)
    Edge P, X1, Y1, X2, Y2, IIf(Look = 2, cNavy, cEdge)
    WriteMid P, X1, Y1, X2, Y2, Text, IIf(Look = 3, cThumb, cInk)
End Sub

' Solid dots (Colors.bas), W wide, to the picture box.
#If Linux Then
Public Sub ShowDots(ByVal P As PictureBox, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByRef Dots() As Long)
    If W < 1 Or H < 1 Then Exit Sub
    P.PaintPicture PictureOfDots(W, H, Dots), X, Y, W, H
End Sub

' UBE has no other way to a picture than a file; this one is in memory.
Public Function PictureOfDots(ByVal W As Long, ByVal H As Long, ByRef Dots() As Long) As StdPicture
    Dim b() As Byte, head(0 To 12) As Long, f As Integer, path As String
    ReDim b(0 To 53 + W * H * 4)
    b(0) = 66: b(1) = 77                      ' BM, and what comes after it
    head(0) = 54 + W * H * 4: head(2) = 54: head(3) = 40: head(4) = W: head(5) = -H: head(6) = &H200001
    CopyMemory VarPtr(b(2)), VarPtr(head(0)), 52
    CopyMemory VarPtr(b(54)), VarPtr(Dots(0)), W * H * 4
    path = TempFile(".bmp")
    f = FreeFile
    Open path For Binary Access Write As #f
    Put #f, , b
    Close #f
    Set PictureOfDots = LoadPicture(path)
    Kill path
End Function
#Else
Public Sub ShowDots(ByVal P As PictureBox, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByRef Dots() As Long)
    Dim head(0 To 9) As Long
    If W < 1 Or H < 1 Then Exit Sub
    head(0) = 40: head(1) = W: head(2) = -H: head(3) = &H200001
    SetDIBitsToDevice P.hDC, X, Y, W, H, 0, 0, 0, H, VarPtr(Dots(0)), VarPtr(head(0)), 0
End Sub
#End If

' An image in the middle of a place that is of one colour, not larger than Most.
Public Sub ShowImage(ByVal P As PictureBox, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Img As PicImage, ByVal Most As Long, ByVal Color As Long)
    Dim i As PicImage, b() As Long, k As Long, c As Long
    Set i = Img.Fitted(Most)
    ReDim b(0 To i.W * i.H - 1)
    c = DotOf(Color)
    For k = 0 To UBound(b): b(k) = c: Next
    i.RenderTo b, i.W, i.H, 0, 0, 1, 255
    ShowDots P, X1 + (X2 - X1 - i.W) \ 2, Y1 + (Y2 - Y1 - i.H) \ 2, i.W, i.H, b
End Sub

' An icon of Theme.IconOf, all in one colour when Tint is not -1.
Public Sub DrawIcon(ByVal P As PictureBox, ByVal Name As String, ByVal X As Long, ByVal Y As Long, ByVal Tint As Long)
    Dim w() As String, v() As String, k As Long, i As Long, n(0 To 3) As Long, c As Long, d As Long
    w = Split(IconOf(Name), " ")
    c = IIf(Tint = -1, cInk, Tint)
    For k = 0 To UBound(w)
        v = Split(Mid$(w(k), 2) & ",0,0,0", ",")
        For i = 0 To 3: n(i) = Dp(Val(v(i))): Next
        Select Case Left$(w(k), 1)
        Case "#": If Tint = -1 Then c = IconTint(Val(v(0)))
        Case "l": P.Line (X + n(0), Y + n(1))-(X + n(2), Y + n(3)), c: P.PSet (X + n(2), Y + n(3)), c
        Case "b": P.Line (X + n(0), Y + n(1))-(X + n(2), Y + n(3)), c, B
        Case "f": Fill P, X + n(0), Y + n(1), X + n(2) + 1, Y + n(3) + 1, c
        Case "c": P.FillStyle = 1: P.Circle (X + n(0), Y + n(1)), n(2), c
        Case "t"
            d = (n(2) - n(1)) \ 2
            For i = 0 To d
                Fill P, X + n(0) + i, Y + n(1) + i, X + n(0) + i + 1, Y + n(2) - i + 1, c
            Next
        End Select
    Next
End Sub

' Gives a dialog the letters of the window.
Public Sub DressForm(ByVal F As Form)
    Dim c As Control
    For Each c In F.Controls
        c.Font.Name = UI_FACE: c.Font.Size = UI_POINTS
    Next
End Sub

' Gives a picture box the letters of the window.
Public Sub Dress(ByVal P As PictureBox)
    P.Font.Name = UI_FACE: P.Font.Size = UI_POINTS
    P.BackColor = cPaper
End Sub
