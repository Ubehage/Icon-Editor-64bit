VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "PicImage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' One image: its dots, and where it points when it is a cursor's. An image that is part of a document is not changed once an undo step has
' it: IconDoc.Own gives a copy to draw on.
Option Explicit

Public W As Long
Public H As Long
Public HotX As Long
Public HotY As Long
Public Depth As Long             ' bits a dot had in the file
Public Touched As Boolean        ' it was changed since it was read
Private mP() As Long
Private mSmall As PicImage       ' the last answer of Fitted
Private mSmallMost As Long

Public Sub Start(ByVal Wide As Long, ByVal High As Long)
    W = Wide: H = High: Depth = 32
    ReDim mP(0 To Wide * High - 1)
End Sub

Public Function Clone() As PicImage
    Dim c As PicImage, x As Long, y As Long
    Set c = New PicImage
    c.Start W, H
    For y = 0 To H - 1
        For x = 0 To W - 1: c.Dot(x, y) = mP(y * W + x): Next
    Next
    c.HotX = HotX: c.HotY = HotY: c.Depth = Depth: c.Touched = Touched
    Set Clone = c
End Function

' Outside of the image there is nothing, and nothing is kept there.
Public Property Get Dot(ByVal X As Long, ByVal Y As Long) As Long
    If X >= 0 And Y >= 0 And X < W And Y < H Then Dot = mP(Y * W + X)
End Property

Public Property Let Dot(ByVal X As Long, ByVal Y As Long, ByVal C As Long)
    If X < 0 Or Y < 0 Or X >= W Or Y >= H Then Exit Property
    mP(Y * W + X) = C
    If Not mSmall Is Nothing Then Set mSmall = Nothing
End Property

' Draws it on Buf (solid dots, Bw wide and Bh high) with its corner at X0, Y0; each dot Cell wide. Strength: 255 as it is, less is fainter.
Public Sub RenderTo(ByRef Buf() As Long, ByVal Bw As Long, ByVal Bh As Long, ByVal X0 As Long, ByVal Y0 As Long, ByVal Cell As Long, ByVal Strength As Long)
    Dim x As Long, y As Long, i As Long, j As Long, c As Long, a As Long, i0 As Long, i1 As Long, j0 As Long, j1 As Long
    For y = 0 To H - 1
        j0 = Y0 + y * Cell: j1 = j0 + Cell - 1
        If j0 < 0 Then j0 = 0
        If j1 >= Bh Then j1 = Bh - 1
        If j0 <= j1 Then
            For x = 0 To W - 1
                c = mP(y * W + x)
                a = AlphaOf(c) * Strength \ 255
                If a > 0 Then
                    i0 = X0 + x * Cell: i1 = i0 + Cell - 1
                    If i0 < 0 Then i0 = 0
                    If i1 >= Bw Then i1 = Bw - 1
                    For j = j0 To j1
                        For i = i0 To i1
                            If a = 255 Then Buf(j * Bw + i) = c Else Buf(j * Bw + i) = Mix(c, a, Buf(j * Bw + i))
                        Next
                    Next
                End If
            Next
        End If
    Next
End Sub

' The image itself, or a smaller one when it is larger than Most.
Public Function Fitted(ByVal Most As Long) As PicImage
    Dim big As Long
    big = IIf(W > H, W, H)
    If big <= Most Then Set Fitted = Me: Exit Function
    If mSmall Is Nothing Or mSmallMost <> Most Then
        Set mSmall = Scaled(IIf(W * Most \ big < 1, 1, W * Most \ big), IIf(H * Most \ big < 1, 1, H * Most \ big))
        mSmallMost = Most
    End If
    Set Fitted = mSmall
End Function

' In another size: each dot is the mean of what lies under it.
Public Function Scaled(ByVal Wide As Long, ByVal High As Long) As PicImage
    Dim q As PicImage, x As Long, y As Long, i As Long, j As Long, fx As Double, fy As Double, wx As Double, wy As Double, v As Double
    Dim a As Double, r As Double, g As Double, b As Double, c As Long, x0 As Double, x1 As Double, y0 As Double, y1 As Double
    Set q = New PicImage
    q.Start Wide, High
    fx = W / Wide: fy = H / High
    For y = 0 To High - 1
        y0 = y * fy: y1 = y0 + fy
        For x = 0 To Wide - 1
            x0 = x * fx: x1 = x0 + fx
            a = 0: r = 0: g = 0: b = 0
            For j = Int(y0) To H - 1
                If j >= y1 - 0.000001 Then Exit For
                wy = IIf(j + 1 < y1, j + 1, y1) - IIf(j > y0, j, y0)
                For i = Int(x0) To W - 1
                    If i >= x1 - 0.000001 Then Exit For
                    wx = IIf(i + 1 < x1, i + 1, x1) - IIf(i > x0, i, x0)
                    c = mP(j * W + i)
                    v = wx * wy * AlphaOf(c)
                    a = a + v: r = r + v * RedOf(c): g = g + v * GreenOf(c): b = b + v * BlueOf(c)
                Next
            Next
            If a > 0 Then q.Dot(x, y) = Argb(Whole(a / (fx * fy)), Whole(r / a), Whole(g / a), Whole(b / a))
        Next
    Next
    q.HotX = Int(HotX * Wide / W): q.HotY = Int(HotY * High / H)
    Set Scaled = q
End Function

Private Function Whole(ByVal V As Double) As Long
    Whole = Int(V + 0.5)
    If Whole > 255 Then Whole = 255
End Function

' "h": left becomes right; "v": top becomes bottom; "r": turned to the right; "l": to the left.
Public Function Turned(ByVal How As String) As PicImage
    Dim q As PicImage, x As Long, y As Long, i As Long, j As Long
    Set q = New PicImage
    If How = "r" Or How = "l" Then q.Start H, W Else q.Start W, H
    For y = 0 To H - 1
        For x = 0 To W - 1
            TurnAt How, x, y, i, j
            q.Dot(i, j) = mP(y * W + x)
        Next
    Next
    TurnAt How, HotX, HotY, i, j
    q.HotX = i: q.HotY = j: q.Touched = True
    Set Turned = q
End Function

Private Sub TurnAt(ByVal How As String, ByVal X As Long, ByVal Y As Long, ByRef I As Long, ByRef J As Long)
    Select Case How
    Case "h": I = W - 1 - X: J = Y
    Case "v": I = X: J = H - 1 - Y
    Case "r": I = H - 1 - Y: J = X
    Case Else: I = Y: J = W - 1 - X
    End Select
End Sub

Public Function Part(ByVal X As Long, ByVal Y As Long, ByVal Wide As Long, ByVal High As Long) As PicImage
    Dim q As PicImage, i As Long, j As Long
    Set q = New PicImage
    q.Start Wide, High
    For j = 0 To High - 1
        For i = 0 To Wide - 1: q.Dot(i, j) = Dot(X + i, Y + j): Next
    Next
    Set Part = q
End Function

Public Sub Wipe(ByVal X As Long, ByVal Y As Long, ByVal Wide As Long, ByVal High As Long)
    Dim i As Long, j As Long
    For j = Y To Y + High - 1
        For i = X To X + Wide - 1: Dot(i, j) = 0: Next
    Next
End Sub

' Lays Other over this one.
Public Sub Lay(ByVal Other As PicImage, ByVal X As Long, ByVal Y As Long)
    Dim i As Long, j As Long
    For j = 0 To Other.H - 1
        For i = 0 To Other.W - 1: Dot(X + i, Y + j) = Over(Other.Dot(i, j), Dot(X + i, Y + j)): Next
    Next
End Sub
