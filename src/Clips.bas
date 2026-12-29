Attribute VB_Name = "Clips"
' Images on the clipboard: as PNG, which keeps what is transparent, and as a bitmap for programs that know no PNG.
Option Explicit

#If Linux Then
' UBE's own Clipboard gives other programs a PNG without what is transparent. So the image is kept here too, for a paste in this program.
Private mOurs As PicImage, mShown As PicImage

Public Function ClipHasImage() As Boolean
    ClipHasImage = Clipboard.GetFormat(vbCFBitmap)
End Function

Public Sub ImageToClip(ByVal Img As PicImage, ByVal hWnd As LongPtr)
    Dim b() As Long, x As Long, y As Long, c As Long
    ReDim b(0 To Img.W * Img.H - 1)
    Set mShown = New PicImage
    mShown.Start Img.W, Img.H
    For y = 0 To Img.H - 1
        For x = 0 To Img.W - 1
            c = Mix(Img.Dot(x, y), AlphaOf(Img.Dot(x, y)), &HFFFFFFFF)
            b(y * Img.W + x) = c
            mShown.Dot(x, y) = c
        Next
    Next
    Set mOurs = Img.Clone
    Clipboard.Clear
    Clipboard.SetData PictureOfDots(Img.W, Img.H, b), vbCFBitmap
End Sub

' Nothing when there is no image, or none that can be read.
Public Function ImageOfClip(ByVal hWnd As LongPtr) As PicImage
    Dim p As StdPicture, path As String, f As Integer, b() As Byte, i As PicImage
    If Not ClipHasImage Then Exit Function
    Set p = Clipboard.GetData(vbCFBitmap)
    If p Is Nothing Then Exit Function
    p.KeepOriginalFormat = True               ' the bytes of the other program, with what is transparent
    path = TempFile(".clip")
    SavePicture p, path
    f = FreeFile
    Open path For Binary Access Read As #f
    ReDim b(0 To LOF(f) - 1)
    Get #f, , b
    Close #f
    Kill path
    Set i = New PicImage
    If b(0) = 137 Then
        If PngToImage(b, 0, UBound(b) + 1, i) <> "" Then Exit Function
    ElseIf b(0) = 66 And b(1) = 77 Then
        CopyMemory VarPtr(b(0)), VarPtr(b(14)), UBound(b) - 13
        If Not TakeDib(b, i) Then Exit Function
    Else
        Exit Function
    End If
    If IsShown(i) Then Set i = mOurs.Clone
    Set ImageOfClip = i
End Function

' True: it is what this program put there.
Private Function IsShown(ByVal Img As PicImage) As Boolean
    Dim x As Long, y As Long
    If mShown Is Nothing Then Exit Function
    If mShown.W <> Img.W Or mShown.H <> Img.H Then Exit Function
    For y = 0 To Img.H - 1
        For x = 0 To Img.W - 1
            If mShown.Dot(x, y) <> Img.Dot(x, y) Then Exit Function
        Next
    Next
    IsShown = True
End Function
#Else
Private Declare PtrSafe Function OpenClipboard Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function CloseClipboard Lib "user32" () As Long
Private Declare PtrSafe Function EmptyClipboard Lib "user32" () As Long
Private Declare PtrSafe Function SetClipboardData Lib "user32" (ByVal Format As Long, ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GetClipboardData Lib "user32" (ByVal Format As Long) As LongPtr
Private Declare PtrSafe Function IsClipboardFormatAvailable Lib "user32" (ByVal Format As Long) As Long
Private Declare PtrSafe Function RegisterClipboardFormatW Lib "user32" (ByVal Name As LongPtr) As Long
Private Declare PtrSafe Function GlobalAlloc Lib "kernel32" (ByVal Flags As Long, ByVal Size As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalFree Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalLock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalUnlock Lib "kernel32" (ByVal hMem As LongPtr) As Long
Private Declare PtrSafe Function GlobalSize Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Const CF_DIB As Long = 8

Private Function PngFormat() As Long
    PngFormat = RegisterClipboardFormatW(StrPtr("PNG"))
End Function

Public Function ClipHasImage() As Boolean
    ClipHasImage = IsClipboardFormatAvailable(PngFormat) <> 0 Or IsClipboardFormatAvailable(CF_DIB) <> 0
End Function

Public Sub ImageToClip(ByVal Img As PicImage, ByVal hWnd As LongPtr)
    Dim png() As Byte, dib() As Byte, x As Long, y As Long, o As Long, c As Long
    ImageToPng Img, png
    ' on white, for programs that do not look at the opacity
    ReDim dib(0 To 39 + Img.W * Img.H * 4)
    dib(0) = 40: PutLong dib, 4, Img.W: PutLong dib, 8, Img.H: dib(12) = 1: dib(14) = 32
    PutLong dib, 20, Img.W * Img.H * 4
    o = 40
    For y = Img.H - 1 To 0 Step -1
        For x = 0 To Img.W - 1
            c = Mix(Img.Dot(x, y), AlphaOf(Img.Dot(x, y)), &HFFFFFFFF)
            dib(o) = BlueOf(c): dib(o + 1) = GreenOf(c): dib(o + 2) = RedOf(c)
            o = o + 4
        Next
    Next
    If OpenClipboard(hWnd) = 0 Then Err.Raise vbObjectError + 1001, "Clips", "Another program is using the clipboard. Try again."
    EmptyClipboard
    PutBytes PngFormat, png
    PutBytes CF_DIB, dib
    CloseClipboard
End Sub

Private Sub PutLong(ByRef B() As Byte, ByVal At As Long, ByVal V As Long)
    B(At) = V And 255: B(At + 1) = (V \ 256) And 255: B(At + 2) = (V \ 65536) And 255: B(At + 3) = (V \ 16777216) And 255
End Sub

Private Sub PutBytes(ByVal Format1 As Long, ByRef B() As Byte)
    Dim h As LongPtr, p As LongPtr
    h = GlobalAlloc(2, UBound(B) + 1)
    If h = 0 Then Exit Sub
    p = GlobalLock(h)
    CopyMemory p, VarPtr(B(0)), UBound(B) + 1
    GlobalUnlock h
    If SetClipboardData(Format1, h) = 0 Then GlobalFree h
End Sub

Private Function GetBytes(ByVal Format1 As Long, ByRef B() As Byte) As Boolean
    Dim h As LongPtr, p As LongPtr, n As LongPtr
    h = GetClipboardData(Format1)
    If h = 0 Then Exit Function
    n = GlobalSize(h): p = GlobalLock(h)
    If p = 0 Then Exit Function
    If n > 0 And n < 500000000 Then
        ReDim B(0 To CLng(n) - 1)
        CopyMemory VarPtr(B(0)), p, n
        GetBytes = True
    End If
    GlobalUnlock h
End Function

' Nothing when there is no image, or none that can be read.
Public Function ImageOfClip(ByVal hWnd As LongPtr) As PicImage
    Dim png() As Byte, dib() As Byte, hasPng As Boolean, hasDib As Boolean, i As PicImage
    If OpenClipboard(hWnd) = 0 Then Err.Raise vbObjectError + 1001, "Clips", "Another program is using the clipboard. Try again."
    hasPng = GetBytes(PngFormat, png)
    hasDib = GetBytes(CF_DIB, dib)
    CloseClipboard
    Set i = New PicImage
    If hasPng Then If PngToImage(png, 0, UBound(png) + 1, i) = "" Then Set ImageOfClip = i: Exit Function
    If hasDib Then If TakeDib(dib, i) Then Set ImageOfClip = i
End Function
#End If

Private Function LongAt(ByRef B() As Byte, ByVal At As Long) As Long
    CopyMemory VarPtr(LongAt), VarPtr(B(At)), 4
End Function

Private Function TakeDib(ByRef B() As Byte, ByVal Img As PicImage) As Boolean
    Dim head As Long, w As Long, h As Long, bits As Long, pack As Long, used As Long, start As Long, row As Long, x As Long, y As Long, o As Long, k As Long, down1 As Boolean, v As Long
    If UBound(B) < 40 Then Exit Function
    head = LongAt(B, 0): w = LongAt(B, 4): h = LongAt(B, 8): bits = B(14): pack = LongAt(B, 16): used = LongAt(B, 32)
    down1 = h < 0: h = Abs(h)
    If head < 40 Or w < 1 Or h < 1 Or w > 8192 Or h > 8192 Then Exit Function
    If pack <> 0 And Not (pack = 3 And bits = 32) Then Exit Function
    Select Case bits
    Case 1, 4, 8: If used < 1 Or used > 2 ^ bits Then used = 2 ^ bits
    Case 16, 24, 32: used = 0
    Case Else: Exit Function
    End Select
    start = head + used * 4
    If pack = 3 And head = 40 Then start = start + 12
    row = ((w * bits + 31) \ 32) * 4
    If CDbl(start) + CDbl(row) * h > UBound(B) + 1 Then Exit Function
    Img.Start w, h
    For y = 0 To h - 1
        o = start + row * IIf(down1, y, h - 1 - y)
        For x = 0 To w - 1
            Select Case bits
            Case 1, 4, 8
                v = (B(o + (x * bits) \ 8) \ 2 ^ (8 - bits - ((x * bits) And 7))) And (2 ^ bits - 1)
                If v >= used Then v = 0
                k = head + v * 4
                Img.Dot(x, y) = Argb(255, B(k + 2), B(k + 1), B(k))
            Case 16
                v = B(o + x * 2) + B(o + x * 2 + 1) * 256&
                Img.Dot(x, y) = Argb(255, ((v \ 1024) And 31) * 255 \ 31, ((v \ 32) And 31) * 255 \ 31, (v And 31) * 255 \ 31)
            Case Else
                k = o + x * (bits \ 8)
                Img.Dot(x, y) = Argb(255, B(k + 2), B(k + 1), B(k))
            End Select
        Next
    Next
    TakeDib = True
End Function
