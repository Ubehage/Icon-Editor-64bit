Attribute VB_Name = "IconFiles"
' Reading and writing icons (.ico), cursors (.cur) and animated cursors (.ani). Old files with few colours are read; what is written always
' has 32 bits a dot, and in icons an image of 256 dots is a PNG.
Option Explicit

Public Const docIcon As Long = 0
Public Const docCursor As Long = 1
Public Const docAnimated As Long = 2
Private Const ERR_FILE As Long = vbObjectError + 1000

Private Type Pile
    B() As Byte
    N As Long
End Type

Private mOld As Long             ' the fewest bits a dot that were read
Private mTurned As Boolean       ' there were dots that turn the screen around

' ---------------------------------------------------------------- reading

' Fails with an error whose text is for the user.
Public Function ReadDoc(ByVal Path As String) As IconDoc
    Dim b() As Byte, n As Long, f As Integer, d As IconDoc
    f = FreeFile
    Open Path For Binary Access Read As #f
    n = LOF(f)
    If n > 0 Then ReDim b(0 To n - 1): Get #f, , b
    Close #f
    Set d = DocOfBytes(b, n)
    d.Path = Path
    d.Title = NamePart(Path)
    Set ReadDoc = d
End Function

' The bytes of a file, N of them; the document has no name yet.
Public Function DocOfBytes(ByRef B() As Byte, ByVal N As Long) As IconDoc
    Dim d As IconDoc
    If N < 22 Then Bad "The file is too short for an icon or a cursor."
    Set d = New IconDoc
    mOld = 32: mTurned = False
    If Tag4(b, 0) = "RIFF" And Tag4(b, 8) = "ACON" Then
        d.Kind = docAnimated
        ReadAni b, n, d
    ElseIf Word(b, 0) = 0 And (Word(b, 2) = 1 Or Word(b, 2) = 2) Then
        d.Kind = IIf(Word(b, 2) = 1, docIcon, docCursor)
        d.Now1.Insert 0, ReadIcon(b, 0, n)
    Else
        Bad "The file is not an icon or a cursor."
    End If
    If mOld < 32 Then
        d.OldText = "This file is in an old format (" & DepthText(mOld) & "). It is saved in the new format, so Save asks for a name."
        If d.HasDoubles Then d.OldText = d.OldText & " Of each size, only the image with the most colours is saved, and those you change."
        If mTurned Then d.OldText = d.OldText & " Dots that turned the screen's colours around are black here."
    End If
    d.SizeAt = BestSize(d.Frame1)
    Set DocOfBytes = d
End Function

' A program or a library: BinaryIcons has what is in it.
Public Function IsProgram(ByVal Path As String) As Boolean
    Dim f As Integer, b(0 To 1) As Byte
    f = FreeFile
    Open Path For Binary Access Read As #f
    If LOF(f) >= 64 Then Get #f, 1, b
    Close #f
    IsProgram = b(0) = 77 And b(1) = 90
End Function

Private Sub Bad(ByVal Text As String)
    Err.Raise ERR_FILE, "IconFiles", Text
End Sub

Public Function DepthText(ByVal Bits As Long) As String
    Select Case Bits
    Case 1, 2, 4, 8: DepthText = 2 ^ Bits & " colours"
    Case Else: DepthText = Bits & "-bit"
    End Select
End Function

' The size to begin with: 48 if there is one, else the largest up to 64, else the first.
Private Function BestSize(ByVal F As AniFrame) As Long
    Dim k As Long, best As Long, w As Long
    For k = 0 To F.Count - 1
        w = F.Img(k).W
        If w = 48 Then BestSize = k: Exit Function
        If w <= 64 And w > best Then best = w: BestSize = k
    Next
End Function

' The icon or cursor file at Start of B, N bytes long.
Private Function ReadIcon(ByRef B() As Byte, ByVal Start As Long, ByVal N As Long) As AniFrame
    Dim count As Long, k As Long, e As Long, size As Long, at As Long, f As AniFrame, i As PicImage, why As String, cursor As Boolean
    If N < 22 Then Bad "An image list in the file is too short."
    cursor = Word(B, Start + 2) = 2
    count = Word(B, Start + 4)
    If count = 0 Then Bad "There are no images in the file."
    If 6 + count * 16 > N Then Bad "The file ends in the middle of its list of images."
    Set f = New AniFrame
    For k = 0 To count - 1
        e = Start + 6 + k * 16
        size = LongOf(B, e + 8): at = LongOf(B, e + 12)
        If size < 16 Or at < 6 + count * 16 Or size > N Or at > N - size Then Bad "Image " & k + 1 & " does not lie in the file."
        at = at + Start
        Set i = New PicImage
        If size > 8 And B(at) = 137 And B(at + 1) = 80 And B(at + 2) = 78 And B(at + 3) = 71 Then
            why = PngToImage(B, at, at + size, i)
            If why <> "" Then Bad "Image " & k + 1 & " " & why & "."
        Else
            ReadDib B, at, size, i, k + 1
        End If
        If cursor Then
            i.HotX = Word(B, e + 4): i.HotY = Word(B, e + 6)
            If i.HotX >= i.W Then i.HotX = i.W - 1
            If i.HotY >= i.H Then i.HotY = i.H - 1
        End If
        f.Add i
    Next
    Set ReadIcon = f
End Function

' A bitmap without a file's head: the colours, then the mask of what is transparent.
Private Sub ReadDib(ByRef B() As Byte, ByVal At As Long, ByVal Size As Long, ByVal Img As PicImage, ByVal Number As Long)
    Dim head As Long, w As Long, h As Long, bits As Long, used As Long, row As Long, maskRow As Long, x As Long, y As Long, o As Long, m As Long, k As Long, c As Long
    Dim start As Long, mask As Long, hasMask As Boolean, seen As Boolean, v As Long, hidden As Boolean
    head = LongOf(B, At)
    If head < 40 Or head > Size Then Bad "Image " & Number & " is of a kind that is not known."
    w = LongOf(B, At + 4): h = LongOf(B, At + 8) \ 2: bits = Word(B, At + 14): used = LongOf(B, At + 32)
    If w < 1 Or h < 1 Or w > 1024 Or h > 1024 Then Bad "Image " & Number & " has a size that is not possible."
    If LongOf(B, At + 16) <> 0 Then Bad "Image " & Number & " is packed in a way that is not known."
    Select Case bits
    Case 1, 4, 8: If used < 1 Or used > 2 ^ bits Then used = 2 ^ bits
    Case 16, 24, 32: used = 0
    Case Else: Bad "Image " & Number & " has " & bits & " bits a dot, which is not known."
    End Select
    If bits < mOld Then mOld = bits
    row = ((w * bits + 31) \ 32) * 4: maskRow = ((w + 31) \ 32) * 4
    start = At + head + used * 4
    mask = start + row * h
    If mask > At + Size Then Bad "Image " & Number & " is not complete."
    hasMask = mask + maskRow * h <= At + Size
    Img.Start w, h
    Img.Depth = bits
    If bits = 32 Then
        For o = start + 3 To mask - 1 Step 4
            If B(o) <> 0 Then seen = True: Exit For
        Next
    End If
    For y = 0 To h - 1
        o = start + row * (h - 1 - y)
        m = mask + maskRow * (h - 1 - y)
        For x = 0 To w - 1
            Select Case bits
            Case 1, 4, 8
                k = B(o + (x * bits) \ 8)
                If bits = 4 Then
                    If (x And 1) = 0 Then k = k \ 16 Else k = k And 15
                ElseIf bits = 1 Then
                    k = (k \ 2 ^ (7 - (x And 7))) And 1
                End If
                If k >= used Then k = 0
                k = At + head + k * 4
                c = Argb(255, B(k + 2), B(k + 1), B(k))
            Case 16
                v = Word(B, o + x * 2)
                c = Argb(255, ((v \ 1024) And 31) * 255 \ 31, ((v \ 32) And 31) * 255 \ 31, (v And 31) * 255 \ 31)
            Case 24
                k = o + x * 3
                c = Argb(255, B(k + 2), B(k + 1), B(k))
            Case Else
                k = o + x * 4
                c = Argb(IIf(seen, B(k + 3), 255), B(k + 2), B(k + 1), B(k))
            End Select
            If Not seen And hasMask Then
                hidden = ((B(m + x \ 8) \ 2 ^ (7 - (x And 7))) And 1) = 1
                If hidden Then
                    If (c And &HFFFFFF) = 0 Then c = 0 Else c = &HFF000000: mTurned = True
                End If
            End If
            Img.Dot(x, y) = c
        Next
    Next
End Sub

Private Sub ReadAni(ByRef B() As Byte, ByVal N As Long, ByVal D As IconDoc)
    Dim at As Long, size As Long, frames() As AniFrame, count As Long, pace As Long, steps As Long, rates As Long, seqs As Long, flags As Long, k As Long, i As Long, inner As Long, stop1 As Long, f As AniFrame, keep() As Byte, head As Boolean
    ReDim frames(0 To 63)
    pace = 5
    at = 12
    Do While at + 8 <= N
        size = LongOf(B, at + 4)
        If size > N - at - 8 Then size = N - at - 8
        Select Case Tag4(B, at)
        Case "anih"
            If size >= 36 Then steps = LongOf(B, at + 16): pace = LongOf(B, at + 36): flags = LongOf(B, at + 40): head = True
        Case "rate": rates = at
        Case "seq ": seqs = at
        Case "LIST"
            If size >= 4 And Tag4(B, at + 8) = "INFO" Then
                ReDim keep(0 To size + 7)
                For k = 0 To size + 7: keep(k) = B(at + k): Next
                D.Info = keep
            ElseIf size >= 4 And Tag4(B, at + 8) = "fram" Then
                If (flags And 1) = 0 And head Then Bad "The frames of this animated cursor are plain bitmaps, which is not known."
                inner = at + 12: stop1 = at + 8 + size
                Do While inner + 8 <= stop1
                    k = LongOf(B, inner + 4)
                    If k > stop1 - inner - 8 Then Bad "The file ends in the middle of a frame."
                    If Tag4(B, inner) = "icon" Then
                        If count > UBound(frames) Then ReDim Preserve frames(0 To count * 2)
                        Set frames(count) = ReadIcon(B, inner + 8, k)
                        count = count + 1
                    End If
                    inner = inner + 8 + k + (k And 1)
                Loop
            End If
        End Select
        at = at + 8 + size + (size And 1)
    Loop
    If count = 0 Then Bad "There are no frames in the file."
    If steps < 1 Or seqs = 0 Then steps = count
    If steps > 1000 Then Bad "The animation has more than 1000 steps."
    If pace < 1 Then pace = 1
    For k = 0 To steps - 1
        i = k
        If seqs > 0 Then If (k + 1) * 4 <= LongOf(B, seqs + 4) Then i = LongOf(B, seqs + 8 + k * 4)
        If i >= count Then Bad "The animation uses a frame that is not there."
        Set f = frames(i).Clone
        f.Ticks = pace
        If rates > 0 Then If (k + 1) * 4 <= LongOf(B, rates + 4) Then f.Ticks = LongOf(B, rates + 8 + k * 4)
        If f.Ticks < 1 Then f.Ticks = 1
        D.Now1.Insert k, f
    Next
End Sub

' ---------------------------------------------------------------- writing

' First everything beside the old file, then in its place: a failure leaves the old file as it was.
Public Sub WriteDoc(ByVal D As IconDoc, ByVal Path As String)
    Dim p As Pile, b() As Byte, k As Long, f As Integer, part As String
    ReDim p.B(0 To 65535)
    If D.Kind = docAnimated Then PutAni p, D Else PutIcon p, D.Frame1, D.Kind, D.Kind = docIcon
    ReDim b(0 To p.N - 1)
    For k = 0 To p.N - 1: b(k) = p.B(k): Next
    Path = RealPath(Path)
    part = Path & ".new"
    f = FreeFile
    Open part For Output As #f
    Close #f
    f = FreeFile
    Open part For Binary Access Write As #f
    Put #f, , b
    Close #f
    If Not PutInPlace(part, Path) Then
        Kill part
        Bad SYSTEM_NAME & " does not let the file be replaced."
    End If
End Sub

Private Sub PutIcon(ByRef P As Pile, ByVal F As AniFrame, ByVal Kind As Long, ByVal MayPng As Boolean)
    Dim k As Long, e As Long, i As PicImage, start As Long, from As Long, png() As Byte, j As Long
    start = P.N
    PutWord P, 0: PutWord P, IIf(Kind = docIcon, 1, 2): PutWord P, F.Count
    For k = 1 To F.Count * 4: PutLong P, 0: Next
    For k = 0 To F.Count - 1
        Set i = F.Img(k)
        from = P.N
        If MayPng And i.W >= 256 Then
            ImageToPng i, png
            For j = 0 To UBound(png): PutByte P, png(j): Next
        Else
            PutDib P, i
        End If
        e = start + 6 + k * 16
        P.B(e) = i.W And 255: P.B(e + 1) = i.H And 255
        If Kind = docIcon Then
            P.B(e + 4) = 1: P.B(e + 6) = 32
        Else
            P.B(e + 4) = i.HotX And 255: P.B(e + 5) = i.HotX \ 256: P.B(e + 6) = i.HotY And 255: P.B(e + 7) = i.HotY \ 256
        End If
        SetLong P, e + 8, P.N - from
        SetLong P, e + 12, from - start
    Next
End Sub

Private Sub PutDib(ByRef P As Pile, ByVal I As PicImage)
    Dim x As Long, y As Long, c As Long, k As Long, m As Long
    PutLong P, 40: PutLong P, I.W: PutLong P, I.H * 2: PutWord P, 1: PutWord P, 32
    PutLong P, 0: PutLong P, I.W * I.H * 4 + ((I.W + 31) \ 32) * 4 * I.H
    For k = 1 To 4: PutLong P, 0: Next
    For y = I.H - 1 To 0 Step -1
        For x = 0 To I.W - 1
            c = I.Dot(x, y)
            PutByte P, BlueOf(c): PutByte P, GreenOf(c): PutByte P, RedOf(c): PutByte P, AlphaOf(c)
        Next
    Next
    For y = I.H - 1 To 0 Step -1
        For x = 0 To ((I.W + 31) \ 32) * 32 - 1 Step 8
            m = 0
            For k = 0 To 7
                m = m * 2
                If x + k < I.W Then If AlphaOf(I.Dot(x + k, y)) = 0 Then m = m + 1
            Next
            PutByte P, m
        Next
    Next
End Sub

Private Sub PutAni(ByRef P As Pile, ByVal D As IconDoc)
    Dim k As Long, n As Long, list As Long, at As Long, same As Boolean, b() As Byte
    n = D.Now1.Count
    PutTag P, "RIFF": PutLong P, 0: PutTag P, "ACON"
    If Not IsEmpty(D.Info) Then
        b = D.Info
        For k = 0 To UBound(b): PutByte P, b(k): Next
        If (P.N And 1) = 1 Then PutByte P, 0
    End If
    PutTag P, "anih": PutLong P, 36: PutLong P, 36: PutLong P, n: PutLong P, n
    For k = 1 To 4: PutLong P, 0: Next
    PutLong P, D.Now1.Frames(0).Ticks: PutLong P, 1
    same = True
    For k = 1 To n - 1
        If D.Now1.Frames(k).Ticks <> D.Now1.Frames(0).Ticks Then same = False
    Next
    If Not same Then
        PutTag P, "rate": PutLong P, n * 4
        For k = 0 To n - 1: PutLong P, D.Now1.Frames(k).Ticks: Next
    End If
    PutTag P, "LIST": list = P.N: PutLong P, 0: PutTag P, "fram"
    For k = 0 To n - 1
        PutTag P, "icon": at = P.N: PutLong P, 0
        PutIcon P, D.Now1.Frames(k), docCursor, False
        SetLong P, at, P.N - at - 4
        If (P.N And 1) = 1 Then PutByte P, 0
    Next
    SetLong P, list, P.N - list - 4
    SetLong P, 4, P.N - 8
End Sub

' ---------------------------------------------------------------- bytes

Private Sub PutByte(ByRef P As Pile, ByVal Value As Long)
    If P.N > UBound(P.B) Then ReDim Preserve P.B(0 To P.N * 2 + 1)
    P.B(P.N) = Value
    P.N = P.N + 1
End Sub

Private Sub PutWord(ByRef P As Pile, ByVal Value As Long)
    PutByte P, Value And 255: PutByte P, (Value \ 256) And 255
End Sub

Private Sub PutLong(ByRef P As Pile, ByVal Value As Long)
    PutWord P, Value And &HFFFF&: PutWord P, (Value \ 65536) And &HFFFF&
End Sub

Private Sub SetLong(ByRef P As Pile, ByVal At As Long, ByVal Value As Long)
    P.B(At) = Value And 255: P.B(At + 1) = (Value \ 256) And 255: P.B(At + 2) = (Value \ 65536) And 255: P.B(At + 3) = (Value \ 16777216) And 255
End Sub

Private Sub PutTag(ByRef P As Pile, ByVal Text As String)
    Dim k As Long
    For k = 1 To 4: PutByte P, Asc(Mid$(Text, k, 1)): Next
End Sub

Private Function Tag4(ByRef B() As Byte, ByVal At As Long) As String
    Tag4 = Chr$(B(At)) & Chr$(B(At + 1)) & Chr$(B(At + 2)) & Chr$(B(At + 3))
End Function

Private Function Word(ByRef B() As Byte, ByVal At As Long) As Long
    Word = B(At) + B(At + 1) * 256&
End Function

' (what is beyond a Long becomes the largest Long: no size or place can be that)
Private Function LongOf(ByRef B() As Byte, ByVal At As Long) As Long
    If B(At + 3) > 127 Then LongOf = &H7FFFFFFF Else LongOf = Word(B, At) + B(At + 2) * 65536 + B(At + 3) * 16777216
End Function
