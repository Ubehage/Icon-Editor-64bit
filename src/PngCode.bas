Attribute VB_Name = "PngCode"
' Reading and writing PNG images. The code is that of UBE's compiler (compiler/IconFile.bas, MIT License).
Option Explicit

' Bytes that are written.
Private Type Bytes
    B() As Byte
    N As Long
End Type

' Dots from the top left on, four bytes each: red, green, blue, opacity.
Private Type Picture4
    B() As Byte
    W As Long
    H As Long
End Type

' The bits of a deflated stream.
Private Type Inflow
    B() As Byte
    At As Long
    Last As Long
    Bits As Long
    Have As Long
    Bad As Boolean
End Type

Private Type Tree
    Count(0 To 15) As Long
    Symbol(0 To 319) As Long
End Type

Private Type Outflow
    Out As Bytes
    Bits As Long
    Have As Long
End Type

Private Const MOST_WIDE As Long = 8192

' The PNG image at Start of B, of which N bytes are used. Gives "" or what is wrong with it.
Public Function PngToImage(ByRef B() As Byte, ByVal Start As Long, ByVal N As Long, ByVal Img As PicImage) As String
    Dim p As Picture4, x As Long, y As Long, o As Long
    PngToImage = ReadPng(B, Start, N, p)
    If PngToImage <> "" Then Exit Function
    Img.Start p.W, p.H
    For y = 0 To p.H - 1
        For x = 0 To p.W - 1
            Img.Dot(x, y) = Argb(p.B(o + 3), p.B(o), p.B(o + 1), p.B(o + 2))
            o = o + 4
        Next
    Next
End Function

' Img as a PNG file; Out has exactly its bytes.
Public Sub ImageToPng(ByVal Img As PicImage, ByRef Out() As Byte)
    Dim q As Picture4, z As Bytes, x As Long, y As Long, o As Long, c As Long
    q.W = Img.W: q.H = Img.H
    ReDim q.B(0 To q.W * q.H * 4 - 1)
    For y = 0 To q.H - 1
        For x = 0 To q.W - 1
            c = Img.Dot(x, y)
            q.B(o) = RedOf(c): q.B(o + 1) = GreenOf(c): q.B(o + 2) = BlueOf(c): q.B(o + 3) = AlphaOf(c)
            o = o + 4
        Next
    Next
    ReDim z.B(0 To 1023)
    WritePng q, z
    ReDim Out(0 To z.N - 1)
    For o = 0 To z.N - 1: Out(o) = z.B(o): Next
End Sub

' ---------------------------------------------------------------- PNG

Private Function ReadPng(ByRef B() As Byte, ByVal Start As Long, ByVal N As Long, ByRef P As Picture4) As String
    Dim at As Long, size As Long, kind As Long, depth As Long, color As Long, laced As Boolean, f As Inflow, k As Long, pal(0 To 1023) As Byte, colors As Long, see(0 To 5) As Long, hasSee As Boolean
    Dim raw As Bytes, need As Double, pass As Long, from As Long, x0 As Long, y0 As Long, dx As Long, dy As Long, channels As Long, w As Long, h As Long
    ReadPng = "is a broken PNG file"
    If N - Start < 45 Then Exit Function
    If Big(B, Start + 12) <> &H49484452 Then Exit Function               ' IHDR
    P.W = Big(B, Start + 16): P.H = Big(B, Start + 20)
    depth = B(Start + 24): color = B(Start + 25): laced = B(Start + 28) = 1
    If P.W < 1 Or P.H < 1 Then Exit Function
    If P.W > MOST_WIDE Or P.H > MOST_WIDE Then ReadPng = "is larger than " & MOST_WIDE & " pixels": Exit Function
    Select Case color
    Case 0: channels = 1
    Case 2: channels = 3
    Case 3: channels = 1
    Case 4: channels = 2
    Case 6: channels = 4
    Case Else: Exit Function
    End Select
    If InStr(" 1 2 4 8 16 ", " " & depth & " ") = 0 Then Exit Function
    If depth < 8 And channels > 1 Then Exit Function
    ReDim f.B(0 To N - Start)
    For k = 0 To 255: pal(k * 4 + 3) = 255: Next
    at = Start + 33
    Do While at + 12 <= N
        size = Big(B, at)
        If size < 0 Or size > N - at - 12 Then Exit Function
        kind = Big(B, at + 4)
        Select Case kind
        Case &H504C5445                                                  ' PLTE
            For k = 0 To size \ 3 - 1
                If k > 255 Then Exit For
                pal(k * 4) = B(at + 8 + k * 3): pal(k * 4 + 1) = B(at + 9 + k * 3): pal(k * 4 + 2) = B(at + 10 + k * 3)
                colors = k + 1
            Next
        Case &H74524E53                                                  ' tRNS
            If color = 3 Then
                For k = 0 To size - 1
                    If k < 256 Then pal(k * 4 + 3) = B(at + 8 + k)
                Next
            ElseIf size >= channels * 2 And channels <> 2 And channels <> 4 Then
                hasSee = True
                For k = 0 To channels - 1: see(k) = B(at + 8 + k * 2) * 256& + B(at + 9 + k * 2): Next
            End If
        Case &H49444154                                                  ' IDAT
            For k = at + 8 To at + 7 + size
                f.B(f.Last) = B(k): f.Last = f.Last + 1
            Next
        Case &H49454E44: Exit Do                                         ' IEND
        End Select
        at = at + 12 + size
    Loop
    If f.Last < 3 Or (color = 3 And colors = 0) Then Exit Function
    ' how much the picture is, before it is taken apart
    For pass = 0 To IIf(laced, 6, 0)
        PassOf laced, pass, x0, y0, dx, dy
        w = (P.W - x0 + dx - 1) \ dx: h = (P.H - y0 + dy - 1) \ dy
        If w > 0 And h > 0 Then need = need + (Int((CDbl(w) * depth * channels + 7) / 8) + 1) * h
    Next
    If need > 600000000 Then ReadPng = "is too large": Exit Function
    ReDim raw.B(0 To CLng(need))
    f.At = 2
    Inflate f, raw, CLng(need)
    If f.Bad Or raw.N < need Then Exit Function
    ReDim P.B(0 To P.W * P.H * 4 - 1)
    For pass = 0 To IIf(laced, 6, 0)
        PassOf laced, pass, x0, y0, dx, dy
        w = (P.W - x0 + dx - 1) \ dx: h = (P.H - y0 + dy - 1) \ dy
        If w > 0 And h > 0 Then TakePass raw.B, from, w, h, depth, color, channels, pal, see, hasSee, P, x0, y0, dx, dy
    Next
    ReadPng = ""
End Function

' Of a PNG in seven passes (Adam7), which dots pass Pass has.
Private Sub PassOf(ByVal Laced As Boolean, ByVal Pass As Long, ByRef X0 As Long, ByRef Y0 As Long, ByRef Dx As Long, ByRef Dy As Long)
    X0 = 0: Y0 = 0: Dx = 1: Dy = 1
    If Not Laced Then Exit Sub
    X0 = Val(Mid$("0402010", Pass + 1, 1)): Y0 = Val(Mid$("0040201", Pass + 1, 1))
    Dx = Val(Mid$("8844221", Pass + 1, 1)): Dy = Val(Mid$("8884422", Pass + 1, 1))
End Sub

Private Sub TakePass(ByRef R() As Byte, ByRef From As Long, ByVal W As Long, ByVal H As Long, ByVal Depth As Long, ByVal Color As Long, ByVal Channels As Long, _
    ByRef Pal() As Byte, ByRef See() As Long, ByVal HasSee As Boolean, ByRef P As Picture4, ByVal X0 As Long, ByVal Y0 As Long, ByVal Dx As Long, ByVal Dy As Long)
    Dim row As Long, unit As Long, x As Long, y As Long, k As Long, a As Long, u As Long, c As Long, o As Long, v(0 To 3) As Long, i As Long, most As Long, same As Boolean, how As Long, d As Long
    row = (W * Depth * Channels + 7) \ 8
    unit = (Depth * Channels + 7) \ 8
    most = 1
    For k = 1 To IIf(Depth < 8, Depth, 0): most = most * 2: Next
    most = most - 1
    For y = 0 To H - 1
        how = R(From)
        From = From + 1
        For k = 0 To row - 1
            a = 0: u = 0: c = 0
            If k >= unit Then a = R(From + k - unit)
            If y > 0 Then u = R(From + k - row - 1): If k >= unit Then c = R(From + k - row - 1 - unit)
            Select Case how
            Case 1: d = a
            Case 2: d = u
            Case 3: d = (a + u) \ 2
            Case 4: d = Paeth(a, u, c)
            Case Else: d = 0
            End Select
            R(From + k) = (R(From + k) + d) And 255
        Next
        For x = 0 To W - 1
            For i = 0 To Channels - 1
                k = x * Channels + i
                If Depth = 16 Then
                    v(i) = R(From + k * 2) * 256& + R(From + k * 2 + 1)
                ElseIf Depth = 8 Then
                    v(i) = R(From + k)
                Else
                    v(i) = (R(From + (k * Depth) \ 8) \ 2 ^ (8 - Depth - ((k * Depth) And 7))) And most
                End If
            Next
            o = ((Y0 + y * Dy) * P.W + X0 + x * Dx) * 4
            If Color = 3 Then
                For i = 0 To 3: P.B(o + i) = Pal(v(0) * 4 + i): Next
            Else
                same = HasSee
                If same Then
                    For i = 0 To Channels - 1
                        If v(i) <> See(i) Then same = False
                    Next
                End If
                For i = 0 To Channels - 1
                    If Depth = 16 Then v(i) = v(i) \ 256 Else If Depth < 8 Then v(i) = v(i) * 255 \ most
                Next
                If Channels < 3 Then v(3) = IIf(Channels = 2, v(1), 255): v(1) = v(0): v(2) = v(0) Else If Channels = 3 Then v(3) = 255
                If same Then v(3) = 0
                For i = 0 To 3: P.B(o + i) = v(i): Next
            End If
        Next
        From = From + row
    Next
End Sub

' PNG's guess at a byte from those to the left (A), above (B) and above that one (C).
Private Function Paeth(ByVal A As Long, ByVal B As Long, ByVal C As Long) As Long
    Dim pa As Long, pb As Long, pc As Long
    pa = Abs(B - C): pb = Abs(A - C): pc = Abs(A + B - 2 * C)
    If pa <= pb And pa <= pc Then
        Paeth = A
    ElseIf pb <= pc Then
        Paeth = B
    Else
        Paeth = C
    End If
End Function

' ---------------------------------------------------------------- deflate, reading

Private Function Take(ByRef F As Inflow, ByVal Count As Long) As Long
    Dim p As Long
    Do While F.Have < Count
        If F.At >= F.Last Then F.Bad = True: Exit Function
        F.Bits = F.Bits + F.B(F.At) * PowerOf(F.Have)
        F.At = F.At + 1
        F.Have = F.Have + 8
    Loop
    p = PowerOf(Count)
    Take = F.Bits And (p - 1)
    F.Bits = F.Bits \ p
    F.Have = F.Have - Count
End Function

Private Function PowerOf(ByVal K As Long) As Long
    PowerOf = 2 ^ K
End Function

' The codes for N symbols, of the lengths in Size from First on.
Private Sub Plant(ByRef T As Tree, ByRef Size() As Long, ByVal First As Long, ByVal N As Long)
    Dim k As Long, at(0 To 15) As Long
    For k = 0 To 15: T.Count(k) = 0: Next
    For k = 0 To N - 1: T.Count(Size(First + k)) = T.Count(Size(First + k)) + 1: Next
    For k = 1 To 14: at(k + 1) = at(k) + T.Count(k): Next
    For k = 0 To N - 1
        If Size(First + k) > 0 Then T.Symbol(at(Size(First + k))) = k: at(Size(First + k)) = at(Size(First + k)) + 1
    Next
End Sub

Private Function Pick(ByRef F As Inflow, ByRef T As Tree) As Long
    Dim k As Long, code As Long, first As Long, index As Long
    For k = 1 To 15
        If F.Have = 0 Then
            If F.At >= F.Last Then F.Bad = True: Exit Function
            F.Bits = F.B(F.At): F.At = F.At + 1: F.Have = 8
        End If
        code = code * 2 + (F.Bits And 1)
        F.Bits = F.Bits \ 2
        F.Have = F.Have - 1
        first = first * 2
        If code - first < T.Count(k) Then Pick = T.Symbol(index + code - first): Exit Function
        index = index + T.Count(k)
        first = first + T.Count(k)
    Next
    F.Bad = True
End Function

' Unpacks F into Out, at most Most bytes.
Private Sub Inflate(ByRef F As Inflow, ByRef Out As Bytes, ByVal Most As Long)
    Dim last As Long, kind As Long, size(0 To 319) As Long, k As Long, n As Long, a As Long, b As Long, c As Long, s As Long, r As Long, was As Long, words As Tree, far As Tree
    Do
        last = Take(F, 1): kind = Take(F, 2)
        If F.Bad Then Exit Sub
        If kind = 0 Then
            F.Bits = 0: F.Have = 0                 ' (never a whole byte more was read)
            If F.At + 4 > F.Last Then F.Bad = True: Exit Sub
            n = Word(F.B, F.At)
            F.At = F.At + 4
            If F.At + n > F.Last Then F.Bad = True: Exit Sub
            For k = 0 To n - 1
                If Out.N >= Most Then Exit Sub
                Out.B(Out.N) = F.B(F.At + k): Out.N = Out.N + 1
            Next
            F.At = F.At + n
        ElseIf kind = 3 Then
            F.Bad = True: Exit Sub
        Else
            If kind = 1 Then
                For k = 0 To 287: size(k) = 8 - (k > 143 And k < 256) + (k > 255 And k < 280): Next
                Plant words, size, 0, 288
                For k = 0 To 29: size(k) = 5: Next
                Plant far, size, 0, 30
            Else
                a = Take(F, 5) + 257: b = Take(F, 5) + 1: c = Take(F, 4) + 4
                If a > 286 Then F.Bad = True: Exit Sub
                For k = 0 To 18: size(k) = 0: Next
                For k = 0 To c - 1: size(OrderOf(k)) = Take(F, 3): Next
                Plant words, size, 0, 19
                k = 0: was = 0
                Do While k < a + b
                    s = Pick(F, words)
                    If F.Bad Then Exit Sub
                    n = 1
                    Select Case s
                    Case 16: n = 3 + Take(F, 2): s = was
                    Case 17: n = 3 + Take(F, 3): s = 0
                    Case 18: n = 11 + Take(F, 7): s = 0
                    End Select
                    If k + n > a + b Then F.Bad = True: Exit Sub
                    was = s
                    For n = n To 1 Step -1: size(k) = s: k = k + 1: Next
                Loop
                Plant words, size, 0, a
                Plant far, size, a, b
            End If
            Do
                s = Pick(F, words)
                If F.Bad Or Out.N >= Most And s <> 256 Then Exit Sub
                If s < 256 Then
                    Out.B(Out.N) = s: Out.N = Out.N + 1
                ElseIf s = 256 Then
                    Exit Do
                Else
                    If s > 285 Then F.Bad = True: Exit Sub
                    LengthBase s - 257, n, k
                    n = n + Take(F, k)
                    s = Pick(F, far)
                    If s > 29 Then F.Bad = True: Exit Sub
                    DistanceBase s, r, k
                    r = r + Take(F, k)
                    If F.Bad Or r > Out.N Then F.Bad = True: Exit Sub
                    If n > Most - Out.N Then n = Most - Out.N
                    For n = n To 1 Step -1: Out.B(Out.N) = Out.B(Out.N - r): Out.N = Out.N + 1: Next
                End If
            Loop
        End If
    Loop Until last = 1
End Sub

Private Function OrderOf(ByVal K As Long) As Long
    OrderOf = Choose(K + 1, 16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15)
End Function

' Of length code K (0 to 28) the shortest length and how many bits follow.
Private Sub LengthBase(ByVal K As Long, ByRef Base As Long, ByRef Extra As Long)
    If K < 8 Then Base = K + 3: Extra = 0: Exit Sub
    If K = 28 Then Base = 258: Extra = 0: Exit Sub
    Extra = K \ 4 - 1
    Base = (4 + (K And 3)) * PowerOf(Extra) + 3
End Sub

Private Sub DistanceBase(ByVal K As Long, ByRef Base As Long, ByRef Extra As Long)
    If K < 4 Then Base = K + 1: Extra = 0: Exit Sub
    Extra = K \ 2 - 1
    Base = (2 + (K And 1)) * PowerOf(Extra) + 1
End Sub

' ---------------------------------------------------------------- PNG, writing

Private Sub WritePng(ByRef Q As Picture4, ByRef Out As Bytes)
    Dim raw As Bytes, z As Bytes, h As Bytes, x As Long, y As Long, k As Long, how As Long, best As Long, least As Long, sum As Long, v As Long, row As Long
    Dim a As Long, b As Long
    row = Q.W * 4
    ReDim raw.B(0 To (row + 1) * Q.H)
    ' of each row the kind that leaves the smallest numbers
    For y = 0 To Q.H - 1
        best = 0: least = &H7FFFFFFF
        For how = 0 To 4
            sum = 0
            For x = 0 To row - 1
                v = Left5(Q, x, y, how, row)
                sum = sum + IIf(v < 128, v, 256 - v)
            Next
            If sum < least Then least = sum: best = how
        Next
        PutByte raw, best
        For x = 0 To row - 1: PutByte raw, Left5(Q, x, y, best, row): Next
    Next
    PutBig Out, &H89504E47: PutBig Out, &HD0A1A0A
    ReDim h.B(0 To 15)
    PutBig h, Q.W: PutBig h, Q.H
    PutByte h, 8: PutByte h, 6: PutByte h, 0: PutByte h, 0: PutByte h, 0
    PutChunk Out, &H49484452, h
    ReDim z.B(0 To raw.N \ 2 + 100)
    PutByte z, 120: PutByte z, 218
    Deflate raw, z
    a = 1
    For k = 0 To raw.N - 1
        a = (a + raw.B(k)) Mod 65521
        b = (b + a) Mod 65521
    Next
    PutByte z, b \ 256: PutByte z, b And 255: PutByte z, a \ 256: PutByte z, a And 255
    PutChunk Out, &H49444154, z
    h.N = 0
    PutChunk Out, &H49454E44, h
End Sub

' What is left of byte X of row Y, with PNG's kind How taken from it.
Private Function Left5(ByRef Q As Picture4, ByVal X As Long, ByVal Y As Long, ByVal How As Long, ByVal Row As Long) As Long
    Dim a As Long, b As Long, c As Long, at As Long
    at = Y * Row + X
    If X > 3 Then a = Q.B(at - 4)
    If Y > 0 Then b = Q.B(at - Row): If X > 3 Then c = Q.B(at - Row - 4)
    Select Case How
    Case 1: b = a
    Case 2
    Case 3: b = (a + b) \ 2
    Case 4: b = Paeth(a, b, c)
    Case Else: b = 0
    End Select
    Left5 = (Q.B(at) - b) And 255
End Function

Private Sub PutChunk(ByRef Out As Bytes, ByVal Kind As Long, ByRef Data As Bytes)
    Dim k As Long, start As Long, c As Long, table(0 To 255) As Long, i As Long
    For k = 0 To 255
        c = k
        For i = 1 To 8
            If (c And 1) <> 0 Then c = (((c And &HFFFFFFFE) \ 2) And &H7FFFFFFF) Xor &HEDB88320 Else c = ((c And &HFFFFFFFE) \ 2) And &H7FFFFFFF
        Next
        table(k) = c
    Next
    PutBig Out, Data.N
    start = Out.N
    PutBig Out, Kind
    For k = 0 To Data.N - 1: PutByte Out, Data.B(k): Next
    c = -1
    For k = start To Out.N - 1
        c = table((c And 255) Xor Out.B(k)) Xor (((c And &HFFFFFF00) \ 256) And &HFFFFFF)
    Next
    PutBig Out, Not c
End Sub

' ---------------------------------------------------------------- deflate, writing

' One block with codes of its own. What came before is found by the last places of every three bytes.
Private Sub Deflate(ByRef R As Bytes, ByRef Z As Bytes)
    Dim head(0 To 32767) As Long, prev() As Long, item() As Long, n As Long, at As Long, k As Long, h As Long, c As Long, best As Long, far As Long, tries As Long, most As Long, i As Long
    Dim freq(0 To 285) As Long, freqD(0 To 29) As Long, size(0 To 319) As Long, sizeD(0 To 29) As Long, code(0 To 319) As Long, codeD(0 To 29) As Long, f As Outflow, base As Long, extra As Long
    Dim cl(0 To 18) As Long, clSize(0 To 18) As Long, clCode(0 To 18) As Long
    ReDim prev(0 To R.N): ReDim item(0 To R.N)
    ' item: a byte, or 65536 * length + distance (at most 32768)
    Do While at < R.N
        best = 0
        If at + 2 < R.N Then
            h = HashOf(R, at)
            c = head(h) - 1: tries = 0
            most = R.N - at: If most > 258 Then most = 258
            Do While c >= 0 And at - c <= 32768 And tries < 200
                If best = 0 Then i = 0 Else If R.B(c + best) = R.B(at + best) Then i = 0 Else i = -1
                If i = 0 Then
                    Do While i < most
                        If R.B(c + i) <> R.B(at + i) Then Exit Do
                        i = i + 1
                    Loop
                    If i > best And i > 2 Then best = i: far = at - c: If best = most Then Exit Do
                End If
                c = prev(c) - 1
                tries = tries + 1
            Loop
        End If
        If best > 2 Then
            item(n) = best * 65536 + far
            k = LengthCode(best): freq(257 + k) = freq(257 + k) + 1
            k = DistanceCode(far): freqD(k) = freqD(k) + 1
        Else
            best = 1
            item(n) = R.B(at)
            freq(R.B(at)) = freq(R.B(at)) + 1
        End If
        n = n + 1
        For k = at To at + best - 1
            If k + 2 < R.N Then h = HashOf(R, k): prev(k) = head(h): head(h) = k + 1
        Next
        at = at + best
    Loop
    freq(256) = 1
    If freqD(0) = 0 Then freqD(0) = 1
    If freqD(1) = 0 Then freqD(1) = 1
    Lengths freq, 286, 15, size
    Lengths freqD, 30, 15, sizeD
    Codes size, 286, code
    Codes sizeD, 30, codeD
    ' the lengths themselves, one by one, with a code of their own
    For k = 0 To 285: cl(size(k)) = cl(size(k)) + 1: Next
    For k = 0 To 29: cl(sizeD(k)) = cl(sizeD(k)) + 1: Next
    Lengths cl, 19, 7, clSize
    Codes clSize, 19, clCode
    f.Out = Z
    Give f, 1, 1: Give f, 2, 2
    Give f, 286 - 257, 5: Give f, 30 - 1, 5: Give f, 19 - 4, 4
    For k = 0 To 18: Give f, clSize(OrderOf(k)), 3: Next
    For k = 0 To 285: Give f, clCode(size(k)), clSize(size(k)): Next
    For k = 0 To 29: Give f, clCode(sizeD(k)), clSize(sizeD(k)): Next
    For i = 0 To n - 1
        If item(i) < 65536 Then
            Give f, code(item(i)), size(item(i))
        Else
            best = item(i) \ 65536: far = item(i) - best * 65536
            k = LengthCode(best)
            LengthBase k, base, extra
            Give f, code(257 + k), size(257 + k)
            Give f, best - base, extra
            k = DistanceCode(far)
            DistanceBase k, base, extra
            Give f, codeD(k), sizeD(k)
            Give f, far - base, extra
        End If
    Next
    Give f, code(256), size(256)
    If f.Have > 0 Then PutByte f.Out, f.Bits
    Z = f.Out
End Sub

Private Function HashOf(ByRef R As Bytes, ByVal At As Long) As Long
    HashOf = (R.B(At) * 1024& Xor R.B(At + 1) * 32& Xor R.B(At + 2)) And 32767
End Function

Private Function LengthCode(ByVal Length As Long) As Long
    Dim base As Long, extra As Long
    If Length = 258 Then LengthCode = 28: Exit Function
    LengthCode = 27
    Do
        LengthBase LengthCode, base, extra
        If base <= Length Then Exit Do
        LengthCode = LengthCode - 1
    Loop
End Function

Private Function DistanceCode(ByVal Distance As Long) As Long
    Dim base As Long, extra As Long
    DistanceCode = 29
    Do
        DistanceBase DistanceCode, base, extra
        If base <= Distance Then Exit Do
        DistanceCode = DistanceCode - 1
    Loop
End Function

' How long the code of each of N symbols becomes, by how often it is used (Huffman), at most Most bits.
Private Sub Lengths(ByRef Freq() As Long, ByVal N As Long, ByVal Most As Long, ByRef Size() As Long)
    Dim weight() As Double, up() As Long, k As Long, nodes As Long, a As Long, b As Long, left0 As Long, deep As Long, worst As Long, use() As Double
    ReDim use(0 To N - 1)
    For k = 0 To N - 1: use(k) = Freq(k): Next
    Do
        ReDim weight(0 To 2 * N): ReDim up(0 To 2 * N)
        left0 = 0: nodes = N
        For k = 0 To N - 1
            weight(k) = use(k): Size(k) = 0
            If use(k) > 0 Then left0 = left0 + 1
        Next
        Do While left0 > 1
            a = -1: b = -1
            For k = 0 To nodes - 1
                If weight(k) > 0 Then
                    If a < 0 Then
                        a = k
                    ElseIf weight(k) < weight(a) Then
                        b = a: a = k
                    ElseIf b < 0 Then
                        b = k
                    ElseIf weight(k) < weight(b) Then
                        b = k
                    End If
                End If
            Next
            weight(nodes) = weight(a) + weight(b)
            weight(a) = 0: weight(b) = 0
            up(a) = nodes: up(b) = nodes
            nodes = nodes + 1
            left0 = left0 - 1
        Loop
        worst = 0
        For k = 0 To N - 1
            If use(k) > 0 Then
                deep = 0: a = k
                Do While up(a) > 0: a = up(a): deep = deep + 1: Loop
                If deep = 0 Then deep = 1
                Size(k) = deep
                If deep > worst Then worst = deep
            End If
        Next
        If worst <= Most Then Exit Do
        ' too long: the rare ones count as less rare
        For k = 0 To N - 1
            If use(k) > 0 Then use(k) = Int(use(k) / 2) + 1
        Next
    Loop
End Sub

' The codes for those lengths, with their first bit last, as deflate writes them.
Private Sub Codes(ByRef Size() As Long, ByVal N As Long, ByRef Code() As Long)
    Dim count(0 To 16) As Long, start(0 To 16) As Long, k As Long, c As Long, v As Long, i As Long
    For k = 0 To N - 1
        If Size(k) > 0 Then count(Size(k)) = count(Size(k)) + 1
    Next
    For k = 1 To 15
        c = (c + count(k - 1)) * 2
        start(k) = c
    Next
    For k = 0 To N - 1
        If Size(k) > 0 Then
            c = start(Size(k)): start(Size(k)) = c + 1
            v = 0
            For i = 1 To Size(k): v = v * 2 + (c And 1): c = c \ 2: Next
            Code(k) = v
        End If
    Next
End Sub

Private Sub Give(ByRef F As Outflow, ByVal Value As Long, ByVal Count As Long)
    If Count = 0 Then Exit Sub
    F.Bits = F.Bits + Value * PowerOf(F.Have)
    F.Have = F.Have + Count
    Do While F.Have >= 8
        PutByte F.Out, F.Bits And 255
        F.Bits = F.Bits \ 256
        F.Have = F.Have - 8
    Loop
End Sub

' ---------------------------------------------------------------- bytes

Private Sub PutByte(ByRef O As Bytes, ByVal Value As Long)
    If O.N > UBound(O.B) Then ReDim Preserve O.B(0 To O.N * 2 + 1)
    O.B(O.N) = Value
    O.N = O.N + 1
End Sub

Private Sub PutWord(ByRef O As Bytes, ByVal Value As Long)
    PutByte O, Value And 255
    PutByte O, (Value \ 256) And 255
End Sub

Private Sub PutLong4(ByRef O As Bytes, ByVal Value As Long)
    PutWord O, Value And &HFFFF&
    PutWord O, (Value \ 65536) And &HFFFF&
End Sub

Private Sub SetLong(ByRef O As Bytes, ByVal At As Long, ByVal Value As Long)
    O.B(At) = Value And 255: O.B(At + 1) = (Value \ 256) And 255
    O.B(At + 2) = (Value \ 65536) And 255: O.B(At + 3) = (Value \ 16777216) And 255
End Sub

' The highest byte first.
Private Sub PutBig(ByRef O As Bytes, ByVal Value As Long)
    PutByte O, ((Value And &HFF000000) \ 16777216) And 255
    PutByte O, (Value And &HFF0000) \ 65536
    PutByte O, (Value And &HFF00&) \ 256
    PutByte O, Value And 255
End Sub

Private Function Word(ByRef B() As Byte, ByVal At As Long) As Long
    Word = B(At) + B(At + 1) * 256&
End Function

' (0 for what is beyond a Long)
Private Function LongOf(ByRef B() As Byte, ByVal At As Long) As Long
    If B(At + 3) < 128 Then LongOf = Word(B, At) + B(At + 2) * 65536 + B(At + 3) * 16777216
End Function

Private Function SignedLong(ByRef B() As Byte, ByVal At As Long) As Long
    If B(At + 3) < 128 Then SignedLong = LongOf(B, At): Exit Function
    SignedLong = -((255 - B(At)) + (255 - B(At + 1)) * 256& + (255 - B(At + 2)) * 65536 + (255 - B(At + 3)) * 16777216) - 1
End Function

' With the highest byte first; -1 for what is beyond a Long.
Private Function Big(ByRef B() As Byte, ByVal At As Long) As Long
    If B(At) > 127 Then Big = -1 Else Big = B(At) * 16777216 + B(At + 1) * 65536 + B(At + 2) * 256& + B(At + 3)
End Function
