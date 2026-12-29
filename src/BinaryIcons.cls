VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "BinaryIcons"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The icons and cursors inside a program or a library (.exe, .dll, .ocx, .icl...), of 16, 32 or 64 bits. The file is only read, it never runs.
Option Explicit

' The kinds of resources. A "group" is the list of the images of one icon; the images are resources of their own.
Private Const resCursor As Long = 1
Private Const resIcon As Long = 3
Private Const resCursors As Long = 12
Private Const resIcons As Long = 14
Private Const resAniCursor As Long = 21
Private Const resAniIcon As Long = 22

Private mB() As Byte             ' the part of the file that has the resources
Private mSize As Long
Private mShift As Long           ' what to take from a place in memory to get a place in mB
Private mKind() As Long, mNumber() As Long, mName() As String, mAt() As Long, mLong() As Long, mCount As Long
Private mPick() As Long, mPicks As Long      ' what the user can choose
Private mThumb() As PicImage, mTried() As Boolean
Private mFile As String

Public Property Get Count() As Long
    Count = mPicks
End Property

Public Property Get Label(ByVal Index As Long) As String
    Label = mName(mPick(Index))
End Property

Private Sub Bad(ByVal Text As String)
    Err.Raise vbObjectError + 1000, "BinaryIcons", Text
End Sub

' ---------------------------------------------------------------- the file

Public Sub ReadFile(ByVal Path As String)
    Dim other As String
    mFile = NamePart(Path)
    ReadOne Path
    If mPicks > 0 Then Exit Sub
    ' Newer Windows keeps the icons of its own libraries in files beside them.
    If Environ$("SystemRoot") = "" Then Exit Sub
    other = Environ$("SystemRoot") & "\"
    If LCase$(Left$(Path, Len(other))) <> LCase$(other) Then Exit Sub
    other = other & "SystemResources\" & mFile & ".mun"
    If Dir$(other) <> "" Then ReadOne other
End Sub

Private Sub ReadOne(ByVal Path As String)
    Dim f As Integer, why As String
    mCount = 0: mPicks = 0
    ReDim mKind(0 To 255): ReDim mNumber(0 To 255): ReDim mName(0 To 255): ReDim mAt(0 To 255): ReDim mLong(0 To 255): ReDim mPick(0 To 63)
    f = FreeFile
    Open Path For Binary Access Read As #f
    On Error GoTo no
    ReadParts f
    Close #f
    If mPicks > 0 Then IconsFirst: ReDim mThumb(0 To mPicks - 1): ReDim mTried(0 To mPicks - 1)
    Exit Sub
no:
    why = Err.Description
    Close #f
    Bad why
End Sub

' The icons come before the cursors in the list.
Private Sub IconsFirst()
    Dim p() As Long, k As Long, n As Long, turn As Long, isIcon As Boolean
    p = mPick
    For turn = 1 To 2
        For k = 0 To mPicks - 1
            isIcon = mKind(p(k)) = resIcons Or mKind(p(k)) = resAniIcon
            If isIcon = (turn = 1) Then mPick(n) = p(k): n = n + 1
        Next
    Next
End Sub

Private Sub Load1(ByVal F As Integer, ByVal At As Long, ByVal Size As Long)
    mSize = 0
    If At < 0 Or Size < 1 Or At > LOF(F) - Size Then Bad "The program file is not complete."
    ReDim mB(0 To Size - 1)
    Get #F, At + 1, mB
    mSize = Size
End Sub

Private Sub ReadParts(ByVal F As Integer)
    Dim o As Long
    Load1 F, 0, 64
    If mB(0) <> 77 Or mB(1) <> 90 Then Bad "The file is not a program."
    o = LongOf(60)
    If o < 64 Or o > LOF(F) - 64 Then Exit Sub              ' a DOS program: it has no icons
    Load1 F, o, 64
    If mB(0) = 80 And mB(1) = 69 Then ReadNew F, o
    If mB(0) = 78 And mB(1) = 69 Then ReadOld F, o
End Sub

' 32 and 64 bits: the section that has the tree of the resources.
Private Sub ReadNew(ByVal F As Integer, ByVal At As Long)
    Dim sections As Long, extra As Long, tree As Long, e As Long, k As Long, start As Long, size As Long, wide As Long, place As Long
    sections = Word(6): extra = Word(20)
    Load1 F, At, 24 + extra + sections * 40
    e = 24 + IIf(Word(24) = &H20B, 112, 96) + 16
    If e + 8 > 24 + extra Then Exit Sub
    tree = LongOf(e)
    If tree = 0 Then Exit Sub
    For k = 0 To sections - 1
        e = 24 + extra + k * 40
        start = LongOf(e + 12): wide = LongOf(e + 8): size = LongOf(e + 16): place = LongOf(e + 20)
        If wide < size Then wide = size
        If tree >= start And tree - start < wide Then
            If size > LOF(F) - place Then size = LOF(F) - place
            Load1 F, place, size
            mShift = start
            Walk tree - start, tree - start, 0, 0, 0, ""
            Exit Sub
        End If
    Next
End Sub

' One level of the tree: the kinds, the names, the languages (of which the first is taken).
Private Sub Walk(ByVal Root As Long, ByVal At As Long, ByVal Level As Long, ByVal Kind As Long, ByVal Id As Long, ByVal Name As String)
    Dim n As Long, k As Long, e As Long, v As Long, p As Long, s As String
    If Not Inside(At, 16) Then Exit Sub
    n = Word(At + 12) + Word(At + 14)
    If Level = 2 And n > 1 Then n = 1
    For k = 0 To n - 1
        e = At + 16 + k * 8
        If Not Inside(e, 8) Then Exit Sub
        p = Low31(e + 4)
        If Level = 2 Then
            If mB(e + 7) < 128 And Inside(Root + p, 16) Then Note Kind, Id, Name, LongOf(Root + p) - mShift, LongOf(Root + p + 4)
        ElseIf mB(e + 7) > 127 Then
            v = Low31(e): s = CStr(v)
            If mB(e + 3) > 127 Then s = NameAt(Root + v): v = -1
            If Level = 0 Then
                If Wanted(v) Then Walk Root, Root + p, 1, v, 0, ""
            Else
                Walk Root, Root + p, 2, Kind, v, s
            End If
        End If
    Next
End Sub

Private Function NameAt(ByVal At As Long) As String
    Dim k As Long
    If Not Inside(At, 2) Then Exit Function
    If Not Inside(At, 2 + Word(At) * 2) Then Exit Function
    For k = 1 To Word(At): NameAt = NameAt & ChrW$(Word(At + k * 2)): Next
End Function

' 16 bits: a table of kinds, each with its resources.
Private Sub ReadOld(ByVal F As Integer, ByVal At As Long)
    Dim table As Long, unit As Long, p As Long, kind As Long, n As Long, k As Long, id As Long, s As String, q As Long
    table = Word(36)
    If table = Word(38) Then Exit Sub                       ' no resources
    table = table + At
    Load1 F, 0, LOF(F)
    mShift = 0
    If Not Inside(table, 2) Then Exit Sub
    If Word(table) > 15 Then Exit Sub
    unit = 2 ^ Word(table)
    p = table + 2
    Do While Inside(p, 8)
        kind = Word(p): n = Word(p + 2)
        If kind = 0 Then Exit Do
        p = p + 8
        For k = 0 To n - 1
            If Not Inside(p, 12) Then Exit Sub
            id = Word(p + 6)
            If id > 32767 Then
                id = id - 32768: s = CStr(id)
            Else
                q = table + id: id = -1: s = ""
                If Inside(q, 1) Then If Inside(q, 1 + mB(q)) Then s = Letters(q + 1, mB(q))
            End If
            If kind > 32767 Then If Wanted(kind - 32768) Then Note kind - 32768, id, s, Word(p) * unit, Word(p + 2) * unit
            p = p + 12
        Next
    Loop
End Sub

Private Function Letters(ByVal At As Long, ByVal N As Long) As String
    Dim k As Long
    For k = 0 To N - 1: Letters = Letters & Chr$(mB(At + k)): Next
End Function

Private Function Wanted(ByVal Kind As Long) As Boolean
    Select Case Kind
    Case resCursor, resIcon, resCursors, resIcons, resAniCursor, resAniIcon: Wanted = True
    End Select
End Function

Private Sub Note(ByVal Kind As Long, ByVal Id As Long, ByVal Name As String, ByVal At As Long, ByVal Size As Long)
    Dim n As Long
    If Not Inside(At, Size) Then Exit Sub
    If mCount > UBound(mKind) Then
        n = mCount * 2
        ReDim Preserve mKind(0 To n): ReDim Preserve mNumber(0 To n): ReDim Preserve mName(0 To n): ReDim Preserve mAt(0 To n): ReDim Preserve mLong(0 To n)
    End If
    mKind(mCount) = Kind: mNumber(mCount) = Id: mName(mCount) = Name: mAt(mCount) = At: mLong(mCount) = Size
    If Kind <> resCursor And Kind <> resIcon Then
        If mPicks > UBound(mPick) Then ReDim Preserve mPick(0 To mPicks * 2)
        mPick(mPicks) = mCount: mPicks = mPicks + 1
    End If
    mCount = mCount + 1
End Sub

' ---------------------------------------------------------------- one icon

' As if it had been a file, not saved yet.
Public Function DocOf(ByVal Index As Long) As IconDoc
    Dim b() As Byte, n As Long, d As IconDoc, s As String
    n = FileOf(Index, False, b)
    Set d = DocOfBytes(b, n)
    s = mFile
    If InStrRev(s, ".") > 1 Then s = Left$(s, InStrRev(s, ".") - 1)
    d.Title = s & " " & Label(Index) & Choose(d.Kind + 1, ".ico", ".cur", ".ani")
    Set DocOf = d
End Function

' A picture for the list; Nothing when it cannot be read.
Public Function Thumb(ByVal Index As Long) As PicImage
    Dim b() As Byte, n As Long, d As IconDoc
    If Not mTried(Index) Then
        mTried(Index) = True
        On Error GoTo no
        n = FileOf(Index, True, b)
        Set d = DocOfBytes(b, n)
        Set mThumb(Index) = d.Img
    End If
no:
    Set Thumb = mThumb(Index)
End Function

' Makes the bytes of a file of it, with all its images or only the one that suits a list.
Private Function FileOf(ByVal Index As Long, ByVal One As Boolean, ByRef Out() As Byte) As Long
    Dim r As Long, at As Long, n As Long, k As Long, e As Long, i As Long, cursor As Boolean, found() As Long, entry() As Long, count As Long
    Dim w As Long, h As Long, worth As Long, best As Long, size As Long, o As Long, p As Long, skip As Long
    r = mPick(Index): at = mAt(r)
    If mKind(r) = resAniCursor Or mKind(r) = resAniIcon Then
        ReDim Out(0 To mLong(r) - 1)
        CopyMemory VarPtr(Out(0)), VarPtr(mB(at)), mLong(r)
        FileOf = mLong(r)
        Exit Function
    End If
    cursor = mKind(r) = resCursors
    If cursor Then skip = 4                                 ' the hotspot stands before the image
    If mLong(r) >= 6 Then n = Word(at + 4)
    If 6 + n * 14 > mLong(r) Then n = (mLong(r) - 6) \ 14
    If n < 1 Then Bad "This icon has no images."
    ReDim found(0 To n - 1): ReDim entry(0 To n - 1)
    best = -1000000
    For k = 0 To n - 1
        e = at + 6 + k * 14
        i = Find(IIf(cursor, resCursor, resIcon), Word(e + 12))
        If i >= 0 Then
            If mLong(i) <= skip Then i = -1
        End If
        If i >= 0 Then
            If One Then
                w = WideOf(e, cursor)
                worth = IIf(w = 48, 1000, IIf(w <= 64, w, -w)) * 100 + Word(e + 6)
                If worth > best Then best = worth: found(0) = i: entry(0) = e: count = 1
            Else
                found(count) = i: entry(count) = e: count = count + 1
            End If
        End If
    Next
    If count = 0 Then Bad "The images of this icon are not in the file."
    size = 6 + count * 16
    For k = 0 To count - 1: size = size + mLong(found(k)) - skip: Next
    ReDim Out(0 To size - 1)
    Out(2) = IIf(cursor, 2, 1)
    SetNumber Out, 4, count, 2
    p = 6 + count * 16
    For k = 0 To count - 1
        e = entry(k): i = found(k): o = 6 + k * 16
        w = WideOf(e, cursor)
        If cursor Then h = Word(e + 2) \ 2 Else h = mB(e + 1)
        Out(o) = w And 255: Out(o + 1) = h And 255
        If cursor Then
            CopyMemory VarPtr(Out(o + 4)), VarPtr(mB(mAt(i))), 4
        Else
            SetNumber Out, o + 4, Word(e + 4), 2: SetNumber Out, o + 6, Word(e + 6), 2
        End If
        SetNumber Out, o + 8, mLong(i) - skip, 4
        SetNumber Out, o + 12, p, 4
        CopyMemory VarPtr(Out(p)), VarPtr(mB(mAt(i) + skip)), mLong(i) - skip
        p = p + mLong(i) - skip
    Next
    FileOf = size
End Function

Private Function WideOf(ByVal Entry As Long, ByVal Cursor As Boolean) As Long
    If Cursor Then WideOf = Word(Entry) Else WideOf = mB(Entry)
    If WideOf = 0 Then WideOf = 256
End Function

Private Function Find(ByVal Kind As Long, ByVal Id As Long) As Long
    Dim k As Long
    For k = 0 To mCount - 1
        If mNumber(k) = Id Then If mKind(k) = Kind Then Find = k: Exit Function
    Next
    Find = -1
End Function

' ---------------------------------------------------------------- bytes

Private Sub SetNumber(ByRef Out() As Byte, ByVal At As Long, ByVal Value As Long, ByVal Bytes As Long)
    CopyMemory VarPtr(Out(At)), VarPtr(Value), Bytes
End Sub

Private Function Inside(ByVal At As Long, ByVal N As Long) As Boolean
    Inside = At >= 0 And N > 0 And N <= mSize And At <= mSize - N
End Function

Private Function Word(ByVal At As Long) As Long
    Word = mB(At) + mB(At + 1) * 256&
End Function

Private Function Low31(ByVal At As Long) As Long
    Low31 = Word(At) + mB(At + 2) * 65536 + (mB(At + 3) And 127) * 16777216
End Function

' (what is beyond a Long becomes the largest Long: no size or place can be that)
Private Function LongOf(ByVal At As Long) As Long
    If mB(At + 3) > 127 Then LongOf = &H7FFFFFFF Else LongOf = Low31(At)
End Function
