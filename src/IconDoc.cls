VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "IconDoc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' An open file: an icon, a cursor or an animated cursor.
Option Explicit

Public Kind As Long              ' docIcon, docCursor, docAnimated
Public Path As String            ' "" when it was never saved
Public Title As String
Public OldText As String         ' the old format it was read from; "" for none. Saving then asks for a name.
Public Info As Variant           ' the texts in an animated cursor (name, author), as they were in the file
Private mNow As DocState
Private mBack As Collection, mForth As Collection
Private mStamp As Long, mSaved As Long
Private Const MOST_STEPS As Long = 200

Private Sub Class_Initialize()
    Set mNow = New DocState
    Set mBack = New Collection: Set mForth = New Collection
End Sub

Public Property Get Now1() As DocState
    Set Now1 = mNow
End Property

Public Property Get Frame1() As AniFrame
    Set Frame1 = mNow.Frames(mNow.FrameAt)
End Property

Public Property Get SizeAt() As Long
    SizeAt = mNow.SizeAt
    If SizeAt >= Frame1.Count Then SizeAt = Frame1.Count - 1
End Property

Public Property Let SizeAt(ByVal Index As Long)
    mNow.SizeAt = Index
End Property

Public Property Get FrameAt() As Long
    FrameAt = mNow.FrameAt
End Property

Public Property Let FrameAt(ByVal Index As Long)
    mNow.FrameAt = Index
End Property

' The image that is edited.
Public Property Get Img() As PicImage
    Set Img = Frame1.Img(SizeAt)
End Property

Public Property Set Img(ByVal NewImage As PicImage)
    Set Frame1.Img(SizeAt) = NewImage
End Property

' The image of frame Index in the size that is edited.
Public Function ImgOf(ByVal Index As Long) As PicImage
    Dim f As AniFrame
    Set f = mNow.Frames(Index)
    If SizeAt < f.Count Then Set ImgOf = f.Img(SizeAt) Else Set ImgOf = f.Img(f.Count - 1)
End Function

' Call this before each change: undo comes back to here.
Public Sub Keep()
    mBack.Add mNow.Clone
    If mBack.Count > MOST_STEPS Then mBack.Remove 1
    Set mForth = New Collection
    mStamp = mStamp + 1
    mNow.Stamp = mStamp
End Sub

' After Keep: the image that is edited, as a copy that may be drawn on.
Public Function Own() As PicImage
    Set Own = Img.Clone
    Own.Depth = 32: Own.Touched = True
    Set Img = Own
End Function

Public Property Get CanUndo() As Boolean
    CanUndo = mBack.Count > 0
End Property

Public Property Get CanRedo() As Boolean
    CanRedo = mForth.Count > 0
End Property

Public Sub Undo()
    If mBack.Count = 0 Then Exit Sub
    mForth.Add mNow
    Set mNow = mBack(mBack.Count)
    mBack.Remove mBack.Count
End Sub

Public Sub Redo()
    If mForth.Count = 0 Then Exit Sub
    mBack.Add mNow
    Set mNow = mForth(mForth.Count)
    mForth.Remove mForth.Count
End Sub

Public Property Get Changed() As Boolean
    Changed = mNow.Stamp <> mSaved
End Property

Public Sub Saved()
    Dim f As Long, k As Long
    mSaved = mNow.Stamp
    OldText = ""
    For f = 0 To mNow.Count - 1
        For k = 0 To mNow.Frames(f).Count - 1: mNow.Frames(f).Img(k).Depth = 32: Next
    Next
End Sub

' Old files have the same size several times, with few and with many colours. Once all have 32 bits a dot, Windows cannot tell them apart. This
' leaves the best one of each size, and those that were changed. Gives how many went.
Public Function Thin() As Long
    Dim f As Long, k As Long, j As Long, fr As AniFrame, a As PicImage, b As PicImage, worse As Boolean, wide As Long
    wide = Img.W
    For f = 0 To mNow.Count - 1
        Set fr = mNow.Frames(f)
        For k = fr.Count - 1 To 0 Step -1
            Set a = fr.Img(k)
            worse = False
            For j = 0 To fr.Count - 1
                Set b = fr.Img(j)
                If j <> k And b.W = a.W And b.H = a.H And Not a.Touched Then
                    If b.Touched Or b.Depth > a.Depth Or (b.Depth = a.Depth And j < k) Then worse = True
                End If
            Next
            If worse Then fr.Remove k: Thin = Thin + 1
        Next
    Next
    If Thin = 0 Then Exit Function
    For k = Frame1.Count - 1 To 0 Step -1
        If Frame1.Img(k).W = wide Then mNow.SizeAt = k
    Next
End Function

' Whether a size is there more than once, with different numbers of colours.
Public Function HasDoubles() As Boolean
    Dim k As Long, j As Long
    For k = 1 To Frame1.Count - 1
        For j = 0 To k - 1
            If Frame1.Img(k).W = Frame1.Img(j).W And Frame1.Img(k).H = Frame1.Img(j).H And (Frame1.Img(k).Depth < 32 Or Frame1.Img(j).Depth < 32) Then HasDoubles = True
        Next
    Next
End Function

' In every frame, the size that is edited points there.
Public Sub PointAt(ByVal X As Long, ByVal Y As Long)
    Dim f As Long, k As Long, i As PicImage
    k = SizeAt
    For f = 0 To mNow.Count - 1
        If k < mNow.Frames(f).Count Then
            Set i = mNow.Frames(f).Img(k).Clone
            i.HotX = IIf(X >= i.W, i.W - 1, IIf(X < 0, 0, X)): i.HotY = IIf(Y >= i.H, i.H - 1, IIf(Y < 0, 0, Y))
            Set mNow.Frames(f).Img(k) = i
        End If
    Next
End Sub

Public Function HasSize(ByVal Wide As Long) As Boolean
    Dim k As Long
    For k = 0 To Frame1.Count - 1
        If Frame1.Img(k).W = Wide And Frame1.Img(k).H = Wide Then HasSize = True
    Next
End Function

' Adds a size to every frame, empty or made from the image that is edited.
Public Sub AddSize(ByVal Wide As Long, ByVal Filled As Boolean)
    Dim f As Long, i As PicImage, at As Long, place As Long
    For f = 0 To mNow.Count - 1
        If Filled Then
            Set i = ImgOf(f).Scaled(Wide, Wide)
        Else
            Set i = New PicImage
            i.Start Wide, Wide
        End If
        place = mNow.Frames(f).AddSorted(i)
        If f = mNow.FrameAt Then at = place
    Next
    mNow.SizeAt = at
End Sub

Public Sub RemoveSize()
    Dim f As Long, k As Long
    k = SizeAt
    For f = 0 To mNow.Count - 1
        If mNow.Frames(f).Count > 1 And k < mNow.Frames(f).Count Then mNow.Frames(f).Remove k
    Next
    If k > 0 And k >= Frame1.Count Then mNow.SizeAt = Frame1.Count - 1
End Sub
