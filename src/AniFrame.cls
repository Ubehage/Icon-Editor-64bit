VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "AniFrame"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' One frame of an animated cursor, with its image in every size. An icon and a still cursor have one frame.
Option Explicit

Public Count As Long
Public Ticks As Long              ' how long it is shown, in 1/60 of a second
Private mImg() As PicImage

Private Sub Class_Initialize()
    Ticks = 5
    ReDim mImg(0 To 15)
End Sub

Public Property Get Img(ByVal Index As Long) As PicImage
    Set Img = mImg(Index)
End Property

Public Property Set Img(ByVal Index As Long, ByVal NewImage As PicImage)
    Set mImg(Index) = NewImage
End Property

Public Sub Add(ByVal NewImage As PicImage)
    If Count > UBound(mImg) Then ReDim Preserve mImg(0 To Count * 2)
    Set mImg(Count) = NewImage
    Count = Count + 1
End Sub

' Puts it where the sizes fall from large to small, and tells where that is.
Public Function AddSorted(ByVal NewImage As PicImage) As Long
    Dim k As Long
    Add NewImage
    k = Count - 1
    Do While k > 0
        If mImg(k - 1).W >= NewImage.W Then Exit Do
        Set mImg(k) = mImg(k - 1)
        k = k - 1
    Loop
    Set mImg(k) = NewImage
    AddSorted = k
End Function

Public Sub Remove(ByVal Index As Long)
    Dim k As Long
    For k = Index To Count - 2: Set mImg(k) = mImg(k + 1): Next
    Count = Count - 1
    Set mImg(Count) = Nothing
End Sub

' Another frame with the same images.
Public Function Clone() As AniFrame
    Dim f As AniFrame, k As Long
    Set f = New AniFrame
    For k = 0 To Count - 1: f.Add mImg(k): Next
    f.Ticks = Ticks
    Set Clone = f
End Function
