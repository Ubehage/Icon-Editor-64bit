VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DocState"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A document as it is at one moment: undo keeps these. The images themselves are shared between them.
Option Explicit

Public Count As Long
Public FrameAt As Long
Public SizeAt As Long
Public Stamp As Long             ' tells one from another
Private mFrame() As AniFrame

Private Sub Class_Initialize()
    ReDim mFrame(0 To 15)
End Sub

Public Property Get Frames(ByVal Index As Long) As AniFrame
    Set Frames = mFrame(Index)
End Property

Public Sub Insert(ByVal Index As Long, ByVal NewFrame As AniFrame)
    Dim k As Long
    If Count > UBound(mFrame) Then ReDim Preserve mFrame(0 To Count * 2)
    For k = Count To Index + 1 Step -1: Set mFrame(k) = mFrame(k - 1): Next
    Set mFrame(Index) = NewFrame
    Count = Count + 1
End Sub

Public Sub Remove(ByVal Index As Long)
    Dim k As Long
    For k = Index To Count - 2: Set mFrame(k) = mFrame(k + 1): Next
    Count = Count - 1
    Set mFrame(Count) = Nothing
End Sub

Public Function Clone() As DocState
    Dim s As DocState, k As Long
    Set s = New DocState
    For k = 0 To Count - 1: s.Insert k, mFrame(k).Clone: Next
    s.FrameAt = FrameAt: s.SizeAt = SizeAt: s.Stamp = Stamp
    Set Clone = s
End Function
