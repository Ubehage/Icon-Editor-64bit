VERSION 5.00
Begin VB.Form PickBox
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Icons"
   ClientHeight    =   6000
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8400
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   400
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   560
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.PictureBox Board
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      Height          =   3000
      Left            =   0
      ScaleHeight     =   200
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   300
      TabIndex        =   0
      Top             =   0
      Width           =   4500
   End
   Begin VB.VScrollBar Down
      Height          =   200
      Left            =   300
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   0
      Width           =   17
   End
   Begin VB.Label HintLabel
      Height          =   17
      Left            =   12
      TabIndex        =   2
      Top             =   360
      Width           =   300
   End
   Begin VB.CommandButton OkButton
      Caption         =   "Open"
      Default         =   -1  'True
      Height          =   25
      Left            =   380
      TabIndex        =   3
      Top             =   360
      Width           =   80
   End
   Begin VB.CommandButton CancelButton
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   25
      Left            =   468
      TabIndex        =   4
      Top             =   360
      Width           =   80
   End
End
Attribute VB_Name = "PickBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' The icons in a program: the user chooses those to open.
Option Explicit

Private Const COLS As Long = 6
Private Const ROWS As Long = 4
Private mIcons As BinaryIcons
Private mSel() As Boolean
Private mAt As Long              ' the icon that the keys move from
Private mFrom As Long            ' where a row of chosen icons begins (Shift)
Private mHot As Long
Private mOk As Boolean

' How many were chosen; Picked gets their numbers.
Public Function Ask(ByVal Owner As Form, ByVal Icons As BinaryIcons, ByVal FileName As String, ByRef Picked() As Long) As Long
    Dim w As Long, h As Long, k As Long, n As Long, lines As Long, bar As Long
    Set mIcons = Icons
    ReDim mSel(0 To Icons.Count - 1)
    mSel(0) = True: mHot = -1
    Caption = "Icons in " & FileName
    Dress Board
    HintLabel.Font.Name = UI_FACE: HintLabel.Font.Size = UI_POINTS
    OkButton.Font.Name = UI_FACE: OkButton.Font.Size = UI_POINTS
    CancelButton.Font.Name = UI_FACE: CancelButton.Font.Size = UI_POINTS
    lines = (Icons.Count + COLS - 1) \ COLS
    bar = Dp(17)
    w = COLS * Dp(92) + Dp(8) + bar: h = ROWS * Dp(84) + Dp(8)
    Width = Width + (w - ScaleWidth) * Screen.TwipsPerPixelX
    Height = Height + (h + Dp(48) - ScaleHeight) * Screen.TwipsPerPixelY
    Down.Visible = lines > ROWS
    If lines > ROWS Then Down.Max = lines - ROWS: Down.LargeChange = ROWS Else bar = 0
    Board.Move 0, 0, w - bar, h
    Down.Move w - bar, 0, Dp(17), h
    HintLabel.Move Dp(12), h + Dp(17), Dp(340), Dp(18)
    OkButton.Move w - Dp(184), h + Dp(12), Dp(82), Dp(25)
    CancelButton.Move w - Dp(94), h + Dp(12), Dp(82), Dp(25)
    Draw
    Me.Show vbModal, Owner
    If mOk Then
        ReDim Picked(0 To Icons.Count - 1)
        For k = 0 To Icons.Count - 1
            If mSel(k) Then Picked(n) = k: n = n + 1
        Next
        Ask = n
    End If
    Unload Me
End Function

Private Sub Draw()
    Dim k As Long, x As Long, y As Long, c As Long, n As Long, i As PicImage
    Fill Board, 0, 0, Board.ScaleWidth, Board.ScaleHeight, cPaper
    For k = Down.Value * COLS To mIcons.Count - 1
        x = Dp(4) + (k Mod COLS) * Dp(92): y = Dp(4) + (k \ COLS - Down.Value) * Dp(84)
        If y >= Board.ScaleHeight Then Exit For
        c = cPaper
        If mSel(k) Then c = cChosen Else If k = mHot Then c = cHover
        If c <> cPaper Then Fill Board, x + 1, y + 1, x + Dp(92) - 1, y + Dp(84) - 1, c
        If k = mAt Then Edge Board, x + 1, y + 1, x + Dp(92) - 1, y + Dp(84) - 1, cNavy
        Set i = mIcons.Thumb(k)
        If i Is Nothing Then
            WriteMid Board, x, y + Dp(6), x + Dp(92), y + Dp(60), "?", cSoft
        Else
            ShowImage Board, x, y + Dp(6), x + Dp(92), y + Dp(60), i, Dp(48), c
        End If
        WriteMid Board, x, y + Dp(62), x + Dp(92), y + Dp(80), Fitting(Board, mIcons.Label(k), Dp(84)), cInk
    Next
    Board.Refresh
    For k = 0 To mIcons.Count - 1
        If mSel(k) Then n = n + 1
    Next
    HintLabel.Caption = n & " of " & mIcons.Count & " chosen. Ctrl or Shift: more than one."
    OkButton.Enabled = n > 0
End Sub

Private Function ThingAt(ByVal X As Long, ByVal Y As Long) As Long
    Dim c As Long, r As Long
    ThingAt = -1
    If X < Dp(4) Or Y < Dp(4) Then Exit Function
    c = (X - Dp(4)) \ Dp(92): r = (Y - Dp(4)) \ Dp(84)
    If c >= COLS Or r > ROWS Then Exit Function
    ThingAt = (Down.Value + r) * COLS + c
    If ThingAt >= mIcons.Count Then ThingAt = -1
End Function

' Chooses K as a list does it: alone, with Ctrl one more or less, with Shift all from the last.
Private Sub Choose1(ByVal K As Long, ByVal Shift As Integer)
    Dim j As Long
    If (Shift And vbCtrlMask) <> 0 Then
        mSel(K) = Not mSel(K)
        mFrom = K
    Else
        If (Shift And vbShiftMask) = 0 Then mFrom = K
        For j = 0 To mIcons.Count - 1
            mSel(j) = (j >= mFrom And j <= K) Or (j <= mFrom And j >= K)
        Next
    End If
    mAt = K
    If K \ COLS < Down.Value Then Down.Value = K \ COLS
    If K \ COLS >= Down.Value + ROWS Then Down.Value = K \ COLS - ROWS + 1
    Draw
End Sub

Private Sub Board_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim k As Long
    k = ThingAt(X, Y)
    If Button = 1 And k >= 0 Then Choose1 k, Shift
End Sub

Private Sub Board_DblClick()
    If mHot >= 0 Then OkButton_Click
End Sub

Private Sub Board_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim k As Long
    k = ThingAt(X, Y)
    If k <> mHot Then mHot = k: Draw
End Sub

Private Sub Board_MouseLeave()
    mHot = -1
    Draw
End Sub

Private Sub Board_MouseWheel(Button As Integer, Shift As Integer, X As Single, Y As Single, Delta As Single)
    Dim v As Long
    If Not Down.Visible Then Exit Sub
    v = Down.Value - Sgn(Delta)
    If v >= 0 And v <= Down.Max Then Down.Value = v
End Sub

Private Sub Board_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim k As Long, j As Long
    k = mAt
    Select Case KeyCode
    Case vbKeyLeft: k = k - 1
    Case vbKeyRight: k = k + 1
    Case vbKeyUp: k = k - COLS
    Case vbKeyDown: k = k + COLS
    Case vbKeyPageUp: k = k - COLS * ROWS
    Case vbKeyPageDown: k = k + COLS * ROWS
    Case vbKeyHome: k = 0
    Case vbKeyEnd: k = mIcons.Count - 1
    Case vbKeyA
        If Shift <> vbCtrlMask Then Exit Sub
        For j = 0 To mIcons.Count - 1: mSel(j) = True: Next
        Draw
        Exit Sub
    Case Else: Exit Sub
    End Select
    KeyCode = 0
    If k >= 0 And k < mIcons.Count Then Choose1 k, Shift And vbShiftMask
End Sub

Private Sub Down_Change()
    If Not mIcons Is Nothing Then Draw
End Sub

Private Sub Down_Scroll()
    Draw
End Sub

Private Sub OkButton_Click()
    Dim k As Long, n As Long
    For k = 0 To mIcons.Count - 1
        If mSel(k) Then n = n + 1
    Next
    If n = 0 Then Exit Sub
    If n > 20 Then If MsgBox("Open " & n & " icons, each in a tab?", vbYesNo Or vbQuestion, APP_NAME) <> vbYes Then Exit Sub
    mOk = True
    Me.Hide
End Sub

Private Sub CancelButton_Click()
    Me.Hide
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If UnloadMode = vbFormControlMenu Then Cancel = True: Me.Hide
End Sub
