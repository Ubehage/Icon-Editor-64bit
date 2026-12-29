VERSION 5.00
Begin VB.Form MainWindow
   Caption         =   "Ubehage's Icon Editor"
   Icon            =   "MainWindow.frx":0000
   ClientHeight    =   11700
   ClientLeft      =   600
   ClientTop       =   900
   ClientWidth     =   18000
   KeyPreview      =   -1  'True
   ScaleHeight     =   780
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   1200
   StartUpPosition =   3  'Windows Default
   Begin VB.Timer Ticker
      Enabled         =   0   'False
      Interval        =   80
      Left            =   600
      Top             =   3000
   End
   Begin IconEditor.ToolStrip Strip
      Height          =   510
      Left            =   0
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   0
      Width           =   3000
   End
   Begin IconEditor.TabRow Tabs
      Height          =   405
      Left            =   0
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   0
      Width           =   3000
   End
   Begin VB.PictureBox DrawBox
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      Height          =   1500
      Left            =   0
      ScaleMode       =   3  'Pixel
      TabIndex        =   2
      TabStop         =   -1  'True
      Top             =   0
      Width           =   1500
   End
   Begin VB.PictureBox ToolBox
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      Height          =   1500
      Left            =   0
      ScaleMode       =   3  'Pixel
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   0
      Width           =   1500
   End
   Begin VB.PictureBox ImageBox
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      Height          =   1500
      Left            =   0
      ScaleMode       =   3  'Pixel
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   0
      Width           =   1500
   End
   Begin VB.PictureBox NoteBox
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      Height          =   1500
      Left            =   0
      ScaleMode       =   3  'Pixel
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   0
      Width           =   1500
   End
   Begin VB.PictureBox PrevBox
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      Height          =   1500
      Left            =   0
      ScaleMode       =   3  'Pixel
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   0
      Width           =   1500
   End
   Begin VB.PictureBox HotBox
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      Height          =   1500
      Left            =   0
      ScaleMode       =   3  'Pixel
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   0
      Width           =   1500
      Begin VB.TextBox HotXText
         BorderStyle     =   0  'None
         Height          =   240
         Left            =   0
         MaxLength       =   3
         TabIndex        =   7
         Top             =   0
         Width           =   600
      End
      Begin VB.TextBox HotYText
         BorderStyle     =   0  'None
         Height          =   240
         Left            =   0
         MaxLength       =   3
         TabIndex        =   8
         Top             =   0
         Width           =   600
      End
      Begin VB.PictureBox TryBox
         AutoRedraw      =   -1  'True
         BorderStyle     =   0  'None
         Height          =   1500
         Left            =   0
         ScaleMode       =   3  'Pixel
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   0
         Width           =   1500
      End
   End
   Begin VB.PictureBox ColorBox
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      Height          =   1500
      Left            =   0
      ScaleMode       =   3  'Pixel
      TabIndex        =   12
      TabStop         =   0   'False
      Top             =   0
      Width           =   1500
      Begin VB.TextBox HexText
         BorderStyle     =   0  'None
         Height          =   240
         Left            =   0
         MaxLength       =   7
         TabIndex        =   11
         Top             =   0
         Width           =   600
      End
   End
   Begin VB.PictureBox FrameBox
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      Height          =   1500
      Left            =   0
      ScaleMode       =   3  'Pixel
      TabIndex        =   14
      TabStop         =   0   'False
      Top             =   0
      Width           =   1500
      Begin VB.TextBox TimeText
         BorderStyle     =   0  'None
         Height          =   240
         Left            =   0
         MaxLength       =   4
         TabIndex        =   13
         Top             =   0
         Width           =   600
      End
   End
   Begin VB.PictureBox StatusBox
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      Height          =   1500
      Left            =   0
      ScaleMode       =   3  'Pixel
      TabIndex        =   15
      TabStop         =   0   'False
      Top             =   0
      Width           =   1500
   End
   Begin VB.HScrollBar Across
      Height          =   255
      Left            =   0
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   0
      Width           =   255
   End
   Begin VB.VScrollBar Down
      Height          =   255
      Left            =   0
      TabIndex        =   17
      TabStop         =   0   'False
      Top             =   0
      Width           =   255
   End
   Begin VB.Menu MenuFile
      Caption         =   "&File"
      Begin VB.Menu FileDo
         Caption         =   "&New..."
         Index           =   0
         Shortcut        =   ^N
         Tag             =   "new"
      End
      Begin VB.Menu FileDo
         Caption         =   "&Open..."
         Index           =   1
         Shortcut        =   ^O
         Tag             =   "open"
      End
      Begin VB.Menu FileDo
         Caption         =   "&Save"
         Index           =   2
         Shortcut        =   ^S
         Tag             =   "save"
      End
      Begin VB.Menu FileDo
         Caption         =   "Save &As...	Ctrl+Shift+S"
         Index           =   3
         Tag             =   "saveas"
      End
      Begin VB.Menu FileDo
         Caption         =   "&Close	Ctrl+W"
         Index           =   4
         Tag             =   "close"
      End
      Begin VB.Menu FileDo
         Caption         =   "-"
         Index           =   5
      End
      Begin VB.Menu FileDo
         Caption         =   "E&xit	Alt+F4"
         Index           =   6
         Tag             =   "exit"
      End
   End
   Begin VB.Menu MenuEdit
      Caption         =   "&Edit"
      Begin VB.Menu EditDo
         Caption         =   "&Undo	Ctrl+Z"
         Index           =   0
         Tag             =   "undo"
      End
      Begin VB.Menu EditDo
         Caption         =   "&Redo	Ctrl+Y"
         Index           =   1
         Tag             =   "redo"
      End
      Begin VB.Menu EditDo
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu EditDo
         Caption         =   "Cu&t	Ctrl+X"
         Index           =   3
         Tag             =   "cut"
      End
      Begin VB.Menu EditDo
         Caption         =   "&Copy	Ctrl+C"
         Index           =   4
         Tag             =   "copy"
      End
      Begin VB.Menu EditDo
         Caption         =   "&Paste	Ctrl+V"
         Index           =   5
         Tag             =   "paste"
      End
      Begin VB.Menu EditDo
         Caption         =   "&Delete	Del"
         Index           =   6
         Tag             =   "delete"
      End
      Begin VB.Menu EditDo
         Caption         =   "-"
         Index           =   7
      End
      Begin VB.Menu EditDo
         Caption         =   "Select &All	Ctrl+A"
         Index           =   8
         Tag             =   "selectall"
      End
      Begin VB.Menu EditDo
         Caption         =   "S&elect Nothing	Esc"
         Index           =   9
         Tag             =   "selectnone"
      End
   End
   Begin VB.Menu MenuView
      Caption         =   "&View"
      Begin VB.Menu ViewDo
         Caption         =   "Zoom &In	+"
         Index           =   0
         Tag             =   "zoomin"
      End
      Begin VB.Menu ViewDo
         Caption         =   "Zoom &Out	-"
         Index           =   1
         Tag             =   "zoomout"
      End
      Begin VB.Menu ViewDo
         Caption         =   "&Fit the Window	0"
         Index           =   2
         Tag             =   "zoomfit"
      End
      Begin VB.Menu ViewDo
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu ViewDo
         Caption         =   "Pixel &Grid	G"
         Index           =   4
         Tag             =   "grid"
      End
      Begin VB.Menu ViewDo
         Caption         =   "&Previous Frame"
         Index           =   5
         Tag             =   "ghost"
      End
      Begin VB.Menu ViewDo
         Caption         =   "-"
         Index           =   6
      End
      Begin VB.Menu ViewDo
         Caption         =   "&Dark Colours"
         Index           =   7
         Tag             =   "dark"
      End
   End
   Begin VB.Menu MenuImage
      Caption         =   "&Image"
      Begin VB.Menu ImageDo
         Caption         =   "Flip &Left to Right"
         Index           =   0
         Tag             =   "fliph"
      End
      Begin VB.Menu ImageDo
         Caption         =   "Flip &Top to Bottom"
         Index           =   1
         Tag             =   "flipv"
      End
      Begin VB.Menu ImageDo
         Caption         =   "Turn &Right"
         Index           =   2
         Tag             =   "turnr"
      End
      Begin VB.Menu ImageDo
         Caption         =   "Turn L&eft"
         Index           =   3
         Tag             =   "turnl"
      End
      Begin VB.Menu ImageDo
         Caption         =   "-"
         Index           =   4
      End
      Begin VB.Menu ImageDo
         Caption         =   "&Add Size..."
         Index           =   5
         Tag             =   "addsize"
      End
      Begin VB.Menu ImageDo
         Caption         =   "Re&move Size"
         Index           =   6
         Tag             =   "removesize"
      End
   End
   Begin VB.Menu MenuAni
      Caption         =   "&Animation"
      Begin VB.Menu AniDo
         Caption         =   "&Play"
         Index           =   0
         Tag             =   "play"
      End
      Begin VB.Menu AniDo
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu AniDo
         Caption         =   "&Add Frame"
         Index           =   2
         Tag             =   "addframe"
      End
      Begin VB.Menu AniDo
         Caption         =   "&Copy Frame"
         Index           =   3
         Tag             =   "copyframe"
      End
      Begin VB.Menu AniDo
         Caption         =   "&Remove Frame"
         Index           =   4
         Tag             =   "removeframe"
      End
      Begin VB.Menu AniDo
         Caption         =   "-"
         Index           =   5
      End
      Begin VB.Menu AniDo
         Caption         =   "Move Frame &Left"
         Index           =   6
         Tag             =   "frameleft"
      End
      Begin VB.Menu AniDo
         Caption         =   "Move Frame R&ight"
         Index           =   7
         Tag             =   "frameright"
      End
      Begin VB.Menu AniDo
         Caption         =   "-"
         Index           =   8
      End
      Begin VB.Menu AniDo
         Caption         =   "&Same Time for All Frames"
         Index           =   9
         Tag             =   "sametime"
      End
   End
   Begin VB.Menu MenuTool
      Caption         =   "&Tools"
      Begin VB.Menu ToolDo
         Caption         =   "&Select	S"
         Index           =   0
         Tag             =   "tool select"
      End
      Begin VB.Menu ToolDo
         Caption         =   "&Move	M"
         Index           =   1
         Tag             =   "tool move"
      End
      Begin VB.Menu ToolDo
         Caption         =   "&Pencil	P"
         Index           =   2
         Tag             =   "tool pencil"
      End
      Begin VB.Menu ToolDo
         Caption         =   "&Eraser	E"
         Index           =   3
         Tag             =   "tool eraser"
      End
      Begin VB.Menu ToolDo
         Caption         =   "&Fill	F"
         Index           =   4
         Tag             =   "tool fill"
      End
      Begin VB.Menu ToolDo
         Caption         =   "P&ick a Colour	I"
         Index           =   5
         Tag             =   "tool pick"
      End
      Begin VB.Menu ToolDo
         Caption         =   "&Line	L"
         Index           =   6
         Tag             =   "tool line"
      End
      Begin VB.Menu ToolDo
         Caption         =   "&Rectangle	R"
         Index           =   7
         Tag             =   "tool rect"
      End
      Begin VB.Menu ToolDo
         Caption         =   "Ellipse	O"
         Index           =   8
         Tag             =   "tool circle"
      End
      Begin VB.Menu ToolDo
         Caption         =   "&Text	T"
         Index           =   9
         Tag             =   "tool text"
      End
      Begin VB.Menu ToolDo
         Caption         =   "&Hotspot	H"
         Index           =   10
         Tag             =   "tool hot"
      End
   End
   Begin VB.Menu MenuHelp
      Caption         =   "&Help"
      Begin VB.Menu HelpDo
         Caption         =   "&About Ubehage's Icon Editor"
         Index           =   0
         Tag             =   "about"
      End
   End
End
Attribute VB_Name = "MainWindow"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' The window: it places the panes, carries out the commands and keeps the open files.
Option Explicit

Private WithEvents mTools As ToolPane
Private WithEvents mImages As ImagePane
Private WithEvents mFrames As FramePane
Private WithEvents mColors As ColorPane
Private WithEvents mDraw As DrawPane
Private mDocs As Collection
Private mShown As Long           ' the frame that the preview and the cursor of TryBox show while time runs
Private mPlaying As Boolean, mTrying As Boolean
Private mCursors As Collection   ' the pictures for TryBox, one for each frame
Private mFilling As Boolean      ' the program writes in the text boxes
Private mReady As Boolean
Private mFresh As Boolean        ' a text box has just got the focus
Private Const FILES_ALL As String = "Icons and cursors|*.ico;*.cur;*.ani|Programs and libraries|*.exe;*.dll;*.ocx;*.scr;*.cpl;*.icl;*.mun|All files|*.*"

Private Sub Form_Load()
    On Error GoTo Fault
    Set mDocs = New Collection
    Set mTools = New ToolPane: mTools.Start ToolBox
    Set mImages = New ImagePane: mImages.Start ImageBox
    Set mFrames = New FramePane: mFrames.Start FrameBox
    Set mColors = New ColorPane: mColors.Start ColorBox
    Set mDraw = New DrawPane: mDraw.Start DrawBox, Across, Down
    With Strip
        .AddButton "new", "new", "New (Ctrl+N)"
        .AddButton "open", "open", "Open (Ctrl+O)"
        .AddButton "save", "save", "Save (Ctrl+S)"
        .AddButton ""
        .AddButton "cut", "cut", "Cut (Ctrl+X)"
        .AddButton "copy", "copy", "Copy (Ctrl+C)"
        .AddButton "paste", "paste", "Paste (Ctrl+V)"
        .AddButton ""
        .AddButton "undo", "undo", "Undo (Ctrl+Z)"
        .AddButton "redo", "redo", "Redo (Ctrl+Y)"
        .AddButton ""
        .AddButton "fliph", "fliph", "Flip left to right"
        .AddButton "flipv", "flipv", "Flip top to bottom"
        .AddButton "turnr", "turn", "Turn right"
        .AddButton ">"
        .AddButton "grid", "grid", "Pixel grid (G)"
        .AddButton "zoomout", "zout", "Zoom out (-)"
        .AddButton "zoomin", "zin", "Zoom in (+)"
        .AddButton "zoomfit", "fit", "Fit the window (0)"
    End With
    Tabs.CanClose = True: Tabs.Active = True
    mReady = True
    Looks
    ShowDoc
    Exit Sub
Fault:
    Oops "Form_Load"
End Sub

Private Sub Looks()
    Dim c As Control
    For Each c In Controls
        If TypeOf c Is PictureBox Then Dress c
        If TypeOf c Is TextBox Then
            c.Font.Name = UI_FACE: c.Font.Size = UI_POINTS
            c.BackColor = cPaper: c.ForeColor = cInk
        End If
    Next
    BackColor = cDesk
End Sub

' ---------------------------------------------------------------- places

Private Sub Form_Resize()
    On Error GoTo Fault
    If mReady And WindowState <> vbMinimized Then Arrange
    Exit Sub
Fault:
    Oops "Form_Resize"
End Sub

' Not so small that the panes do not fit (the sizes are in twips).
Private Sub Form_Sizing(X As Single, Y As Single, Width As Single, Height As Single)
    If Width < Dp(880) * Screen.TwipsPerPixelX Then Width = Dp(880) * Screen.TwipsPerPixelX
    If Height < Dp(690) * Screen.TwipsPerPixelY Then Height = Dp(690) * Screen.TwipsPerPixelY
End Sub

Private Sub PlaceIt(ByVal C As Object, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long)
    If W < 1 Then W = 1
    If H < 1 Then H = 1
    C.Move X, Y, W, H
End Sub

Private Sub Arrange()
    Dim w As Long, h As Long, top1 As Long, low As Long, x1 As Long, x2 As Long, y As Long, b As Long, isCursor As Boolean, isAni As Boolean
    w = ScaleWidth: h = ScaleHeight
    If Not Doc Is Nothing Then isCursor = Doc.Kind <> docIcon: isAni = Doc.Kind = docAnimated
    top1 = Dp(34): low = h - Dp(24)
    PlaceIt Strip, 0, 0, w, top1
    PlaceIt StatusBox, 0, low, w, Dp(24)
    PlaceIt ToolBox, 0, top1, Dp(78), low - top1
    PlaceIt ImageBox, Dp(78), top1, Dp(146), low - top1
    x1 = Dp(224): x2 = w - Dp(252)
    PlaceIt Tabs, x1, top1, x2 - x1, Dp(27)
    y = top1 + Dp(27)
    b = low
    FrameBox.Visible = isAni
    If isAni Then b = low - Dp(122): PlaceIt FrameBox, x1, b, x2 - x1, Dp(122)
    NoteBox.Visible = False
    If Not Doc Is Nothing Then
        If Doc.OldText <> "" Then
            NoteBox.Visible = True
            PlaceIt NoteBox, x1, y, x2 - x1, Dp(24) * NoteLines(x2 - x1 - Dp(20)) + Dp(6)
            y = y + NoteBox.Height
        End If
    End If
    PlaceIt Across, x1, b - Dp(17), x2 - x1 - Dp(17), Dp(17)
    PlaceIt Down, x2 - Dp(17), y, Dp(17), b - Dp(17) - y
    PlaceIt DrawBox, x1, y, x2 - x1 - Dp(17), b - Dp(17) - y
    PlaceIt PrevBox, x2, top1, w - x2, Dp(138)
    y = top1 + Dp(138)
    HotBox.Visible = isCursor
    If isCursor Then
        PlaceIt HotBox, x2, y, w - x2, Dp(130)
        PlaceIt HotXText, Dp(28), Dp(36), Dp(34), Dp(16): PlaceIt HotYText, Dp(92), Dp(36), Dp(34), Dp(16)
        PlaceIt TryBox, Dp(9), Dp(63), w - x2 - Dp(18), Dp(58)
        y = y + Dp(130)
    End If
    PlaceIt ColorBox, x2, y, w - x2, low - y
    PlaceIt HexText, Dp(73), Dp(35), Dp(72), Dp(16)
    DrawAll
    If isAni Then PlaceIt TimeText, mFrames.TimeX, Dp(9), Dp(30), Dp(16)
End Sub

' ---------------------------------------------------------------- showing

Private Sub DrawAll()
    If Not mReady Then Exit Sub
    Strip.Draw
    ShowTabs
    mTools.Draw
    mColors.Draw
    HexText.BackColor = cPaper
    DrawNote
    DrawImages
    ShowCommands
End Sub

' What shows the images themselves.
Private Sub DrawImages()
    mImages.Draw
    If Not Doc Is Nothing Then If Doc.Kind = docAnimated Then mFrames.Draw
    mDraw.Draw
    DrawPreview
    DrawHot
    DrawStatus
End Sub

Private Function NoteLines(ByVal Wide As Long) As Long
    NoteLines = 1
    If NoteBox.TextWidth(Doc.OldText) > Wide Then NoteLines = 2
End Function

Private Sub DrawNote()
    Dim s As String, k As Long, wide As Long
    If Doc Is Nothing Then Exit Sub
    If Doc.OldText = "" Then Exit Sub
    Fill NoteBox, 0, 0, NoteBox.ScaleWidth, NoteBox.ScaleHeight, cTip
    Fill NoteBox, 0, NoteBox.ScaleHeight - 1, NoteBox.ScaleWidth, NoteBox.ScaleHeight, cEdge
    s = Doc.OldText: wide = NoteBox.ScaleWidth - Dp(20)
    k = Len(s)
    Do While NoteBox.TextWidth(Left$(s, k)) > wide And InStrRev(s, " ", k) > 1
        k = InStrRev(s, " ", k) - 1
    Loop
    Write1 NoteBox, Dp(10), Dp(6), Left$(s, k), cTipInk
    If k < Len(s) Then Write1 NoteBox, Dp(10), Dp(26), Fitting(NoteBox, Mid$(s, k + 2), wide), cTipInk
    NoteBox.Refresh
End Sub

Private Function ImageShown() As PicImage
    If mPlaying And mShown < Doc.Now1.Count Then Set ImageShown = Doc.ImgOf(mShown) Else Set ImageShown = Doc.Img
End Function

Private Sub DrawPreview()
    Dim k As Long, w As Long, x As Long, c As Long, i As PicImage, y As Long
    Fill PrevBox, 0, 0, PrevBox.ScaleWidth, PrevBox.ScaleHeight, cPaper
    y = Heading(PrevBox, 0, "Preview") + Dp(8)
    w = (PrevBox.ScaleWidth - Dp(18)) \ 3
    For k = 0 To 2
        x = Dp(9) + k * w
        c = Choose(k + 1, vbWhite, RGB(127, 152, 184), RGB(32, 36, 40))
        Fill PrevBox, x, y, x + w, y + Dp(78), c
        If Not Doc Is Nothing Then ShowImage PrevBox, x, y, x + w, y + Dp(78), ImageShown, 72, c
    Next
    Edge PrevBox, Dp(9) - 1, y - 1, Dp(9) + 3 * w + 1, y + Dp(78) + 1, cEdge
    If Not Doc Is Nothing Then
        Set i = Doc.Img
        Write1 PrevBox, Dp(9), y + Dp(82), IIf(i.W > 72 Or i.H > 72, "Shown smaller than it is (" & i.W & " x " & i.H & ")", "Actual size"), cSoft
    End If
    Fill PrevBox, 0, 0, 1, PrevBox.ScaleHeight, cEdge
    PrevBox.Refresh
End Sub

Private Sub DrawHot()
    If Doc Is Nothing Then Exit Sub
    If Doc.Kind = docIcon Then Exit Sub
    Fill HotBox, 0, 0, HotBox.ScaleWidth, HotBox.ScaleHeight, cPaper
    Heading HotBox, 0, "Hotspot"
    Write1 HotBox, Dp(9), Dp(36), "X", cInk: Edge HotBox, Dp(24), Dp(33), Dp(66), Dp(55), cEdge
    Write1 HotBox, Dp(73), Dp(36), "Y", cInk: Edge HotBox, Dp(88), Dp(33), Dp(130), Dp(55), cEdge
    Fill HotBox, 0, 0, 1, HotBox.ScaleHeight, cEdge
    HotBox.Refresh
    Fill TryBox, 0, 0, TryBox.ScaleWidth, TryBox.ScaleHeight, cFace
    Edge TryBox, 0, 0, TryBox.ScaleWidth, TryBox.ScaleHeight, cEdge
    WriteMid TryBox, 0, 0, TryBox.ScaleWidth, TryBox.ScaleHeight, "Try the cursor here", cSoft
    TryBox.Refresh
    mFilling = True
    If Not ActiveControl Is HotXText Then HotXText.Text = CStr(Doc.Img.HotX)
    If Not ActiveControl Is HotYText Then HotYText.Text = CStr(Doc.Img.HotY)
    If Not ActiveControl Is TimeText Then TimeText.Text = CStr(Doc.Frame1.Ticks)
    mFilling = False
End Sub

Private Sub DrawStatus(Optional ByVal Place As String)
    Dim x As Long, k As Long, s As String
    Fill StatusBox, 0, 0, StatusBox.ScaleWidth, StatusBox.ScaleHeight, cFace
    Fill StatusBox, 0, 0, StatusBox.ScaleWidth, 1, cEdge
    Write1 StatusBox, Dp(10), Dp(4), mTools.NameOf(Tool), cInk
    If Not Doc Is Nothing Then
        x = StatusBox.ScaleWidth - Dp(8)
        For k = 1 To 4
            Select Case k
            Case 1: If Doc.Kind = docAnimated Then s = Doc.Now1.Count & " frames, " & Doc.Frame1.Count & " sizes" Else s = Doc.Frame1.Count & IIf(Doc.Frame1.Count = 1, " image", " images")
            Case 2: s = "Zoom " & mDraw.Cell & "x"
            Case 3: s = Doc.Img.W & " x " & Doc.Img.H
            Case 4: s = Place
            End Select
            If s <> "" Then
                x = x - StatusBox.TextWidth(s)
                Write1 StatusBox, x, Dp(4), s, cInk
                x = x - Dp(10)
                Fill StatusBox, x, Dp(4), x + 1, StatusBox.ScaleHeight - Dp(3), cEdge
                x = x - Dp(10)
            End If
        Next
    End If
    StatusBox.Refresh
End Sub

Private Sub ShowTabs()
    Dim k As Long, d As IconDoc
    Tabs.Count = mDocs.Count
    Tabs.Chosen = -1
    For k = 1 To mDocs.Count
        Set d = mDocs(k)
        Tabs.SetTab k - 1, d.Title, d.Changed
        If d Is Doc Then Tabs.Chosen = k - 1
    Next
    Tabs.Draw
    If Doc Is Nothing Then Caption = APP_NAME Else Caption = Doc.Title & " - " & APP_NAME
End Sub

' What can be done now, in the menus and on the tool bar.
Private Sub ShowCommands()
    Dim has As Boolean, ani As Boolean, k As Long, u As Boolean, r As Boolean
    has = Not Doc Is Nothing
    If has Then ani = Doc.Kind = docAnimated: u = Doc.CanUndo: r = Doc.CanRedo
    Strip.SetButton "save", has
    Strip.SetButton "cut", has: Strip.SetButton "copy", has: Strip.SetButton "paste", has
    Strip.SetButton "undo", u: Strip.SetButton "redo", r
    Strip.SetButton "fliph", has: Strip.SetButton "flipv", has: Strip.SetButton "turnr", has
    Strip.SetButton "zoomin", has: Strip.SetButton "zoomout", has: Strip.SetButton "zoomfit", has
    Strip.SetButton "grid", True, GridOn
    For k = 2 To 4: FileDo(k).Enabled = has: Next
    EditDo(0).Enabled = u: EditDo(1).Enabled = r
    For k = 3 To 9
        If k <> 7 Then EditDo(k).Enabled = has
    Next
    For k = 0 To 2: ViewDo(k).Enabled = has: Next
    ViewDo(4).Checked = GridOn: ViewDo(5).Checked = GhostOn: ViewDo(7).Checked = IsDark
    ViewDo(5).Enabled = ani
    MenuImage.Enabled = has: MenuAni.Enabled = ani
    If has Then
        ImageDo(6).Enabled = Doc.Frame1.Count > 1
        AniDo(4).Enabled = Doc.Now1.Count > 1
        AniDo(6).Enabled = Doc.FrameAt > 0: AniDo(7).Enabled = Doc.FrameAt < Doc.Now1.Count - 1
        ToolDo(10).Enabled = Doc.Kind <> docIcon
    End If
    AniDo(0).Checked = mPlaying
End Sub

' Another file, or none, is shown now.
Private Sub ShowDoc()
    mDraw.DropSelection
    mDraw.ResetView
    StopTime
    If Doc Is Nothing Then
        If Tool = "hot" Then Tool = "pencil"
    Else
        If Doc.Kind = docIcon And Tool = "hot" Then Tool = "pencil"
        mImages.Follow
    End If
    ShowHex
    Arrange
End Sub

' The document changed: undo, sizes and frames come here; Edited (below) is for the dots alone.
Private Sub Renew()
    mDraw.DropSelection
    If Not Doc Is Nothing Then
        mImages.Follow
        If Doc.Kind = docAnimated Then mFrames.Follow
    End If
    Set mCursors = Nothing
    ShowTabs
    DrawImages
    ShowCommands
End Sub

Private Sub mDraw_Edited()
    Set mCursors = Nothing
    ShowTabs
    DrawImages
    ShowCommands
End Sub

Private Sub mDraw_ViewChanged()
    DrawStatus
End Sub

Private Sub mDraw_Moved(ByVal X As Long, ByVal Y As Long, ByVal Inside As Boolean)
    Static was As String
    Dim s As String, c As Long
    If Inside Then
        c = Doc.Img.Dot(X, Y)
        s = X & ", " & Y & "   " & IIf(AlphaOf(c) = 0, "transparent", HexOf(c) & IIf(AlphaOf(c) < 255, " opacity " & AlphaOf(c), ""))
    End If
    If s <> was Then was = s: DrawStatus s
End Sub

Private Sub mDraw_ColorPicked(ByVal Button As Long, ByVal C As Long)
    If Button = 2 Then Back = C Else Fore = C
    ShowHex
    mColors.Draw
End Sub

Private Sub mDraw_TextAsked(ByVal X As Long, ByVal Y As Long)
    Dim i As PicImage, b As LetterBox
    Set b = New LetterBox
    Set i = b.Ask(Me, Fore)
    If i Is Nothing Then Exit Sub
    mDraw.Paste i, X, Y
    PickTool "select"
End Sub

' ---------------------------------------------------------------- the panes

Private Sub mTools_Picked(ByVal Key As String)
    PickTool Key
End Sub

Private Sub PickTool(ByVal Key As String)
    If Key = "hot" Then
        If Doc Is Nothing Then Exit Sub
        If Doc.Kind = docIcon Then Exit Sub
    End If
    Tool = Key
    mTools.Draw
    DrawStatus
End Sub

Private Sub mImages_Picked(ByVal Index As Long)
    If Index = Doc.SizeAt Then Exit Sub
    Doc.SizeAt = Index
    mDraw.ResetView
    Renew
End Sub

Private Sub mImages_Asked(ByVal Key As String)
    Do1 Key
End Sub

Private Sub mFrames_Picked(ByVal Index As Long)
    If Index = Doc.FrameAt Then Exit Sub
    Doc.FrameAt = Index
    Renew
End Sub

Private Sub mFrames_Asked(ByVal Key As String)
    Do1 Key
End Sub

Private Sub mColors_Changed()
    ShowHex
    mColors.Draw
End Sub

Private Function HexOf(ByVal C As Long) As String
    HexOf = "#" & Right$("00000" & Hex$(C And &HFFFFFF), 6)
End Function

Private Sub ShowHex()
    mFilling = True
    HexText.Text = HexOf(Fore)
    mFilling = False
End Sub

Private Sub HexText_Change()
    Dim s As String, k As Long
    If mFilling Then Exit Sub
    s = HexText.Text
    If Left$(s, 1) = "#" Then s = Mid$(s, 2)
    If Len(s) <> 6 Then Exit Sub
    For k = 1 To 6
        If InStr("0123456789abcdefABCDEF", Mid$(s, k, 1)) = 0 Then Exit Sub
    Next
    Fore = Argb(AlphaOf(Fore), CLng("&H" & Mid$(s, 1, 2)), CLng("&H" & Mid$(s, 3, 2)), CLng("&H" & Mid$(s, 5, 2)))
    mColors.Draw
End Sub

Private Sub HexText_LostFocus()
    ShowHex
End Sub

Private Sub HotXText_LostFocus()
    TakeHot
End Sub

Private Sub HotYText_LostFocus()
    TakeHot
End Sub

Private Sub TakeHot()
    Dim x As Long, y As Long
    If Doc Is Nothing Then Exit Sub
    If Doc.Kind = docIcon Then Exit Sub
    x = Val(HotXText.Text): y = Val(HotYText.Text)
    If x >= Doc.Img.W Then x = Doc.Img.W - 1
    If y >= Doc.Img.H Then y = Doc.Img.H - 1
    If x <> Doc.Img.HotX Or y <> Doc.Img.HotY Then
        Doc.Keep
        Doc.PointAt x, y
        mDraw_Edited
    End If
    HotXText.Text = CStr(Doc.Img.HotX): HotYText.Text = CStr(Doc.Img.HotY)
End Sub

Private Sub TimeText_LostFocus()
    Dim v As Long
    If Doc Is Nothing Then Exit Sub
    v = Val(TimeText.Text)
    If v < 1 Then v = 1
    If v <> Doc.Frame1.Ticks Then
        Doc.Keep
        Doc.Frame1.Ticks = v
        Call ShowTabs: ShowCommands
    End If
    TimeText.Text = CStr(v)
End Sub

' A click into a text box chooses all that is in it, so that typing replaces it.
Private Sub Whole(ByVal T As TextBox)
    If mFresh And T.SelLength = 0 Then T.SelStart = 0: T.SelLength = Len(T.Text)
    mFresh = False
End Sub

Private Sub HexText_GotFocus(): mFresh = True: HexText.SelStart = 0: HexText.SelLength = Len(HexText.Text): End Sub
Private Sub HexText_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single): Whole HexText: End Sub
Private Sub HotXText_GotFocus(): mFresh = True: HotXText.SelStart = 0: HotXText.SelLength = Len(HotXText.Text): End Sub
Private Sub HotXText_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single): Whole HotXText: End Sub
Private Sub HotYText_GotFocus(): mFresh = True: HotYText.SelStart = 0: HotYText.SelLength = Len(HotYText.Text): End Sub
Private Sub HotYText_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single): Whole HotYText: End Sub
Private Sub TimeText_GotFocus(): mFresh = True: TimeText.SelStart = 0: TimeText.SelLength = Len(TimeText.Text): End Sub
Private Sub TimeText_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single): Whole TimeText: End Sub

' Enter in a text box takes what is written.
Private Sub TakeKey(ByRef KeyAscii As Integer)
    If KeyAscii = 13 Then KeyAscii = 0: DrawBox.SetFocus
End Sub

Private Sub HexText_KeyPress(KeyAscii As Integer): TakeKey KeyAscii: End Sub
Private Sub HotXText_KeyPress(KeyAscii As Integer): TakeKey KeyAscii: End Sub
Private Sub HotYText_KeyPress(KeyAscii As Integer): TakeKey KeyAscii: End Sub
Private Sub TimeText_KeyPress(KeyAscii As Integer): TakeKey KeyAscii: End Sub

' ---------------------------------------------------------------- time

Private Sub StopTime()
    mPlaying = False: mTrying = False
    mFrames.Playing = False
    Ticker.Enabled = False
    Set mCursors = Nothing
End Sub

Private Sub Pace()
    Dim n As Long
    n = Doc.Now1.Frames(mShown).Ticks * 1000& \ 60
    If n < 10 Then n = 10
    If n > 60000 Then n = 60000
    If Ticker.Interval <> n Then Ticker.Interval = n
    Ticker.Enabled = True
End Sub

Private Sub Ticker_Timer()
    On Error GoTo Fault
    If Doc Is Nothing Or Not (mPlaying Or mTrying) Then Ticker.Enabled = False: Exit Sub
    mShown = mShown + 1
    If mShown >= Doc.Now1.Count Then mShown = 0
    If mPlaying Then DrawPreview
    If mTrying Then ShowCursor1
    Pace
    Exit Sub
Fault:
    Ticker.Enabled = False
    Oops "Ticker_Timer"
End Sub

Private Sub PlayOrStop()
    mPlaying = Not mPlaying
    mFrames.Playing = mPlaying
    mShown = Doc.FrameAt
    If mPlaying Then Pace
    mFrames.Draw
    DrawPreview
    ShowCommands
End Sub

' The mouse comes over TryBox: it gets the cursor, as Windows itself makes it from a file.
Private Sub TryBox_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error GoTo Fault
    If Doc Is Nothing Then Exit Sub
    If mTrying Then Exit Sub
    If mCursors Is Nothing Then MakeCursors
    If mShown >= Doc.Now1.Count Then mShown = 0
    If Doc.Kind <> docAnimated Then mShown = 0
    ShowCursor1
    TryBox.MousePointer = vbCustom
    If Doc.Now1.Count > 1 Then mTrying = True: Pace
    Exit Sub
Fault:
    Oops "TryBox_MouseMove"
End Sub

Private Sub TryBox_MouseLeave()
    mTrying = False
End Sub

Private Sub ShowCursor1()
    If mCursors Is Nothing Then Exit Sub
    Set TryBox.MouseIcon = mCursors(mShown + 1)
    If mTrying Then Screen.MousePointer = Screen.MousePointer      ' it is seen at once: a new MouseIcon alone waits until the mouse moves
End Sub

Private Sub MakeCursors()
    Dim k As Long, d As IconDoc, f As AniFrame, path As String, i As PicImage
    Set mCursors = New Collection
    path = TempFile(".cur")
    For k = 0 To Doc.Now1.Count - 1
        Set i = Doc.ImgOf(k)
        Set f = New AniFrame
        f.Add i
        Set d = New IconDoc
        d.Kind = docCursor
        d.Now1.Insert 0, f
        WriteDoc d, path
        mCursors.Add LoadPicture(path, vbLPCustom, , i.W, i.H)
    Next
    Kill path
End Sub

' ---------------------------------------------------------------- commands

Private Sub Strip_Clicked(ByVal Key As String)
    Do1 Key
End Sub

Public Sub Do1(ByVal Key As String)
    Dim i As PicImage, f As AniFrame, n As Long, filled As Boolean, b As SizeBox, k As Long
    On Error GoTo Fault
    Select Case Key
    Case "new": NewDoc: Exit Sub
    Case "open": OpenDocs: Exit Sub
    Case "exit": Unload Me: Exit Sub
    Case "about": MsgBox APP_NAME & " " & App.Major & "." & App.Minor & "." & App.Revision & vbCrLf & vbCrLf & "Draws icons, cursors and animated cursors." & vbCrLf & "Made with UBE.", vbInformation, APP_NAME: Exit Sub
    Case "grid"
        GridOn = Not GridOn
        SaveSetting SETTINGS_KEY, "Window", "Grid", IIf(GridOn, "1", "0")
        mDraw.Draw: ShowCommands: Exit Sub
    Case "dark"
        PickTheme Not IsDark
        SaveSetting SETTINGS_KEY, "Window", "Dark", IIf(IsDark, "1", "0")
        Call Looks: Arrange: Exit Sub
    End Select
    If Left$(Key, 5) = "tool " Then PickTool Mid$(Key, 6): Exit Sub
    If Doc Is Nothing Or Key = "" Then Exit Sub
    Select Case Key
    Case "save": SaveDoc Doc, False
    Case "saveas": SaveDoc Doc, True
    Case "close": CloseDoc Doc
    Case "undo": If Doc.CanUndo Then Doc.Undo: Renew
    Case "redo": If Doc.CanRedo Then Doc.Redo: Renew
    Case "cut": ImageToClip mDraw.Selected, Me.hWnd: mDraw.EraseSelected
    Case "copy": ImageToClip mDraw.Selected, Me.hWnd
    Case "paste"
        Set i = ImageOfClip(Me.hWnd)
        If i Is Nothing Then MsgBox "There is no picture on the clipboard.", vbInformation, APP_NAME: Exit Sub
        mDraw.Paste i, IIf(i.W < Doc.Img.W, (Doc.Img.W - i.W) \ 2, 0), IIf(i.H < Doc.Img.H, (Doc.Img.H - i.H) \ 2, 0)
        PickTool "select"
    Case "delete": mDraw.EraseSelected
    Case "selectall": PickTool "select": mDraw.SelectAll
    Case "selectnone": mDraw.DropSelection: mDraw.Draw
    Case "zoomin": mDraw.Zoom 1
    Case "zoomout": mDraw.Zoom -1
    Case "zoomfit": mDraw.Zoom 0
    Case "ghost": GhostOn = Not GhostOn: mFrames.Draw: mDraw.Draw: ShowCommands
    Case "fliph", "flipv", "turnr", "turnl"
        Doc.Keep
        Set Doc.Img = Doc.Img.Turned(Mid$(Key, 5))
        Renew
    Case "addsize"
        Set b = New SizeBox
        n = b.Ask(Me, filled)
        If n > 0 Then Doc.Keep: Doc.AddSize n, filled: mDraw.ResetView: Renew
    Case "removesize"
        If Doc.Frame1.Count > 1 Then Doc.Keep: Doc.RemoveSize: mDraw.ResetView: Renew
    End Select
    If Doc Is Nothing Then Exit Sub
    If Doc.Kind <> docAnimated Then Exit Sub
    Select Case Key
    Case "play": PlayOrStop
    Case "addframe", "copyframe"
        Doc.Keep
        Set f = Doc.Frame1.Clone
        If Key = "addframe" Then
            For k = 0 To f.Count - 1
                Set i = New PicImage
                i.Start f.Img(k).W, f.Img(k).H
                i.HotX = f.Img(k).HotX: i.HotY = f.Img(k).HotY
                Set f.Img(k) = i
            Next
        End If
        Doc.Now1.Insert Doc.FrameAt + 1, f
        Doc.FrameAt = Doc.FrameAt + 1
        Renew
    Case "removeframe"
        If Doc.Now1.Count > 1 Then
            Doc.Keep
            Doc.Now1.Remove Doc.FrameAt
            If Doc.FrameAt >= Doc.Now1.Count Then Doc.FrameAt = Doc.Now1.Count - 1
            Renew
        End If
    Case "frameleft", "frameright"
        n = Doc.FrameAt + IIf(Key = "frameleft", -1, 1)
        If n >= 0 And n < Doc.Now1.Count Then
            Doc.Keep
            Set f = Doc.Frame1
            Doc.Now1.Remove Doc.FrameAt
            Doc.Now1.Insert n, f
            Doc.FrameAt = n
            Renew
        End If
    Case "sametime"
        Doc.Keep
        For k = 0 To Doc.Now1.Count - 1: Doc.Now1.Frames(k).Ticks = Doc.Frame1.Ticks: Next
        Renew
    End Select
    Exit Sub
Fault:
    If Err.Number = vbObjectError + 1001 Then MsgBox Err.Description, vbExclamation, APP_NAME Else Oops "Do1 " & Key
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim k As String
    On Error GoTo Fault
    If TypeOf ActiveControl Is TextBox Then
        If Shift = vbCtrlMask And KeyCode = vbKeyA Then ActiveControl.SelStart = 0: ActiveControl.SelLength = Len(ActiveControl.Text): KeyCode = 0
        Exit Sub
    End If
    If Shift = vbCtrlMask Then
        Select Case KeyCode
        Case vbKeyZ: k = "undo"
        Case vbKeyY: k = "redo"
        Case vbKeyX: k = "cut"
        Case vbKeyC: k = "copy"
        Case vbKeyV: k = "paste"
        Case vbKeyA: k = "selectall"
        Case vbKeyW: k = "close"
        End Select
    ElseIf Shift = vbCtrlMask + vbShiftMask Then
        If KeyCode = vbKeyZ Then k = "redo"
        If KeyCode = vbKeyS Then k = "saveas"
    ElseIf Shift = 0 Or Shift = vbShiftMask Then
        Select Case KeyCode
        Case vbKeyS: k = "tool select"
        Case vbKeyM: k = "tool move"
        Case vbKeyP: k = "tool pencil"
        Case vbKeyE: k = "tool eraser"
        Case vbKeyF: k = "tool fill"
        Case vbKeyI: k = "tool pick"
        Case vbKeyL: k = "tool line"
        Case vbKeyR: k = "tool rect"
        Case vbKeyO: k = "tool circle"
        Case vbKeyT: k = "tool text"
        Case vbKeyH: k = "tool hot"
        Case vbKeyG: k = "grid"
        Case vbKeyAdd, 187: k = "zoomin"
        Case vbKeySubtract, 189: k = "zoomout"
        Case vbKey0, vbKeyNumpad0: k = "zoomfit"
        Case vbKeyDelete: k = "delete"
        Case vbKeyEscape: k = "selectnone"
        Case vbKeyLeft, vbKeyRight, vbKeyUp, vbKeyDown
            If Doc Is Nothing Or (Tool <> "select" And Tool <> "move") Then Exit Sub
            mDraw.Nudge (KeyCode = vbKeyLeft) - (KeyCode = vbKeyRight), (KeyCode = vbKeyUp) - (KeyCode = vbKeyDown)
            KeyCode = 0
        End Select
    End If
    If k <> "" Then KeyCode = 0: Do1 k
    Exit Sub
Fault:
    Oops "Form_KeyDown"
End Sub

' ---------------------------------------------------------------- files

Private Sub NewDoc()
    Static number As Long
    Dim kind As Long, sizes As String, w() As String, k As Long, d As IconDoc, f As AniFrame, i As PicImage, b As NewBox
    Set b = New NewBox
    If Not b.Ask(Me, kind, sizes) Then Exit Sub
    number = number + 1
    Set d = New IconDoc
    d.Kind = kind
    d.Title = "Untitled" & number & Choose(kind + 1, ".ico", ".cur", ".ani")
    Set f = New AniFrame
    w = Split(Trim$(sizes), " ")
    For k = 0 To UBound(w)
        Set i = New PicImage
        i.Start Val(w(k)), Val(w(k))
        f.Add i
        If Val(w(k)) = 32 Then d.SizeAt = k
    Next
    d.Now1.Insert 0, f
    mDocs.Add d
    Set Doc = d
    ShowDoc
End Sub

Private Sub OpenDocs()
    Dim p As String
    p = AskFile("Open", False, FILES_ALL, 1, "")
    If p <> "" Then OpenPath p
End Sub

Public Sub OpenPath(ByVal Path As String)
    Dim d As IconDoc, k As Long
    Path = FullPath(Path)
    For k = 1 To mDocs.Count
        Set d = mDocs(k)
        If SamePath(d.Path, Path) Then Set Doc = d: ShowDoc: Exit Sub
    Next
    On Error GoTo no
    If IsProgram(Path) Then OpenProgram Path: Exit Sub
    Set d = ReadDoc(Path)
    On Error GoTo 0
    mDocs.Add d
    Set Doc = d
    ShowDoc
    Exit Sub
no:
    MsgBox "This file cannot be opened:" & vbCrLf & Path & vbCrLf & vbCrLf & Err.Description, vbExclamation, APP_NAME
End Sub

' Icons out of a program: each that is chosen gets a tab, without a file of its own yet.
Private Sub OpenProgram(ByVal Path As String)
    Dim s As BinaryIcons, picked() As Long, n As Long, k As Long, b As PickBox, d As IconDoc
    Set s = New BinaryIcons
    s.ReadFile Path
    If s.Count = 0 Then Err.Raise vbObjectError + 1000, "MainWindow", "There are no icons or cursors in it."
    If s.Count = 1 Then
        n = 1: ReDim picked(0 To 0)
    Else
        Set b = New PickBox
        n = b.Ask(Me, s, NamePart(Path), picked)
    End If
    If n = 0 Then Exit Sub
    For k = 0 To n - 1
        Set d = s.DocOf(picked(k))
        mDocs.Add d
        Set Doc = d
    Next
    ShowDoc
End Sub

' The files on the command line, in quotation marks or not.
Public Sub OpenLine(ByVal Line1 As String)
    Dim k As Long, c As String, s As String, quoted As Boolean
    For k = 1 To Len(Line1) + 1
        c = Mid$(Line1 & " ", k, 1)
        If c = """" Then
            quoted = Not quoted
        ElseIf c = " " And (Not quoted Or k > Len(Line1)) Then
            If s <> "" Then OpenPath s
            s = ""
        Else
            s = s & c
        End If
    Next
End Sub

' False when it was not saved. A file that was read from an old format, and one without a name, always asks for the name.
Private Function SaveDoc(ByVal D As IconDoc, ByVal AskName As Boolean) As Boolean
    Dim p As String, kinds As String, kind As Long, which As Long, thinned As Boolean, why As String
    mDraw.DropSelection
    mDraw.Draw
    p = D.Path: kind = D.Kind
    If AskName Or p = "" Or D.OldText <> "" Then
        which = 1
        If kind = docAnimated Then
            kinds = "Animated cursor (*.ani)|*.ani"
        Else
            kinds = "Icon (*.ico)|*.ico|Cursor (*.cur)|*.cur"
            which = kind + 1
        End If
        p = AskFile("Save As", True, kinds, which, IIf(p = "", D.Title, p))
        If p = "" Then Exit Function
        If kind <> docAnimated Then
            If LCase$(Right$(p, 4)) = ".cur" Then kind = docCursor
            If LCase$(Right$(p, 4)) = ".ico" Then kind = docIcon
        End If
    End If
    On Error GoTo no
    which = D.Kind
    D.Kind = kind
    If D.HasDoubles Then D.Keep: thinned = True: D.Thin
    WriteDoc D, p
    On Error GoTo 0
    D.Path = p
    D.Title = NamePart(p)
    D.Saved
    SaveDoc = True
    If D Is Doc Then ShowDoc
    Exit Function
no:
    D.Kind = which
    why = Err.Description
    If thinned Then D.Undo: ShowDoc
    MsgBox "The file could not be saved:" & vbCrLf & p & vbCrLf & vbCrLf & why, vbExclamation, APP_NAME
End Function

' False when the user wants to keep it open.
Private Function MayClose(ByVal D As IconDoc) As Boolean
    MayClose = True
    If Not D.Changed Then Exit Function
    Set Doc = D
    ShowDoc
    Select Case MsgBox("Save the changes to " & D.Title & "?", vbYesNoCancel Or vbQuestion, APP_NAME)
    Case vbYes: MayClose = SaveDoc(D, False)
    Case vbCancel: MayClose = False
    End Select
End Function

Private Sub CloseDoc(ByVal D As IconDoc)
    Dim k As Long, at As Long
    If Not MayClose(D) Then Exit Sub
    For k = 1 To mDocs.Count
        If mDocs(k) Is D Then at = k
    Next
    mDocs.Remove at
    If D Is Doc Then
        If at > mDocs.Count Then at = mDocs.Count
        If at = 0 Then Set Doc = Nothing Else Set Doc = mDocs(at)
    End If
    ShowDoc
End Sub

Private Sub Tabs_Picked(ByVal Index As Long)
    If mDocs(Index + 1) Is Doc Then Exit Sub
    Set Doc = mDocs(Index + 1)
    ShowDoc
End Sub

Private Sub Tabs_CloseAsked(ByVal Index As Long)
    CloseDoc mDocs(Index + 1)
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Dim k As Long
    On Error GoTo Fault
    For k = 1 To mDocs.Count
        If Not MayClose(mDocs(k)) Then Cancel = True: Exit Sub
    Next
    Exit Sub
Fault:
    Cancel = True
    Oops "Form_QueryUnload"
End Sub

Private Sub Form_Unload(Cancel As Integer)
    StopTime
    Set Doc = Nothing
End Sub


Private Sub FileDo_Click(Index As Integer): Do1 FileDo(Index).Tag: End Sub
Private Sub EditDo_Click(Index As Integer): Do1 EditDo(Index).Tag: End Sub
Private Sub ViewDo_Click(Index As Integer): Do1 ViewDo(Index).Tag: End Sub
Private Sub ImageDo_Click(Index As Integer): Do1 ImageDo(Index).Tag: End Sub
Private Sub AniDo_Click(Index As Integer): Do1 AniDo(Index).Tag: End Sub
Private Sub ToolDo_Click(Index As Integer): Do1 ToolDo(Index).Tag: End Sub
Private Sub HelpDo_Click(Index As Integer): Do1 HelpDo(Index).Tag: End Sub
