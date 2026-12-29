VERSION 5.00
Begin VB.Form LetterBox
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Text"
   ClientHeight    =   2700
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4800
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2700
   ScaleWidth      =   4800
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Label TextLabel
      Caption         =   "&Text:"
      Height          =   240
      Left            =   180
      TabIndex        =   0
      Top             =   225
      Width           =   780
   End
   Begin VB.TextBox TextText
      Height          =   315
      Left            =   1320
      TabIndex        =   1
      Top             =   180
      Width           =   3300
   End
   Begin VB.Label FontLabel
      Caption         =   "&Font:"
      Height          =   240
      Left            =   180
      TabIndex        =   2
      Top             =   705
      Width           =   780
   End
   Begin VB.ComboBox FontCombo
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      Left            =   1320
      TabIndex        =   3
      Top             =   660
      Width           =   3300
   End
   Begin VB.Label HighLabel
      Caption         =   "&Pixels high:"
      Height          =   240
      Left            =   180
      TabIndex        =   4
      Top             =   1185
      Width           =   1120
   End
   Begin VB.TextBox HighText
      Text            =   "12"
      Height          =   315
      Left            =   1320
      TabIndex        =   5
      Top             =   1140
      Width           =   600
   End
   Begin VB.CheckBox BoldCheck
      Caption         =   "&Bold"
      Height          =   300
      Left            =   2160
      TabIndex        =   6
      Top             =   1140
      Width           =   1100
   End
   Begin VB.CheckBox ItalicCheck
      Caption         =   "&Italic"
      Height          =   300
      Left            =   3360
      TabIndex        =   7
      Top             =   1140
      Width           =   1100
   End
   Begin VB.CommandButton OkButton
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   2160
      TabIndex        =   8
      Top             =   2145
      Width           =   1200
   End
   Begin VB.CommandButton CancelButton
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3480
      TabIndex        =   9
      Top             =   2145
      Width           =   1200
   End
   Begin VB.PictureBox Sheet
      AutoRedraw      =   -1  'True
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      ForeColor       =   &H00000000&
      Height          =   300
      Left            =   0
      ScaleMode       =   3  'Pixel
      TabIndex        =   20
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   300
   End
End
Attribute VB_Name = "LetterBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' A text that becomes a part of the image.
Option Explicit

Private mOk As Boolean

' The text in the colour Ink, or Nothing.
Public Function Ask(ByVal Owner As Form, ByVal Ink As Long) As PicImage
    Dim k As Long
    DressForm Me
    For k = 0 To Screen.FontCount - 1
        If Left$(Screen.Fonts(k), 1) <> "@" And Screen.Fonts(k) <> "" Then FontCombo.AddItem Screen.Fonts(k)
    Next
    For k = 0 To FontCombo.ListCount - 1
        If FontCombo.List(k) = UI_FACE Then FontCombo.ListIndex = k
    Next
    If FontCombo.ListIndex < 0 And FontCombo.ListCount > 0 Then FontCombo.ListIndex = 0
    Me.Show vbModal, Owner
    If mOk Then Set Ask = Picture1(Ink)
    Unload Me
End Function

' Black letters on white tell how much of each dot is covered.
Private Function Picture1(ByVal Ink As Long) As PicImage
    Dim w As Long, h As Long, x As Long, y As Long, c As Long, i As PicImage, a As Long, x0 As Long, y0 As Long, x1 As Long, y1 As Long
    Sheet.Font.Name = FontCombo.Text
    Sheet.Font.Size = Val(HighText.Text) * Screen.TwipsPerPixelY / 20
    Sheet.Font.Bold = BoldCheck.Value = vbChecked: Sheet.Font.Italic = ItalicCheck.Value = vbChecked
    w = Sheet.TextWidth(TextText.Text) + 8: h = Sheet.TextHeight("Ag") + 4
    If w > 512 Then w = 512
    Sheet.Move 0, 0, w * Screen.TwipsPerPixelX, h * Screen.TwipsPerPixelY
    Sheet.Cls
    Sheet.CurrentX = 4: Sheet.CurrentY = 2
    Sheet.Print TextText.Text;
    Set i = New PicImage
    i.Start w, h
    x0 = w: y0 = h: x1 = -1: y1 = -1
    For y = 0 To h - 1
        For x = 0 To w - 1
            c = Sheet.Point(x, y)
            a = 255 - ((c And 255) + ((c \ 256) And 255) + ((c \ 65536) And 255)) \ 3
            If a > 0 Then
                i.Dot(x, y) = Argb(a * AlphaOf(Ink) \ 255, RedOf(Ink), GreenOf(Ink), BlueOf(Ink))
                If x < x0 Then x0 = x
                If x > x1 Then x1 = x
                If y < y0 Then y0 = y
                If y > y1 Then y1 = y
            End If
        Next
    Next
    If x1 >= 0 Then Set Picture1 = i.Part(x0, y0, x1 - x0 + 1, y1 - y0 + 1)
End Function

Private Sub OkButton_Click()
    If Val(HighText.Text) < 4 Or Val(HighText.Text) > 256 Then MsgBox "The height must be from 4 to 256.", vbInformation, APP_NAME: Exit Sub
    If Trim$(TextText.Text) = "" Then MsgBox "Write a text first.", vbInformation, APP_NAME: Exit Sub
    mOk = True
    Me.Hide
End Sub

Private Sub CancelButton_Click()
    Me.Hide
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If UnloadMode = vbFormControlMenu Then Cancel = True: Me.Hide
End Sub
