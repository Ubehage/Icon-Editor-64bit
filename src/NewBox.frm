VERSION 5.00
Begin VB.Form NewBox
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "New"
   ClientHeight    =   3300
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4500
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3300
   ScaleWidth      =   4500
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.OptionButton KindOption
      Caption         =   "&Icon (.ico)"
      Index           =   0
      Height          =   300
      Left            =   180
      TabIndex        =   0
      Top             =   180
      Width           =   2400
   End
   Begin VB.OptionButton KindOption
      Caption         =   "&Cursor (.cur)"
      Index           =   1
      Height          =   300
      Left            =   180
      TabIndex        =   1
      Top             =   510
      Width           =   2400
   End
   Begin VB.OptionButton KindOption
      Caption         =   "&Animated cursor (.ani)"
      Index           =   2
      Height          =   300
      Left            =   180
      TabIndex        =   2
      Top             =   840
      Width           =   2400
   End
   Begin VB.Label SizeLabel
      Caption         =   "Sizes to begin with:"
      Height          =   240
      Left            =   180
      TabIndex        =   3
      Top             =   1290
      Width           =   3600
   End
   Begin VB.CheckBox SizeCheck
      Caption         =   "256 x 256"
      Index           =   0
      Height          =   300
      Left            =   180
      TabIndex        =   4
      Top             =   1590
      Width           =   1320
   End
   Begin VB.CheckBox SizeCheck
      Caption         =   "64 x 64"
      Index           =   1
      Height          =   300
      Left            =   1560
      TabIndex        =   5
      Top             =   1590
      Width           =   1320
   End
   Begin VB.CheckBox SizeCheck
      Caption         =   "48 x 48"
      Index           =   2
      Height          =   300
      Left            =   2940
      TabIndex        =   6
      Top             =   1590
      Width           =   1320
   End
   Begin VB.CheckBox SizeCheck
      Caption         =   "32 x 32"
      Index           =   3
      Height          =   300
      Left            =   180
      TabIndex        =   7
      Top             =   1920
      Width           =   1320
   End
   Begin VB.CheckBox SizeCheck
      Caption         =   "24 x 24"
      Index           =   4
      Height          =   300
      Left            =   1560
      TabIndex        =   8
      Top             =   1920
      Width           =   1320
   End
   Begin VB.CheckBox SizeCheck
      Caption         =   "16 x 16"
      Index           =   5
      Height          =   300
      Left            =   2940
      TabIndex        =   9
      Top             =   1920
      Width           =   1320
   End
   Begin VB.CommandButton OkButton
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   1860
      TabIndex        =   10
      Top             =   2745
      Width           =   1200
   End
   Begin VB.CommandButton CancelButton
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3180
      TabIndex        =   11
      Top             =   2745
      Width           =   1200
   End
End
Attribute VB_Name = "NewBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' What a new file is, and its sizes.
Option Explicit

Private mOk As Boolean

' Sizes: "48 32 16 ". False when the user does not want to.
Public Function Ask(ByVal Owner As Form, ByRef Kind As Long, ByRef Sizes As String) As Boolean
    Dim k As Long
    DressForm Me
    KindOption(0).Value = True
    Me.Show vbModal, Owner
    Ask = mOk
    If mOk Then
        For k = 0 To 2
            If KindOption(k).Value Then Kind = k
        Next
        Sizes = Chosen1()
    End If
    Unload Me
End Function

Private Function Chosen1() As String
    Dim k As Long
    For k = 0 To 5
        If SizeCheck(k).Value = vbChecked Then Chosen1 = Chosen1 & Val(SizeCheck(k).Caption) & " "
    Next
End Function

Private Sub KindOption_Click(Index As Integer)
    Dim k As Long, usual As String
    usual = IIf(Index = 0, "101111", "011100")
    For k = 0 To 5: SizeCheck(k).Value = IIf(Mid$(usual, k + 1, 1) = "1", vbChecked, vbUnchecked): Next
End Sub

Private Sub OkButton_Click()
    If Chosen1() = "" Then MsgBox "Choose at least one size.", vbInformation, APP_NAME: Exit Sub
    mOk = True
    Me.Hide
End Sub

Private Sub CancelButton_Click()
    Me.Hide
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If UnloadMode = vbFormControlMenu Then Cancel = True: Me.Hide
End Sub
