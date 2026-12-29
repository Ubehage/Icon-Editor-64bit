VERSION 5.00
Begin VB.Form SizeBox
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add a Size"
   ClientHeight    =   2250
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4200
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2250
   ScaleWidth      =   4200
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Label SizeLabel
      Caption         =   "&Width and height:"
      Height          =   240
      Left            =   180
      TabIndex        =   0
      Top             =   225
      Width           =   1500
   End
   Begin VB.ComboBox SizeCombo
      Left            =   1740
      TabIndex        =   1
      Top             =   180
      Width           =   1200
   End
   Begin VB.OptionButton FromOption
      Caption         =   "&Made from the chosen image"
      Index           =   0
      Value           =   -1  'True
      Height          =   300
      Left            =   180
      TabIndex        =   2
      Top             =   720
      Width           =   3800
   End
   Begin VB.OptionButton FromOption
      Caption         =   "&Empty"
      Index           =   1
      Height          =   300
      Left            =   180
      TabIndex        =   3
      Top             =   1050
      Width           =   3800
   End
   Begin VB.CommandButton OkButton
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   1560
      TabIndex        =   4
      Top             =   1695
      Width           =   1200
   End
   Begin VB.CommandButton CancelButton
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   2880
      TabIndex        =   5
      Top             =   1695
      Width           =   1200
   End
End
Attribute VB_Name = "SizeBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' The size of an image to add.
Option Explicit

Private mOk As Boolean

' 0 when the user does not want to.
Public Function Ask(ByVal Owner As Form, ByRef Filled As Boolean) As Long
    Dim k As Long, s As Long
    DressForm Me
    For k = 1 To 11
        s = Choose(k, 16, 20, 24, 32, 40, 48, 64, 72, 96, 128, 256)
        If Not Doc.HasSize(s) Then SizeCombo.AddItem CStr(s)
    Next
    If SizeCombo.ListCount > 0 Then SizeCombo.ListIndex = 0
    Me.Show vbModal, Owner
    If mOk Then Ask = Val(SizeCombo.Text): Filled = FromOption(0).Value
    Unload Me
End Function

Private Sub OkButton_Click()
    Dim s As Long
    s = Val(SizeCombo.Text)
    If s < 1 Or s > 256 Then MsgBox "The size must be from 1 to 256.", vbInformation, APP_NAME: Exit Sub
    If Doc.HasSize(s) Then MsgBox "The file has an image of this size already.", vbInformation, APP_NAME: Exit Sub
    mOk = True
    Me.Hide
End Sub

Private Sub CancelButton_Click()
    Me.Hide
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If UnloadMode = vbFormControlMenu Then Cancel = True: Me.Hide
End Sub
