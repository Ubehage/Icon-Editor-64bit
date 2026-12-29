VERSION 5.00
Begin VB.Form FileBox
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Open"
   ClientHeight    =   6000
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8400
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6000
   ScaleWidth      =   8400
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Label Label2
      Caption         =   "File &name:"
      Height          =   240
      Left            =   180
      TabIndex        =   0
      Top             =   4875
      Width           =   960
   End
   Begin VB.TextBox NameText
      Height          =   345
      Left            =   1200
      TabIndex        =   1
      Top             =   4830
      Width           =   5460
   End
   Begin VB.Label Label1
      Caption         =   "&Folder:"
      Height          =   240
      Left            =   180
      TabIndex        =   2
      Top             =   225
      Width           =   900
   End
   Begin VB.TextBox FolderText
      Height          =   345
      Left            =   1200
      TabIndex        =   3
      Top             =   180
      Width           =   5940
   End
   Begin VB.CommandButton UpIt
      Caption         =   "&Up"
      Height          =   375
      Left            =   7260
      TabIndex        =   4
      Top             =   165
      Width           =   960
   End
   Begin VB.ListBox Items
      Height          =   4020
      Left            =   180
      TabIndex        =   5
      Top             =   660
      Width           =   8040
   End
   Begin VB.Label Label3
      Caption         =   "&Kind:"
      Height          =   240
      Left            =   180
      TabIndex        =   6
      Top             =   5355
      Width           =   1020
   End
   Begin VB.ComboBox FilterList
      Left            =   1200
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   5295
      Width           =   5460
   End
   Begin VB.CommandButton TakeIt
      Caption         =   "Open"
      Default         =   -1  'True
      Height          =   390
      Left            =   6840
      TabIndex        =   8
      Top             =   4815
      Width           =   1380
   End
   Begin VB.CommandButton LeaveIt
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   390
      Left            =   6840
      TabIndex        =   9
      Top             =   5280
      Width           =   1380
   End
End
Attribute VB_Name = "FileBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' Asks for a file where the system has no dialog of its own for that: Linux (from UBE's IDE). See FilePick.
Option Explicit

Private mFolder As String        ' with a slash after it; it is kept for the next time
Private mSaving As Boolean, mAnswer As String, mPatterns() As String

Public Function Ask(ByVal Title As String, ByVal Saving As Boolean, ByVal Filter As String, ByVal Which As Long, ByVal Name As String) As String
    Dim w() As String, k As Long
    mAnswer = ""                              ' (a form keeps its variables when it is unloaded)
    DressForm Me
    Caption = Title
    mSaving = Saving
    TakeIt.Caption = IIf(Saving, "Save", "Open")
    If InStr(Name, SLASH) > 0 Then mFolder = FolderPart(Name)
    If mFolder = "" And Not Doc Is Nothing Then mFolder = FolderPart(Doc.Path)
    If mFolder = "" Or Not IsFolder(mFolder) Then mFolder = WithSlash(CurDir$)
    NameText.Text = NamePart(Name)
    w = Split(Filter, "|")
    ReDim mPatterns(0 To UBound(w) \ 2)
    For k = 0 To UBound(w) - 1 Step 2
        FilterList.AddItem w(k)
        mPatterns(k \ 2) = w(k + 1)
    Next
    FilterList.ListIndex = Which - 1          ' (it fills the list)
    Show vbModal, MainWindow
    Ask = mAnswer
End Function

Private Function WithSlash(ByVal Path As String) As String
    WithSlash = Path & IIf(Right$(Path, 1) = SLASH, "", SLASH)
End Function

Private Function IsFolder(ByVal Path As String) As Boolean
    On Error Resume Next
    IsFolder = (GetAttr(Path) And vbDirectory) <> 0
End Function

Private Function IsFile(ByVal Path As String) As Boolean
    On Error Resume Next
    IsFile = (GetAttr(Path) And vbDirectory) = 0
    If Err.Number <> 0 Then IsFile = False
End Function

Private Function EndingOf(ByVal Name As String) As String
    Name = NamePart(Name)
    If InStrRev(Name, ".") > 1 Then EndingOf = LCase$(Mid$(Name, InStrRev(Name, ".") + 1))
End Function

' The first ending of the kind that is chosen, "*" for all files.
Private Function EndingNow() As String
    EndingNow = Mid$(Split(mPatterns(FilterList.ListIndex) & ";", ";")(0), 3)
End Function

Private Function Fits(ByVal Name As String) As Boolean
    Dim p As Variant
    For Each p In Split(mPatterns(FilterList.ListIndex), ";")
        If p = "*.*" Then Fits = True Else If LCase$(Name) Like LCase$(p) Then Fits = True
    Next
End Function

' The folders come first; a file has the mark 2 before its name while they are sorted.
Private Sub Fill1()
    Dim f As String, names() As String, n As Long, k As Long, j As Long
    ReDim names(0 To 63)
    On Error GoTo failed
    f = Dir$(mFolder & "*", vbDirectory)
    Do While f <> ""
        If Left$(f, 1) <> "." Then
            If IsFolder(mFolder & f) Then
                f = Chr$(1) & f & SLASH
            ElseIf Fits(f) Then
                f = Chr$(2) & f
            Else
                f = ""
            End If
            If f <> "" Then
                If n > UBound(names) Then ReDim Preserve names(0 To 2 * n)
                j = n
                Do While j > 0
                    If LCase$(names(j - 1)) <= LCase$(f) Then Exit Do
                    names(j) = names(j - 1)
                    j = j - 1
                Loop
                names(j) = f
                n = n + 1
            End If
        End If
        f = Dir$()
    Loop
failed:
    Items.Clear
    For k = 0 To n - 1
        Items.AddItem Mid$(names(k), 2)
    Next
    FolderText.Text = mFolder
End Sub

' Another kind when saving: the name gets its ending, when it had that of a kind in the list.
Private Sub FilterList_Click()
    Dim k As Long, e As String
    On Error GoTo fault
    e = EndingOf(NameText.Text)
    If mSaving And e <> "" Then
        For k = 0 To UBound(mPatterns)
            If mPatterns(k) = "*." & e Then NameText.Text = Left$(NameText.Text, Len(NameText.Text) - Len(e)) & EndingNow: Exit For
        Next
    End If
    Fill1
    Exit Sub
fault:
    Oops "FilterList_Click"
End Sub

Private Sub UpIt_Click()
    On Error GoTo fault
    If Len(mFolder) > 1 Then mFolder = FolderPart(Left$(mFolder, Len(mFolder) - 1))
    Fill1
    Exit Sub
fault:
    Oops "UpIt_Click"
End Sub

Private Sub Items_Click()
    On Error GoTo fault
    If Items.ListIndex >= 0 Then If Right$(Items.Text, 1) <> SLASH Then NameText.Text = Items.Text
    Exit Sub
fault:
    Oops "Items_Click"
End Sub

Private Sub Items_DblClick()
    On Error GoTo fault
    If Items.ListIndex < 0 Then Exit Sub
    If Right$(Items.Text, 1) = SLASH Then mFolder = mFolder & Items.Text: Fill1 Else Take Items.Text
    Exit Sub
fault:
    Oops "Items_DblClick"
End Sub

Private Sub TakeIt_Click()
    Dim f As String
    On Error GoTo fault
    If ActiveControl Is FolderText Then
        f = FolderText.Text
        If Left$(f, 1) = "~" Then f = Environ$("HOME") & Mid$(f, 2)
        If IsFolder(f) Then mFolder = WithSlash(FullPath(f)): Fill1 Else MsgBox "There is no folder " & f & ".", vbExclamation, APP_NAME
    ElseIf ActiveControl Is Items And Right$(Items.Text, 1) = SLASH Then
        Items_DblClick
    Else
        Take Trim$(NameText.Text)
    End If
    Exit Sub
fault:
    Oops "TakeIt_Click"
End Sub

Private Sub Take(ByVal Name As String)
    Dim f As String
    If Name = "" Then Exit Sub
    f = Name
    If Left$(f, 1) = "~" Then f = Environ$("HOME") & Mid$(f, 2)
    If Left$(f, 1) <> SLASH Then f = mFolder & f
    f = FullPath(f)
    If IsFolder(f) Then mFolder = WithSlash(f): NameText.Text = "": Fill1: Exit Sub
    If mSaving Then
        If EndingOf(f) = "" And EndingNow <> "*" Then f = f & "." & EndingNow
        If Not IsFolder(FolderPart(f)) Then MsgBox "There is no folder " & FolderPart(f) & ".", vbExclamation, APP_NAME: Exit Sub
        If IsFile(f) Then If MsgBox(NamePart(f) & " already exists. Do you want to replace it?", vbQuestion Or vbYesNo Or vbDefaultButton2, APP_NAME) <> vbYes Then Exit Sub
    ElseIf Not IsFile(f) Then
        MsgBox f & " was not found.", vbExclamation, APP_NAME
        Exit Sub
    End If
    mFolder = FolderPart(f)
    mAnswer = f
    Unload Me
End Sub

Private Sub LeaveIt_Click()
    On Error GoTo fault
    Unload Me
    Exit Sub
fault:
    Oops "LeaveIt_Click"
End Sub
