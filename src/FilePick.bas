Attribute VB_Name = "FilePick"
' Asking for the name of a file: with Windows' own dialogs (from UBE's IDE), and with FileBox on Linux.
Option Explicit

#If Linux Then
Public Function AskFile(ByVal Title As String, ByVal Saving As Boolean, ByVal Filter As String, ByVal Which As Long, ByVal Name As String) As String
    AskFile = FileBox.Ask(Title, Saving, Filter, Which, Name)
End Function
#Else
Private Type OPENFILENAMEW
    lStructSize As Long
    hwndOwner As LongPtr
    hInstance As LongPtr
    lpstrFilter As LongPtr
    lpstrCustomFilter As LongPtr
    nMaxCustFilter As Long
    nFilterIndex As Long
    lpstrFile As LongPtr
    nMaxFile As Long
    lpstrFileTitle As LongPtr
    nMaxFileTitle As Long
    lpstrInitialDir As LongPtr
    lpstrTitle As LongPtr
    Flags As Long
    nFileOffset As Integer
    nFileExtension As Integer
    lpstrDefExt As LongPtr
    lCustData As LongPtr
    lpfnHook As LongPtr
    lpTemplateName As LongPtr
    pvReserved As LongPtr
    dwReserved As Long
    FlagsEx As Long
End Type
Private Declare PtrSafe Function GetOpenFileNameW Lib "comdlg32" (ByRef Data As OPENFILENAMEW) As Long
Private Declare PtrSafe Function GetSaveFileNameW Lib "comdlg32" (ByRef Data As OPENFILENAMEW) As Long

' Filter: "Text|*.a;*.b|Text|*.c"; Which: the one that is chosen, from 1. "": the user does not want to. Windows asks before a file is replaced.
Public Function AskFile(ByVal Title As String, ByVal Saving As Boolean, ByVal Filter As String, ByVal Which As Long, ByVal Name As String) As String
    Dim o As OPENFILENAMEW, buf As String, filters As String, ext As String, ok As Long, folder As String
    folder = FolderPart(Name)
    buf = Name & String$(32768 - Len(Name), 0)
    filters = Replace(Filter, "|", vbNullChar) & vbNullChar & vbNullChar
    ext = Mid$(Split(Filter, "|")(Which * 2 - 1), 3, 3)
    o.lStructSize = LenB(o)
    o.hwndOwner = MainWindow.hWnd
    o.lpstrFilter = StrPtr(filters)
    o.nFilterIndex = Which
    o.lpstrFile = StrPtr(buf)
    o.nMaxFile = 32768
    If folder <> "" Then o.lpstrInitialDir = StrPtr(folder)
    o.lpstrTitle = StrPtr(Title)
    o.lpstrDefExt = StrPtr(ext)
    If Saving Then
        o.Flags = &H80806                ' EXPLORER, PATHMUSTEXIST, OVERWRITEPROMPT, HIDEREADONLY
        ok = GetSaveFileNameW(o)
    Else
        o.Flags = &H81804                ' EXPLORER, PATHMUSTEXIST, FILEMUSTEXIST, HIDEREADONLY
        ok = GetOpenFileNameW(o)
    End If
    If ok <> 0 Then AskFile = Left$(buf, InStr(buf, vbNullChar) - 1)
End Function
#End If
