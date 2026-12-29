Attribute VB_Name = "Platform"
' What Windows and Linux do each in their own way: the names of files, and putting a new file in the place of an old one.
Option Explicit

#If Linux Then
Public Declare PtrSafe Sub CopyMemory Lib "libc.so.6" Alias "memcpy" (ByVal ToPlace As LongPtr, ByVal FromPlace As LongPtr, ByVal Size As LongPtr)
Private Declare PtrSafe Function CRename Lib "libc.so.6" Alias "rename" (ByVal FromName As String, ByVal ToName As String) As Long
Private Declare PtrSafe Function CStat Lib "libc.so.6" Alias "stat" (ByVal Name As String, ByVal Out As LongPtr) As Long
Private Declare PtrSafe Function CChmod Lib "libc.so.6" Alias "chmod" (ByVal Name As String, ByVal Mode As Long) As Long
Private Declare PtrSafe Function CRealPath Lib "libc.so.6" Alias "realpath" (ByVal Name As String, ByVal Out As LongPtr) As LongPtr
Private Declare PtrSafe Function CAccess Lib "libc.so.6" Alias "access" (ByVal Name As String, ByVal Mode As Long) As Long
Private Declare PtrSafe Function CGetPid Lib "libc.so.6" Alias "getpid" () As Long
Public Const SLASH As String = "/"
Public Const SYSTEM_NAME As String = "Linux"
#Else
Public Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal ToPlace As LongPtr, ByVal FromPlace As LongPtr, ByVal Size As LongPtr)
Private Declare PtrSafe Function MoveFileExW Lib "kernel32" (ByVal FromName As LongPtr, ByVal ToName As LongPtr, ByVal Flags As Long) As Long
Private Declare PtrSafe Function GetFullPathNameW Lib "kernel32" (ByVal Name As LongPtr, ByVal Room As Long, ByVal Out As LongPtr, ByVal FilePart As LongPtr) As Long
Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long
Public Const SLASH As String = "\"
Public Const SYSTEM_NAME As String = "Windows"
#End If

' The name of a file without its folders.
Public Function NamePart(ByVal Path As String) As String
    NamePart = Mid$(Path, InStrRev(Path, SLASH) + 1)
End Function

' The folders with the slash after them, or "".
Public Function FolderPart(ByVal Path As String) As String
    FolderPart = Left$(Path, InStrRev(Path, SLASH))
End Function

#If Linux Then
' From the root, without "." and "..".
Public Function FullPath(ByVal Name As String) As String
    Dim w() As String, k As Long
    If Left$(Name, 1) <> "/" Then Name = CurDir$ & "/" & Name
    w = Split(Name, "/")
    For k = 0 To UBound(w)
        If w(k) = ".." Then
            If FullPath <> "" Then FullPath = Left$(FullPath, InStrRev(FullPath, "/") - 1)
        ElseIf w(k) <> "." And w(k) <> "" Then
            FullPath = FullPath & "/" & w(k)
        End If
    Next
    If FullPath = "" Then FullPath = "/"
End Function

Public Function SamePath(ByVal One As String, ByVal Other As String) As Boolean
    SamePath = (One = Other)
End Function

' The file itself, when Path is a link to it.
Public Function RealPath(ByVal Path As String) As String
    Dim b(0 To 4100) As Byte, k As Long, c As Long, more As Long
    RealPath = Path
    If CRealPath(Path, VarPtr(b(0))) = 0 Then Exit Function      ' a new file
    RealPath = ""
    Do While b(k) <> 0                        ' it is UTF-8
        c = b(k): more = 0
        If c >= 240 Then
            c = c And 7: more = 3
        ElseIf c >= 224 Then
            c = c And 15: more = 2
        ElseIf c >= 192 Then
            c = c And 31: more = 1
        End If
        For more = more To 1 Step -1: k = k + 1: c = c * 64 + (b(k) And 63): Next
        If c > 65535 Then
            RealPath = RealPath & ChrW$(&HD7C0& + c \ 1024) & ChrW$(&HDC00& + (c And 1023))
        Else
            RealPath = RealPath & ChrW$(c)
        End If
        k = k + 1
    Loop
End Function

' Puts the file Part in the place of Path, with the rights that the old one had. Not when that is write-protected (as on Windows).
Public Function PutInPlace(ByVal Part As String, ByVal Path As String) As Boolean
    Dim s(0 To 63) As Long
    If CStat(Path, VarPtr(s(0))) = 0 Then
        If CAccess(Path, 2) <> 0 Then Exit Function      ' W_OK
        CChmod Part, s(6) And &HFFF
    End If
    PutInPlace = (CRename(Part, Path) = 0)
End Function

' A file for a moment. The folder is the user's own, and in memory.
Public Function TempFile(ByVal Ending As String) As String
    TempFile = Environ$("XDG_RUNTIME_DIR")
    If TempFile = "" Then TempFile = "/tmp"
    TempFile = TempFile & "/IconEditor-" & CGetPid() & Ending
End Function
#Else
' With its drive and folders.
Public Function FullPath(ByVal Name As String) As String
    Dim buf As String, n As Long
    buf = String$(32768, 0)
    n = GetFullPathNameW(StrPtr(Name), 32768, StrPtr(buf), 0)
    If n > 0 And n < 32768 Then FullPath = Left$(buf, n) Else FullPath = Name
End Function

Public Function SamePath(ByVal One As String, ByVal Other As String) As Boolean
    SamePath = (LCase$(One) = LCase$(Other))
End Function

Public Function RealPath(ByVal Path As String) As String
    RealPath = Path
End Function

' Puts the file Part in the place of Path.
Public Function PutInPlace(ByVal Part As String, ByVal Path As String) As Boolean
    PutInPlace = (MoveFileExW(StrPtr(Part), StrPtr(Path), 9) <> 0)            ' REPLACE_EXISTING, WRITE_THROUGH
End Function

' A file for a moment.
Public Function TempFile(ByVal Ending As String) As String
    TempFile = Environ$("TEMP") & "\IconEditor-" & GetCurrentProcessId() & Ending
End Function
#End If
