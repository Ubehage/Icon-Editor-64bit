Attribute VB_Name = "AppMain"
' The start of the program, and what all of its panes know: the open file, the tool, the colours.
Option Explicit

Public Const APP_NAME As String = "Ubehage's Icon Editor"
Public Const SETTINGS_KEY As String = "Icon Editor"      ' where GetSetting keeps the choices

Public Doc As IconDoc            ' the file that is shown, or Nothing
Public Tool As String            ' the names are those of Theme.IconOf
Public BrushSize As Long         ' 1 to 4
Public ShapeMode As Long         ' 0 outline, 1 filled, 2 both
Public Fore As Long              ' the dots that the left button draws, and the right one
Public Back As Long
Public GridOn As Boolean
Public GhostOn As Boolean        ' the frame before this one shows through

Public Sub Main()
    Tool = "pencil": BrushSize = 1
    Fore = Argb(255, 31, 79, 156): Back = Argb(255, 255, 255, 255)
    GridOn = GetSetting(SETTINGS_KEY, "Window", "Grid", "1") <> "0"
    PickTheme GetSetting(SETTINGS_KEY, "Window", "Dark", "0") = "1"
    MainWindow.Show
    MainWindow.OpenLine Command$
End Sub

' Every event ends here when something in the program itself goes wrong. It says so and goes on, so that no drawing is lost.
Public Sub Oops(ByVal Where As String)
    Dim what As String
    what = Where & ": " & Err.Number & " " & Err.Description
    MsgBox "Something went wrong in the program itself (" & what & ")." & vbCrLf & vbCrLf & "Your files are still open. Save them under another name to be safe.", vbExclamation, APP_NAME
End Sub
