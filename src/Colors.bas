Attribute VB_Name = "Colors"
' A dot of a picture is a Long: opacity, red, green, blue, the highest byte first. Colours of the window are Basic's (blue highest).
Option Explicit

Public Function Argb(ByVal A As Long, ByVal R As Long, ByVal G As Long, ByVal B As Long) As Long
    Argb = R * 65536 + G * 256& + B
    If A > 127 Then Argb = Argb Or ((A - 128) * 16777216) Or &H80000000 Else Argb = Argb Or (A * 16777216)
End Function

Public Function AlphaOf(ByVal C As Long) As Long
    AlphaOf = ((C And &HFF000000) \ 16777216) And 255
End Function

Public Function RedOf(ByVal C As Long) As Long
    RedOf = (C And &HFF0000) \ 65536
End Function

Public Function GreenOf(ByVal C As Long) As Long
    GreenOf = (C And &HFF00&) \ 256
End Function

Public Function BlueOf(ByVal C As Long) As Long
    BlueOf = C And 255
End Function

' From a colour of the window to that of a solid dot, and back.
Public Function DotOf(ByVal Color As Long) As Long
    DotOf = Argb(255, Color And 255, (Color \ 256) And 255, (Color \ 65536) And 255)
End Function

Public Function ScreenOf(ByVal C As Long) As Long
    ScreenOf = RGB(RedOf(C), GreenOf(C), BlueOf(C))
End Function

' Top with opacity A (0 to 255) over the solid dot Under.
Public Function Mix(ByVal Top As Long, ByVal A As Long, ByVal Under As Long) As Long
    Dim r As Long, g As Long, b As Long, n As Long
    n = 255 - A
    r = (RedOf(Top) * A + RedOf(Under) * n + 127) \ 255
    g = (GreenOf(Top) * A + GreenOf(Under) * n + 127) \ 255
    b = (BlueOf(Top) * A + BlueOf(Under) * n + 127) \ 255
    Mix = Argb(255, r, g, b)
End Function

' Top laid over Under; both may be clear in part.
Public Function Over(ByVal Top As Long, ByVal Under As Long) As Long
    Dim a As Long, u As Long, w As Long, all As Long
    a = AlphaOf(Top)
    If a = 255 Then Over = Top: Exit Function
    If a = 0 Then Over = Under: Exit Function
    u = AlphaOf(Under)
    w = u * (255 - a)
    all = a * 255 + w
    Over = Argb((all + 127) \ 255, (RedOf(Top) * a * 255 + RedOf(Under) * w + all \ 2) \ all, _
        (GreenOf(Top) * a * 255 + GreenOf(Under) * w + all \ 2) \ all, (BlueOf(Top) * a * 255 + BlueOf(Under) * w + all \ 2) \ all)
End Function
