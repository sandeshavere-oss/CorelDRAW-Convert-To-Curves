Sub ConvertAllText()
    Dim i As Long, n As Long
    For i = 0 To ActiveDocument.Pages.Count
        DoShapes ActiveDocument.Pages(i).Shapes, n
    Next i
    MsgBox n & " text objects converted"
End Sub

Private Sub DoShapes(ss As Shapes, n As Long)
    Dim i As Long, s As Shape, pc As PowerClip
    For i = ss.Count To 1 Step -1
        Set s = ss(i)
        If s.Locked Then s.Locked = False
        If s.Type = cdrGroupShape Then DoShapes s.Shapes, n
        Set pc = Nothing
        On Error Resume Next
        Set pc = s.PowerClip
        On Error GoTo 0
        If Not pc Is Nothing Then DoShapes pc.Shapes, n
        If s.Type = cdrTextShape Then
            s.ConvertToCurves
            n = n + 1
        End If
    Next i
End Sub
