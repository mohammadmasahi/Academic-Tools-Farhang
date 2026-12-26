Attribute VB_Name = "EquationFormatter"
Option Explicit

Public Sub FormatAllEquations()
    Dim eq As OMath, r As Range, ch As Range
    Dim i As Long, n As Long, u As Long, count As Long
    Dim s As String, oldScreen As Boolean
    oldScreen = Application.ScreenUpdating
    On Error GoTo Failed
    Application.ScreenUpdating = False
    For Each eq In ActiveDocument.OMaths
        Set r = eq.Range.Duplicate
        r.Font.Italic = False
        r.Font.ItalicBi = False
        For i = r.Characters.Count To 1 Step -1
            Set ch = r.Characters(i)
            s = ch.Text
            If Len(s) = 1 Then
                u = AscW(s)
                Select Case u
                    Case 48 To 57
                        ch.Text = ChrW(&H6F0 + u - 48)
                        ApplyNumberFont ch
                    Case &H660 To &H669
                        ch.Text = ChrW(&H6F0 + u - &H660)
                        ApplyNumberFont ch
                    Case &H6F0 To &H6F9
                        ApplyNumberFont ch
                    Case 65 To 90, 97 To 122
                        With ch.Font
                            .Name = "Times New Roman"
                            .NameAscii = "Times New Roman"
                            .NameOther = "Times New Roman"
                            .Italic = False
                            .ItalicBi = False
                        End With
                    Case 46, &H66B, 47
                        n = r.Characters.Count
                        If i > 1 And i < n Then
                            If IsNumericDigit(r.Characters(i - 1).Text) And _
                               IsNumericDigit(r.Characters(i + 1).Text) Then
                                If u <> 47 Then ch.Text = "/"
                                ApplyNumberFont ch
                            End If
                        End If
                End Select
            End If
        Next i
        count = count + 1
    Next eq
    Application.ScreenUpdating = oldScreen
    MsgBox count & " equations processed.", vbInformation
    Exit Sub
Failed:
    Application.ScreenUpdating = oldScreen
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbExclamation
End Sub

Private Sub ApplyNumberFont(ByVal r As Range)
    With r.Font
        .Name = "B Nazanin"
        .NameBi = "B Nazanin"
        .NameAscii = "B Nazanin"
        .NameOther = "B Nazanin"
        .Italic = False
        .ItalicBi = False
    End With
End Sub

Private Function IsNumericDigit(ByVal s As String) As Boolean
    Dim u As Long
    If Len(s) <> 1 Then Exit Function
    u = AscW(s)
    IsNumericDigit = (u >= 48 And u <= 57) Or _
        (u >= &H660 And u <= &H669) Or _
        (u >= &H6F0 And u <= &H6F9)
End Function
