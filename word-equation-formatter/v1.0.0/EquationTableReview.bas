Attribute VB_Name = "EquationTableReview"
Option Explicit

Private Function CompactLabel(ByVal s As String) As String
    Dim i As Long, n As Long, result As String
    For i = 1 To Len(s)
        n = AscW(Mid$(s, i, 1))
        Select Case n
            Case 7, 13, 32, 160, &H200E, &H200F, &H61C
            Case &H6F0 To &H6F9
                result = result & Chr$(48 + n - &H6F0)
            Case &H660 To &H669
                result = result & Chr$(48 + n - &H660)
            Case Else
                result = result & Mid$(s, i, 1)
        End Select
    Next i
    CompactLabel = result
End Function

Private Function NumberOK(ByVal s As String) As Boolean
    Dim parts As Variant
    s = CompactLabel(s)
    If Len(s) < 5 Then Exit Function
    If Left$(s, 1) <> "(" Or Right$(s, 1) <> ")" Then Exit Function
    parts = Split(Mid$(s, 2, Len(s) - 2), "-")
    If UBound(parts) <> 1 Then Exit Function
    If Len(parts(0)) = 0 Or Len(parts(1)) = 0 Then Exit Function
    If parts(0) Like "*[!0-9]*" Or parts(1) Like "*[!0-9]*" Then Exit Function
    NumberOK = True
End Function

Private Function MathOnly(ByVal r As Range) As Boolean
    Dim m As Range, a As Range, z As Range, obj As InlineShape
    If r.OMaths.Count = 1 And r.InlineShapes.Count = 0 Then
        Set m = r.OMaths(1).Range
    ElseIf r.OMaths.Count = 0 And r.InlineShapes.Count = 1 Then
        Set obj = r.InlineShapes(1)
        If obj.Type <> wdInlineShapeEmbeddedOLEObject Then Exit Function
        If LCase$(obj.OLEFormat.ProgID) <> "equation.3" Then Exit Function
        Set m = obj.Range
    Else
        Exit Function
    End If
    Set a = r.Duplicate
    Set z = r.Duplicate
    a.End = m.Start
    z.Start = m.End
    MathOnly = (CompactLabel(a.Text & z.Text) = "")
End Function

Private Function Candidate(ByVal t As Table) As Boolean
    Dim x As Range, y As Range
    On Error GoTo SkipTable
    If t.NestingLevel <> 1 Or Not t.Uniform Then Exit Function
    If t.Rows.Count <> 1 Or t.Columns.Count <> 2 Then Exit Function
    If t.Range.Cells.Count <> 2 Or t.Range.Tables.Count > 1 Then Exit Function
    Set x = t.Cell(1, 1).Range
    Set y = t.Cell(1, 2).Range
    If NumberOK(x.Text) Then
        Candidate = MathOnly(y)
    ElseIf NumberOK(y.Text) Then
        Candidate = MathOnly(x)
    End If
SkipTable:
End Function

Public Sub ReviewEquationTables()
    Dim t As Table, answer As VbMsgBoxResult, changed As Long
    Dim doc As Document, initial As Range
    Set doc = ActiveDocument
    Set initial = Selection.Range.Duplicate
    On Error GoTo Failed
    If doc.ReadOnly Or doc.ProtectionType <> wdNoProtection Then
        MsgBox "Use an editable copy first.", vbExclamation
        Exit Sub
    End If
    For Each t In doc.Tables
        If Candidate(t) Then
            If t.Borders.Enable <> False Then
                t.Range.Select
                ActiveWindow.ScrollIntoView t.Range, True
                answer = MsgBox("Remove printable borders from this equation table only?" & vbCrLf & _
                    "Yes = remove, No = skip, Cancel = stop. Earlier edits remain.", _
                    vbYesNoCancel Or vbQuestion Or vbDefaultButton2)
                If answer = vbCancel Then Exit For
                If answer = vbYes Then
                    If Candidate(t) Then
                        t.Borders.Enable = False
                        changed = changed + 1
                    End If
                End If
            End If
        End If
    Next t
    initial.Select
    MsgBox "Tables changed: " & changed & ". Check Print Preview before saving."
    Exit Sub
Failed:
    MsgBox "Stopped. Review prior changes before saving. Error " & Err.Number, vbExclamation
End Sub

Public Sub TestEquationTableReview()
    Dim d As Document, t As Table, r As Range, eqRange As Range
    On Error GoTo Failed
    Set d = Documents.Add
    Set t = d.Tables.Add(d.Range(0, 0), 1, 2)
    t.Cell(1, 1).Range.Text = "(" & ChrW(&H200F) & "4-10)"
    t.Cell(1, 2).Range.Text = "x=2"
    If Candidate(t) Then GoTo Failed
    Set r = t.Cell(1, 2).Range
    r.End = r.Start + 3
    Set eqRange = d.OMaths.Add(r)
    If Not Candidate(t) Then GoTo Failed
    If Not NumberOK("(" & ChrW(&H6F4) & "-1)") Then GoTo Failed
    t.Cell(1, 1).Range.Text = "4-10"
    If Candidate(t) Then GoTo Failed
    t.Rows.Add
    If Candidate(t) Then GoTo Failed
    d.Close wdDoNotSaveChanges
    MsgBox "Word checks passed."
    Exit Sub
Failed:
    On Error Resume Next
    If Not d Is Nothing Then d.Close wdDoNotSaveChanges
    MsgBox "Word check failed. Do not apply to your thesis.", vbExclamation
End Sub
