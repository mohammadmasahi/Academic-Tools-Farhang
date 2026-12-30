Attribute VB_Name = "ThesisFormatter"
' SPDX-License-Identifier: BSD-3-Clause
' Version: 0.1.0 (preview; Word runtime validation pending)
' =============================================================================
' ThesisFormatter.bas
'
' Purpose:
'   Offline VBA macro for Microsoft Word to normalize Persian thesis documents.
'
' Features:
'   - Convert selected regular spaces to Persian half-space (ZWNJ) and highlight.
'   - Convert Latin and Arabic digits to Persian digits.
'   - Convert decimal separators between digits to slash without breaking numbers.
'   - Convert common Arabic letters to Persian letters.
'   - Remove extra spaces and unwanted spaces before punctuation.
'   - Convert repeated hyphens/dots to em-dash/ellipsis.
'   - Category-based highlighting with configurable colors.
'   - Fully automatic mode and step-by-step interactive mode.
'
' Environment:
'   Microsoft Word VBA, Windows. No external dependency, no internet, no DLL.
'
' Important notes:
'   - Always test on a backup copy.
'   - Paragraphs containing fields, hyperlinks, or OMath objects are skipped
'     to avoid corrupting dynamic objects.
'   - ZWNJ is invisible; therefore the macro highlights the adjacent character
'     for half-space changes to make review possible.
' =============================================================================

Option Explicit

Private Const BAR_NAME As String = "Thesis Formatter"
Private Const VERSION As String = "0.1.0"
Private gRunning As Boolean

Private Const KEY_OPT_ZWNJ As String = "TF_OPT_ZWNJ"
Private Const KEY_OPT_DIGITS As String = "TF_OPT_DIGITS"
Private Const KEY_OPT_DECIMAL As String = "TF_OPT_DECIMAL"
Private Const KEY_OPT_LETTERS As String = "TF_OPT_LETTERS"
Private Const KEY_OPT_PUNCT As String = "TF_OPT_PUNCT"
Private Const KEY_OPT_CLEANUP As String = "TF_OPT_CLEANUP"
Private Const KEY_OPT_HIGHLIGHT As String = "TF_OPT_HIGHLIGHT"
Private Const KEY_OPT_BACKUP As String = "TF_OPT_BACKUP"

Private Const KEY_COLOR_ZWNJ As String = "TF_COLOR_ZWNJ"
Private Const KEY_COLOR_DIGITS As String = "TF_COLOR_DIGITS"
Private Const KEY_COLOR_DECIMAL As String = "TF_COLOR_DECIMAL"
Private Const KEY_COLOR_LETTERS As String = "TF_COLOR_LETTERS"
Private Const KEY_COLOR_PUNCT As String = "TF_COLOR_PUNCT"
Private Const KEY_COLOR_CLEANUP As String = "TF_COLOR_CLEANUP"

Private gCancel As Boolean

' =============================================================================
' Public entry points
' =============================================================================

Public Sub InstallThesisFormatter()
    Dim cb As CommandBar

    On Error Resume Next
    Set cb = CommandBars(BAR_NAME)
    On Error GoTo 0

    If Not cb Is Nothing Then cb.Delete

    Set cb = Application.CommandBars.Add(Name:=BAR_NAME, Position:=msoBarTop, Temporary:=True)

    Dim settingsPopup As CommandBarPopup
    Set settingsPopup = cb.Controls.Add(msoControlPopup)
    settingsPopup.Caption = U16("062A0646063806CC06450627062A")

    AddCheckBox settingsPopup, U16("064606CC0645200C06410627063506440647200C06330627063206CC"), KEY_OPT_ZWNJ
    AddCheckBox settingsPopup, U16("062A0628062F06CC0644002006270639062F0627062F0020062806470020064106270631063306CC"), KEY_OPT_DIGITS
    AddCheckBox settingsPopup, U16("062A0628062F06CC064400200645064506CC06320020062806470020062E063700200645064806310628"), KEY_OPT_DECIMAL
    AddCheckBox settingsPopup, U16("064106270631063306CC200C06330627063206CC0020062D063106480641002006390631062806CC"), KEY_OPT_LETTERS
    AddCheckBox settingsPopup, U16("0627063506440627062D002006460634062706460647200C06AF06300627063106CC"), KEY_OPT_PUNCT
    AddCheckBox settingsPopup, U16("067E062706A9200C06330627063206CC002006410627063506440647200C0647062706CC0020062706360627064106CC"), KEY_OPT_CLEANUP
    AddCheckBox settingsPopup, U16("0647062706CC0644062706CC062A0020062A063A06CC06CC06310627062A"), KEY_OPT_HIGHLIGHT
    AddCheckBox settingsPopup, U16("067E0634062A06CC062806270646200C06AF06CC063106CC002006420628064400200627063200200627062C06310627"), KEY_OPT_BACKUP

    Dim colorPopup As CommandBarPopup
    Set colorPopup = settingsPopup.Controls.Add(msoControlPopup)
    colorPopup.Caption = U16("0631064606AF00200647062706CC0644062706CC062A")

    AddColorButton colorPopup, KEY_COLOR_ZWNJ
    AddColorButton colorPopup, KEY_COLOR_DIGITS
    AddColorButton colorPopup, KEY_COLOR_DECIMAL
    AddColorButton colorPopup, KEY_COLOR_LETTERS
    AddColorButton colorPopup, KEY_COLOR_PUNCT
    AddColorButton colorPopup, KEY_COLOR_CLEANUP

    Dim runPopup As CommandBarPopup
    Set runPopup = cb.Controls.Add(msoControlPopup)
    runPopup.Caption = U16("0627062C06310627")

    AddButton runPopup, U16("0627062C0631062706CC0020062E0648062F06A906270631"), "RunAutomatic"
    AddButton runPopup, U16("0627062C0631062706CC002006AF06270645200C06280647200C06AF06270645"), "RunStepByStep"
    AddButton runPopup, U16("067E0634062A06CC062806270646200C06AF06CC063106CC"), "BackupNow"
    AddButton runPopup, U16("062D06300641002006470645064700200647062706CC0644062706CC062A200C06470627"), "ClearAllHighlights"
    AddButton runPopup, U16("063106270647064606450627"), "ShowHelp"

    cb.Visible = True
    RefreshUI
End Sub

Public Sub RemoveThesisFormatter()
    On Error Resume Next
    CommandBars(BAR_NAME).Delete
    On Error GoTo 0
End Sub

Public Sub ToggleBoolSetting()
    Dim ctl As CommandBarButton
    Set ctl = Application.CommandBars.ActionControl

    If ctl Is Nothing Then Exit Sub

    If Documents.Count = 0 Then
        MsgBox U16("06270628062A062F0627002006CC06A9002006330646062F00200057006F007200640020062806270632002006A9064606CC062F002E"), vbExclamation, "Thesis Formatter"
        RefreshUI
        Exit Sub
    End If

    If Left(ctl.Parameter, 7) = "TF_OPT_" Then
        SetBoolSetting ctl.Parameter, Not GetBoolSetting(ctl.Parameter, DefaultBool(ctl.Parameter))
        RefreshUI
    End If
End Sub

Public Sub CycleColor()
    Dim ctl As CommandBarControl
    Set ctl = Application.CommandBars.ActionControl

    If ctl Is Nothing Then Exit Sub

    If Documents.Count = 0 Then
        MsgBox U16("06270628062A062F0627002006CC06A9002006330646062F00200057006F007200640020062806270632002006A9064606CC062F002E"), vbExclamation, "Thesis Formatter"
        RefreshUI
        Exit Sub
    End If

    Dim key As String
    key = ctl.Parameter

    If Not IsColorKey(key) Then Exit Sub

    Dim colors As Variant
    colors = AllowedHighlightColors()

    Dim currentColor As Long
    currentColor = GetColorSetting(key, DefaultColor(key))

    Dim nextColor As Long
    nextColor = colors(LBound(colors))

    Dim i As Long
    For i = LBound(colors) To UBound(colors)
        If colors(i) = currentColor Then
            If i = UBound(colors) Then
                nextColor = colors(LBound(colors))
            Else
                nextColor = colors(i + 1)
            End If
            Exit For
        End If
    Next i

    SetDocumentVariable key, CStr(nextColor)
    RefreshUI
End Sub

Public Sub RunAutomatic()
    RunOperations False
End Sub

Public Sub RunStepByStep()
    RunOperations True
End Sub

Public Sub BackupNow()
    Dim backupPath As String
    backupPath = CreateBackupFile()

    If backupPath <> "" Then
        MsgBox U16("067E0634062A06CC06280627064600200630062E06CC0631064700200634062F003A") & vbCrLf & backupPath, vbInformation, "Thesis Formatter"
    Else
        MsgBox U16("067E0634062A06CC062806270646200C06AF06CC063106CC002006270646062C06270645002006460634062F002E002006330646062F00200631062700200630062E06CC06310647002006A9064606CC062F002006CC06270020062F0633062A0631063306CC00200645063306CC06310020063106270020062806310631063306CC002006A9064606CC062F002E"), vbExclamation, "Thesis Formatter"
    End If
End Sub

Public Sub ClearAllHighlights()
    If Not EnsureEditableDocument() Then Exit Sub

    Dim ans As VbMsgBoxResult
    ans = MsgBox(U16("06470645064700200647062706CC0644062706CC062A200C0647062706CC00200645062A0646002006270635064406CC002006330646062F0020062D063006410020063406480646062F061F"), vbYesNo + vbQuestion, "Thesis Formatter")
    If ans = vbNo Then Exit Sub

    On Error Resume Next
    ActiveDocument.Content.HighlightColorIndex = wdNoHighlight
    On Error GoTo 0
End Sub

Public Sub ShowHelp()
    Dim helpText As String

    helpText = "Thesis Formatter" & vbCrLf & _
               "================" & vbCrLf & vbCrLf & _
               U16("062706CC064600200645062706A906310648002006280631062706CC0020067E062706CC06270646200C0646062706450647200C0647062706CC0020064106270631063306CC0020062F06310020004D006900630072006F0073006F0066007400200057006F007200640020063706310627062D06CC00200634062F0647002006270633062A002E") & vbCrLf & vbCrLf & _
               U16("06AF063206CC06460647200C06470627003A") & vbCrLf & _
               U16("002D0020064606CC0645200C06410627063506440647200C06330627063206CC003A002006410627063506440647200C0647062706CC00200645063406A9064806A90020062806470020064606CC062706320020064606CC0645200C064106270635064406470020063106270020062A0628062F06CC06440020064506CC200C06A90646062F002E") & vbCrLf & _
               U16("002D0020062A0628062F06CC0644002006270639062F0627062F003A002006270639062F0627062F002006440627062A06CC064600200648002006390631062806CC0020063106270020062806470020064106270631063306CC0020062A0628062F06CC06440020064506CC200C06A90646062F002E") & vbCrLf & _
               U16("002D0020062A0628062F06CC064400200645064506CC0632003A00200646064206370647002F062C062F062706A906460646062F0647002006270639063406270631002006390631062806CC0020062806CC06460020062F064800200631064206450020063106270020062806470020062E0637002006450648063106280020062A0628062F06CC06440020064506CC200C06A90646062F002E") & vbCrLf & _
               U16("002D0020064106270631063306CC200C06330627063206CC0020062D063106480641003A0020064A060C002006430020064800200649002006390631062806CC0020063106270020062806470020064506390627062F06440020064106270631063306CC0020062A0628062F06CC06440020064506CC200C06A90646062F002E") & vbCrLf & _
               U16("002D00200627063506440627062D002006460634062706460647200C06AF06300627063106CC003A0020064106270635064406470020064206280644002006270632002006460634062706460647200C064706270020063106270020062D06300641002006480020002D002D002D002006CC06270020002E002E002E0020063106270020062A0628062F06CC06440020064506CC200C06A90646062F002E") & vbCrLf & _
               U16("002D0020067E062706A9200C06330627063206CC003A002006860646062F00200641062706350644064700200645062A06480627064406CC002006310627002006280647002006CC06A90020064106270635064406470020062A0628062F06CC06440020064506CC200C06A90646062F002E") & vbCrLf & vbCrLf & _
               U16("062D06270644062A002006AF06270645200C06280647200C06AF06270645003A") & vbCrLf & _
               U16("06280631062706CC0020064706310020062A063A06CC06CC06310020067E06CC0634064606470627062F06CC0020067E06CC062706450020005900650073002F004E006F002F00430061006E00630065006C002006460645062706CC06340020062F0627062F06470020064506CC200C06340648062F002E") & vbCrLf & _
               U16("0059006500730020003D0020062706390645062706440020062A063A06CC06CC0631060C0020004E006F0020003D00200631062F0020062A063A06CC06CC0631060C002000430061006E00630065006C0020003D0020062A064806420641002006390645064406CC0627062A002E") & vbCrLf & vbCrLf & _
               U16("0647062706CC0644062706CC062A003A") & vbCrLf & _
               U16("064706310020062F0633062A064700200631064606AF0020062C062F062706AF0627064606470020062F06270631062F002E002006280631062706CC0020064606CC0645200C06410627063506440647060C00200686064806460020062E0648062F002006A906270631062706A9062A063100200646062706450631062606CC002006270633062A060C002006A906270631062706A9062A063100200645062C06270648063100200647062706CC0644062706CC062A0020064506CC200C06340648062F002E") & vbCrLf & vbCrLf & _
               U16("0645062D062F0648062F06CC062A200C06470627003A") & vbCrLf & _
               U16("002D0020067E06270631062706AF063106270641200C0647062706CC0020062F06270631062706CC0020004600690065006C0064060C002000480079007000650072006C0069006E006B002006CC06270020064106310645064806440020067E0631062F06270632063400200646064506CC200C063406480646062F002E") & vbCrLf & _
               U16("002D002006410642063700200645062A0646002006270635064406CC0020067E0631062F0627063206340020064506CC200C06340648062F061B00200633063106350641062D0647060C0020067E062706350641062D0647002006480020067E062706480631064206CC0020067E0631062F06270632063400200646064506CC200C063406480646062F002E") & vbCrLf & _
               U16("002D002006420628064400200627063200200627062C0631062706CC0020062E0648062F06A9062706310020062D062A06450627064B0020067E0634062A06CC0628062706460020062A064706CC0647002006A9064606CC062F002E") & vbCrLf

    MsgBox helpText, vbInformation, "Thesis Formatter " & VERSION
End Sub

' =============================================================================
' UI helpers
' =============================================================================

Private Sub AddCheckBox(ByVal parentPopup As CommandBarPopup, ByVal caption As String, ByVal key As String)
    Dim ctl As CommandBarButton
    Set ctl = parentPopup.Controls.Add(msoControlButton)
    ctl.Caption = caption
    ctl.Parameter = key
    ctl.OnAction = "ThesisFormatter.ToggleBoolSetting"
End Sub

Private Sub AddButton(ByVal parentPopup As CommandBarPopup, ByVal caption As String, ByVal macroName As String)
    Dim ctl As CommandBarControl
    Set ctl = parentPopup.Controls.Add(msoControlButton)
    ctl.Caption = caption
    ctl.OnAction = "ThesisFormatter." & macroName
End Sub

Private Sub AddColorButton(ByVal parentPopup As CommandBarPopup, ByVal key As String)
    Dim ctl As CommandBarControl
    Set ctl = parentPopup.Controls.Add(msoControlButton)
    ctl.Caption = GetColorButtonCaption(key)
    ctl.Parameter = key
    ctl.OnAction = "ThesisFormatter.CycleColor"
End Sub

Private Sub RefreshUI()
    Dim cb As CommandBar

    On Error Resume Next
    Set cb = CommandBars(BAR_NAME)
    On Error GoTo 0

    If cb Is Nothing Then Exit Sub

    RefreshCommandBarControls cb.Controls
End Sub

Private Sub RefreshCommandBarControls(ByVal ctlCollection As CommandBarControls)
    Dim ctl As CommandBarControl
    Dim pop As CommandBarPopup
    Dim btn As CommandBarButton
    For Each ctl In ctlCollection
        If ctl.Type = msoControlPopup Then
            Set pop = ctl
            RefreshCommandBarControls pop.Controls
        ElseIf ctl.Type = msoControlButton Then
            Set btn = ctl
            If Left$(btn.Parameter, 7) = "TF_OPT_" Then
                If GetBoolSetting(btn.Parameter, DefaultBool(btn.Parameter)) Then
                    btn.State = msoButtonDown
                Else
                    btn.State = msoButtonUp
                End If
            ElseIf IsColorKey(btn.Parameter) Then
                btn.Caption = GetColorButtonCaption(btn.Parameter)
            End If
        End If
    Next ctl
End Sub

' =============================================================================
' Main processing pipeline
' =============================================================================

Private Sub RunOperations(ByVal interactive As Boolean)
    If gRunning Then Exit Sub
    If Not EnsureEditableDocument() Then Exit Sub
    If Not PrepareDocumentForEditing() Then Exit Sub

    If GetBoolSetting(KEY_OPT_BACKUP, DefaultBool(KEY_OPT_BACKUP)) Then
        If Not TryCreateBackup() Then Exit Sub
    End If

    Dim anyOption As Boolean
    anyOption = GetBoolSetting(KEY_OPT_CLEANUP, DefaultBool(KEY_OPT_CLEANUP)) Or _
                GetBoolSetting(KEY_OPT_LETTERS, DefaultBool(KEY_OPT_LETTERS)) Or _
                GetBoolSetting(KEY_OPT_PUNCT, DefaultBool(KEY_OPT_PUNCT)) Or _
                GetBoolSetting(KEY_OPT_ZWNJ, DefaultBool(KEY_OPT_ZWNJ)) Or _
                GetBoolSetting(KEY_OPT_DECIMAL, DefaultBool(KEY_OPT_DECIMAL)) Or _
                GetBoolSetting(KEY_OPT_DIGITS, DefaultBool(KEY_OPT_DIGITS))

    If Not anyOption Then
        MsgBox U16("064706CC0686002006AF063206CC06460647200C062706CC002006280631062706CC00200627062C06310627002006270646062A062E06270628002006460634062F0647002006270633062A002E"), vbInformation, "Thesis Formatter"
        Exit Sub
    End If

    Dim priorScreen As Boolean
    Dim undoStarted As Boolean
    Dim errorText As String
    priorScreen = Application.ScreenUpdating
    gRunning = True
    gCancel = False
    On Error GoTo ErrHandler
    Application.ScreenUpdating = interactive
    Application.UndoRecord.StartCustomRecord "Thesis Formatter"
    undoStarted = True

    Dim report As String
    Dim count As Long

    On Error GoTo ErrHandler

    If GetBoolSetting(KEY_OPT_CLEANUP, DefaultBool(KEY_OPT_CLEANUP)) Then
        Application.StatusBar = U16("067E062706A9200C06330627063206CC002006410627063506440647200C0647062706CC0020062706360627064106CC002E002E002E")
        count = ProcessCleanupSpaces(interactive)
        report = report & U16("067E062706A9200C06330627063206CC002006410627063506440647200C0647062706CC0020062706360627064106CC003A0020") & count & vbCrLf
        If gCancel Then GoTo Finish
    End If

    If GetBoolSetting(KEY_OPT_LETTERS, DefaultBool(KEY_OPT_LETTERS)) Then
        Application.StatusBar = U16("064106270631063306CC200C06330627063206CC0020062D063106480641002E002E002E")
        count = ProcessLetters(interactive)
        report = report & U16("064106270631063306CC200C06330627063206CC0020062D063106480641003A0020") & count & vbCrLf
        If gCancel Then GoTo Finish
    End If

    If GetBoolSetting(KEY_OPT_PUNCT, DefaultBool(KEY_OPT_PUNCT)) Then
        Application.StatusBar = U16("062D063006410020064106270635064406470020064206280644002006270632002006460634062706460647200C06470627002E002E002E")
        count = ProcessPunctuationSpacing(interactive)
        report = report & U16("062D063006410020064106270635064406470020064206280644002006270632002006460634062706460647200C06470627003A0020") & count & vbCrLf
        If gCancel Then GoTo Finish
    End If

    If GetBoolSetting(KEY_OPT_ZWNJ, DefaultBool(KEY_OPT_ZWNJ)) Then
        Application.StatusBar = U16("064606CC0645200C06410627063506440647200C06330627063206CC002E002E002E")
        count = ProcessZwnj(interactive)
        report = report & U16("064606CC0645200C06410627063506440647003A0020") & count & vbCrLf
        If gCancel Then GoTo Finish
    End If

    If GetBoolSetting(KEY_OPT_DECIMAL, DefaultBool(KEY_OPT_DECIMAL)) Then
        Application.StatusBar = U16("0627063506440627062D00200645064506CC0632002E002E002E")
        count = ProcessDecimal(interactive)
        report = report & U16("062A0628062F06CC064400200645064506CC0632003A0020") & count & vbCrLf
        If gCancel Then GoTo Finish
    End If

    If GetBoolSetting(KEY_OPT_DIGITS, DefaultBool(KEY_OPT_DIGITS)) Then
        Application.StatusBar = U16("064106270631063306CC200C06330627063206CC002006270639062F0627062F002E002E002E")
        count = ProcessDigits(interactive)
        report = report & U16("064106270631063306CC200C06330627063206CC002006270639062F0627062F003A0020") & count & vbCrLf
        If gCancel Then GoTo Finish
    End If

    If GetBoolSetting(KEY_OPT_PUNCT, DefaultBool(KEY_OPT_PUNCT)) Then
        Application.StatusBar = U16("062A0628062F06CC0644002006460634062706460647200C06470627002E002E002E")
        count = ProcessPunctuationSymbols(interactive)
        report = report & U16("062A0628062F06CC0644002006460634062706460647200C06470627003A0020") & count & vbCrLf
        If gCancel Then GoTo Finish
    End If

Finish:
    On Error Resume Next
    If undoStarted Then Application.UndoRecord.EndCustomRecord
    Application.StatusBar = ""
    Application.ScreenUpdating = priorScreen
    gRunning = False
    On Error GoTo 0

    If gCancel Then
        report = U16("06390645064406CC0627062A0020062A064806330637002006A9062706310628063100200645062A06480642064100200634062F002E") & vbCrLf & report
    End If

    MsgBox report, vbInformation, U16("06AF063206270631063400200627063506440627062D0020067E062706CC06270646200C0646062706450647")
    Exit Sub

ErrHandler:
    errorText = Err.Description
    On Error Resume Next
    If undoStarted Then Application.UndoRecord.EndCustomRecord
    Application.StatusBar = ""
    Application.ScreenUpdating = priorScreen
    gRunning = False
    MsgBox U16("062E063706270020062F063100200627062C06310627061B00200645064506A90646002006270633062A002006410642063700200628062E063406CC0020062706320020062A063A06CC06CC06310627062A00200627063906450627064400200634062F064700200628062706340646062F003A0020") & errorText, vbCritical, "Thesis Formatter"
End Sub

' =============================================================================
' Processing functions
' =============================================================================

Private Function ProcessCleanupSpaces(ByVal interactive As Boolean) As Long
    Dim para As Paragraph
    Dim s As String
    Dim i As Long
    Dim j As Long
    Dim colorIdx As Long
    Dim highlightOn As Boolean

    colorIdx = GetColorSetting(KEY_COLOR_CLEANUP, DefaultColor(KEY_COLOR_CLEANUP))
    highlightOn = GetBoolSetting(KEY_OPT_HIGHLIGHT, True)

    For Each para In ActiveDocument.Paragraphs
        If gCancel Then Exit For

        If IsSafeParagraph(para) Then
            s = para.Range.Text
            i = Len(s)

            Do While i >= 1
                If Mid$(s, i, 1) = " " Then
                    j = i
                    Do While j > 1
                        If Mid$(s, j - 1, 1) = " " Then
                            j = j - 1
                        Else
                            Exit Do
                        End If
                    Loop

                    If i - j + 1 >= 2 Then
                        If ReplaceRange(para, j, i, " ", colorIdx, highlightOn, interactive, _
                                        U16("062A0628062F06CC0644002006860646062F00200641062706350644064700200645062A06480627064406CC002006280647002006CC06A9002006410627063506440647"), GetContext(s, j)) Then
                            ProcessCleanupSpaces = ProcessCleanupSpaces + 1
                        End If
                        If gCancel Then Exit Do
                    End If

                    i = j - 1
                Else
                    i = i - 1
                End If
            Loop
        End If
    Next para
End Function

Private Function ProcessLetters(ByVal interactive As Boolean) As Long
    Dim para As Paragraph
    Dim s As String
    Dim i As Long
    Dim c As Long
    Dim ch As String
    Dim newText As String
    Dim desc As String
    Dim colorIdx As Long
    Dim highlightOn As Boolean

    colorIdx = GetColorSetting(KEY_COLOR_LETTERS, DefaultColor(KEY_COLOR_LETTERS))
    highlightOn = GetBoolSetting(KEY_OPT_HIGHLIGHT, True)

    For Each para In ActiveDocument.Paragraphs
        If gCancel Then Exit For

        If IsSafeParagraph(para) Then
            s = para.Range.Text

            For i = Len(s) To 1 Step -1
                ch = Mid$(s, i, 1)
                c = UnicodeCode(ch)
                newText = ""
                desc = ""

                If c = &H64A Then
                    newText = ChrW(&H6CC)
                    desc = U16("062A0628062F06CC06440020064A002006390631062806CC002006280647002006CC0020064106270631063306CC")
                ElseIf c = &H643 Then
                    newText = ChrW(&H6A9)
                    desc = U16("062A0628062F06CC064400200643002006390631062806CC002006280647002006A90020064106270631063306CC")
                ElseIf c = &H649 Then
                    newText = ChrW(&H6CC)
                    desc = U16("062A0628062F06CC064400200649002006390631062806CC002006280647002006CC0020064106270631063306CC")
                End If

                If newText <> "" Then
                    If ReplaceChar(para, i, newText, colorIdx, highlightOn, interactive, desc, GetContext(s, i)) Then
                        ProcessLetters = ProcessLetters + 1
                    End If
                    If gCancel Then Exit For
                End If
            Next i

            If gCancel Then Exit For
        End If
    Next para
End Function

Private Function ProcessPunctuationSpacing(ByVal interactive As Boolean) As Long
    Dim para As Paragraph
    Dim s As String
    Dim i As Long
    Dim j As Long
    Dim ch As String
    Dim colorIdx As Long
    Dim highlightOn As Boolean

    colorIdx = GetColorSetting(KEY_COLOR_PUNCT, DefaultColor(KEY_COLOR_PUNCT))
    highlightOn = GetBoolSetting(KEY_OPT_HIGHLIGHT, True)

    For Each para In ActiveDocument.Paragraphs
        If gCancel Then Exit For

        If IsSafeParagraph(para) Then
            s = para.Range.Text
            i = Len(s)

            Do While i >= 2
                ch = Mid$(s, i, 1)

                If IsSpacingPunctuation(ch) Then
                    j = i - 1
                    Do While j >= 1
                        If Mid$(s, j, 1) = " " Then
                            j = j - 1
                        Else
                            Exit Do
                        End If
                    Loop

                    If j < i - 1 Then
                        If j >= 1 And Mid$(s, j, 1) <> vbCr Then
                            If ReplaceRange(para, j + 1, i - 1, "", colorIdx, highlightOn, interactive, _
                                            U16("062D063006410020064106270635064406470020064206280644002006270632002006460634062706460647"), GetContext(s, i)) Then
                                ProcessPunctuationSpacing = ProcessPunctuationSpacing + 1
                            End If
                            If gCancel Then Exit Do
                        End If
                    End If

                    i = j
                Else
                    i = i - 1
                End If
            Loop
        End If
    Next para
End Function

Private Function ProcessZwnj(ByVal interactive As Boolean) As Long
    Dim para As Paragraph
    Dim s As String
    Dim i As Long
    Dim colorIdx As Long
    Dim highlightOn As Boolean

    colorIdx = GetColorSetting(KEY_COLOR_ZWNJ, DefaultColor(KEY_COLOR_ZWNJ))
    highlightOn = GetBoolSetting(KEY_OPT_HIGHLIGHT, True)

    For Each para In ActiveDocument.Paragraphs
        If gCancel Then Exit For

        If IsSafeParagraph(para) Then
            s = para.Range.Text

            For i = Len(s) - 1 To 2 Step -1
                If Mid$(s, i, 1) = " " Then
                    If ShouldReplaceSpaceWithZwnj(s, i) Then
                        If ReplaceChar(para, i, ZWNJ(), colorIdx, highlightOn, interactive, _
                                       U16("062A0628062F06CC06440020064106270635064406470020062806470020064606CC0645200C06410627063506440647"), GetContext(s, i)) Then
                            ProcessZwnj = ProcessZwnj + 1
                        End If
                        If gCancel Then Exit For
                    End If
                End If
            Next i

            If gCancel Then Exit For
        End If
    Next para
End Function

Private Function ProcessDecimal(ByVal interactive As Boolean) As Long
    Dim para As Paragraph
    Dim s As String
    Dim i As Long
    Dim ch As String
    Dim colorIdx As Long
    Dim highlightOn As Boolean

    colorIdx = GetColorSetting(KEY_COLOR_DECIMAL, DefaultColor(KEY_COLOR_DECIMAL))
    highlightOn = GetBoolSetting(KEY_OPT_HIGHLIGHT, True)

    For Each para In ActiveDocument.Paragraphs
        If gCancel Then Exit For

        If IsSafeParagraph(para) Then
            s = para.Range.Text

            For i = Len(s) To 1 Step -1
                ch = Mid$(s, i, 1)

                If IsDecimalSeparator(ch) Then
                    If i > 1 And i < Len(s) Then
                        If IsStandaloneDecimal(s, i) Then
                            If ReplaceChar(para, i, DecimalSlash(), colorIdx, highlightOn, interactive, _
                                           U16("062A0628062F06CC064400200645064506CC06320020062806470020062E063700200645064806310628"), GetContext(s, i)) Then
                                ProcessDecimal = ProcessDecimal + 1
                            End If
                            If gCancel Then Exit For
                        End If
                    End If
                End If
            Next i

            If gCancel Then Exit For
        End If
    Next para
End Function

Private Function ProcessDigits(ByVal interactive As Boolean) As Long
    Dim para As Paragraph
    Dim s As String
    Dim i As Long
    Dim c As Long
    Dim ch As String
    Dim newText As String
    Dim desc As String
    Dim colorIdx As Long
    Dim highlightOn As Boolean

    colorIdx = GetColorSetting(KEY_COLOR_DIGITS, DefaultColor(KEY_COLOR_DIGITS))
    highlightOn = GetBoolSetting(KEY_OPT_HIGHLIGHT, True)

    For Each para In ActiveDocument.Paragraphs
        If gCancel Then Exit For

        If IsSafeParagraph(para) Then
            s = para.Range.Text

            For i = Len(s) To 1 Step -1
                ch = Mid$(s, i, 1)
                c = UnicodeCode(ch)
                newText = ""
                desc = ""

                If c >= 48 And c <= 57 Then
                    newText = ChrW(&H6F0 + (c - 48))
                    desc = U16("062A0628062F06CC06440020063106420645002006440627062A06CC06460020") & ch & U16("0020062806470020") & newText
                ElseIf c >= &H660 And c <= &H669 Then
                    newText = ChrW(&H6F0 + (c - &H660))
                    desc = U16("062A0628062F06CC06440020063106420645002006390631062806CC0020") & ch & U16("0020062806470020") & newText
                End If

                If newText <> "" Then
                    If ReplaceChar(para, i, newText, colorIdx, highlightOn, interactive, desc, GetContext(s, i)) Then
                        ProcessDigits = ProcessDigits + 1
                    End If
                    If gCancel Then Exit For
                End If
            Next i

            If gCancel Then Exit For
        End If
    Next para
End Function

Private Function ProcessPunctuationSymbols(ByVal interactive As Boolean) As Long
    Dim para As Paragraph
    Dim s As String
    Dim i As Long
    Dim j As Long
    Dim ch As String
    Dim runLen As Long
    Dim newText As String
    Dim desc As String
    Dim colorIdx As Long
    Dim highlightOn As Boolean

    colorIdx = GetColorSetting(KEY_COLOR_PUNCT, DefaultColor(KEY_COLOR_PUNCT))
    highlightOn = GetBoolSetting(KEY_OPT_HIGHLIGHT, True)

    For Each para In ActiveDocument.Paragraphs
        If gCancel Then Exit For

        If IsSafeParagraph(para) Then
            s = para.Range.Text
            i = Len(s)

            Do While i >= 1
                ch = Mid$(s, i, 1)

                If ch = "-" Or ch = "." Then
                    j = i
                    Do While j > 1
                        If Mid$(s, j - 1, 1) = ch Then
                            j = j - 1
                        Else
                            Exit Do
                        End If
                    Loop

                    runLen = i - j + 1
                    newText = ""
                    desc = ""

                    If ch = "-" And runLen >= 2 Then
                        newText = ChrW(&H2014)
                        desc = U16("062A0628062F06CC06440020062E06370020062A06CC063106470020064506A9063106310020062806470020062E06370020062A06CC063106470020062806440646062F")
                    ElseIf ch = "." And runLen >= 3 Then
                        newText = ChrW(&H2026)
                        desc = U16("062A0628062F06CC064400200646064206370647200C0647062706CC00200645062A06480627064406CC002006280647002006330647200C0646064206370647")
                    End If

                    If newText <> "" Then
                        If ReplaceRange(para, j, i, newText, colorIdx, highlightOn, interactive, desc, GetContext(s, j)) Then
                            ProcessPunctuationSymbols = ProcessPunctuationSymbols + 1
                        End If
                        If gCancel Then Exit Do
                    End If

                    i = j - 1
                Else
                    i = i - 1
                End If
            Loop
        End If
    Next para
End Function

' =============================================================================
' Safe paragraph check
' =============================================================================

Private Function IsSafeParagraph(ByVal para As Paragraph) As Boolean
    On Error GoTo Unsafe
    Dim r As Range, t As String, i As Long, hasPersian As Boolean
    Set r = para.Range
    If r.StoryType <> wdMainTextStory Then Exit Function
    If r.Fields.Count > 0 Or r.Hyperlinks.Count > 0 Or r.OMaths.Count > 0 Then Exit Function
    If r.ContentControls.Count > 0 Or r.Revisions.Count > 0 Or r.Bookmarks.Count > 0 Then Exit Function
    Dim cc As ContentControl
    For Each cc In ActiveDocument.ContentControls
        If cc.Range.StoryType = r.StoryType Then
            If cc.Range.Start < r.End And cc.Range.End > r.Start Then Exit Function
        End If
    Next cc
    t = r.Text
    If InStr(1, t, "://", vbTextCompare) > 0 Or InStr(1, t, "www.", vbTextCompare) > 0 Then Exit Function
    If InStr(1, t, "doi:", vbTextCompare) > 0 Or InStr(t, "@") > 0 Then Exit Function
    ' Avoid corrupting numeric references, identifiers, and English-only paragraphs.
    For i = 1 To Len(t)
        If IsPersianLetter(Mid$(t, i, 1)) Then
            hasPersian = True
            Exit For
        End If
    Next i
    IsSafeParagraph = hasPersian
    Exit Function
Unsafe:
    IsSafeParagraph = False
End Function

' =============================================================================
' Replacement helpers
' =============================================================================

Private Function ReplaceChar(ByVal para As Paragraph, ByVal charPos As Long, ByVal newText As String, _
                             ByVal colorIdx As Long, ByVal highlightEnabled As Boolean, _
                             ByVal interactive As Boolean, ByVal description As String, _
                             ByVal contextText As String) As Boolean

    Dim r As Range
    Set r = ActiveDocument.Range(para.Range.Start + charPos - 1, para.Range.Start + charPos)

    If interactive Then
        Dim ans As VbMsgBoxResult
        r.Select
        ans = MsgBox(description & vbCrLf & U16("067E06CC0634200C06460645062706CC0634003A") & vbCrLf & CleanPreview(contextText) & vbCrLf & _
                     "Before: " & CleanPreview(r.Text) & vbCrLf & "After: " & CleanPreview(newText), _
                     vbYesNoCancel + vbQuestion, U16("062A062306CC06CC062F0020062A063A06CC06CC0631"))

        If ans = vbCancel Then
            gCancel = True
            Exit Function
        End If

        If ans = vbNo Then Exit Function
    End If

    r.Text = newText

    If highlightEnabled Then
        On Error Resume Next

        If newText = ZWNJ() Then
            Dim highlightRange As Range
            Set highlightRange = r.Duplicate

            If highlightRange.End < para.Range.End Then
                highlightRange.SetRange highlightRange.End, highlightRange.End + 1
            ElseIf highlightRange.Start > para.Range.Start Then
                highlightRange.SetRange highlightRange.Start - 1, highlightRange.Start
            End If

            highlightRange.HighlightColorIndex = colorIdx
        Else
            r.HighlightColorIndex = colorIdx
        End If

        On Error GoTo 0
    End If

    ReplaceChar = True
End Function

Private Function ReplaceRange(ByVal para As Paragraph, ByVal startPos As Long, ByVal endPos As Long, _
                              ByVal newText As String, ByVal colorIdx As Long, _
                              ByVal highlightEnabled As Boolean, ByVal interactive As Boolean, _
                              ByVal description As String, ByVal contextText As String) As Boolean

    Dim r As Range
    Set r = ActiveDocument.Range(para.Range.Start + startPos - 1, para.Range.Start + endPos)

    If interactive Then
        Dim ans As VbMsgBoxResult
        r.Select
        ans = MsgBox(description & vbCrLf & U16("067E06CC0634200C06460645062706CC0634003A") & vbCrLf & CleanPreview(contextText) & vbCrLf & _
                     "Before: " & CleanPreview(r.Text) & vbCrLf & "After: " & CleanPreview(newText), _
                     vbYesNoCancel + vbQuestion, U16("062A062306CC06CC062F0020062A063A06CC06CC0631"))

        If ans = vbCancel Then
            gCancel = True
            Exit Function
        End If

        If ans = vbNo Then Exit Function
    End If

    r.Text = newText

    If highlightEnabled Then
        On Error Resume Next

        If Len(newText) > 0 Then
            r.HighlightColorIndex = colorIdx
        Else
            Dim highlightRange As Range
            Set highlightRange = r.Duplicate

            If highlightRange.End < para.Range.End Then
                highlightRange.SetRange highlightRange.End, highlightRange.End + 1
            ElseIf highlightRange.Start > para.Range.Start Then
                highlightRange.SetRange highlightRange.Start - 1, highlightRange.Start
            End If

            highlightRange.HighlightColorIndex = colorIdx
        End If

        On Error GoTo 0
    End If

    ReplaceRange = True
End Function

' =============================================================================
' Text analysis helpers
' =============================================================================

Private Function GetContext(ByVal s As String, ByVal pos As Long, Optional ByVal radius As Long = 30) As String
    Dim startPos As Long
    Dim endPos As Long

    If Len(s) = 0 Or pos < 1 Then
        GetContext = ""
        Exit Function
    End If

    startPos = pos - radius
    If startPos < 1 Then startPos = 1

    endPos = pos + radius
    If endPos > Len(s) Then endPos = Len(s)

    GetContext = Mid$(s, startPos, endPos - startPos + 1)
End Function

Private Function CleanPreview(ByVal s As String) As String
    s = Replace(s, ZWNJ(), U16("27E8005A0057004E004A27E9"))
    s = Replace(s, vbCr, U16("00B6"))
    s = Replace(s, vbTab, U16("2192"))
    CleanPreview = s
End Function

Private Function UnicodeCode(ByVal ch As String) As Long
    Dim c As Long

    If Len(ch) = 0 Then Exit Function

    c = AscW(ch)
    If c < 0 Then c = c + 65536

    UnicodeCode = c
End Function

Private Function ZWNJ() As String
    ZWNJ = ChrW(8204)
End Function

Private Function DecimalSlash() As String
    ' Requested visual decimal separator: slash.
    ' For standard Persian decimal separator, return ChrW(&H66B) instead.
    DecimalSlash = "/"
End Function

Private Function IsStandaloneDecimal(ByVal s As String, ByVal pos As Long) As Boolean
    Dim a As Long, b As Long, c As String
    If pos <= 1 Or pos >= Len(s) Then Exit Function
    If Not IsDigitAny(Mid$(s, pos - 1, 1)) Or Not IsDigitAny(Mid$(s, pos + 1, 1)) Then Exit Function
    a = pos - 1
    Do While a > 1
        If Not IsDigitAny(Mid$(s, a - 1, 1)) Then Exit Do
        a = a - 1
    Loop
    b = pos + 1
    Do While b < Len(s)
        If Not IsDigitAny(Mid$(s, b + 1, 1)) Then Exit Do
        b = b + 1
    Loop
    If a > 1 Then
        c = Mid$(s, a - 1, 1)
        If IsWordChar(c) Or IsDecimalSeparator(c) Or c = "/" Or c = "," Or c = ChrW(&H66C) Then Exit Function
    End If
    If b < Len(s) Then
        c = Mid$(s, b + 1, 1)
        ' A sentence stop followed by whitespace or the paragraph mark is safe.
        If c = "." Then
            If b + 1 < Len(s) Then
                Select Case Mid$(s, b + 2, 1)
                    Case " ", vbTab, vbCr, vbLf, ChrW(160), ChrW(11)
                        ' Sentence boundary.
                    Case Else
                        Exit Function
                End Select
            End If
        ElseIf IsWordChar(c) Or IsDecimalSeparator(c) Or c = "/" Or c = "," Or c = ChrW(&H66C) Then
            Exit Function
        End If
    End If
    IsStandaloneDecimal = True
End Function

Public Sub TestDecimalBoundaries()
    If Not IsStandaloneDecimal("3.14.", 2) Then GoTo Failed
    If Not IsStandaloneDecimal("3.14." & vbCr, 2) Then GoTo Failed
    If Not IsStandaloneDecimal("3.14. Next", 2) Then GoTo Failed
    If Not IsStandaloneDecimal(ChrW(&H6F3) & ChrW(&H66B) & ChrW(&H6F1) & ".", 2) Then GoTo Failed
    If IsStandaloneDecimal("1.2.3", 2) Then GoTo Failed
    If IsStandaloneDecimal("1.2.3", 4) Then GoTo Failed
    If IsStandaloneDecimal("192.168.0.1", 4) Then GoTo Failed
    If IsStandaloneDecimal("3.14.txt", 2) Then GoTo Failed
    If IsStandaloneDecimal("3.14...", 2) Then GoTo Failed
    MsgBox "9 decimal checks passed."
    Exit Sub
Failed:
    Err.Raise vbObjectError + 301, "TestDecimalBoundaries", "Decimal boundary check failed."
End Sub

Private Function IsDecimalSeparator(ByVal ch As String) As Boolean
    If ch = "." Or ch = ChrW(&H66B) Then
        IsDecimalSeparator = True
    End If
End Function

Private Function IsDigitAny(ByVal ch As String) As Boolean
    Dim c As Long
    c = UnicodeCode(ch)

    If (c >= 48 And c <= 57) Or _
       (c >= &H660 And c <= &H669) Or _
       (c >= &H6F0 And c <= &H6F9) Then
        IsDigitAny = True
    End If
End Function

Private Function IsPersianLetter(ByVal ch As String) As Boolean
    Dim c As Long
    c = UnicodeCode(ch)

    If c >= &H622 And c <= &H6CC Then
        If (c >= &H660 And c <= &H669) Or _
           (c >= &H6F0 And c <= &H6F9) Or _
           (c >= &H66A And c <= &H66D) Then
            IsPersianLetter = False
        Else
            IsPersianLetter = True
        End If
    End If
End Function

Private Function IsWordChar(ByVal ch As String) As Boolean
    Dim c As Long
    c = UnicodeCode(ch)

    If (c >= 48 And c <= 57) Or _
       (c >= 65 And c <= 90) Or _
       (c >= 97 And c <= 122) Then
        IsWordChar = True
        Exit Function
    End If

    If IsPersianLetter(ch) Then
        IsWordChar = True
        Exit Function
    End If

    If IsDigitAny(ch) Then
        IsWordChar = True
        Exit Function
    End If
End Function

Private Function GetWordBefore(ByVal s As String, ByVal pos As Long) As String
    Dim startPos As Long
    Dim endPos As Long

    If pos < 1 Or pos > Len(s) Then Exit Function
    If Not IsWordChar(Mid$(s, pos, 1)) Then Exit Function

    endPos = pos
    startPos = pos

    Do While startPos > 1
        If IsWordChar(Mid$(s, startPos - 1, 1)) Then
            startPos = startPos - 1
        Else
            Exit Do
        End If
    Loop

    GetWordBefore = Mid$(s, startPos, endPos - startPos + 1)
End Function

Private Function GetWordAfter(ByVal s As String, ByVal pos As Long) As String
    Dim startPos As Long
    Dim endPos As Long

    If pos < 1 Or pos > Len(s) Then Exit Function
    If Not IsWordChar(Mid$(s, pos, 1)) Then Exit Function

    startPos = pos
    endPos = pos

    Do While endPos < Len(s)
        If IsWordChar(Mid$(s, endPos + 1, 1)) Then
            endPos = endPos + 1
        Else
            Exit Do
        End If
    Loop

    GetWordAfter = Mid$(s, startPos, endPos - startPos + 1)
End Function

Private Function IsCommonSuffix(ByVal word As String) As Boolean
    Select Case word
        Case U16("06470627"), U16("0647062706CC"), U16("0647062706CC06CC"), U16("0647062706CC0645"), U16("0647062706CC062A"), U16("0647062706CC0634"), _
             U16("0647062706CC064506270646"), U16("0647062706CC062A06270646"), U16("0647062706CC063406270646"), _
             U16("062A0631"), U16("062A063106CC0646")
            IsCommonSuffix = True
    End Select
End Function

Private Function ShouldReplaceSpaceWithZwnj(ByVal s As String, ByVal pos As Long) As Boolean
    Dim beforeWord As String
    Dim afterWord As String
    Dim nextCh As String

    If pos <= 1 Or pos >= Len(s) Then Exit Function
    If Mid$(s, pos, 1) <> " " Then Exit Function

    beforeWord = GetWordBefore(s, pos - 1)

    If beforeWord = U16("064506CC") Or beforeWord = U16("0646064506CC") Then
        If pos < Len(s) Then
            nextCh = Mid$(s, pos + 1, 1)
            If IsPersianLetter(nextCh) Then
                ShouldReplaceSpaceWithZwnj = True
                Exit Function
            End If
        End If
    End If

    afterWord = GetWordAfter(s, pos + 1)

    If IsCommonSuffix(afterWord) Then
        If IsPersianLetter(Mid$(s, pos - 1, 1)) Then
            ShouldReplaceSpaceWithZwnj = True
            Exit Function
        End If
    End If
End Function

Private Function IsSpacingPunctuation(ByVal ch As String) As Boolean
    Select Case ch
        Case ".", ",", ";", ":", "!", "?", U16("060C"), U16("061B"), U16("061F"), U16("00BB"), ")", "]", "}"
            IsSpacingPunctuation = True
    End Select
End Function

' =============================================================================
' Document preparation and backup
' =============================================================================

Private Function EnsureEditableDocument() As Boolean
    If Documents.Count = 0 Then
        MsgBox U16("06270628062A062F0627002006CC06A9002006330646062F00200057006F007200640020062806270632002006A9064606CC062F002E"), vbExclamation, "Thesis Formatter"
        Exit Function
    End If

    If ActiveDocument.ReadOnly Then
        MsgBox U16("06330646062F0020064106420637200C062E064806270646062F064606CC002006270633062A002E002006420628064400200627063200200627062C06310627002006220646002006310627002006420627062806440020064806CC0631062706CC0634002006A9064606CC062F002E"), vbExclamation, "Thesis Formatter"
        Exit Function
    End If

    If ActiveDocument.ProtectionType <> wdNoProtection Then
        MsgBox U16("06330646062F00200645062D062706410638062A200C0634062F0647002006270633062A002E002006420628064400200627063200200627062C0631062700200645062D062706410638062A002006310627002006280631062F0627063106CC062F002E"), vbExclamation, "Thesis Formatter"
        Exit Function
    End If

    EnsureEditableDocument = True
End Function

Private Function PrepareDocumentForEditing() As Boolean
    If ActiveDocument.TrackRevisions Then
        MsgBox U16("0054007200610063006B0020004300680061006E00670065007300200641063906270644002006270633062A002E0020067E06330020062706320020062A064706CC0647002006460633062E06470020067E0634062A06CC062806270646060C0020062F06310020063506480631062A0020062A0645062706CC06440020062206460020063106270020062E0648062F062A062706460020063A06CC06310641063906270644002006A9064606CC062F002006480020062F0648062806270631064700200627062C06310627002006A9064606CC062F002E"), vbExclamation, "Thesis Formatter"
        Exit Function
    End If
    PrepareDocumentForEditing = True
End Function

Private Function TryCreateBackup() As Boolean
    If CreateBackupFile() <> "" Then
        TryCreateBackup = True
    Else
        MsgBox U16("067E0634062A06CC062806270646002006330627062E062A0647002006460634062F061B002006390645064406CC0627062A00200645062A06480642064100200634062F002E002006330646062F0020063106270020062F0631002006CC06A900200645063306CC063100200645062D064406CC00200630062E06CC06310647002006A9064606CC062F002006480020062F064806280627063106470020062A064406270634002006A9064606CC062F002E"), vbExclamation, "Thesis Formatter"
    End If
End Function

Private Function CreateBackupFile() As String
    On Error GoTo Fail
    If Documents.Count = 0 Then Exit Function
    Dim doc As Document
    Set doc = ActiveDocument
    If doc.Path = "" Or InStr(1, doc.FullName, "://", vbTextCompare) > 0 Then Exit Function
    If Not doc.Saved Then
        If MsgBox(U16("06280631062706CC0020062A064706CC06470020067E0634062A06CC06280627064600200627063200200622062E063106CC06460020062A063A06CC06CC06310627062A060C002006270628062A062F0627002006330646062F00200630062E06CC06310647002006340648062F061F"), vbYesNo + vbQuestion, "Thesis Formatter") <> vbYes Then Exit Function
        doc.Save
        If Not doc.Saved Then Exit Function
    End If
    Dim baseName As String, ext As String, dotPos As Long
    Dim backupPath As String, suffix As String, n As Long
    dotPos = InStrRev(doc.Name, ".")
    If dotPos <= 1 Then Exit Function
    baseName = Left$(doc.Name, dotPos - 1)
    ext = Mid$(doc.Name, dotPos)
    suffix = "_backup_" & Format$(Now, "yyyymmdd_hhnnss")
    backupPath = doc.Path & Application.PathSeparator & baseName & suffix & ext
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Do While fso.FileExists(backupPath)
        n = n + 1
        backupPath = doc.Path & Application.PathSeparator & baseName & suffix & "_" & n & ext
    Loop
    fso.CopyFile doc.FullName, backupPath, False
    If fso.FileExists(backupPath) Then
        If fso.GetFile(backupPath).Size = fso.GetFile(doc.FullName).Size Then CreateBackupFile = backupPath
    End If
    Exit Function
Fail:
    CreateBackupFile = ""
End Function

' =============================================================================
' Settings storage
' =============================================================================

Private Function GetBoolSetting(ByVal key As String, ByVal defaultVal As Boolean) As Boolean
    Dim stored As String
    stored = GetDocumentVariable(key, IIf(defaultVal, "1", "0"))
    GetBoolSetting = (stored = "1")
End Function

Private Sub SetBoolSetting(ByVal key As String, ByVal value As Boolean)
    SetDocumentVariable key, IIf(value, "1", "0")
End Sub

Private Function GetColorSetting(ByVal key As String, ByVal defaultColor As Long) As Long
    Dim stored As String
    stored = GetDocumentVariable(key, "")

    If stored = "" Or Not IsNumeric(stored) Then
        GetColorSetting = defaultColor
        Exit Function
    End If

    Dim c As Long
    On Error GoTo InvalidColor
    c = CLng(stored)

    If IsAllowedColor(c) Then
        GetColorSetting = c
    Else
        GetColorSetting = defaultColor
    End If
    Exit Function
InvalidColor:
    GetColorSetting = defaultColor
End Function

Private Function GetDocumentVariable(ByVal key As String, ByVal defaultVal As String) As String
    If Documents.Count = 0 Then
        GetDocumentVariable = defaultVal
        Exit Function
    End If

    Dim v As Variable
    For Each v In ActiveDocument.Variables
        If StrComp(v.Name, key, vbTextCompare) = 0 Then
            GetDocumentVariable = v.Value
            Exit Function
        End If
    Next v

    GetDocumentVariable = defaultVal
End Function

Private Sub SetDocumentVariable(ByVal key As String, ByVal value As String)
    If Documents.Count = 0 Then Exit Sub
    If ActiveDocument.ReadOnly Or ActiveDocument.ProtectionType <> wdNoProtection Then Exit Sub

    Dim v As Variable
    For Each v In ActiveDocument.Variables
        If StrComp(v.Name, key, vbTextCompare) = 0 Then
            v.Value = value
            Exit Sub
        End If
    Next v

    ActiveDocument.Variables.Add Name:=key, value:=value
End Sub

Private Function DefaultBool(ByVal key As String) As Boolean
    Select Case key
        Case KEY_OPT_HIGHLIGHT, KEY_OPT_BACKUP
            DefaultBool = True
        Case Else
            DefaultBool = False
    End Select
End Function

Private Function DefaultColor(ByVal key As String) As Long
    Select Case key
        Case KEY_COLOR_ZWNJ
            DefaultColor = wdYellow
        Case KEY_COLOR_DIGITS
            DefaultColor = wdTurquoise
        Case KEY_COLOR_DECIMAL
            DefaultColor = wdBrightGreen
        Case KEY_COLOR_LETTERS
            DefaultColor = wdPink
        Case KEY_COLOR_PUNCT
            DefaultColor = wdViolet
        Case KEY_COLOR_CLEANUP
            DefaultColor = wdGreen
        Case Else
            DefaultColor = wdYellow
    End Select
End Function

Private Function AllowedHighlightColors() As Variant
    AllowedHighlightColors = Array(wdYellow, wdTurquoise, wdBrightGreen, wdPink, _
                                   wdViolet, wdGreen, wdGray25)
End Function

Private Function IsAllowedColor(ByVal c As Long) As Boolean
    Dim colors As Variant
    colors = AllowedHighlightColors()

    Dim v As Variant
    For Each v In colors
        If CLng(v) = c Then
            IsAllowedColor = True
            Exit Function
        End If
    Next v
End Function

Private Function ColorName(ByVal c As Long) As String
    Select Case c
        Case wdYellow
            ColorName = U16("06320631062F")
        Case wdTurquoise
            ColorName = U16("064106CC0631064806320647200C062706CC")
        Case wdBrightGreen
            ColorName = U16("06330628063200200631064806340646")
        Case wdPink
            ColorName = U16("063506480631062A06CC")
        Case wdViolet
            ColorName = U16("0628064606410634")
        Case wdGreen
            ColorName = U16("063306280632")
        Case wdGray25
            ColorName = U16("062E062706A90633062A063106CC")
        Case Else
            ColorName = U16("0631064606AF0020") & c
    End Select
End Function

Private Function GetColorButtonCaption(ByVal key As String) As String
    Dim label As String

    Select Case key
        Case KEY_COLOR_ZWNJ
            label = U16("064606CC0645200C06410627063506440647")
        Case KEY_COLOR_DIGITS
            label = U16("06270639062F0627062F")
        Case KEY_COLOR_DECIMAL
            label = U16("0645064506CC0632")
        Case KEY_COLOR_LETTERS
            label = U16("062D063106480641")
        Case KEY_COLOR_PUNCT
            label = U16("06460634062706460647200C06AF06300627063106CC")
        Case KEY_COLOR_CLEANUP
            label = U16("067E062706A9200C06330627063206CC")
        Case Else
            label = ""
    End Select

    GetColorButtonCaption = label & ": " & ColorName(GetColorSetting(key, DefaultColor(key)))
End Function

Private Function IsColorKey(ByVal key As String) As Boolean
    Select Case key
        Case KEY_COLOR_ZWNJ, KEY_COLOR_DIGITS, KEY_COLOR_DECIMAL, _
             KEY_COLOR_LETTERS, KEY_COLOR_PUNCT, KEY_COLOR_CLEANUP
            IsColorKey = True
    End Select
End Function



' Decode Unicode string literals on any Windows ANSI code page.
Private Function U16(ByVal hexText As String) As String
    Dim i As Long, code As Long, result As String
    For i = 1 To Len(hexText) Step 4
        code = CLng("&H" & Mid$(hexText, i, 4))
        If code > 32767 Then code = code - 65536
        result = result & ChrW(code)
    Next i
    U16 = result
End Function
