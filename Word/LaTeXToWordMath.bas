Attribute VB_Name = "LaTeXToWordMath"
Option Explicit

' Convert delimited LaTeX in the main body of the active Word document into
' editable Word equations. Run ConvertAllLaTeXToWordMath from the Macros dialog.
'
'   \( ... \)  Inline equation within the surrounding text.
'   \[ ... \]  Display equation in its own centered paragraph.
'   $$ ... $$  Display equation with the same layout as \[ ... \].
'
' The macro pairs unescaped delimiters from left to right. Paragraph and
' manual line breaks inside a formula become spaces. Empty pairs and unmatched
' openers are left in place and counted. Headers, footers and other stories
' are outside the search range. Select LaTeX as Word's equation input format.
'
' Screen updates are suspended during conversion. The final message reports
' completed conversions and skips, including partial totals if Word stops.

Public Sub ConvertAllLaTeXToWordMath()
    Dim doc As Document
    Dim totalConverted As Long
    Dim totalSkipped As Long
    Dim previousScreenUpdating As Boolean
    Dim errorMessage As String
    Dim summary As String

    ' Remember the caller's setting, including when another macro disabled it.
    previousScreenUpdating = Application.ScreenUpdating
    On Error GoTo ConversionFailed
    Set doc = ActiveDocument
    Application.ScreenUpdating = False

    ConvertDelimiterPair doc, "\(", "\)", False, totalConverted, totalSkipped
    ConvertDelimiterPair doc, "\[", "\]", True, totalConverted, totalSkipped
    ConvertDelimiterPair doc, "$$", "$$", True, totalConverted, totalSkipped

Finish:
    ' Restore the screen before showing either the success or the error dialog.
    On Error GoTo 0
    Application.ScreenUpdating = previousScreenUpdating
    summary = "Equations converted: " & totalConverted & vbCrLf & _
              "Skipped: " & totalSkipped

    If Len(errorMessage) = 0 Then
        MsgBox "Conversion complete." & vbCrLf & vbCrLf & summary, _
               vbInformation, "LaTeX to Word Math"
    Else
        MsgBox errorMessage & vbCrLf & vbCrLf & summary, _
               vbExclamation, "LaTeX to Word Math"
    End If
    Exit Sub

ConversionFailed:
    ' An error can occur after Word starts editing the current expression.
    errorMessage = "Conversion stopped. Word error " & Err.Number & ": " & _
                   Err.Description
    Resume Finish
End Sub

Private Sub ConvertDelimiterPair(ByVal doc As Document, _
        ByVal openDelim As String, ByVal closeDelim As String, _
        ByVal isDisplayMath As Boolean, ByRef convertedCount As Long, _
        ByRef skippedCount As Long)

    Dim openRng As Range
    Dim closeRng As Range
    Dim insideRng As Range
    Dim eqRng As Range
    Dim equation As OMath
    Dim cleanTex As String
    Dim nextPos As Long
    Dim lastChar As String

    Set openRng = doc.Content
    Do While FindDelimiter(openRng, openDelim)
        ' Start after the whole opener. For $$ the next $$ is the closer.
        Set closeRng = doc.Range(openRng.End, doc.Content.End)
        If Not FindDelimiter(closeRng, closeDelim) Then
            ' No closer remains. Count this opener and any remaining openers.
            Do
                skippedCount = skippedCount + 1
                openRng.SetRange openRng.End, doc.Content.End
            Loop While FindDelimiter(openRng, openDelim)
            Exit Do
        End If

        Set insideRng = doc.Range(openRng.End, closeRng.Start)
        Set eqRng = doc.Range(openRng.Start, closeRng.End)
        cleanTex = insideRng.Text
        nextPos = closeRng.End

        ' A second opener before the closer belongs to the next candidate.
        ' With identical delimiters the first subsequent token already closed it.
        If openDelim <> closeDelim Then
            If InStr(1, cleanTex, openDelim, vbBinaryCompare) > 0 Then
                If FindDelimiter(insideRng, openDelim) Then nextPos = insideRng.Start
            End If
        End If

        If nextPos < closeRng.End Then
            skippedCount = skippedCount + 1
        ElseIf InStr(cleanTex, Chr$(7)) > 0 Or eqRng.Sections.Count > 1 Then
            ' Preserve cell and section boundaries. Retry from after the opener.
            skippedCount = skippedCount + 1
            nextPos = openRng.End
        ElseIf eqRng.OMaths.Count > 0 Then
            ' Preserve any existing Word equation enclosed by these delimiters.
            skippedCount = skippedCount + 1
        Else
            ' Flatten breaks before the empty check so a blank multiline pair
            ' is counted once. Preserve the other spacing inside the formula.
            cleanTex = Replace(cleanTex, vbCr, " ")
            cleanTex = Replace(cleanTex, vbLf, " ")
            cleanTex = Replace(cleanTex, Chr$(11), " ")
            cleanTex = Replace(cleanTex, Chr$(12), " ")

            If Len(Trim$(Replace(cleanTex, vbTab, " "))) = 0 Then
                skippedCount = skippedCount + 1
            Else
                eqRng.Text = cleanTex
                ' Keep any paragraph or cell terminator Word included in the
                ' replacement range out of the equation without deleting it.
                Do While eqRng.End > eqRng.Start
                    lastChar = Right$(eqRng.Characters.Last.Text, 1)
                    If lastChar <> vbCr And lastChar <> Chr$(7) Then Exit Do
                    eqRng.MoveEnd wdCharacter, -1
                Loop
                If isDisplayMath Then IsolateDisplayEquation doc, eqRng

                ' Add returns the range of the equation Word actually created.
                Set eqRng = doc.OMaths.Add(eqRng)
                Set equation = eqRng.OMaths(1)
                If isDisplayMath Then
                    equation.Type = wdOMathDisplay
                    equation.Justification = wdOMathJcCenter
                Else
                    equation.Type = wdOMathInline
                End If
                equation.BuildUp
                convertedCount = convertedCount + 1

                ' Building a fraction or script can change the range length.
                nextPos = equation.Range.End
            End If
        End If

        ' Word edits move character positions. Use the current document end.
        openRng.SetRange nextPos, doc.Content.End
    Loop
End Sub

Private Function FindDelimiter(ByVal scope As Range, ByVal token As String) As Boolean
    Dim searchEnd As Long
    Dim prefix As Range
    Dim slashCount As Long

    searchEnd = scope.End
    Do While scope.Start < searchEnd
        ' A successful Word Find narrows scope to the matched characters.
        With scope.Find
            .ClearFormatting
            .Text = token
            .Forward = True
            .Wrap = wdFindStop
            .Format = False
            .MatchWildcards = False
            .MatchWholeWord = False
            .MatchPrefix = False
            .MatchSuffix = False
            .MatchSoundsLike = False
            .MatchAllWordForms = False
            .IgnorePunct = False
            .IgnoreSpace = False
            If Not .Execute Then Exit Function
        End With

        ' An odd number of preceding backslashes escapes the token. Advance
        ' one character so an escaped dollar can sit directly before a real $$.
        Set prefix = scope.Document.Range(scope.Start, scope.Start)
        slashCount = prefix.MoveStartWhile(Cset:="\", Count:=wdBackward)
        If slashCount Mod 2 = 0 Then
            FindDelimiter = True
            Exit Function
        End If
        scope.SetRange scope.Start + 1, searchEnd
    Loop
End Function

Private Sub IsolateDisplayEquation(ByVal doc As Document, ByVal eqRng As Range)
    Dim paraRng As Range
    Dim beforeText As String
    Dim afterText As String

    ' Split only where the equation shares its paragraph with surrounding text.
    Set paraRng = eqRng.Paragraphs(1).Range
    beforeText = doc.Range(paraRng.Start, eqRng.Start).Text
    If Len(Trim$(Replace(beforeText, vbTab, " "))) > 0 Then
        eqRng.InsertBefore vbCr
        eqRng.MoveStart wdCharacter, 1
    End If

    ' Ignore Word's trailing paragraph and end-of-cell marks when testing the
    ' suffix. Inserted breaks stay outside the range passed to OMaths.Add.
    Set paraRng = eqRng.Paragraphs(1).Range
    afterText = doc.Range(eqRng.End, paraRng.End).Text
    afterText = Replace(Replace(afterText, vbCr, ""), Chr$(7), "")
    If Len(Trim$(Replace(afterText, vbTab, " "))) > 0 Then
        eqRng.InsertAfter vbCr
        eqRng.MoveEnd wdCharacter, -1
    End If
    eqRng.Paragraphs(1).Alignment = wdAlignParagraphCenter
End Sub
