VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True

Option Explicit

Public Sub PrintChangeSummary()

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim lastCell As Range
    Dim lastRow As Long
    Dim i As Long, p As Long, j As Long
    Dim changeText As String
    Dim changed As Boolean
    Dim changedRows As Long
    Dim processed As Long

    Dim oldName As String, newName As String
    Dim distance As Long
    Dim ratio As Double

    Dim oldPhones(1 To 4) As String
    Dim newPhones(1 To 4) As String
    Dim oldMatched(1 To 4) As Boolean
    Dim newMatched(1 To 4) As Boolean
    Dim oldCount As Long, newCount As Long
    Dim removedCount As Long, addedCount As Long

    Dim oldValue As String, newValue As String
    Dim oldEmail As String, newEmail As String

    Dim oldCalculation As XlCalculation
    Dim oldScreenUpdating As Boolean
    Dim oldEnableEvents As Boolean
    Dim errorMessage As String

    '====================================================
    ' ACTIVE WORKBOOK AND ACTIVE WORKSHEET
    '====================================================

    If ActiveWorkbook Is Nothing Then
        MsgBox "Please open a workbook first.", vbExclamation
        Exit Sub
    End If

    Set wb = ActiveWorkbook

    If Not TypeOf wb.ActiveSheet Is Worksheet Then
        MsgBox "Please select a worksheet first.", vbExclamation
        Exit Sub
    End If

    Set ws = wb.ActiveSheet

    If ws.ProtectContents Then
        MsgBox "The worksheet is protected. Unprotect it first.", _
               vbExclamation
        Exit Sub
    End If

    'Find the last used row in the data columns.
    Set lastCell = ws.Range("A:R").Find( _
        What:="*", _
        After:=ws.Cells(1, 1), _
        LookIn:=xlFormulas, _
        LookAt:=xlPart, _
        SearchOrder:=xlByRows, _
        SearchDirection:=xlPrevious, _
        MatchCase:=False)

    If lastCell Is Nothing Then
        MsgBox "No data was found.", vbInformation
        Exit Sub
    End If

    lastRow = lastCell.Row

    If lastRow < 3 Then
        MsgBox "No customer records found. Data must start on row 3.", _
               vbInformation
        Exit Sub
    End If

    oldCalculation = Application.Calculation
    oldScreenUpdating = Application.ScreenUpdating
    oldEnableEvents = Application.EnableEvents

    On Error GoTo ErrorHandler

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    'Only write the header text. Preserve its formatting.
    ws.Cells(2, 19).Value = "Change Summary"

    '====================================================
    ' PROCESS EACH CUSTOMER
    '====================================================

    For i = 3 To lastRow

        changeText = ""
        changed = False

        '-----------------------------------------------
        ' 1. CUSTOMER FULL NAME: D vs K
        ' Preserve original 75% Levenshtein threshold.
        '-----------------------------------------------

        oldName = SafeText(ws.Cells(i, 4).Value2)
        newName = SafeText(ws.Cells(i, 11).Value2)

        If oldName = "" And newName <> "" Then

            AddChange changeText, "Name Changed"
            HighlightCell ws.Cells(i, 11)
            changed = True

        ElseIf oldName <> "" And newName = "" Then

            AddChange changeText, "Name Removed"
            HighlightCell ws.Cells(i, 4)
            changed = True

        ElseIf oldName <> "" And newName <> "" Then

            If StrComp(oldName, newName, vbTextCompare) <> 0 Then

                distance = Levenshtein(oldName, newName)
                ratio = distance / Len(oldName)

                If ratio >= 0.75 Then

                    AddChange changeText, "Name Changed"
                    HighlightCell ws.Cells(i, 11)
                    changed = True

                End If

            End If

        End If

        '-----------------------------------------------
        ' 2. PHONE NUMBERS: E:H vs L:O
        '
        ' Match each phone once, regardless of position.
        ' Highlight only unmatched original/new cells.
        '-----------------------------------------------

        oldCount = 0
        newCount = 0
        removedCount = 0
        addedCount = 0

        For p = 1 To 4

            oldPhones(p) = StandardizeEmiratiPhone( _
                SafeText(ws.Cells(i, 4 + p).Value2))

            newPhones(p) = StandardizeEmiratiPhone( _
                SafeText(ws.Cells(i, 11 + p).Value2))

            oldMatched(p) = False
            newMatched(p) = False

            If oldPhones(p) <> "" Then oldCount = oldCount + 1
            If newPhones(p) <> "" Then newCount = newCount + 1

        Next p

        'Match original numbers against updated numbers.
        For p = 1 To 4

            If oldPhones(p) <> "" Then

                For j = 1 To 4

                    If newPhones(j) <> "" And Not newMatched(j) Then

                        If oldPhones(p) = newPhones(j) Then

                            oldMatched(p) = True
                            newMatched(j) = True
                            Exit For

                        End If

                    End If

                Next j

                If Not oldMatched(p) Then

                    removedCount = removedCount + 1

                    'Only this original phone was removed.
                    HighlightCell ws.Cells(i, 4 + p)

                End If

            End If

        Next p

        'Find new numbers that did not exist before.
        For p = 1 To 4

            If newPhones(p) <> "" And Not newMatched(p) Then

                addedCount = addedCount + 1

                'Only this updated phone was added.
                HighlightCell ws.Cells(i, 11 + p)

            End If

        Next p

        If removedCount > 0 Or addedCount > 0 Then

            If oldCount = 0 Then

                AddChange changeText, "Phone Added"

            ElseIf newCount = 0 Then

                AddChange changeText, "Phone Removed"

            ElseIf removedCount > 0 And addedCount > 0 Then

                AddChange changeText, "Phone Changed"

            ElseIf removedCount > 0 Then

                AddChange changeText, "Phone Removed"

            Else

                AddChange changeText, "Phone Added"

            End If

            changed = True

        End If

        '-----------------------------------------------
        ' 3. EMAIL: I vs P
        '-----------------------------------------------

        oldEmail = SafeText(ws.Cells(i, 9).Value2)
        newEmail = SafeText(ws.Cells(i, 16).Value2)

        If StrComp(oldEmail, newEmail, vbTextCompare) <> 0 Then

            If oldEmail = "" Then

                AddChange changeText, "Email Added"
                HighlightCell ws.Cells(i, 16)

            ElseIf newEmail = "" Then

                AddChange changeText, "Email Removed"
                HighlightCell ws.Cells(i, 9)

            Else

                AddChange changeText, "Email Changed"
                HighlightCell ws.Cells(i, 9)
                HighlightCell ws.Cells(i, 16)

            End If

            changed = True

        End If

        '-----------------------------------------------
        ' 4. PERSONAL ID: J vs Q
        '-----------------------------------------------

        oldValue = SafeText(ws.Cells(i, 10).Text)
        newValue = SafeText(ws.Cells(i, 17).Text)

        If oldValue <> newValue Then

            If oldValue = "" Then

                AddChange changeText, "Personal ID Added"
                HighlightCell ws.Cells(i, 17)

            ElseIf newValue = "" Then

                AddChange changeText, "Personal ID Removed"
                HighlightCell ws.Cells(i, 10)

            Else

                AddChange changeText, "Personal ID Changed"
                HighlightCell ws.Cells(i, 10)
                HighlightCell ws.Cells(i, 17)

            End If

            changed = True

        End If

        '-----------------------------------------------
        ' 5. MAGIC: C vs R
        '-----------------------------------------------

        oldValue = SafeText(ws.Cells(i, 3).Text)
        newValue = SafeText(ws.Cells(i, 18).Text)

        If oldValue <> newValue Then

            If oldValue = "" Then

                AddChange changeText, "Magic No Added"
                HighlightCell ws.Cells(i, 18)

            ElseIf newValue = "" Then

                AddChange changeText, "Magic No Removed"
                HighlightCell ws.Cells(i, 3)

            Else

                AddChange changeText, "Magic No Changed"
                HighlightCell ws.Cells(i, 3)
                HighlightCell ws.Cells(i, 18)

            End If

            changed = True

        End If

        '-----------------------------------------------
        ' 6. MODIFIED DATE AND MODIFIED USER
        ' These are details, not before/after comparisons.
        '-----------------------------------------------

        If changed Then

           ' If SafeText(ws.Cells(i, 1).Text) <> "" Then

               ' AddChange changeText, _
                  '  "Modified Date: " & SafeText(ws.Cells(i, 1).Text)

          '  End If

            If SafeText(ws.Cells(i, 2).Text) <> "" Then

                AddChange changeText, _
                    "--------" & SafeText(ws.Cells(i, 2).Text)

            End If

            ws.Cells(i, 19).Value = changeText
            HighlightCell ws.Cells(i, 19)

            changedRows = changedRows + 1

        Else

            'Clear old summary text only.
            'Do not alter the cell's formatting.
            ws.Cells(i, 19).ClearContents

        End If

        processed = processed + 1

    Next i

CleanExit:

    Application.Calculation = oldCalculation
    Application.EnableEvents = oldEnableEvents
    Application.ScreenUpdating = oldScreenUpdating

    MsgBox "Change summary completed." & vbCrLf & vbCrLf & _
           "Workbook: " & wb.Name & vbCrLf & _
           "Worksheet: " & ws.Name & vbCrLf & _
           "Rows checked: " & processed & vbCrLf & _
           "Rows with changes: " & changedRows, vbInformation

    Exit Sub

ErrorHandler:

    errorMessage = err.description

    Application.Calculation = oldCalculation
    Application.EnableEvents = oldEnableEvents
    Application.ScreenUpdating = oldScreenUpdating

    MsgBox "Error: " & errorMessage, vbCritical

End Sub


'============================================================
' ADD AN ITEM TO THE CHANGE SUMMARY
'============================================================

Private Sub AddChange( _
    ByRef changeText As String, _
    ByVal description As String)

    If Len(changeText) > 0 Then
        changeText = changeText & "; "
    End If

    changeText = changeText & description

End Sub


'============================================================
' HIGHLIGHT ONLY THE SPECIFIED CELL
'============================================================

Private Sub HighlightCell(ByVal target As Range)

    target.Interior.Color = RGB(255, 255, 0)

End Sub


'============================================================
' SAFE TEXT CONVERSION
'============================================================

Private Function SafeText(ByVal v As Variant) As String

    If IsError(v) Or IsEmpty(v) Then
        SafeText = ""
    Else
        SafeText = Trim$(CStr(v))
    End If

End Function


'============================================================
' LEVENSHTEIN DISTANCE
'============================================================

Private Function Levenshtein( _
    ByVal s As String, _
    ByVal t As String) As Long

    Dim m As Long, n As Long
    Dim i As Long, j As Long
    Dim cost As Long
    Dim previousRow() As Long
    Dim currentRow() As Long

    s = LCase$(s)
    t = LCase$(t)

    m = Len(s)
    n = Len(t)

    If m = 0 Then
        Levenshtein = n
        Exit Function
    End If

    If n = 0 Then
        Levenshtein = m
        Exit Function
    End If

    ReDim previousRow(0 To n)
    ReDim currentRow(0 To n)

    For j = 0 To n
        previousRow(j) = j
    Next j

    For i = 1 To m

        currentRow(0) = i

        For j = 1 To n

            If Mid$(s, i, 1) = Mid$(t, j, 1) Then
                cost = 0
            Else
                cost = 1
            End If

            currentRow(j) = Minimum3( _
                currentRow(j - 1) + 1, _
                previousRow(j) + 1, _
                previousRow(j - 1) + cost)

        Next j

        For j = 0 To n
            previousRow(j) = currentRow(j)
        Next j

    Next i

    Levenshtein = previousRow(n)

End Function


'============================================================
' MINIMUM OF THREE NUMBERS
'============================================================

Private Function Minimum3( _
    ByVal a As Long, _
    ByVal b As Long, _
    ByVal c As Long) As Long

    Minimum3 = a

    If b < Minimum3 Then Minimum3 = b
    If c < Minimum3 Then Minimum3 = c

End Function


'============================================================
' STANDARDIZE UAE PHONE NUMBERS
'============================================================

Private Function StandardizeEmiratiPhone( _
    ByVal rawPhone As String) As String

    Dim digitsOnly As String
    Dim processedDigits As String
    Dim originalPlus As Boolean
    Dim i As Long
    Dim ch As String

    rawPhone = Trim$(rawPhone)

    If rawPhone = "" Then
        StandardizeEmiratiPhone = ""
        Exit Function
    End If

    originalPlus = (left$(rawPhone, 1) = "+")
    digitsOnly = ""

    For i = 1 To Len(rawPhone)

        ch = Mid$(rawPhone, i, 1)

        If ch >= "0" And ch <= "9" Then
            digitsOnly = digitsOnly & ch
        End If

    Next i

    If digitsOnly = "" Then
        StandardizeEmiratiPhone = ""
        Exit Function
    End If

    If Len(digitsOnly) < 6 Then
        StandardizeEmiratiPhone = digitsOnly
        Exit Function
    End If

    processedDigits = digitsOnly

    If left$(digitsOnly, 5) = "00971" Then

        processedDigits = "971" & Mid$(digitsOnly, 6)

    ElseIf left$(digitsOnly, 4) = "0971" Then

        processedDigits = "971" & Mid$(digitsOnly, 5)

    ElseIf left$(digitsOnly, 2) = "05" Then

        processedDigits = "971" & Mid$(digitsOnly, 2)

    ElseIf left$(digitsOnly, 3) = "971" Then

        processedDigits = digitsOnly

    ElseIf originalPlus Then

        processedDigits = "+" & digitsOnly

    End If

    If left$(processedDigits, 4) = "+971" Then
        processedDigits = "971" & Mid$(processedDigits, 5)
    End If

    StandardizeEmiratiPhone = processedDigits

End Function




