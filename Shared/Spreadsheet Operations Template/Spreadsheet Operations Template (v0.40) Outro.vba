' ************ '
' Alteration   '
' ************ '

Sub ApplyFormulaToCellOnWorksheet(ByVal formulaToApply As String, ByVal useLocalFormula As Boolean, ByVal cellColumnLetter As String, ByVal cellRowNumber As Long, ByVal worksheetName As String, Optional ByVal cellStyle As String)
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "ApplyFormulaToCellOnWorksheet"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal formulaToApply As String, ByVal useLocalFormula As Boolean, ByVal cellColumnLetter As String, ByVal cellRowNumber As Long, ByVal worksheetName As String, Optional ByVal cellStyle As String", methodName, "Alteration")

        Call ConfigureMethodSetting(methodName, "Keep Formula Active", 0, 0, 1)
    End If

    Dim validation As String
    Call ValidateColumnLetter(cellColumnLetter, "cellColumnLetter", validation)
    Call ValidateNumeric(Array(cellRowNumber), "Long", Array(CLng(1)), Array(maximumNumberOfRowsInWorksheet), "cellRowNumber", validation)
    Call ValidateWorksheet(worksheetName, "worksheetName", validation)
    If cellStyle <> "" Then Call ValidateCellStyle(cellStyle, "cellStyle", validation)

    Call LogStart(methodName, qpcReading, operationTrace, """" & formulaToApply & """" & ", " & IIf(useLocalFormula, "TRUE", "FALSE") & ", " & """" & cellColumnLetter & """" & ", " & cellRowNumber & ", " & """" & worksheetName & """" & ", " & """" & cellStyle & """", validation)

    Dim settings As Object
    Dim worksheet As Worksheet
    Dim cellColumnNumber As Long
    Dim cellRange As Range

    Set settings = methodRegistry(methodName)("Settings")
    Set worksheet = mainWorkbook.Worksheets(worksheetName)
    cellColumnNumber = ConvertColumnLetterToColumnNumber(cellColumnLetter)
    Set cellRange = worksheet.Cells(cellRowNumber, cellColumnNumber)

    If CellStyleExists("Formula") = False Then
        Call LogFailed(operationTrace, "Cell style Formula not found.")
    End If

    cellRange.Style = "Formula"

    On Error GoTo ApplyFormulaToCellOnWorksheetError
    If useLocalFormula = True Then
        cellRange.FormulaLocal = formulaToApply
    Else
        cellRange.Formula = formulaToApply
    End If
    On Error GoTo 0

    If Application.Calculation <> xlCalculationAutomatic Then
        cellRange.Calculate
    End If

    If settings("Keep Formula Active")("Value") = False Then
        cellRange.Value = cellRange.Value
    End If

    If cellStyle <> "" Then
        If CellStyleExists(cellStyle) = False And cellStyles.Exists(cellStyle) = True Then
            cellStyle = cellStyles(cellStyle)
        End If

        cellRange.Style = cellStyle
    End If

    Call LogCompleted(operationTrace)
    Exit Sub
ApplyFormulaToCellOnWorksheetError:
    Call LogFailed(operationTrace, "Error " & Err.Number & ": " & Err.Description)
End Sub

Sub ApplyFormulaToColumnOnWorksheet(ByVal formulaToApply As String, ByVal useLocalFormula As Boolean, ByVal columnName As String, ByVal worksheetName As String)
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "ApplyFormulaToColumnOnWorksheet"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal formulaToApply As String, ByVal useLocalFormula As Boolean, ByVal columnName As String, ByVal worksheetName As String", methodName, "Alteration")

        Call ConfigureMethodSetting(methodName, "Keep Formula Active", 0, 0, 1)
    End If

    Dim validation As String
    Call ValidateColumnOnWorksheet(columnName, "columnName", worksheetName, "worksheetName", validation)

    Call LogStart(methodName, qpcReading, operationTrace, """" & formulaToApply & """" & ", " & IIf(useLocalFormula, "TRUE", "FALSE") & ", " & """" & columnName & """" & ", " & """" & worksheetName & """", validation)

    Dim settings As Object
    Dim worksheet As Worksheet
    Dim lastUsedRowNumber As Long
    Dim columnLetter As String
    Dim columnDataRange As Range

    If CellStyleExists("Formula") = False Then
        Call LogFailed(operationTrace, "Cell style Formula not found.")
    End If

    Set settings = methodRegistry(methodName)("Settings")
    Set worksheet = mainWorkbook.Worksheets(worksheetName)
    lastUsedRowNumber = LastUsedRowNumberOnWorksheet(worksheetName)

    If lastUsedRowNumber = 1 Then
        Call LogFailed(operationTrace, "No data available in worksheet.")
    End If

    columnLetter = FindColumnLetterOnWorksheet(columnName, worksheetName)
    Set columnDataRange = worksheet.Range(columnLetter & "2:" & columnLetter & LastUsedRowNumberOnWorksheet(worksheetName))
    columnDataRange.Style = "Formula"

    On Error GoTo ApplyFormulaToColumnOnWorksheetError
    If useLocalFormula = True Then
        columnDataRange.FormulaLocal = formulaToApply
    Else
        columnDataRange.Formula = formulaToApply
    End If
    On Error GoTo 0

    If Application.Calculation <> xlCalculationAutomatic Then
        columnDataRange.Calculate
    End If

    If settings("Keep Formula Active")("Value") = False Then
        columnDataRange.Value = columnDataRange.Value
    End If

    Call LogCompleted(operationTrace)
    Exit Sub
ApplyFormulaToColumnOnWorksheetError:
    Call LogFailed(operationTrace, "Error " & Err.Number & ": " & Err.Description)
End Sub

Sub FindAndReplaceInColumnOnWorksheet(ByVal findValue As String, ByVal replaceValue As String, ByVal columnName As String, ByVal worksheetName As String, Optional ByVal exactMatch As Boolean) ' Repeat Support: columnName. '
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "FindAndReplaceInColumnOnWorksheet"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    Dim columnNames As Variant
    Dim columnNamesHasMultipleValues As Boolean

    If Len(columnName) <> 0 And InStr(1, columnName, delimiter, vbBinaryCompare) > 0 Then
        columnNames = ParseMethodArgumentsIntoValues(columnName)
        If LBound(columnNames) < UBound(columnNames) Then columnNamesHasMultipleValues = True
    End If

    If columnNamesHasMultipleValues = True Then
        If methodRegistry.Exists("Repeat" & methodName) = True Then If methodRegistry("Repeat" & methodName).Exists("Registered") = True Then isRegistered = True
        If isRegistered = False Then
            Call RegisterMethod("ByVal findValue As String, ByVal replaceValue As String, ByVal columnNames As String, ByVal worksheetName As String, ByVal exactMatch As Boolean", "Repeat" & methodName, "Repetition")
        End If

        Call LogStart("Repeat" & methodName, qpcReading, operationTrace, """" & findValue & """" & ", " & """" & replaceValue & """" & ", " & """" & columnName & """" & ", " & """" & worksheetName & """" & ", " & IIf(exactMatch, "TRUE", "FALSE"))

        Dim columnNameIndex As Long

        For columnNameIndex = LBound(columnNames) To UBound(columnNames)
            columnName = columnNames(columnNameIndex)

            Call FindAndReplaceInColumnOnWorksheet(findValue, replaceValue, columnName, worksheetName, exactMatch)
        Next columnNameIndex

        Call LogCompleted(operationTrace)
        Exit Sub
    End If

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal findValue As String, ByVal replaceValue As String, ByVal columnName As String, ByVal worksheetName As String, Optional ByVal exactMatch As Boolean", methodName, "Alteration")
    End If

    If Len(columnName) >= 3 And InStr(1, columnName, delimiter, vbBinaryCompare) > 0 And Left$(columnName, 1) = """" And Right$(columnName, 1) = """" Then
        columnName = Mid$(columnName, 2, Len(columnName) - 2)
    End If

    Dim validation As String
    Call ValidateColumnOnWorksheet(columnName, "columnName", worksheetName, "worksheetName", validation)

    Call LogStart(methodName, qpcReading, operationTrace, """" & findValue & """" & ", " & """" & replaceValue & """" & ", " & """" & columnName & """" & ", " & """" & worksheetName & """" & ", " & IIf(exactMatch, "TRUE", "FALSE"), validation)

    Dim worksheet As Worksheet
    Dim columnLetter As String
    Dim columnDataRange As Range

    Set worksheet = mainWorkbook.Worksheets(worksheetName)
    columnLetter = FindColumnLetterOnWorksheet(columnName, worksheetName)
    Set columnDataRange = worksheet.Range(columnLetter & "2:" & columnLetter & LastUsedRowNumberOnWorksheet(worksheetName))

    Dim lookAtMode As Long
    If exactMatch = True Then
        lookAtMode = xlWhole
    Else
        lookAtMode = xlPart
    End If

    Call columnDataRange.Replace(What:=findValue, Replacement:=replaceValue, LookAt:=lookAtMode, SearchOrder:=xlByRows, MatchCase:=False, MatchByte:=False, SearchFormat:=False, ReplaceFormat:=False)

    Call LogCompleted(operationTrace)
End Sub

Sub MoveColumnBesideColumnOnWorksheet(ByVal sourceColumnName As String, ByVal sideToInsertOn As String, ByVal anchorColumnName As String, ByVal worksheetName As String) ' Repeat Support: sourceColumnName. '
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "MoveColumnBesideColumnOnWorksheet"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    Dim sourceColumnNames As Variant
    Dim sourceColumnNamesHasMultipleValues As Boolean

    If Len(sourceColumnName) <> 0 And InStr(1, sourceColumnName, delimiter, vbBinaryCompare) > 0 Then
        sourceColumnNames = ParseMethodArgumentsIntoValues(sourceColumnName)
        If LBound(sourceColumnNames) < UBound(sourceColumnNames) Then sourceColumnNamesHasMultipleValues = True
    End If

    If sourceColumnNamesHasMultipleValues = True Then
        If methodRegistry.Exists("Repeat" & methodName) = True Then If methodRegistry("Repeat" & methodName).Exists("Registered") = True Then isRegistered = True
        If isRegistered = False Then
            Call RegisterMethod("ByVal sourceColumnNames As String, ByVal sideToInsertOn As String, ByVal anchorColumnName As String, ByVal worksheetName As String", "Repeat" & methodName, "Repetition")
        End If

        Call LogStart("Repeat" & methodName, qpcReading, operationTrace, """" & sourceColumnName & """" & ", " & """" & sideToInsertOn & """" & ", " & """" & anchorColumnName & """" & ", " & """" & worksheetName & """")

        Dim sourceColumnNameIndex As Long

        For sourceColumnNameIndex = LBound(sourceColumnNames) To UBound(sourceColumnNames)
            sourceColumnName = sourceColumnNames(sourceColumnNameIndex)

            Call MoveColumnBesideColumnOnWorksheet(sourceColumnName, sideToInsertOn, anchorColumnName, worksheetName)
        Next sourceColumnNameIndex

        Call LogCompleted(operationTrace)
        Exit Sub
    End If

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal sourceColumnName As String, ByVal sideToInsertOn As String, ByVal anchorColumnName As String, ByVal worksheetName As String", methodName, "Alteration")
    End If

    If Len(sourceColumnName) >= 3 And InStr(1, sourceColumnName, delimiter, vbBinaryCompare) > 0 And Left$(sourceColumnName, 1) = """" And Right$(sourceColumnName, 1) = """" Then
        sourceColumnName = Mid$(sourceColumnName, 2, Len(sourceColumnName) - 2)
    End If

    Dim validation As String
    Call ValidateColumnOnWorksheet(sourceColumnName, "sourceColumnName", worksheetName, "worksheetName", validation)
    Call ValidateWhitelist(sideToInsertOn, "sideToInsertOn", Array("Left", "Right"), validation)
    Call ValidateColumnOnWorksheet(anchorColumnName, "anchorColumnName", worksheetName, "worksheetName", validation)

    Call LogStart(methodName, qpcReading, operationTrace, """" & sourceColumnName & """" & ", " & """" & sideToInsertOn & """" & ", " & """" & anchorColumnName & """" & ", " & """" & worksheetName & """", validation)

    Dim worksheet As Worksheet
    Dim sourceColumnLetter As String
    Dim anchorColumnLetter As String
    Dim sourceColumnNumber As Long
    Dim anchorColumnNumber As Long
    Dim lastColumnLetter As String
    Dim numberOfColumnsInUse As Long
    Dim targetColumnNumber As Long
    Dim resultingSourceColumnNumber As Long
    Dim worksheetIsVisible As Boolean

    Set worksheet = mainWorkbook.Worksheets(worksheetName)
    sourceColumnLetter = FindColumnLetterOnWorksheet(sourceColumnName, worksheetName)
    anchorColumnLetter = FindColumnLetterOnWorksheet(anchorColumnName, worksheetName)
    sourceColumnNumber = ConvertColumnLetterToColumnNumber(sourceColumnLetter)
    anchorColumnNumber = ConvertColumnLetterToColumnNumber(anchorColumnLetter)
    lastColumnLetter = LastUsedColumnLetterOnWorksheet(worksheetName)
    numberOfColumnsInUse = ConvertColumnLetterToColumnNumber(lastColumnLetter)

    If numberOfColumnsInUse = 1 Then
        Call LogFailed(operationTrace, "Only one column available, unable to move it relative to anything else.")
    End If

    If sourceColumnLetter = anchorColumnLetter Then
        Call LogFailed(operationTrace, "Source column and anchor column are the same column.")
    End If

    If (sideToInsertOn = "Left" And sourceColumnNumber = anchorColumnNumber - 1) Or (sideToInsertOn = "Right" And sourceColumnNumber = anchorColumnNumber + 1) Then
        Call LogSkipped(operationTrace)

        Exit Sub
    End If

    worksheetIsVisible = (worksheet.Visible = xlSheetVisible)
    If worksheetIsVisible = True And mainWorkbook.ActiveSheet.Name <> worksheetName Then
        worksheet.Select
    End If

    targetColumnNumber = anchorColumnNumber
    If sideToInsertOn = "Right" Then
        targetColumnNumber = targetColumnNumber + 1
    End If

    On Error GoTo MoveColumnBesideColumnOnWorksheetError
    Call worksheet.Columns(sourceColumnNumber).Cut
    If worksheetIsVisible = True Then
        Call worksheet.Columns(targetColumnNumber).Select
    End If
    Call worksheet.Columns(targetColumnNumber).Insert(Shift:=xlToRight)
    If worksheetIsVisible = True Then
        Call worksheet.Range("A1").Select
    End If
    On Error GoTo 0

    If sourceColumnNumber < targetColumnNumber Then
        resultingSourceColumnNumber = targetColumnNumber - 1
    Else
        resultingSourceColumnNumber = targetColumnNumber
    End If

    If resultingSourceColumnNumber = numberOfColumnsInUse Or resultingSourceColumnNumber = 1 Then
        If worksheet.AutoFilterMode = True Then
            worksheet.AutoFilterMode = False

            worksheet.Range("A1:" & lastColumnLetter & "1").AutoFilter
        End If
    End If

    Call LogCompleted(operationTrace)
    Exit Sub
MoveColumnBesideColumnOnWorksheetError:
    Call LogFailed(operationTrace, "Error " & Err.Number & ": " & Err.Description)
End Sub

Sub MoveWorksheetToEnd(ByVal worksheetName As String) ' Repeat Support: worksheetName. '
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "MoveWorksheetToEnd"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    Dim worksheetNames As Variant
    Dim worksheetNamesHasMultipleValues As Boolean

    If Len(worksheetName) <> 0 And InStr(1, worksheetName, delimiter, vbBinaryCompare) > 0 Then
        worksheetNames = ParseMethodArgumentsIntoValues(worksheetName)
        If LBound(worksheetNames) < UBound(worksheetNames) Then worksheetNamesHasMultipleValues = True
    End If

    If worksheetNamesHasMultipleValues = True Then
        If methodRegistry.Exists("Repeat" & methodName) = True Then If methodRegistry("Repeat" & methodName).Exists("Registered") = True Then isRegistered = True
        If isRegistered = False Then
            Call RegisterMethod("ByVal worksheetNames As String", "Repeat" & methodName, "Repetition")
        End If

        Call LogStart("Repeat" & methodName, qpcReading, operationTrace, """" & worksheetName & """")

        Dim worksheetNameIndex As Long

        For worksheetNameIndex = LBound(worksheetNames) To UBound(worksheetNames)
            worksheetName = worksheetNames(worksheetNameIndex)

            Call MoveWorksheetToEnd(worksheetName)
        Next worksheetNameIndex

        Call LogCompleted(operationTrace)
        Exit Sub
    End If

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal worksheetName As String", methodName, "Alteration")
    End If

    If Len(worksheetName) >= 3 And InStr(1, worksheetName, delimiter, vbBinaryCompare) > 0 And Left$(worksheetName, 1) = """" And Right$(worksheetName, 1) = """" Then
        worksheetName = Mid$(worksheetName, 2, Len(worksheetName) - 2)
    End If

    Dim validation As String
    Call ValidateWorksheet(worksheetName, "worksheetName", validation)

    Call LogStart(methodName, qpcReading, operationTrace, """" & worksheetName & """", validation)

    Dim worksheet As Worksheet
    Dim worksheetVisibility As XlSheetVisibility

    Set worksheet = mainWorkbook.Worksheets(worksheetName)
    worksheetVisibility = worksheet.Visible

    On Error GoTo MoveWorksheetToEndError
    If worksheetVisibility <> xlSheetVisible Then
        worksheet.Visible = xlSheetVisible
    End If

    Call worksheet.Move(After:=mainWorkbook.Sheets(mainWorkbook.Sheets.Count))

    If worksheetVisibility <> xlSheetVisible Then
        worksheet.Visible = worksheetVisibility
    End If
    On Error GoTo 0

    Call LogCompleted(operationTrace)
    Exit Sub
MoveWorksheetToEndError:
    Call LogFailed(operationTrace, "Error " & Err.Number & ": " & Err.Description)
End Sub

Sub RenameWorksheet(ByVal currentWorksheetName As String, ByVal newWorksheetName As String)
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "RenameWorksheet"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal currentWorksheetName As String, ByVal newWorksheetName As String", methodName, "Alteration")
    End If

    Dim validation As String
    Call ValidateWorksheet(currentWorksheetName, "currentWorksheetName", validation)
    Call ValidateWorksheet(newWorksheetName, "newWorksheetName", validation, True)

    Call LogStart(methodName, qpcReading, operationTrace, """" & currentWorksheetName & """" & ", " & """" & newWorksheetName & """", validation)

    Dim currentWorksheet As Worksheet

    Set currentWorksheet = mainWorkbook.Worksheets(currentWorksheetName)

    On Error GoTo RenameWorksheetError
    currentWorksheet.Name = newWorksheetName
    On Error GoTo 0

    Call LogCompleted(operationTrace)
    Exit Sub
RenameWorksheetError:
    Call LogFailed(operationTrace, "Error " & Err.Number & ": " & Err.Description)
End Sub

Sub SetHeaderOnColumnOnWorksheet(ByVal columnHeader As String, ByVal columnName As String, ByVal worksheetName As String)
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "SetHeaderOnColumnOnWorksheet"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal columnHeader As String, ByVal columnName As String, ByVal worksheetName As String", methodName, "Alteration")
    End If

    Dim validation As String
    Call ValidateColumnOnWorksheet(columnHeader, "columnHeader", worksheetName, "worksheetName", validation, True)
    Call ValidateColumnOnWorksheet(columnName, "columnName", worksheetName, "worksheetName", validation)

    Call LogStart(methodName, qpcReading, operationTrace, """" & columnHeader & """" & ", " & """" & columnName & """" & ", " & """" & worksheetName & """", validation)

    Dim worksheet As Worksheet
    Dim columnLetter As String

    Set worksheet = mainWorkbook.Worksheets(worksheetName)
    columnLetter = FindColumnLetterOnWorksheet(columnName, worksheetName)

    worksheet.Range(columnLetter & "1").Value = columnHeader

    Call LogCompleted(operationTrace)
End Sub

Sub SetMethodSetting(ByVal settingMethod As String, ByVal settingName As String, ByVal settingValue As Long)
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "SetMethodSetting"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal settingMethod As String, ByVal settingName As String, ByVal settingValue As Long", methodName, "Alteration")
    End If

    Call LogStart(methodName, qpcReading, operationTrace, """" & settingMethod & """" & ", " & """" & settingName & """" & ", " & settingValue)

    Call ConfigureMethodSetting(settingMethod, settingName, settingValue)

    Call LogCompleted(operationTrace)
End Sub

Sub SetVisibilityOfWorksheet(ByVal visibilityState As String, ByVal worksheetName As String) ' Repeat Support: worksheetName. '
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "SetVisibilityOfWorksheet"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    Dim worksheetNames As Variant
    Dim worksheetNamesHasMultipleValues As Boolean

    If Len(worksheetName) <> 0 And InStr(1, worksheetName, delimiter, vbBinaryCompare) > 0 Then
        worksheetNames = ParseMethodArgumentsIntoValues(worksheetName)
        If LBound(worksheetNames) < UBound(worksheetNames) Then worksheetNamesHasMultipleValues = True
    End If

    If worksheetNamesHasMultipleValues = True Then
        If methodRegistry.Exists("Repeat" & methodName) = True Then If methodRegistry("Repeat" & methodName).Exists("Registered") = True Then isRegistered = True
        If isRegistered = False Then
            Call RegisterMethod("ByVal visibilityState As String, ByVal worksheetNames As String", "Repeat" & methodName, "Repetition")
        End If

        Call LogStart("Repeat" & methodName, qpcReading, operationTrace, """" & visibilityState & """" & ", " & """" & worksheetName & """")

        Dim worksheetNameIndex As Long

        For worksheetNameIndex = LBound(worksheetNames) To UBound(worksheetNames)
            worksheetName = worksheetNames(worksheetNameIndex)

            Call SetVisibilityOfWorksheet(visibilityState, worksheetName)
        Next worksheetNameIndex

        Call LogCompleted(operationTrace)
        Exit Sub
    End If

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal visibilityState As String, ByVal worksheetName As String", methodName, "Alteration")
    End If

    If Len(worksheetName) >= 3 And InStr(1, worksheetName, delimiter, vbBinaryCompare) > 0 And Left$(worksheetName, 1) = """" And Right$(worksheetName, 1) = """" Then
        worksheetName = Mid$(worksheetName, 2, Len(worksheetName) - 2)
    End If

    Dim validation As String
    Call ValidateWhitelist(visibilityState, "visibilityState", Array("Hidden", "Very Hidden", "Visible"), validation)
    Call ValidateWorksheet(worksheetName, "worksheetName", validation)

    Call LogStart(methodName, qpcReading, operationTrace, """" & visibilityState & """" & ", " & """" & worksheetName & """", validation)

    Dim worksheet As Worksheet
    Dim alreadyMatchesRequestedVisibility As Boolean
    Dim currentSheet As Object
    Dim visibleSheetCount As Long

    Set worksheet = mainWorkbook.Worksheets(worksheetName)

    Select Case visibilityState
        Case "Hidden"
            alreadyMatchesRequestedVisibility = (worksheet.Visible = xlSheetHidden)
        Case "Very Hidden"
            alreadyMatchesRequestedVisibility = (worksheet.Visible = xlSheetVeryHidden)
        Case "Visible"
            alreadyMatchesRequestedVisibility = (worksheet.Visible = xlSheetVisible)
    End Select

    If alreadyMatchesRequestedVisibility = True Then
        Call LogSkipped(operationTrace)
        Exit Sub
    End If

    If visibilityState = "Hidden" Or visibilityState = "Very Hidden" Then
        For Each currentSheet In mainWorkbook.Sheets
            If currentSheet.Visible = xlSheetVisible Then
                visibleSheetCount = visibleSheetCount + 1
            End If
        Next currentSheet

        If worksheet.Visible = xlSheetVisible And visibleSheetCount = 1 Then
            Call LogFailed(operationTrace, "A workbook must contain at least one visible sheet.")
        End If
    End If

    Select Case visibilityState
        Case "Hidden"
            worksheet.Visible = xlSheetHidden
        Case "Very Hidden"
            worksheet.Visible = xlSheetVeryHidden
        Case "Visible"
            worksheet.Visible = xlSheetVisible
    End Select

    Call LogCompleted(operationTrace)
End Sub

Sub SetWidthOnColumnOnWorksheet(ByVal columnWidth As Double, ByVal columnName As String, ByVal worksheetName As String) ' Repeat Support: worksheetName. '
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "SetWidthOnColumnOnWorksheet"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    Dim worksheetNames As Variant
    Dim worksheetNamesHasMultipleValues As Boolean

    If Len(worksheetName) <> 0 And InStr(1, worksheetName, delimiter, vbBinaryCompare) > 0 Then
        worksheetNames = ParseMethodArgumentsIntoValues(worksheetName)
        If LBound(worksheetNames) < UBound(worksheetNames) Then worksheetNamesHasMultipleValues = True
    End If

    If worksheetNamesHasMultipleValues = True Then
        If methodRegistry.Exists("Repeat" & methodName) = True Then If methodRegistry("Repeat" & methodName).Exists("Registered") = True Then isRegistered = True
        If isRegistered = False Then
            Call RegisterMethod("ByVal columnWidth As Double, ByVal columnName As String, ByVal worksheetNames As String", "Repeat" & methodName, "Repetition")
        End If

        Call LogStart("Repeat" & methodName, qpcReading, operationTrace, columnWidth & ", " & """" & columnName & """" & ", " & """" & worksheetName & """")

        Dim worksheetNameIndex As Long

        For worksheetNameIndex = LBound(worksheetNames) To UBound(worksheetNames)
            worksheetName = worksheetNames(worksheetNameIndex)

            Call SetWidthOnColumnOnWorksheet(columnWidth, columnName, worksheetName)
        Next worksheetNameIndex

        Call LogCompleted(operationTrace)
        Exit Sub
    End If

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal columnWidth As Double, ByVal columnName As String, ByVal worksheetName As String", methodName, "Alteration")
    End If

    If Len(worksheetName) >= 3 And InStr(1, worksheetName, delimiter, vbBinaryCompare) > 0 And Left$(worksheetName, 1) = """" And Right$(worksheetName, 1) = """" Then
        worksheetName = Mid$(worksheetName, 2, Len(worksheetName) - 2)
    End If

    Dim validation As String
    Call ValidateNumeric(Array(columnWidth), "Double", Array(CDbl(0)), Array(CDbl(255)), "columnWidth", validation)
    Call ValidateColumnOnWorksheet(columnName, "columnName", worksheetName, "worksheetName", validation)

    Call LogStart(methodName, qpcReading, operationTrace, columnWidth & ", " & """" & columnName & """" & ", " & """" & worksheetName & """", validation)

    Dim worksheet As Worksheet
    Dim columnLetter As String

    Set worksheet = mainWorkbook.Worksheets(worksheetName)
    columnLetter = FindColumnLetterOnWorksheet(columnName, worksheetName)

    On Error GoTo SetWidthOnColumnOnWorksheetError
    worksheet.Columns(columnLetter).ColumnWidth = columnWidth
    On Error GoTo 0

    Call LogCompleted(operationTrace)
    Exit Sub
SetWidthOnColumnOnWorksheetError:
    Call LogFailed(operationTrace, "Error " & Err.Number & ": " & Err.Description)
End Sub

Sub SortColumnByOrderOnWorksheet(ByVal columnName As String, ByVal sortOrder As String, ByVal worksheetName As String) ' Repeat Support: columnName, worksheetName, columnName + worksheetName. '
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "SortColumnByOrderOnWorksheet"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    Dim columnNames As Variant
    Dim worksheetNames As Variant
    Dim columnNamesHasMultipleValues As Boolean
    Dim worksheetNamesHasMultipleValues As Boolean

    If Len(columnName) <> 0 And InStr(1, columnName, delimiter, vbBinaryCompare) > 0 Then
        columnNames = ParseMethodArgumentsIntoValues(columnName)
        If LBound(columnNames) < UBound(columnNames) Then columnNamesHasMultipleValues = True
    End If

    If Len(worksheetName) <> 0 And InStr(1, worksheetName, delimiter, vbBinaryCompare) > 0 Then
        worksheetNames = ParseMethodArgumentsIntoValues(worksheetName)
        If LBound(worksheetNames) < UBound(worksheetNames) Then worksheetNamesHasMultipleValues = True
    End If

    If columnNamesHasMultipleValues = True Or worksheetNamesHasMultipleValues = True Then
        If methodRegistry.Exists("Repeat" & methodName) = True Then If methodRegistry("Repeat" & methodName).Exists("Registered") = True Then isRegistered = True
        If isRegistered = False Then
            Call RegisterMethod("ByVal columnNames As String, ByVal sortOrder As String, ByVal worksheetNames As String", "Repeat" & methodName, "Repetition")
        End If

        Call LogStart("Repeat" & methodName, qpcReading, operationTrace, """" & columnName & """" & ", " & """" & sortOrder & """" & ", " & """" & worksheetName & """")

        Dim columnNameIndex As Long
        Dim worksheetNameIndex As Long

        If columnNamesHasMultipleValues = True And worksheetNamesHasMultipleValues = True Then
            For columnNameIndex = LBound(columnNames) To UBound(columnNames)
                For worksheetNameIndex = LBound(worksheetNames) To UBound(worksheetNames)
                    columnName = columnNames(columnNameIndex)
                    worksheetName = worksheetNames(worksheetNameIndex)

                    Call SortColumnByOrderOnWorksheet(columnName, sortOrder, worksheetName)
                Next worksheetNameIndex
            Next columnNameIndex
        ElseIf columnNamesHasMultipleValues = True And worksheetNamesHasMultipleValues = False Then
            For columnNameIndex = LBound(columnNames) To UBound(columnNames)
                columnName = columnNames(columnNameIndex)

                Call SortColumnByOrderOnWorksheet(columnName, sortOrder, worksheetName)
            Next columnNameIndex
        ElseIf columnNamesHasMultipleValues = False And worksheetNamesHasMultipleValues = True Then
            For worksheetNameIndex = LBound(worksheetNames) To UBound(worksheetNames)
                worksheetName = worksheetNames(worksheetNameIndex)

                Call SortColumnByOrderOnWorksheet(columnName, sortOrder, worksheetName)
            Next worksheetNameIndex
        End If

        Call LogCompleted(operationTrace)
        Exit Sub
    End If

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal columnName As String, ByVal sortOrder As String, ByVal worksheetName As String", methodName, "Alteration")
    End If

    If Len(columnName) >= 3 And InStr(1, columnName, delimiter, vbBinaryCompare) > 0 And Left$(columnName, 1) = """" And Right$(columnName, 1) = """" Then
        columnName = Mid$(columnName, 2, Len(columnName) - 2)
    End If

    If Len(worksheetName) >= 3 And InStr(1, worksheetName, delimiter, vbBinaryCompare) > 0 And Left$(worksheetName, 1) = """" And Right$(worksheetName, 1) = """" Then
        worksheetName = Mid$(worksheetName, 2, Len(worksheetName) - 2)
    End If

    Dim validation As String
    Call ValidateColumnOnWorksheet(columnName, "columnName", worksheetName, "worksheetName", validation)
    Call ValidateWhitelist(sortOrder, "sortOrder", Array("Ascending", "Descending"), validation)

    Call LogStart(methodName, qpcReading, operationTrace, """" & columnName & """" & ", " & """" & sortOrder & """" & ", " & """" & worksheetName & """", validation)

    Dim worksheet As Worksheet
    Dim columnLetter As String
    Dim keyRange As Range
    Dim sortRange As Range
    Dim sortXlOrder As XlSortOrder

    Set worksheet = mainWorkbook.Worksheets(worksheetName)
    columnLetter = FindColumnLetterOnWorksheet(columnName, worksheetName)
    Set keyRange = worksheet.Range(columnLetter & "2")
    Set sortRange = worksheet.Range("2:" & LastUsedRowNumberOnWorksheet(worksheetName))

    sortXlOrder = xlAscending
    If sortOrder = "Descending" Then
        sortXlOrder = xlDescending
    End If

    On Error GoTo SortColumnByOrderOnWorksheetError
    Call sortRange.Sort(Key1:=keyRange, Order1:=sortXlOrder, Header:=xlNo)
    On Error GoTo 0

    Call LogCompleted(operationTrace)
    Exit Sub
SortColumnByOrderOnWorksheetError:
    Call LogFailed(operationTrace, "Error " & Err.Number & ": " & Err.Description)
End Sub

Sub SplitDelimitedTextOnWorksheet(ByVal columnDelimiter As String, ByVal worksheetName As String)
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "SplitDelimitedTextOnWorksheet"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal columnDelimiter As String, ByVal worksheetName As String, Context columnsAfterSplit As Long", methodName, "Alteration")
    End If

    Dim validation As String
    Call ValidateRequiredText(columnDelimiter, "columnDelimiter", validation, 1, 1)
    Call ValidateWorksheet(worksheetName, "worksheetName", validation, False)

    Call LogStart(methodName, qpcReading, operationTrace, """" & columnDelimiter & """" & ", " & """" & worksheetName & """" & ", 0", validation)

    Dim worksheet As Worksheet
    Dim lastUsedRowNumber As Long
    Dim sourceRange As Range
    Dim sourceValues As Variant
    Dim textQualifier As String
    Dim doubleTextQualifier As String
    Dim rowCount As Long
    Dim lineIndex As Long
    Dim lineText As String
    Dim lineLength As Long
    Dim parsedRows() As Variant
    Dim rowFieldCounts() As Long
    Dim maximumColumnCount As Long
    Dim lineParts() As String
    Dim fieldCount As Long
    Dim parsedValues As Variant
    Dim columnIndex As Long
    Dim destinationRange As Range

    Set worksheet = mainWorkbook.Worksheets(worksheetName)

    If worksheet.Range("A1").Value = "" Then
        Call LogFailed(operationTrace, "No text to split found.")
    End If

    lastUsedRowNumber = LastUsedRowNumberOnWorksheet(worksheetName)

    Set sourceRange = worksheet.Range(worksheet.Cells(1, 1), worksheet.Cells(lastUsedRowNumber, 1))
    sourceValues = sourceRange.Value

    textQualifier = """"
    doubleTextQualifier = """"""

    If IsArray(sourceValues) = False Then
        ReDim sourceValues(1 To 1, 1 To 1)
        sourceValues(1, 1) = sourceRange.Value
    End If

    rowCount = UBound(sourceValues, 1)
    ReDim parsedRows(1 To rowCount)
    ReDim rowFieldCounts(1 To rowCount)
    maximumColumnCount = 1

    Dim characterIndex As Long
    Dim scanIndex As Long
    Dim nextQuoteIndex As Long
    Dim nextCharacter As String
    Dim qualifierCloseIndex As Long
    Dim delimiterPosition As Long
    Dim innerText As String
    Dim currentField As String
    Dim usedQuotedField As Boolean
    Dim lineFields() As String
    Dim fieldCapacity As Long
    Dim currentFieldCount As Long

    For lineIndex = 1 To rowCount
        lineText = CStr(sourceValues(lineIndex, 1) & "")
        lineLength = Len(lineText)

        If lineLength = 0 Then
            ReDim lineFields(0 To 0)
            lineFields(0) = ""
            parsedRows(lineIndex) = lineFields
            rowFieldCounts(lineIndex) = 1
        ElseIf InStr(1, lineText, textQualifier, vbBinaryCompare) = 0 Then
            lineParts = Split(lineText, columnDelimiter, -1, vbBinaryCompare)
            fieldCount = UBound(lineParts) - LBound(lineParts) + 1
            parsedRows(lineIndex) = lineParts
            rowFieldCounts(lineIndex) = fieldCount
            If fieldCount > maximumColumnCount Then
                maximumColumnCount = fieldCount
            End If
        Else
            fieldCapacity = maximumColumnCount
            If fieldCapacity < 8 Then
                fieldCapacity = 8
            End If
            ReDim lineFields(0 To fieldCapacity - 1)
            currentFieldCount = 0

            characterIndex = 1
            Do While characterIndex <= lineLength
                usedQuotedField = False
                qualifierCloseIndex = 0

                If Mid$(lineText, characterIndex, 1) = textQualifier Then
                    scanIndex = characterIndex + 1
                    Do While scanIndex <= lineLength
                        nextQuoteIndex = InStr(scanIndex, lineText, textQualifier, vbBinaryCompare)
                        If nextQuoteIndex = 0 Then
                            Exit Do
                        End If

                        If nextQuoteIndex < lineLength Then
                            nextCharacter = Mid$(lineText, nextQuoteIndex + 1, 1)
                            If nextCharacter = textQualifier Then
                                scanIndex = nextQuoteIndex + 2
                            ElseIf StrComp(nextCharacter, columnDelimiter, vbBinaryCompare) = 0 Then
                                qualifierCloseIndex = nextQuoteIndex
                                Exit Do
                            Else
                                scanIndex = nextQuoteIndex + 1
                            End If
                        Else
                            qualifierCloseIndex = nextQuoteIndex
                            Exit Do
                        End If
                    Loop
                End If

                If qualifierCloseIndex > 0 Then
                    innerText = Mid$(lineText, characterIndex + 1, qualifierCloseIndex - characterIndex - 1)
                    If InStr(1, innerText, columnDelimiter, vbBinaryCompare) > 0 Then
                        currentField = Replace(innerText, doubleTextQualifier, textQualifier, 1, -1, vbBinaryCompare)
                    Else
                        currentField = Mid$(lineText, characterIndex, qualifierCloseIndex - characterIndex + 1)
                    End If

                    If currentFieldCount >= fieldCapacity Then
                        fieldCapacity = fieldCapacity * 2
                        ReDim Preserve lineFields(0 To fieldCapacity - 1)
                    End If
                    lineFields(currentFieldCount) = currentField
                    currentFieldCount = currentFieldCount + 1

                    characterIndex = qualifierCloseIndex + 1
                    usedQuotedField = True

                    If characterIndex <= lineLength Then
                        If StrComp(Mid$(lineText, characterIndex, 1), columnDelimiter, vbBinaryCompare) = 0 Then
                            characterIndex = characterIndex + 1
                            If characterIndex > lineLength Then
                                If currentFieldCount >= fieldCapacity Then
                                    fieldCapacity = fieldCapacity * 2
                                    ReDim Preserve lineFields(0 To fieldCapacity - 1)
                                End If
                                lineFields(currentFieldCount) = ""
                                currentFieldCount = currentFieldCount + 1
                            End If
                        End If
                    End If
                End If

                If usedQuotedField = False Then
                    delimiterPosition = InStr(characterIndex, lineText, columnDelimiter, vbBinaryCompare)
                    If delimiterPosition > 0 Then
                        currentField = Mid$(lineText, characterIndex, delimiterPosition - characterIndex)
                        If currentFieldCount >= fieldCapacity Then
                            fieldCapacity = fieldCapacity * 2
                            ReDim Preserve lineFields(0 To fieldCapacity - 1)
                        End If
                        lineFields(currentFieldCount) = currentField
                        currentFieldCount = currentFieldCount + 1

                        characterIndex = delimiterPosition + 1
                        If characterIndex > lineLength Then
                            If currentFieldCount >= fieldCapacity Then
                                fieldCapacity = fieldCapacity * 2
                                ReDim Preserve lineFields(0 To fieldCapacity - 1)
                            End If
                            lineFields(currentFieldCount) = ""
                            currentFieldCount = currentFieldCount + 1
                        End If
                    Else
                        currentField = Mid$(lineText, characterIndex)
                        If currentFieldCount >= fieldCapacity Then
                            fieldCapacity = fieldCapacity * 2
                            ReDim Preserve lineFields(0 To fieldCapacity - 1)
                        End If
                        lineFields(currentFieldCount) = currentField
                        currentFieldCount = currentFieldCount + 1

                        characterIndex = lineLength + 1
                    End If
                End If
            Loop

            parsedRows(lineIndex) = lineFields
            rowFieldCounts(lineIndex) = currentFieldCount
            If currentFieldCount > maximumColumnCount Then
                maximumColumnCount = currentFieldCount
            End If
        End If
    Next lineIndex

    ReDim parsedValues(1 To rowCount, 1 To maximumColumnCount)
    For lineIndex = 1 To rowCount
        lineParts = parsedRows(lineIndex)
        fieldCount = rowFieldCounts(lineIndex)
        For columnIndex = 1 To fieldCount
            parsedValues(lineIndex, columnIndex) = lineParts(columnIndex - 1)
        Next columnIndex
    Next lineIndex

    On Error GoTo SplitDelimitedTextOnWorksheetError
    sourceRange.Clear
    Set destinationRange = worksheet.Range(worksheet.Cells(1, 1), worksheet.Cells(rowCount, maximumColumnCount))
    destinationRange.NumberFormat = "@"
    destinationRange.Value = parsedValues
    On Error GoTo 0

    Dim lastUsedColumnLetter As String
    Dim lastUsedColumnNumber As Long
    Dim logArgumentsCell As Range
    Dim logArgumentsCellValue As String

    lastUsedColumnLetter = LastUsedColumnLetterOnWorksheet(worksheetName)
    lastUsedColumnNumber = ConvertColumnLetterToColumnNumber(lastUsedColumnLetter)
    Set logArgumentsCell = logWorksheet.Cells(operationTrace.operationSequenceNumber, 2)
    logArgumentsCellValue = logArgumentsCell.Value

    logArgumentsCell.Value = Left$(logArgumentsCellValue, Len(logArgumentsCellValue) - 1) & lastUsedColumnNumber

    Call LogCompleted(operationTrace)
    Exit Sub
SplitDelimitedTextOnWorksheetError:
    Call LogFailed(operationTrace, "Error " & Err.Number & ": " & Err.Description)
End Sub

' Functions: Alteration '

' ************ '
' Conjuration  '
' ************ '

Sub AddColumnOnWorksheet(ByVal columnName As String, ByVal columnWidth As Double, ByVal worksheetName As String) ' Repeat Support: columnName, worksheetName, columnName + worksheetName. '
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "AddColumnOnWorksheet"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    Dim columnNames As Variant
    Dim worksheetNames As Variant
    Dim columnNamesHasMultipleValues As Boolean
    Dim worksheetNamesHasMultipleValues As Boolean

    If Len(columnName) <> 0 And InStr(1, columnName, delimiter, vbBinaryCompare) > 0 Then
        columnNames = ParseMethodArgumentsIntoValues(columnName)
        If LBound(columnNames) < UBound(columnNames) Then columnNamesHasMultipleValues = True
    End If

    If Len(worksheetName) <> 0 And InStr(1, worksheetName, delimiter, vbBinaryCompare) > 0 Then
        worksheetNames = ParseMethodArgumentsIntoValues(worksheetName)
        If LBound(worksheetNames) < UBound(worksheetNames) Then worksheetNamesHasMultipleValues = True
    End If

    If columnNamesHasMultipleValues = True Or worksheetNamesHasMultipleValues = True Then
        If methodRegistry.Exists("Repeat" & methodName) = True Then If methodRegistry("Repeat" & methodName).Exists("Registered") = True Then isRegistered = True
        If isRegistered = False Then
            Call RegisterMethod("ByVal columnNames As String, ByVal columnWidth As Double, ByVal worksheetNames As String", "Repeat" & methodName, "Repetition")
        End If

        Call LogStart("Repeat" & methodName, qpcReading, operationTrace, """" & columnName & """" & ", " & columnWidth & ", " & """" & worksheetName & """")

        Dim columnNameIndex As Long
        Dim worksheetNameIndex As Long

        If columnNamesHasMultipleValues = True And worksheetNamesHasMultipleValues = True Then
            For columnNameIndex = LBound(columnNames) To UBound(columnNames)
                For worksheetNameIndex = LBound(worksheetNames) To UBound(worksheetNames)
                    columnName = columnNames(columnNameIndex)
                    worksheetName = worksheetNames(worksheetNameIndex)

                    Call AddColumnOnWorksheet(columnName, columnWidth, worksheetName)
                Next worksheetNameIndex
            Next columnNameIndex
        ElseIf columnNamesHasMultipleValues = True And worksheetNamesHasMultipleValues = False Then
            For columnNameIndex = LBound(columnNames) To UBound(columnNames)
                columnName = columnNames(columnNameIndex)

                Call AddColumnOnWorksheet(columnName, columnWidth, worksheetName)
            Next columnNameIndex
        ElseIf columnNamesHasMultipleValues = False And worksheetNamesHasMultipleValues = True Then
            For worksheetNameIndex = LBound(worksheetNames) To UBound(worksheetNames)
                worksheetName = worksheetNames(worksheetNameIndex)

                Call AddColumnOnWorksheet(columnName, columnWidth, worksheetName)
            Next worksheetNameIndex
        End If

        Call LogCompleted(operationTrace)
        Exit Sub
    End If

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal columnName As String, ByVal columnWidth As Double, ByVal worksheetName As String", methodName, "Conjuration")
    End If

    If Len(columnName) >= 3 And InStr(1, columnName, delimiter, vbBinaryCompare) > 0 And Left$(columnName, 1) = """" And Right$(columnName, 1) = """" Then
        columnName = Mid$(columnName, 2, Len(columnName) - 2)
    End If

    If Len(worksheetName) >= 3 And InStr(1, worksheetName, delimiter, vbBinaryCompare) > 0 And Left$(worksheetName, 1) = """" And Right$(worksheetName, 1) = """" Then
        worksheetName = Mid$(worksheetName, 2, Len(worksheetName) - 2)
    End If

    Dim validation As String
    Call ValidateColumnOnWorksheet(columnName, "columnName", worksheetName, "worksheetName", validation, True)
    Call ValidateNumeric(Array(columnWidth), "Double", Array(CDbl(0)), Array(CDbl(255)), "columnWidth", validation)

    Call LogStart(methodName, qpcReading, operationTrace, """" & columnName & """" & ", " & columnWidth & ", " & """" & worksheetName & """", validation)

    Dim worksheet As Worksheet
    Dim columnLetter As String
    Dim columnNumber As Long

    Set worksheet = mainWorkbook.Worksheets(worksheetName)
    columnLetter = LastUsedColumnLetterOnWorksheet(worksheetName)

    If worksheet.Range(columnLetter & "1").Value <> "" Then
        columnNumber = ConvertColumnLetterToColumnNumber(columnLetter)
        columnNumber = columnNumber + 1

        If columnNumber > maximumNumberOfColumnsInWorksheet Then
            Call LogFailed(operationTrace, "The worksheet already has the maximum of 16,384 columns. Another column can't be added.")
        End If

        columnLetter = ConvertColumnNumberToColumnLetter(columnNumber)
    End If

    If CellStyleExists("Header") = False Then
        Call LogFailed(operationTrace, "Cell style Header not found.")
    End If

    With worksheet.Range(columnLetter & "1")
        .ColumnWidth = columnWidth
        .Style = "Header"
        .Value = columnName
    End With

    If worksheet.AutoFilterMode = True Then
        worksheet.AutoFilterMode = False
    End If

    worksheet.Range("A1:" & columnLetter & "1").AutoFilter

    Call LogCompleted(operationTrace)
End Sub

Sub CopyWorksheetAs(ByVal currentWorksheetName As String, ByVal newWorksheetName As String)
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "CopyWorksheetAs"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal currentWorksheetName As String, ByVal newWorksheetName As String", methodName, "Conjuration")
    End If

    Dim validation As String
    Call ValidateWorksheet(currentWorksheetName, "currentWorksheetName", validation)
    Call ValidateWorksheet(newWorksheetName, "newWorksheetName", validation, True)

    Call LogStart(methodName, qpcReading, operationTrace, """" & currentWorksheetName & """" & ", " & """" & newWorksheetName & """", validation)

    Dim currentWorksheet As Worksheet
    Dim lastWorksheetIndex As Long
    Dim newWorksheet As Worksheet

    Set currentWorksheet = mainWorkbook.Worksheets(currentWorksheetName)
    lastWorksheetIndex = mainWorkbook.Worksheets.Count

    On Error GoTo CopyWorksheetAsError
    Call currentWorksheet.Copy(After:=mainWorkbook.Worksheets(lastWorksheetIndex))
    Set newWorksheet = mainWorkbook.Worksheets(lastWorksheetIndex + 1)
    newWorksheet.Name = newWorksheetName
    On Error GoTo 0

    Call LogCompleted(operationTrace)
    Exit Sub
CopyWorksheetAsError:
    Call LogFailed(operationTrace, "Error " & Err.Number & ": " & Err.Description)
End Sub

Sub CreateWorksheet(ByVal worksheetName As String, Optional ByVal insertAfterWorksheetName As String) ' Repeat Support: worksheetName. '
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "CreateWorksheet"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    Dim worksheetNames As Variant
    Dim worksheetNamesHasMultipleValues As Boolean

    If Len(worksheetName) <> 0 And InStr(1, worksheetName, delimiter, vbBinaryCompare) > 0 Then
        worksheetNames = ParseMethodArgumentsIntoValues(worksheetName)
        If LBound(worksheetNames) < UBound(worksheetNames) Then worksheetNamesHasMultipleValues = True
    End If

    If worksheetNamesHasMultipleValues = True Then
        If methodRegistry.Exists("Repeat" & methodName) = True Then If methodRegistry("Repeat" & methodName).Exists("Registered") = True Then isRegistered = True
        If isRegistered = False Then
            Call RegisterMethod("ByVal worksheetNames As String, Optional ByVal insertAfterWorksheetName As String", "Repeat" & methodName, "Repetition")
        End If

        Call LogStart("Repeat" & methodName, qpcReading, operationTrace, """" & worksheetName & """" & ", " & """" & insertAfterWorksheetName & """")

        Dim worksheetNameIndex As Long

        For worksheetNameIndex = LBound(worksheetNames) To UBound(worksheetNames)
            worksheetName = worksheetNames(worksheetNameIndex)

            Call CreateWorksheet(worksheetName, insertAfterWorksheetName)
        Next worksheetNameIndex

        Call LogCompleted(operationTrace)
        Exit Sub
    End If

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal worksheetName As String, Optional ByVal insertAfterWorksheetName As String", methodName, "Conjuration")
    End If

    If Len(worksheetName) >= 3 And InStr(1, worksheetName, delimiter, vbBinaryCompare) > 0 And Left$(worksheetName, 1) = """" And Right$(worksheetName, 1) = """" Then
        worksheetName = Mid$(worksheetName, 2, Len(worksheetName) - 2)
    End If

    Dim validation As String
    Call ValidateWorksheet(worksheetName, "worksheetName", validation, True)
    If insertAfterWorksheetName <> "" Then Call ValidateWorksheet(insertAfterWorksheetName, "insertAfterWorksheetName", validation)

    Call LogStart(methodName, qpcReading, operationTrace, """" & worksheetName & """" & ", " & """" & insertAfterWorksheetName & """", validation)

    Dim worksheet As Worksheet

    On Error GoTo CreateWorksheetError
    If insertAfterWorksheetName = "" Then
        Set worksheet = mainWorkbook.Worksheets.Add(Before:=mainWorkbook.Worksheets(1))
    Else
        Set worksheet = mainWorkbook.Worksheets.Add(After:=mainWorkbook.Worksheets(insertAfterWorksheetName))
    End If

    worksheet.Name = worksheetName
    On Error GoTo 0

    Call LogCompleted(operationTrace)
    Exit Sub
CreateWorksheetError:
    Call LogFailed(operationTrace, "Error " & Err.Number & ": " & Err.Description)
End Sub

Sub ImportTextFileOntoNewWorksheet(ByVal filePath As String, ByVal worksheetName As String, ByVal characterEncoding As String)
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "ImportTextFileOntoNewWorksheet"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal filePath As String, ByVal worksheetName As String, ByVal characterEncoding As String, Context rowsImported As Long", methodName, "Conjuration")
    End If

    Dim validation As String
    Call ValidateFilePath(filePath, "filePath", validation)
    Call ValidateWorksheet(worksheetName, "worksheetName", validation, True)
    Call ValidateRequiredText(characterEncoding, "characterEncoding", validation)

    Call LogStart(methodName, qpcReading, operationTrace, """" & filePath & """" & ", " & """" & worksheetName & """" & ", " & """" & characterEncoding & """" & ", 0", validation)

    Dim fileStream As Object
    Dim fileText As String
    Dim normalizedText As String
    Dim lineParts As Variant
    Dim lineCount As Long
    Dim worksheet As Worksheet
    Dim lineValues As Variant
    Dim lineIndex As Long
    Dim destinationRange As Range

    On Error GoTo ImportTextFileOntoNewWorksheetError
    Set fileStream = CreateObject("ADODB.Stream")
    fileStream.Type = 2
    fileStream.Charset = characterEncoding
    fileStream.Open
    Call fileStream.LoadFromFile(filePath)
    fileText = fileStream.ReadText
    fileStream.Close
    Set fileStream = Nothing

    If Len(fileText) > 0 Then
        If AscW(Left$(fileText, 1)) = &HFEFF Then
            fileText = Mid$(fileText, 2)
        End If
    End If

    If Len(fileText) = 0 Then
        Call LogFailed(operationTrace, "Decoded file text is empty.")
    End If

    normalizedText = fileText
    normalizedText = Replace(normalizedText, vbCrLf, vbLf)
    normalizedText = Replace(normalizedText, vbCr, vbLf)
    lineParts = Split(normalizedText, vbLf)
    lineCount = UBound(lineParts) - LBound(lineParts) + 1

    If lineCount > maximumNumberOfRowsInWorksheet Then
        Call LogFailed(operationTrace, "File exceeds maximum worksheet row limit (" & lineCount & " rows).")
    End If

    Set worksheet = mainWorkbook.Worksheets.Add(Before:=mainWorkbook.Worksheets(1))
    worksheet.Name = worksheetName

    ReDim lineValues(1 To lineCount, 1 To 1)
    For lineIndex = 1 To lineCount
        lineValues(lineIndex, 1) = lineParts(lineIndex - 1)
    Next lineIndex

    Set destinationRange = worksheet.Range(worksheet.Cells(1, 1), worksheet.Cells(lineCount, 1))
    destinationRange.NumberFormat = "@"
    destinationRange.Value = lineValues
    On Error GoTo 0

    Dim lastUsedRowNumber As Long
    Dim logArgumentsCell As Range
    Dim logArgumentsCellValue As String

    lastUsedRowNumber = LastUsedRowNumberOnWorksheet(worksheetName)
    Set logArgumentsCell = logWorksheet.Cells(operationTrace.operationSequenceNumber, 2)
    logArgumentsCellValue = logArgumentsCell.Value

    logArgumentsCell.Value = Left$(logArgumentsCellValue, Len(logArgumentsCellValue) - 1) & lastUsedRowNumber

    Call LogCompleted(operationTrace)
    Exit Sub
ImportTextFileOntoNewWorksheetError:
    Call LogFailed(operationTrace, "Error " & Err.Number & ": " & Err.Description)
End Sub

Sub ImportWorksheetFromWorkbook(ByVal worksheetName As String, ByRef workbook As Workbook, ByVal workbookVariableName As String) ' Repeat Support: worksheetName. '
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "ImportWorksheetFromWorkbook"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    Dim worksheetNames As Variant
    Dim worksheetNamesHasMultipleValues As Boolean

    If Len(worksheetName) <> 0 And InStr(1, worksheetName, delimiter, vbBinaryCompare) > 0 Then
        worksheetNames = ParseMethodArgumentsIntoValues(worksheetName)
        If LBound(worksheetNames) < UBound(worksheetNames) Then worksheetNamesHasMultipleValues = True
    End If

    If worksheetNamesHasMultipleValues = True Then
        If methodRegistry.Exists("Repeat" & methodName) = True Then If methodRegistry("Repeat" & methodName).Exists("Registered") = True Then isRegistered = True
        If isRegistered = False Then
            Call RegisterMethod("ByVal worksheetNames As String, Withheld ByRef workbook As Workbook, ByVal workbookVariableName As String", "Repeat" & methodName, "Repetition")
        End If

        Call LogStart("Repeat" & methodName, qpcReading, operationTrace, """" & worksheetName & """" & ", " & """" & workbookVariableName & """")

        Dim worksheetNameIndex As Long

        For worksheetNameIndex = LBound(worksheetNames) To UBound(worksheetNames)
            worksheetName = worksheetNames(worksheetNameIndex)

            Call ImportWorksheetFromWorkbook(worksheetName, workbook, workbookVariableName)
        Next worksheetNameIndex

        Call LogCompleted(operationTrace)
        Exit Sub
    End If

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal worksheetName As String, Withheld ByRef workbook As Workbook, ByVal workbookVariableName As String, Context numberOfColumns As Long, Context numberOfRows As Long", methodName, "Conjuration")
    End If

    If Len(worksheetName) >= 3 And InStr(1, worksheetName, delimiter, vbBinaryCompare) > 0 And Left$(worksheetName, 1) = """" And Right$(worksheetName, 1) = """" Then
        worksheetName = Mid$(worksheetName, 2, Len(worksheetName) - 2)
    End If

    Dim validation As String
    Call ValidateWorksheet(worksheetName, "worksheetName", validation, True)
    Call ValidateWorkbook(workbook, "workbook", validation)
    Call ValidateRequiredText(workbookVariableName, "workbookVariableName", validation, 1, 255)

    Call LogStart(methodName, qpcReading, operationTrace, """" & worksheetName & """" & ", " & """" & workbookVariableName & """" & ", 0, 0", validation)

    Dim worksheetEntry As Worksheet
    Dim worksheetFound As Boolean

    For Each worksheetEntry In workbook.Worksheets
        If StrComp(worksheetEntry.Name, worksheetName, vbTextCompare) = 0 Then
            worksheetFound = True
            Exit For
        End If
    Next worksheetEntry

    If worksheetFound = False Then
        Call LogFailed(operationTrace, "Worksheet not found in workbook.")
    End If

    Dim worksheet As Worksheet

    Set worksheet = workbook.Worksheets(worksheetName)

    On Error GoTo ImportWorksheetFromWorkbookError
    Call worksheet.Copy(Before:=mainWorkbook.Worksheets(1))
    On Error GoTo 0

    Set worksheet = mainWorkbook.Worksheets(1)

    If worksheet.Range("A1").Value <> "" Then
        Dim lastUsedColumnLetter As String
        Dim lastUsedColumnNumber As Long
        Dim lastUsedRowNumber As Long
        Dim logArgumentsCell As Range
        Dim logArgumentsCellValue As String

        lastUsedColumnLetter = LastUsedColumnLetterOnWorksheet(worksheetName)
        lastUsedColumnNumber = ConvertColumnLetterToColumnNumber(lastUsedColumnLetter)
        lastUsedRowNumber = LastUsedRowNumberOnWorksheet(worksheetName)
        Set logArgumentsCell = logWorksheet.Cells(operationTrace.operationSequenceNumber, 2)
        logArgumentsCellValue = logArgumentsCell.Value

        logArgumentsCell.Value = Left$(logArgumentsCellValue, Len(logArgumentsCellValue) - 4) & lastUsedColumnNumber & ", " & lastUsedRowNumber
    End If

    Call LogCompleted(operationTrace)
    Exit Sub
ImportWorksheetFromWorkbookError:
    Call LogFailed(operationTrace, "Error " & Err.Number & ": " & Err.Description)
End Sub

Sub InsertRowOnWorksheet(ByVal rowValues As String, ByVal worksheetName As String) ' Repeat Support: worksheetName. '
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "InsertRowOnWorksheet"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    Dim worksheetNames As Variant
    Dim worksheetNamesHasMultipleValues As Boolean

    If Len(worksheetName) <> 0 And InStr(1, worksheetName, delimiter, vbBinaryCompare) > 0 Then
        worksheetNames = ParseMethodArgumentsIntoValues(worksheetName)
        If LBound(worksheetNames) < UBound(worksheetNames) Then worksheetNamesHasMultipleValues = True
    End If

    If worksheetNamesHasMultipleValues = True Then
        If methodRegistry.Exists("Repeat" & methodName) = True Then If methodRegistry("Repeat" & methodName).Exists("Registered") = True Then isRegistered = True
        If isRegistered = False Then
            Call RegisterMethod("ByVal rowValues As String, ByVal worksheetNames As String", "Repeat" & methodName, "Repetition")
        End If

        Call LogStart("Repeat" & methodName, qpcReading, operationTrace, """" & rowValues & """" & ", " & """" & worksheetName & """")

        Dim worksheetNameIndex As Long

        For worksheetNameIndex = LBound(worksheetNames) To UBound(worksheetNames)
            worksheetName = worksheetNames(worksheetNameIndex)

            Call InsertRowOnWorksheet(rowValues, worksheetName)
        Next worksheetNameIndex

        Call LogCompleted(operationTrace)
        Exit Sub
    End If

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal rowValues As String, ByVal worksheetName As String", methodName, "Conjuration")
    End If

    If Len(worksheetName) >= 3 And InStr(1, worksheetName, delimiter, vbBinaryCompare) > 0 And Left$(worksheetName, 1) = """" And Right$(worksheetName, 1) = """" Then
        worksheetName = Mid$(worksheetName, 2, Len(worksheetName) - 2)
    End If

    Dim validation As String
    Call ValidateRequiredText(rowValues, "rowValues", validation, 1)
    Call ValidateWorksheet(worksheetName, "worksheetName", validation)

    Call LogStart(methodName, qpcReading, operationTrace, """" & rowValues & """" & ", " & """" & worksheetName & """", validation)

    Dim worksheet As Worksheet
    Dim lastUsedColumnLetter As String
    Dim columnCount As Long
    Dim parsedValues As Variant
    Dim valueCount As Long
    Dim valueIndex As Long
    Dim currentValue As String
    Dim innerText As String
    Dim hasNonEmptyValue As Boolean
    Dim rowOutputValues() As Variant
    Dim columnIndex As Long
    Dim columnLastRowNumber As Long
    Dim highestUsedRowNumber As Long
    Dim nextEmptyRowNumber As Long
    Dim destinationRange As Range

    Set worksheet = mainWorkbook.Worksheets(worksheetName)

    If worksheet.Range("A1").Value = "" Then
        Call LogFailed(operationTrace, "First column doesn't have a header.")
    End If

    lastUsedColumnLetter = LastUsedColumnLetterOnWorksheet(worksheetName)
    columnCount = ConvertColumnLetterToColumnNumber(lastUsedColumnLetter)

    parsedValues = ParseMethodArgumentsIntoValues(rowValues)
    valueCount = UBound(parsedValues) - LBound(parsedValues) + 1

    If valueCount > columnCount Then
        Call LogFailed(operationTrace, "Row contains " & CStr(valueCount) & " values, which exceeds the " & CStr(columnCount) & " columns on the worksheet.")
    End If

    ReDim rowOutputValues(1 To 1, 1 To valueCount)

    For valueIndex = 1 To valueCount
        currentValue = CStr(parsedValues(LBound(parsedValues) + valueIndex - 1))

        If Len(currentValue) >= 3 And Left$(currentValue, 1) = """" And Right$(currentValue, 1) = """" Then
            innerText = Mid$(currentValue, 2, Len(currentValue) - 2)
            If InStr(1, innerText, delimiter, vbBinaryCompare) > 0 Then
                currentValue = Replace(innerText, """""", """", 1, -1, vbBinaryCompare)
            End If
        End If

        If Len(currentValue) > 0 Then
            hasNonEmptyValue = True
            rowOutputValues(1, valueIndex) = currentValue
        Else
            rowOutputValues(1, valueIndex) = Empty
        End If
    Next valueIndex

    If hasNonEmptyValue = False Then
        Call LogFailed(operationTrace, "Row values contain no data to insert.")
    End If

    highestUsedRowNumber = 1
    For columnIndex = 1 To columnCount
        If IsEmpty(worksheet.Cells(maximumNumberOfRowsInWorksheet, columnIndex).Value) = False Then
            columnLastRowNumber = maximumNumberOfRowsInWorksheet
        Else
            columnLastRowNumber = worksheet.Cells(maximumNumberOfRowsInWorksheet, columnIndex).End(xlUp).Row
        End If

        If columnLastRowNumber > highestUsedRowNumber Then
            highestUsedRowNumber = columnLastRowNumber
        End If
    Next columnIndex

    nextEmptyRowNumber = highestUsedRowNumber + 1

    If nextEmptyRowNumber > maximumNumberOfRowsInWorksheet Then
        Call LogFailed(operationTrace, "The worksheet already has the maximum of 1,048,576 rows. Another row can't be inserted.")
    End If

    On Error GoTo InsertRowOnWorksheetError
    Set destinationRange = worksheet.Range(worksheet.Cells(nextEmptyRowNumber, 1), worksheet.Cells(nextEmptyRowNumber, valueCount))
    destinationRange.Value = rowOutputValues
    On Error GoTo 0

    Call LogCompleted(operationTrace)
    Exit Sub
InsertRowOnWorksheetError:
    Call LogFailed(operationTrace, "Error " & Err.Number & ": " & Err.Description)
End Sub

Sub OpenWorkbook(ByVal filePath As String, ByRef workbook As Workbook, ByVal workbookVariableName As String)
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "OpenWorkbook"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal filePath As String, Withheld ByRef workbook As Workbook, ByVal workbookVariableName As String, Context fileSizeInBytes As LongLong", methodName, "Conjuration")
    End If

    Dim validation As String
    Call ValidateFilePath(filePath, "filePath", validation)
    Call ValidateWorkbook(workbook, "workbook", validation, True)
    Call ValidateRequiredText(workbookVariableName, "workbookVariableName", validation, 1, 255)

    Call LogStart(methodName, qpcReading, operationTrace, """" & filePath & """" & ", " & """" & workbookVariableName & """" & ", 0", validation)

    Dim fileSizeInBytes As LongLong
    fileSizeInBytes = GetFileSizeInBytes(filePath)

    Dim logArgumentsCell As Range
    Dim logArgumentsCellValue As String

    Set logArgumentsCell = logWorksheet.Cells(operationTrace.operationSequenceNumber, 2)
    logArgumentsCellValue = logArgumentsCell.Value

    logArgumentsCell.Value = Left$(logArgumentsCellValue, Len(logArgumentsCellValue) - 1) & fileSizeInBytes

    If fileSizeInBytes < 1024 Then
        Call LogFailed(operationTrace, "File size is under 1 KB which is too small to be a workbook.")
    End If

    On Error GoTo OpenWorkbookError
    Set workbook = Workbooks.Open(Filename:=filePath, UpdateLinks:=False, ReadOnly:=True, IgnoreReadOnlyRecommended:=True, Notify:=False, AddToMru:=False)
    On Error GoTo 0

    mainWorkbook.Activate

    Call LogCompleted(operationTrace)
    Exit Sub
OpenWorkbookError:
    Call LogFailed(operationTrace, "Error " & Err.Number & ": " & Err.Description)
End Sub

Sub PopulateColumnFromWorksheetOntoWorksheet(ByVal columnNameToPopulate As String, ByVal fromKeyColumnName As String, ByVal fromWorksheetName As String, ByVal ontoKeyColumnName As String, ByVal ontoWorksheetName As String) ' Repeat Support: columnNameToPopulate. '
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "PopulateColumnFromWorksheetOntoWorksheet"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    Dim columnNamesToPopulate As Variant
    Dim columnNamesToPopulateHasMultipleValues As Boolean

    If Len(columnNameToPopulate) <> 0 And InStr(1, columnNameToPopulate, delimiter, vbBinaryCompare) > 0 Then
        columnNamesToPopulate = ParseMethodArgumentsIntoValues(columnNameToPopulate)
        If LBound(columnNamesToPopulate) < UBound(columnNamesToPopulate) Then columnNamesToPopulateHasMultipleValues = True
    End If

    If columnNamesToPopulateHasMultipleValues = True Then
        If methodRegistry.Exists("Repeat" & methodName) = True Then If methodRegistry("Repeat" & methodName).Exists("Registered") = True Then isRegistered = True
        If isRegistered = False Then
            Call RegisterMethod("ByVal columnNamesToPopulate As String, ByVal fromKeyColumnName As String, ByVal fromWorksheetName As String, ByVal ontoKeyColumnName As String, ByVal ontoWorksheetName As String", "Repeat" & methodName, "Repetition")
        End If

        Call LogStart("Repeat" & methodName, qpcReading, operationTrace, """" & columnNameToPopulate & """" & ", " & """" & fromKeyColumnName & """" & ", " & """" & fromWorksheetName & """" & ", " & """" & ontoKeyColumnName & """" & ", " & """" & ontoWorksheetName & """")

        Dim columnNameToPopulateIndex As Long

        For columnNameToPopulateIndex = LBound(columnNamesToPopulate) To UBound(columnNamesToPopulate)
            columnNameToPopulate = columnNamesToPopulate(columnNameToPopulateIndex)

            Call PopulateColumnFromWorksheetOntoWorksheet(columnNameToPopulate, fromKeyColumnName, fromWorksheetName, ontoKeyColumnName, ontoWorksheetName)
        Next columnNameToPopulateIndex

        Call LogCompleted(operationTrace)
        Exit Sub
    End If

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal columnNameToPopulate As String, ByVal fromKeyColumnName As String, ByVal fromWorksheetName As String, ByVal ontoKeyColumnName As String, ByVal ontoWorksheetName As String", methodName, "Conjuration")
    End If

    If Len(columnNameToPopulate) >= 3 And InStr(1, columnNameToPopulate, delimiter, vbBinaryCompare) > 0 And Left$(columnNameToPopulate, 1) = """" And Right$(columnNameToPopulate, 1) = """" Then
        columnNameToPopulate = Mid$(columnNameToPopulate, 2, Len(columnNameToPopulate) - 2)
    End If

    Dim validation As String
    Call ValidateColumnOnWorksheet(columnNameToPopulate, "columnNameToPopulate", fromWorksheetName, "fromWorksheetName", validation)
    Call ValidateColumnOnWorksheet(columnNameToPopulate, "columnNameToPopulate", ontoWorksheetName, "ontoWorksheetName", validation, True)
    Call ValidateColumnOnWorksheet(fromKeyColumnName, "fromKeyColumnName", fromWorksheetName, "fromWorksheetName", validation)
    Call ValidateColumnOnWorksheet(ontoKeyColumnName, "ontoKeyColumnName", ontoWorksheetName, "ontoWorksheetName", validation)

    Call LogStart(methodName, qpcReading, operationTrace, """" & columnNameToPopulate & """" & ", " & """" & fromKeyColumnName & """" & ", " & """" & fromWorksheetName & """" & ", " & """" & ontoKeyColumnName & """" & ", " & """" & ontoWorksheetName & """", validation)

    Dim catalogWorksheet As Worksheet
    Dim workingWorksheet As Worksheet
    Dim columnToPopulateWidth As Double
    Dim catalogKeyColumnLetter As String
    Dim catalogValueColumnLetter As String
    Dim workingKeyColumnLetter As String
    Dim catalogLastRowNumber As Long
    Dim workingLastRowNumber As Long
    Dim workingValueColumnLetter As String
    Dim workingKeyValues As Variant
    Dim populatedValues() As Variant
    Dim catalogValueByKey As Object
    Dim workingKey As Variant

    Set catalogWorksheet = mainWorkbook.Worksheets(fromWorksheetName)
    Set workingWorksheet = mainWorkbook.Worksheets(ontoWorksheetName)
    columnToPopulateWidth = catalogWorksheet.Range(FindColumnLetterOnWorksheet(columnNameToPopulate, fromWorksheetName) & "2").ColumnWidth
    catalogKeyColumnLetter = FindColumnLetterOnWorksheet(fromKeyColumnName, fromWorksheetName)
    catalogValueColumnLetter = FindColumnLetterOnWorksheet(columnNameToPopulate, fromWorksheetName)
    workingKeyColumnLetter = FindColumnLetterOnWorksheet(ontoKeyColumnName, ontoWorksheetName)
    catalogLastRowNumber = LastUsedRowNumberOnWorksheet(fromWorksheetName)
    workingLastRowNumber = LastUsedRowNumberOnWorksheet(ontoWorksheetName)

    If catalogLastRowNumber < 2 Then
        Call LogFailed(operationTrace, "Worksheet """ & fromWorksheetName & """ has no data rows.")
    End If

    If workingLastRowNumber < 2 Then
        Call LogFailed(operationTrace, "Worksheet """ & ontoWorksheetName & """ has no data rows.")
    End If

    Call AddColumnOnWorksheet(columnNameToPopulate, columnToPopulateWidth, ontoWorksheetName)
    workingValueColumnLetter = FindColumnLetterOnWorksheet(columnNameToPopulate, ontoWorksheetName)

    workingKeyValues = workingWorksheet.Range(workingKeyColumnLetter & "2:" & workingKeyColumnLetter & workingLastRowNumber).Value
    If IsArray(workingKeyValues) = False Then
        Dim workingKeyValuesSingleCell(1 To 1, 1 To 1) As Variant
        workingKeyValuesSingleCell(1, 1) = workingKeyValues
        workingKeyValues = workingKeyValuesSingleCell
    End If

    ReDim populatedValues(1 To UBound(workingKeyValues, 1), 1 To 1)

    Set catalogValueByKey = CreateObject("Scripting.Dictionary")
    catalogValueByKey.CompareMode = vbBinaryCompare

    If catalogLastRowNumber >= 2 Then
        Dim catalogKeyValues As Variant
        Dim catalogFieldValues As Variant
        catalogKeyValues = catalogWorksheet.Range(catalogKeyColumnLetter & "2:" & catalogKeyColumnLetter & catalogLastRowNumber).Value
        catalogFieldValues = catalogWorksheet.Range(catalogValueColumnLetter & "2:" & catalogValueColumnLetter & catalogLastRowNumber).Value

        If IsArray(catalogKeyValues) = False Then
            Dim catalogKeyValuesSingleCell(1 To 1, 1 To 1) As Variant
            catalogKeyValuesSingleCell(1, 1) = catalogKeyValues
            catalogKeyValues = catalogKeyValuesSingleCell
        End If

        If IsArray(catalogFieldValues) = False Then
            Dim catalogFieldValuesSingleCell(1 To 1, 1 To 1) As Variant
            catalogFieldValuesSingleCell(1, 1) = catalogFieldValues
            catalogFieldValues = catalogFieldValuesSingleCell
        End If

        Dim catalogRowIndex As Long
        Dim catalogKey As Variant
        For catalogRowIndex = 1 To UBound(catalogKeyValues, 1)
            catalogKey = catalogKeyValues(catalogRowIndex, 1)
            If IsError(catalogKey) = False Then
                If IsEmpty(catalogKey) = False Then
                    If Not (VarType(catalogKey) = vbString And catalogKey = "") Then
                        catalogValueByKey(catalogKey) = catalogFieldValues(catalogRowIndex, 1)
                    End If
                End If
            End If
        Next catalogRowIndex
    End If

    Dim index As Long
    For index = 1 To UBound(workingKeyValues, 1)
        populatedValues(index, 1) = ""
        workingKey = workingKeyValues(index, 1)
        If IsError(workingKey) = False Then
            If IsEmpty(workingKey) = False Then
                If Not (VarType(workingKey) = vbString And workingKey = "") Then
                    If catalogValueByKey.Exists(workingKey) = True Then
                        populatedValues(index, 1) = catalogValueByKey(workingKey)
                    End If
                End If
            End If
        End If
    Next index

    workingWorksheet.Range(workingValueColumnLetter & "2:" & workingValueColumnLetter & workingLastRowNumber).Value = populatedValues

    Call LogCompleted(operationTrace)
End Sub

' Functions: Conjuration '

Sub GetFilesFromDirectory(ByVal directoryPath As String, ByVal filterValue As String, ByRef files As Variant, ByVal filesVariableName As String)
    Const methodName As String = "GetFilesFromDirectory"
    Dim isRegistered As Boolean

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal directoryPath As String, ByVal filterValue As String, Withheld ByRef files As Variant, ByVal filesVariableName As String", methodName, "Conjuration")
    End If

    Dim validation As String
    Call ValidateDirectory(directoryPath, "directoryPath", validation)
    Call ValidateRequiredText(filesVariableName, "filesVariableName", validation, 1, 255)

    If validation <> "" Then Call LogOnFailure(methodName, validation, """" & directoryPath & """" & ", " & """" & filterValue & """" & ", " & """" & filesVariableName & """")

    Const defaultFilePattern As String = "*.*"
    Const initialArrayCapacity As Long = 16

    Dim currentFilename As String
    Dim fileListArray() As String
    Dim fileCount As Long
    Dim fileListCapacity As Long

    If Len(filterValue) <> 0 Then
        currentFilename = Dir$(directoryPath & filterValue)
    Else
        currentFilename = Dir$(directoryPath & defaultFilePattern)
    End If

    Do While Len(currentFilename) > 0
        If fileCount = fileListCapacity Then
            If fileListCapacity = 0 Then
                fileListCapacity = initialArrayCapacity
            Else
                fileListCapacity = fileListCapacity * 2
            End If

            ReDim Preserve fileListArray(0 To fileListCapacity - 1)
        End If

        fileListArray(fileCount) = directoryPath & currentFilename
        fileCount = fileCount + 1

        currentFilename = Dir$()
    Loop

    If fileCount = 0 Then
        files = Split(vbNullString)
    Else
        ReDim Preserve fileListArray(0 To fileCount - 1)
        files = fileListArray
    End If
End Sub

Sub GetSingleFileFromDirectory(ByVal directoryPath As String, ByVal filterValue As String, ByRef filePath As String, ByVal filePathVariableName As String)
    Const methodName As String = "GetSingleFileFromDirectory"
    Dim isRegistered As Boolean

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal directoryPath As String, ByVal filterValue As String, Withheld ByRef filePath As String, ByVal filePathVariableName As String", methodName, "Conjuration")
    End If

    Dim validation As String
    Call ValidateDirectory(directoryPath, "directoryPath", validation)
    Call ValidateRequiredText(filePathVariableName, "filePathVariableName", validation, 1, 255)

    If validation <> "" Then Call LogOnFailure(methodName, validation, """" & directoryPath & """" & ", " & """" & filterValue & """" & ", " & """" & filePathVariableName & """")

    Const defaultFilePattern As String = "*.*"

    Dim currentFilename As String
    Dim firstFilename As String
    Dim fileCount As Long

    If Len(filterValue) <> 0 Then
        currentFilename = Dir$(directoryPath & filterValue)
    Else
        currentFilename = Dir$(directoryPath & defaultFilePattern)
    End If

    Do While Len(currentFilename) > 0
        If fileCount = 0 Then firstFilename = currentFilename
        fileCount = fileCount + 1
        currentFilename = Dir$()
    Loop

    If fileCount <> 1 Then
        filePath = vbNullString
        Call LogOnFailure(methodName, fileCount & " files found when one was expected.", """" & directoryPath & """" & ", " & """" & filterValue & """" & ", " & """" & filePathVariableName & """")
    End If

    filePath = directoryPath & firstFilename
End Sub

' ************ '
' Destruction  '
' ************ '

Sub CloseWorkbook(ByRef workbook As Workbook, ByVal workbookVariableName As String)
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "CloseWorkbook"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("Withheld ByRef workbook As Workbook, ByVal workbookVariableName As String", methodName, "Destruction")
    End If

    Dim validation As String
    Call ValidateWorkbook(workbook, "workbook", validation)
    Call ValidateRequiredText(workbookVariableName, "workbookVariableName", validation, 1, 255)

    Call LogStart(methodName, qpcReading, operationTrace, """" & workbookVariableName & """", validation)

    On Error GoTo CloseWorkbookError
    If StrComp(workbook.Name, "PERSONAL.XLSB", vbTextCompare) = 0 Then
        Call LogFailed(operationTrace, "Unable to close Personal Macro Workbook.")
    End If

    Call workbook.Close(SaveChanges:=False)
    On Error GoTo 0

    Set workbook = Nothing

    Call LogCompleted(operationTrace)
    Exit Sub
CloseWorkbookError:
    Call LogFailed(operationTrace, "Error " & Err.Number & ": " & Err.Description)
End Sub

Sub DeleteCellStyle(ByVal cellStyleName As String) ' Repeat Support: cellStyleName. '
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "DeleteCellStyle"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    Dim cellStyleNames As Variant
    Dim cellStyleNamesHasMultipleValues As Boolean

    If Len(cellStyleName) <> 0 And InStr(1, cellStyleName, delimiter, vbBinaryCompare) > 0 Then
        cellStyleNames = ParseMethodArgumentsIntoValues(cellStyleName)
        If LBound(cellStyleNames) < UBound(cellStyleNames) Then cellStyleNamesHasMultipleValues = True
    End If

    If cellStyleNamesHasMultipleValues = True Then
        If methodRegistry.Exists("Repeat" & methodName) = True Then If methodRegistry("Repeat" & methodName).Exists("Registered") = True Then isRegistered = True
        If isRegistered = False Then
            Call RegisterMethod("ByVal cellStyleNames As String", "Repeat" & methodName, "Repetition")
        End If

        Call LogStart("Repeat" & methodName, qpcReading, operationTrace, """" & cellStyleName & """")

        Dim cellStyleNameIndex As Long

        For cellStyleNameIndex = LBound(cellStyleNames) To UBound(cellStyleNames)
            cellStyleName = cellStyleNames(cellStyleNameIndex)

            Call DeleteCellStyle(cellStyleName)
        Next cellStyleNameIndex

        Call LogCompleted(operationTrace)
        Exit Sub
    End If

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal cellStyleName As String, Context regionalizedCellStyleName As String", methodName, "Destruction")
    End If

    If Len(cellStyleName) >= 3 And InStr(1, cellStyleName, delimiter, vbBinaryCompare) > 0 And Left$(cellStyleName, 1) = """" And Right$(cellStyleName, 1) = """" Then
        cellStyleName = Mid$(cellStyleName, 2, Len(cellStyleName) - 2)
    End If

    Dim regionalizedCellStyleName As String
    If cellStyles.Exists(cellStyleName) = True Then
        regionalizedCellStyleName = cellStyles(cellStyleName)
    End If

    Call LogStart(methodName, qpcReading, operationTrace, """" & cellStyleName & """" & ", " & """" & regionalizedCellStyleName & """")

    Dim targetCellStyle As Style
    Dim cellStyleNameToDelete As String

    On Error Resume Next
    Set targetCellStyle = mainWorkbook.Styles(cellStyleName)
    If targetCellStyle Is Nothing = False Then
        cellStyleNameToDelete = cellStyleName
    ElseIf Len(regionalizedCellStyleName) > 0 Then
        If StrComp(regionalizedCellStyleName, cellStyleName, vbTextCompare) <> 0 Then
            Set targetCellStyle = mainWorkbook.Styles(regionalizedCellStyleName)
            If targetCellStyle Is Nothing = False Then
                cellStyleNameToDelete = regionalizedCellStyleName
            End If
        End If
    End If
    On Error GoTo 0

    If targetCellStyle Is Nothing = True Or Right$(cellStyleNameToDelete, 1) = " " Then
        Call LogSkipped(operationTrace)

        Exit Sub
    End If

    If cellStyleNameToDelete = "Normal" Or cellStyleNameToDelete = cellStyles("Normal") Then
        Call LogFailed(operationTrace, "The cell style ""Normal"" is reserved and can't be deleted.")
    End If

    targetCellStyle.Delete
    Call LogCompleted(operationTrace)
End Sub

Sub DeleteColumnOnWorksheet(ByVal columnName As String, ByVal worksheetName As String) ' Repeat Support: columnName, worksheetName, columnName + worksheetName. '
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "DeleteColumnOnWorksheet"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    Dim columnNames As Variant
    Dim worksheetNames As Variant
    Dim columnNamesHasMultipleValues As Boolean
    Dim worksheetNamesHasMultipleValues As Boolean

    If Len(columnName) <> 0 And InStr(1, columnName, delimiter, vbBinaryCompare) > 0 Then
        columnNames = ParseMethodArgumentsIntoValues(columnName)
        If LBound(columnNames) < UBound(columnNames) Then columnNamesHasMultipleValues = True
    End If

    If Len(worksheetName) <> 0 And InStr(1, worksheetName, delimiter, vbBinaryCompare) > 0 Then
        worksheetNames = ParseMethodArgumentsIntoValues(worksheetName)
        If LBound(worksheetNames) < UBound(worksheetNames) Then worksheetNamesHasMultipleValues = True
    End If

    If columnNamesHasMultipleValues = True Or worksheetNamesHasMultipleValues = True Then
        If methodRegistry.Exists("Repeat" & methodName) = True Then If methodRegistry("Repeat" & methodName).Exists("Registered") = True Then isRegistered = True
        If isRegistered = False Then
            Call RegisterMethod("ByVal columnNames As String, ByVal worksheetNames As String", "Repeat" & methodName, "Repetition")
        End If

        Call LogStart("Repeat" & methodName, qpcReading, operationTrace, """" & columnName & """" & ", " & """" & worksheetName & """")

        Dim columnNameIndex As Long
        Dim worksheetNameIndex As Long

        If columnNamesHasMultipleValues = True And worksheetNamesHasMultipleValues = True Then
            For columnNameIndex = LBound(columnNames) To UBound(columnNames)
                For worksheetNameIndex = LBound(worksheetNames) To UBound(worksheetNames)
                    columnName = columnNames(columnNameIndex)
                    worksheetName = worksheetNames(worksheetNameIndex)

                    Call DeleteColumnOnWorksheet(columnName, worksheetName)
                Next worksheetNameIndex
            Next columnNameIndex
        ElseIf columnNamesHasMultipleValues = True And worksheetNamesHasMultipleValues = False Then
            For columnNameIndex = LBound(columnNames) To UBound(columnNames)
                columnName = columnNames(columnNameIndex)

                Call DeleteColumnOnWorksheet(columnName, worksheetName)
            Next columnNameIndex
        ElseIf columnNamesHasMultipleValues = False And worksheetNamesHasMultipleValues = True Then
            For worksheetNameIndex = LBound(worksheetNames) To UBound(worksheetNames)
                worksheetName = worksheetNames(worksheetNameIndex)

                Call DeleteColumnOnWorksheet(columnName, worksheetName)
            Next worksheetNameIndex
        End If

        Call LogCompleted(operationTrace)
        Exit Sub
    End If

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal columnName As String, ByVal worksheetName As String", methodName, "Destruction")
    End If

    If Len(columnName) >= 3 And InStr(1, columnName, delimiter, vbBinaryCompare) > 0 And Left$(columnName, 1) = """" And Right$(columnName, 1) = """" Then
        columnName = Mid$(columnName, 2, Len(columnName) - 2)
    End If

    If Len(worksheetName) >= 3 And InStr(1, worksheetName, delimiter, vbBinaryCompare) > 0 And Left$(worksheetName, 1) = """" And Right$(worksheetName, 1) = """" Then
        worksheetName = Mid$(worksheetName, 2, Len(worksheetName) - 2)
    End If

    Dim validation As String
    Call ValidateColumnOnWorksheet(columnName, "columnName", worksheetName, "worksheetName", validation)

    Call LogStart(methodName, qpcReading, operationTrace, """" & columnName & """" & ", " & """" & worksheetName & """", validation)

    Dim worksheet As Worksheet
    Dim columnLetter As String

    Set worksheet = mainWorkbook.Worksheets(worksheetName)
    columnLetter = FindColumnLetterOnWorksheet(columnName, worksheetName)

    On Error GoTo DeleteColumnOnWorksheetError
    Call worksheet.Columns(columnLetter).Delete(Shift:=xlToLeft)
    On Error GoTo 0

    Call LogCompleted(operationTrace)
    Exit Sub
DeleteColumnOnWorksheetError:
    Call LogFailed(operationTrace, "Error " & Err.Number & ": " & Err.Description)
End Sub

Sub DeleteWorksheet(ByVal worksheetName As String) ' Repeat Support: worksheetName. '
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "DeleteWorksheet"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    Dim worksheetNames As Variant
    Dim worksheetNamesHasMultipleValues As Boolean

    If Len(worksheetName) <> 0 And InStr(1, worksheetName, delimiter, vbBinaryCompare) > 0 Then
        worksheetNames = ParseMethodArgumentsIntoValues(worksheetName)
        If LBound(worksheetNames) < UBound(worksheetNames) Then worksheetNamesHasMultipleValues = True
    End If

    If worksheetNamesHasMultipleValues = True Then
        If methodRegistry.Exists("Repeat" & methodName) = True Then If methodRegistry("Repeat" & methodName).Exists("Registered") = True Then isRegistered = True
        If isRegistered = False Then
            Call RegisterMethod("ByVal worksheetNames As String", "Repeat" & methodName, "Repetition")
        End If

        Call LogStart("Repeat" & methodName, qpcReading, operationTrace, """" & worksheetName & """")

        Dim worksheetNameIndex As Long

        For worksheetNameIndex = LBound(worksheetNames) To UBound(worksheetNames)
            worksheetName = worksheetNames(worksheetNameIndex)

            Call DeleteWorksheet(worksheetName)
        Next worksheetNameIndex

        Call LogCompleted(operationTrace)
        Exit Sub
    End If

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal worksheetName As String", methodName, "Destruction")
    End If

    If Len(worksheetName) >= 3 And InStr(1, worksheetName, delimiter, vbBinaryCompare) > 0 And Left$(worksheetName, 1) = """" And Right$(worksheetName, 1) = """" Then
        worksheetName = Mid$(worksheetName, 2, Len(worksheetName) - 2)
    End If

    Dim validation As String
    Call ValidateWorksheet(worksheetName, "worksheetName", validation)

    Call LogStart(methodName, qpcReading, operationTrace, """" & worksheetName & """", validation)

    Dim worksheet As Worksheet

    Set worksheet = mainWorkbook.Worksheets(worksheetName)

    worksheet.Delete

    Call LogCompleted(operationTrace)
End Sub

' Functions: Destruction '

' ************ '
' Elementals   '
' ************ '

Sub SelectWorksheet(ByVal worksheetName As String)
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "SelectWorksheet"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal worksheetName As String", methodName, "Elementals")
    End If

    Dim validation As String
    Call ValidateWorksheet(worksheetName, "worksheetName", validation)

    Call LogStart(methodName, qpcReading, operationTrace, """" & worksheetName & """", validation)

    Dim worksheet As Worksheet

    Set worksheet = mainWorkbook.Worksheets(worksheetName)

    If mainWorkbook.ActiveSheet.Name = worksheetName Then
        Call LogSkipped(operationTrace)
    Else
        worksheet.Select
        Call LogCompleted(operationTrace)
    End If
End Sub

' Functions: Elementals '

Function ConvertColumnLetterToColumnNumber(ByVal columnLetterToConvert As String) As Long
    Const methodName As String = "ConvertColumnLetterToColumnNumber"
    Dim isRegistered As Boolean

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal columnLetterToConvert As String", methodName, "Elementals")
    End If

    Dim validation As String
    Call ValidateColumnLetter(columnLetterToConvert, "columnLetterToConvert", validation)

    If validation <> "" Then Call LogOnFailure(methodName, validation, """" & columnLetterToConvert & """")

    Const ASCII_CODE_BEFORE_UPPERCASE_A As Long = 64

    Dim normalizedColumnLetter As String
    Dim currentCharacter As String
    Dim characterValue As Long
    Dim columnNumber As Long

    ConvertColumnLetterToColumnNumber = 0
    normalizedColumnLetter = UCase$(columnLetterToConvert)

    Dim characterIndex As Long
    For characterIndex = 1 To Len(normalizedColumnLetter)
        currentCharacter = Mid$(normalizedColumnLetter, characterIndex, 1)
        characterValue = AscW(currentCharacter) - ASCII_CODE_BEFORE_UPPERCASE_A

        columnNumber = columnNumber * 26 + characterValue
    Next characterIndex

    ConvertColumnLetterToColumnNumber = columnNumber
End Function

Function ConvertColumnNumberToColumnLetter(ByVal columnNumberToConvert As Long) As String
    Const methodName As String = "ConvertColumnNumberToColumnLetter"
    Dim isRegistered As Boolean

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal columnNumberToConvert As Long", methodName, "Elementals")
    End If

    Const ASCII_CODE_FOR_UPPERCASE_A As Long = 65

    Dim remainingColumnNumber As Long
    Dim remainderValue As Long
    Dim columnLetter As String

    ConvertColumnNumberToColumnLetter = ""

    If columnNumberToConvert < 1 Then
        Call LogOnFailure(methodName, "Column number " & CStr(columnNumberToConvert) & " is below Excel's minimum supported column.", CStr(columnNumberToConvert))
    ElseIf columnNumberToConvert > maximumNumberOfColumnsInWorksheet Then
        Call LogOnFailure(methodName, "Column number " & CStr(columnNumberToConvert) & " exceeds Excel's maximum supported column limit of 16,384 columns.", CStr(columnNumberToConvert))
    End If

    remainingColumnNumber = columnNumberToConvert
    Do While remainingColumnNumber > 0
        remainderValue = (remainingColumnNumber - 1) Mod 26
        columnLetter = ChrW$(ASCII_CODE_FOR_UPPERCASE_A + remainderValue) & columnLetter
        remainingColumnNumber = (remainingColumnNumber - 1) \ 26
    Loop

    ConvertColumnNumberToColumnLetter = columnLetter
End Function

Function ConvertDurationToMicroseconds(ByVal durationText As String) As LongLong
    Const methodName As String = "ConvertDurationToMicroseconds"
    Dim isRegistered As Boolean

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal durationText As String", methodName, "Elementals")
    End If

    Const microsecondsPerHour As LongLong = 3600000000^
    Const microsecondsPerMinute As LongLong = 60000000^
    Const microsecondsPerSecond As LongLong = 1000000^

    Dim timeParts() As String
    Dim secondParts() As String
    Dim partsToValidate As Variant
    Dim partIndex As Long
    Dim partText As String
    Dim characterIndex As Long
    Dim characterCode As Long
    Dim hours As LongLong
    Dim minutes As LongLong
    Dim seconds As LongLong
    Dim microseconds As LongLong

    If Len(durationText) = 0 Or StrComp(durationText, "N/A", vbTextCompare) = 0 Then
        ConvertDurationToMicroseconds = 0^
        Exit Function
    End If

    If InStr(1, durationText, ":", vbBinaryCompare) = 0 Then
        For characterIndex = 1 To Len(durationText)
            characterCode = AscW(Mid$(durationText, characterIndex, 1))
            If characterCode < 48 Or characterCode > 57 Then
                Call LogOnFailure(methodName, "Duration """ & durationText & """ isn't a valid microsecond value or HH:MM:SS(.ffffff) duration.", """" & durationText & """")
            End If
        Next characterIndex

        On Error GoTo ConvertDurationToMicrosecondsError
        ConvertDurationToMicroseconds = CLngLng(durationText)
        On Error GoTo 0

        Exit Function
    End If

    timeParts = Split(durationText, ":")
    If UBound(timeParts) <> 2 Then
        Call LogOnFailure(methodName, "Duration """ & durationText & """ must be in HH:MM:SS or HH:MM:SS.ffffff format.", """" & durationText & """")
    End If

    If Len(timeParts(2)) = 0 Then
        Call LogOnFailure(methodName, "Duration """ & durationText & """ contains an empty time component.", """" & durationText & """")
    End If

    secondParts = Split(timeParts(2), ".")
    If UBound(secondParts) > 1 Then
        Call LogOnFailure(methodName, "Duration """ & durationText & """ contains multiple decimal points in the seconds component.", """" & durationText & """")
    End If

    If UBound(secondParts) = 1 Then
        If Len(secondParts(1)) = 0 Or Len(secondParts(1)) > 6 Then
            Call LogOnFailure(methodName, "Duration """ & durationText & """ must have between 1 and 6 fractional digits.", """" & durationText & """")
        End If
        partsToValidate = Array(timeParts(0), timeParts(1), secondParts(0), secondParts(1))
    Else
        partsToValidate = Array(timeParts(0), timeParts(1), secondParts(0))
    End If

    For partIndex = LBound(partsToValidate) To UBound(partsToValidate)
        partText = CStr(partsToValidate(partIndex))
        If Len(partText) = 0 Then
            Call LogOnFailure(methodName, "Duration """ & durationText & """ contains an empty time component.", """" & durationText & """")
        End If

        For characterIndex = 1 To Len(partText)
            characterCode = AscW(Mid$(partText, characterIndex, 1))
            If characterCode < 48 Or characterCode > 57 Then
                Call LogOnFailure(methodName, "Duration """ & durationText & """ contains a non-numeric character.", """" & durationText & """")
            End If
        Next characterIndex
    Next partIndex

    On Error GoTo ConvertDurationToMicrosecondsError
    hours = CLngLng(timeParts(0))
    minutes = CLngLng(timeParts(1))
    seconds = CLngLng(secondParts(0))
    On Error GoTo 0

    If minutes > 59^ Then
        Call LogOnFailure(methodName, "Duration """ & durationText & """ has minutes outside the valid 0-59 range.", """" & durationText & """")
    End If

    If seconds > 59^ Then
        Call LogOnFailure(methodName, "Duration """ & durationText & """ has seconds outside the valid 0-59 range.", """" & durationText & """")
    End If

    If UBound(secondParts) = 1 Then
        microseconds = CLngLng(Left$(secondParts(1) & "000000", 6))
    Else
        microseconds = 0^
    End If

    On Error GoTo ConvertDurationToMicrosecondsError
    ConvertDurationToMicroseconds = (hours * microsecondsPerHour) + (minutes * microsecondsPerMinute) + (seconds * microsecondsPerSecond) + microseconds
    On Error GoTo 0

    Exit Function
ConvertDurationToMicrosecondsError:
    Call LogOnFailure(methodName, "Duration """ & durationText & """ couldn't be converted. Error " & Err.Number & ": " & Err.Description, """" & durationText & """")
End Function

Function ConvertMicrosecondsToDuration(ByVal totalMicroseconds As LongLong) As String
    Const methodName As String = "ConvertMicrosecondsToDuration"
    Dim isRegistered As Boolean

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal totalMicroseconds As LongLong", methodName, "Elementals")
    End If

    Dim validation As String
    Call ValidateNumeric(Array(totalMicroseconds), "LongLong", Array(CLngLng(0)), Array(CLngLng("9223372036854775807")), "totalMicroseconds", validation)

    If validation <> "" Then Call LogOnFailure(methodName, validation, totalMicroseconds)

    Const microsecondsPerHour As LongLong = 3600000000^
    Const microsecondsPerMinute As LongLong = 60000000^
    Const microsecondsPerSecond As LongLong = 1000000^

    Dim remainingMicroseconds As LongLong
    Dim hours As LongLong
    Dim minutes As LongLong
    Dim seconds As LongLong
    Dim microseconds As LongLong
    Dim hoursText As String

    remainingMicroseconds = totalMicroseconds

    hours = remainingMicroseconds \ microsecondsPerHour
    remainingMicroseconds = remainingMicroseconds - (hours * microsecondsPerHour)

    minutes = remainingMicroseconds \ microsecondsPerMinute
    remainingMicroseconds = remainingMicroseconds - (minutes * microsecondsPerMinute)

    seconds = remainingMicroseconds \ microsecondsPerSecond
    microseconds = remainingMicroseconds - (seconds * microsecondsPerSecond)

    If hours < 10^ Then
        hoursText = "0" & CStr(hours)
    Else
        hoursText = CStr(hours)
    End If

    ConvertMicrosecondsToDuration = hoursText & ":" & Right$("00" & CStr(minutes), 2) & ":" & Right$("00" & CStr(seconds), 2) & "." & Right$("000000" & CStr(microseconds), 6)
End Function

Function FindColumnLetterOnWorksheet(ByVal columnName As String, ByVal worksheetName As String) As String
    Const methodName As String = "FindColumnLetterOnWorksheet"
    Dim isRegistered As Boolean

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal columnName As String, ByVal worksheetName As String", methodName, "Elementals")
    End If

    Dim validation As String
    Call ValidateColumnOnWorksheet(columnName, "columnName", worksheetName, "worksheetName", validation)

    If validation <> "" Then Call LogOnFailure(methodName, validation, """" & columnName & """" & ", " & """" & worksheetName & """")

    Dim worksheet As Worksheet
    Dim headerSearchRange As Range
    Dim foundHeaderCell As Range

    Set worksheet = mainWorkbook.Worksheets(worksheetName)
    Set headerSearchRange = worksheet.Rows(1)
    Set foundHeaderCell = headerSearchRange.Find(What:=columnName, LookIn:=xlValues, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:=xlNext, MatchCase:=False)

    FindColumnLetterOnWorksheet = Split(foundHeaderCell.Address, "$")(1)
End Function

Function GetFileSizeInBytes(ByVal filePath As String) As LongLong
    Const methodName As String = "GetFileSizeInBytes"
    Dim isRegistered As Boolean

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal filePath As String", methodName, "Elementals")
    End If

    Dim validation As String
    Call ValidateFilePath(filePath, "filePath", validation)

    If validation <> "" Then Call LogOnFailure(methodName, validation, """" & filePath & """")

    Const GENERIC_READ As Long = &H80000000
    Const FILE_SHARE_READ As Long = 1
    Const FILE_SHARE_WRITE As Long = 2
    Const OPEN_EXISTING As Long = 3
    Const FILE_ATTRIBUTE_NORMAL As Long = &H80
    Const INVALID_HANDLE_VALUE As LongPtr = -1

    Dim fileHandle As LongPtr
    Dim rawFileSize As LongLong
    Dim sizeWasRetrieved As Long

    fileHandle = CreateFileW(StrPtr(filePath), GENERIC_READ, FILE_SHARE_READ Or FILE_SHARE_WRITE, 0, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, 0)

    If fileHandle = INVALID_HANDLE_VALUE Then Call LogOnFailure(methodName, "Unable to open the file.", """" & filePath & """")

    sizeWasRetrieved = GetFileSizeEx(fileHandle, rawFileSize)
    Call CloseHandle(fileHandle)

    If sizeWasRetrieved = 0 Then Call LogOnFailure(methodName, "Unable to read the size of the file.", """" & filePath & """")

    GetFileSizeInBytes = rawFileSize
End Function

Function GetValuesFromColumnOnWorksheet(ByVal columnName As String, ByVal worksheetName As String) As Variant
    Const methodName As String = "GetValuesFromColumnOnWorksheet"
    Dim isRegistered As Boolean

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal columnName As String, ByVal worksheetName As String", methodName, "Elementals")
    End If

    Dim validation As String
    Call ValidateColumnOnWorksheet(columnName, "columnName", worksheetName, "worksheetName", validation)

    If validation <> "" Then Call LogOnFailure(methodName, validation, """" & columnName & """" & ", " & """" & worksheetName & """")

    Dim worksheet As Worksheet
    Dim columnLetter As String
    Dim lastUsedRowNumber As Long
    Dim rowCount As Long
    Dim columnDataRange As Range
    Dim hasFormulaState As Variant
    Dim hasActiveFormula As Boolean
    Dim firstFormulaRowNumber As Long
    Dim rawColumnValues As Variant
    Dim temporarySingleCellValues(1 To 1, 1 To 1) As Variant
    Dim columnValues() As String
    Dim rowIndex As Long
    Dim currentCellValue As Variant

    Set worksheet = mainWorkbook.Worksheets(worksheetName)
    columnLetter = FindColumnLetterOnWorksheet(columnName, worksheetName)
    lastUsedRowNumber = LastUsedRowNumberOnWorksheet(worksheetName)

    If lastUsedRowNumber < 2 Then
        GetValuesFromColumnOnWorksheet = Split(vbNullString)
        Exit Function
    End If

    rowCount = lastUsedRowNumber - 1
    Set columnDataRange = worksheet.Range(columnLetter & "2:" & columnLetter & lastUsedRowNumber)

    hasFormulaState = columnDataRange.HasFormula
    If IsNull(hasFormulaState) = True Then
        hasActiveFormula = True
    ElseIf hasFormulaState = True Then
        hasActiveFormula = True
    End If

    If hasActiveFormula = True Then
        If rowCount = 1 Then
            firstFormulaRowNumber = 2
        Else
            On Error Resume Next
            firstFormulaRowNumber = columnDataRange.SpecialCells(xlCellTypeFormulas).Cells(1, 1).Row
            On Error GoTo 0

            If firstFormulaRowNumber = 0 Then
                For rowIndex = 1 To rowCount
                    If columnDataRange.Cells(rowIndex, 1).HasFormula = True Then
                        firstFormulaRowNumber = rowIndex + 1
                        Exit For
                    End If
                Next rowIndex
            End If
        End If

        If firstFormulaRowNumber > 0 Then
            Call LogOnFailure(methodName, "Row " & CStr(firstFormulaRowNumber) & " contains an active formula.", """" & columnName & """" & ", " & """" & worksheetName & """")
        Else
            Call LogOnFailure(methodName, "Column contains an active formula.", """" & columnName & """" & ", " & """" & worksheetName & """")
        End If
    End If

    rawColumnValues = columnDataRange.Value
    If IsArray(rawColumnValues) = False Then
        temporarySingleCellValues(1, 1) = rawColumnValues
        rawColumnValues = temporarySingleCellValues
    End If

    ReDim columnValues(0 To rowCount - 1)

    For rowIndex = 1 To rowCount
        currentCellValue = rawColumnValues(rowIndex, 1)

        If IsError(currentCellValue) = True Then
            Select Case currentCellValue
                Case CVErr(xlErrNull)
                    columnValues(rowIndex - 1) = "#NULL!"
                Case CVErr(xlErrDiv0)
                    columnValues(rowIndex - 1) = "#DIV/0!"
                Case CVErr(xlErrValue)
                    columnValues(rowIndex - 1) = "#VALUE!"
                Case CVErr(xlErrRef)
                    columnValues(rowIndex - 1) = "#REF!"
                Case CVErr(xlErrName)
                    columnValues(rowIndex - 1) = "#NAME?"
                Case CVErr(xlErrNum)
                    columnValues(rowIndex - 1) = "#NUM!"
                Case CVErr(xlErrNA)
                    columnValues(rowIndex - 1) = "#N/A"
                Case CVErr(2043)
                    columnValues(rowIndex - 1) = "#GETTING_DATA"
                Case CVErr(2045)
                    columnValues(rowIndex - 1) = "#SPILL!"
                Case CVErr(2046)
                    columnValues(rowIndex - 1) = "#CONNECT!"
                Case CVErr(2047)
                    columnValues(rowIndex - 1) = "#BLOCKED!"
                Case CVErr(2048)
                    columnValues(rowIndex - 1) = "#UNKNOWN!"
                Case CVErr(2049)
                    columnValues(rowIndex - 1) = "#FIELD!"
                Case CVErr(2050)
                    columnValues(rowIndex - 1) = "#CALC!"
                Case Else
                    columnValues(rowIndex - 1) = worksheet.Range(columnLetter & CStr(rowIndex + 1)).Text
            End Select
        ElseIf IsEmpty(currentCellValue) = True Or IsNull(currentCellValue) = True Then
            columnValues(rowIndex - 1) = vbNullString
        ElseIf VarType(currentCellValue) = vbBoolean Then
            columnValues(rowIndex - 1) = IIf(currentCellValue, "TRUE", "FALSE")
        Else
            columnValues(rowIndex - 1) = CStr(currentCellValue)
        End If
    Next rowIndex

    GetValuesFromColumnOnWorksheet = columnValues
End Function

Function LastUsedColumnLetterOnWorksheet(ByVal worksheetName As String) As String
    Const methodName As String = "LastUsedColumnLetterOnWorksheet"
    Dim isRegistered As Boolean

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal worksheetName As String", methodName, "Elementals")
    End If

    Dim validation As String
    Call ValidateWorksheet(worksheetName, "worksheetName", validation)

    If validation <> "" Then Call LogOnFailure(methodName, validation, """" & worksheetName & """")

    Dim worksheet As Worksheet
    Dim lastUsedColumnNumber As Long
    Dim workingColumnNumber As Long
    Dim resultingColumnLetter As String

    Set worksheet = mainWorkbook.Worksheets(worksheetName)

    If IsEmpty(worksheet.Cells(1, maximumNumberOfColumnsInWorksheet).Value) = False Then
        lastUsedColumnNumber = maximumNumberOfColumnsInWorksheet
    Else
        lastUsedColumnNumber = worksheet.Cells(1, maximumNumberOfColumnsInWorksheet).End(xlToLeft).Column
    End If

    workingColumnNumber = lastUsedColumnNumber
    Do While workingColumnNumber > 0
        workingColumnNumber = workingColumnNumber - 1
        resultingColumnLetter = Chr$(65 + (workingColumnNumber Mod 26)) & resultingColumnLetter
        workingColumnNumber = workingColumnNumber \ 26
    Loop

    LastUsedColumnLetterOnWorksheet = resultingColumnLetter
End Function

Function LastUsedRowNumberOnWorksheet(ByVal worksheetName As String) As Long
    Const methodName As String = "LastUsedRowNumberOnWorksheet"
    Dim isRegistered As Boolean

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal worksheetName As String", methodName, "Elementals")
    End If

    Dim validation As String
    Call ValidateWorksheet(worksheetName, "worksheetName", validation)

    If validation <> "" Then Call LogOnFailure(methodName, validation, """" & worksheetName & """")

    Dim worksheet As Worksheet
    Dim lastUsedRowNumber As Long

    Set worksheet = mainWorkbook.Worksheets(worksheetName)

    If IsEmpty(worksheet.Cells(maximumNumberOfRowsInWorksheet, 1).Value) = False Then
        lastUsedRowNumber = maximumNumberOfRowsInWorksheet
    Else
        lastUsedRowNumber = worksheet.Cells(maximumNumberOfRowsInWorksheet, 1).End(xlUp).Row
    End If

    LastUsedRowNumberOnWorksheet = lastUsedRowNumber
End Function

' Functions: Elementals, Formulas '

Function AdjacentRange(ByVal columnName As String, ByVal worksheetName As String) As String
    Const methodName As String = "AdjacentRange"
    Dim isRegistered As Boolean

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal columnName As String, ByVal worksheetName As String", methodName, "Elementals")
    End If

    Dim validation As String
    Call ValidateColumnOnWorksheet(columnName, "columnName", worksheetName, "worksheetName", validation)

    If validation <> "" Then Call LogOnFailure(methodName, validation, """" & columnName & """" & ", " & """" & worksheetName & """")

    Dim columnLetter As String

    columnLetter = FindColumnLetterOnWorksheet(columnName, worksheetName)

    AdjacentRange = columnLetter & "1:" & columnLetter & "3"
End Function

Function ContainsCriteria(ByVal columnName As String, ByVal worksheetName As String) As String
    Const methodName As String = "ContainsCriteria"
    Dim isRegistered As Boolean

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal columnName As String, ByVal worksheetName As String", methodName, "Elementals")
    End If

    Dim validation As String
    Call ValidateColumnOnWorksheet(columnName, "columnName", worksheetName, "worksheetName", validation)

    If validation <> "" Then Call LogOnFailure(methodName, validation, """" & columnName & """" & ", " & """" & worksheetName & """")

    Dim columnLetter As String

    columnLetter = FindColumnLetterOnWorksheet(columnName, worksheetName)

    ContainsCriteria = """*;"" & " & columnLetter & "2 & "";*"""
End Function

Function DataRange(ByVal columnName As String, ByVal worksheetName As String) As String
    Const methodName As String = "DataRange"
    Dim isRegistered As Boolean

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal columnName As String, ByVal worksheetName As String", methodName, "Elementals")
    End If

    Dim validation As String
    Call ValidateColumnOnWorksheet(columnName, "columnName", worksheetName, "worksheetName", validation)

    If validation <> "" Then Call LogOnFailure(methodName, validation, """" & columnName & """" & ", " & """" & worksheetName & """")

    Dim columnLetter As String
    Dim lastUsedRowNumber As Long

    columnLetter = FindColumnLetterOnWorksheet(columnName, worksheetName)
    lastUsedRowNumber = LastUsedRowNumberOnWorksheet(worksheetName)

    DataRange = "'" & Replace(worksheetName, "'", "''") & "'!" & columnLetter & "$2:" & columnLetter & "$" & lastUsedRowNumber
End Function

Function StartCell(ByVal columnName As String, ByVal worksheetName As String) As String
    Const methodName As String = "StartCell"
    Dim isRegistered As Boolean

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal columnName As String, ByVal worksheetName As String", methodName, "Elementals")
    End If

    Dim validation As String
    Call ValidateColumnOnWorksheet(columnName, "columnName", worksheetName, "worksheetName", validation)

    If validation <> "" Then Call LogOnFailure(methodName, validation, """" & columnName & """" & ", " & """" & worksheetName & """")

    Dim columnLetter As String

    columnLetter = FindColumnLetterOnWorksheet(columnName, worksheetName)

    StartCell = columnLetter & "2"
End Function

' Helpers: Elementals '

Private Sub ApplyBoldBeforeFirstColon(ByVal targetCells As Range)
    Dim currentCell As Range
    Dim firstColonPosition As Long

    For Each currentCell In targetCells.Cells
        If currentCell.MergeCells = False Or currentCell.Address = currentCell.MergeArea.Cells(1, 1).Address Then
            firstColonPosition = InStr(currentCell.Text, ":")
            currentCell.Font.Bold = False
            currentCell.Characters(Start:=1, Length:=firstColonPosition - 1).Font.Bold = True
        End If
    Next currentCell
End Sub

Private Sub ApplyConsolasAfterFirstColonAndSpace(ByVal targetCells As Range)
    Dim currentCell As Range
    Dim firstColonPosition As Long

    For Each currentCell In targetCells.Cells
        If currentCell.MergeCells = False Or currentCell.Address = currentCell.MergeArea.Cells(1, 1).Address Then
            firstColonPosition = InStr(currentCell.Text, ":")
            currentCell.Characters(Start:=firstColonPosition + 2).Font.Name = "Consolas"
        End If
    Next currentCell
End Sub

Private Sub CaptureQpcAndUtcTimestamp(ByRef qpcMidpoint As LongLong, ByRef utcTimestamp As String)
    Dim qpcPre As LongLong
    Dim qpcPost As LongLong
    Dim preciseFileTimeValue As LongLong
    Dim systemTime As SystemTimeStructure
    Dim microseconds As LongLong

    Call QueryPerformanceCounter(qpcPre)
    Call GetSystemTimePreciseAsFileTime(preciseFileTimeValue)
    Call QueryPerformanceCounter(qpcPost)

    qpcMidpoint = qpcPre + (qpcPost - qpcPre) \ 2

    Call FileTimeToSystemTime(preciseFileTimeValue, systemTime)
    microseconds = (preciseFileTimeValue \ 10) Mod 1000000

    utcTimestamp = Format$(systemTime.year, "0000") & "-" & Format$(systemTime.month, "00") & "-" & Format$(systemTime.day, "00") & " " & _
        Format$(systemTime.hour, "00") & ":" & Format$(systemTime.minute, "00") & ":" & Format$(systemTime.second, "00") & "." & Format$(microseconds, "000000")
End Sub

' ************ '
' Formatting   '
' ************ '

Sub ApplyCellStyleToColumnOnWorksheet(ByVal cellStyle As String, ByVal columnName As String, ByVal worksheetName As String) ' Repeat Support: columnName, worksheetName, columnName + worksheetName. '
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "ApplyCellStyleToColumnOnWorksheet"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    Dim columnNames As Variant
    Dim worksheetNames As Variant
    Dim columnNamesHasMultipleValues As Boolean
    Dim worksheetNamesHasMultipleValues As Boolean

    If Len(columnName) <> 0 And InStr(1, columnName, delimiter, vbBinaryCompare) > 0 Then
        columnNames = ParseMethodArgumentsIntoValues(columnName)
        If LBound(columnNames) < UBound(columnNames) Then columnNamesHasMultipleValues = True
    End If

    If Len(worksheetName) <> 0 And InStr(1, worksheetName, delimiter, vbBinaryCompare) > 0 Then
        worksheetNames = ParseMethodArgumentsIntoValues(worksheetName)
        If LBound(worksheetNames) < UBound(worksheetNames) Then worksheetNamesHasMultipleValues = True
    End If

    If columnNamesHasMultipleValues = True Or worksheetNamesHasMultipleValues = True Then
        If methodRegistry.Exists("Repeat" & methodName) = True Then If methodRegistry("Repeat" & methodName).Exists("Registered") = True Then isRegistered = True
        If isRegistered = False Then
            Call RegisterMethod("ByVal cellStyle As String, ByVal columnNames As String, ByVal worksheetNames As String", "Repeat" & methodName, "Repetition")
        End If

        Call LogStart("Repeat" & methodName, qpcReading, operationTrace, """" & cellStyle & """" & ", " & """" & columnName & """" & ", " & """" & worksheetName & """")

        Dim columnNameIndex As Long
        Dim worksheetNameIndex As Long

        If columnNamesHasMultipleValues = True And worksheetNamesHasMultipleValues = True Then
            For columnNameIndex = LBound(columnNames) To UBound(columnNames)
                For worksheetNameIndex = LBound(worksheetNames) To UBound(worksheetNames)
                    columnName = columnNames(columnNameIndex)
                    worksheetName = worksheetNames(worksheetNameIndex)

                    Call ApplyCellStyleToColumnOnWorksheet(cellStyle, columnName, worksheetName)
                Next worksheetNameIndex
            Next columnNameIndex
        ElseIf columnNamesHasMultipleValues = True And worksheetNamesHasMultipleValues = False Then
            For columnNameIndex = LBound(columnNames) To UBound(columnNames)
                columnName = columnNames(columnNameIndex)

                Call ApplyCellStyleToColumnOnWorksheet(cellStyle, columnName, worksheetName)
            Next columnNameIndex
        ElseIf columnNamesHasMultipleValues = False And worksheetNamesHasMultipleValues = True Then
            For worksheetNameIndex = LBound(worksheetNames) To UBound(worksheetNames)
                worksheetName = worksheetNames(worksheetNameIndex)

                Call ApplyCellStyleToColumnOnWorksheet(cellStyle, columnName, worksheetName)
            Next worksheetNameIndex
        End If

        Call LogCompleted(operationTrace)
        Exit Sub
    End If

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal cellStyle As String, ByVal columnName As String, ByVal worksheetName As String", methodName, "Formatting")
    End If

    If Len(columnName) >= 3 And InStr(1, columnName, delimiter, vbBinaryCompare) > 0 And Left$(columnName, 1) = """" And Right$(columnName, 1) = """" Then
        columnName = Mid$(columnName, 2, Len(columnName) - 2)
    End If

    If Len(worksheetName) >= 3 And InStr(1, worksheetName, delimiter, vbBinaryCompare) > 0 And Left$(worksheetName, 1) = """" And Right$(worksheetName, 1) = """" Then
        worksheetName = Mid$(worksheetName, 2, Len(worksheetName) - 2)
    End If

    Dim validation As String
    Call ValidateCellStyle(cellStyle, "cellStyle", validation)
    Call ValidateColumnOnWorksheet(columnName, "columnName", worksheetName, "worksheetName", validation)

    Call LogStart(methodName, qpcReading, operationTrace, """" & cellStyle & """" & ", " & """" & columnName & """" & ", " & """" & worksheetName & """", validation)

    Dim worksheet As Worksheet

    Set worksheet = mainWorkbook.Worksheets(worksheetName)

    If CellStyleExists(cellStyle) = False And cellStyles.Exists(cellStyle) = True Then
        cellStyle = cellStyles(cellStyle)
    End If

    Dim columnLetter As String
    Dim lastUsedRowNumber As Long

    columnLetter = FindColumnLetterOnWorksheet(columnName, worksheetName)
    lastUsedRowNumber = LastUsedRowNumberOnWorksheet(worksheetName)

    With worksheet.Range(columnLetter & "2:" & columnLetter & lastUsedRowNumber)
        .Style = cellStyle
        .Value = .Value
    End With

    If lastUsedRowNumber <> maximumNumberOfRowsInWorksheet Then
        With worksheet.Range(columnLetter & (lastUsedRowNumber + 1) & ":" & columnLetter & maximumNumberOfRowsInWorksheet)
            .Style = cellStyle
        End With
    End If

    Call LogCompleted(operationTrace)
End Sub

Sub ColorWorksheet(ByVal colorName As String, ByRef colorDictionary As Object, ByVal colorDictionaryVariableName As String, ByVal worksheetName As String) ' Repeat Support: worksheetName. '
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "ColorWorksheet"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    Dim worksheetNames As Variant
    Dim worksheetNamesHasMultipleValues As Boolean

    If Len(worksheetName) <> 0 And InStr(1, worksheetName, delimiter, vbBinaryCompare) > 0 Then
        worksheetNames = ParseMethodArgumentsIntoValues(worksheetName)
        If LBound(worksheetNames) < UBound(worksheetNames) Then worksheetNamesHasMultipleValues = True
    End If

    If worksheetNamesHasMultipleValues = True Then
        If methodRegistry.Exists("Repeat" & methodName) = True Then If methodRegistry("Repeat" & methodName).Exists("Registered") = True Then isRegistered = True
        If isRegistered = False Then
            Call RegisterMethod("ByVal colorName As String, Withheld ByRef colorDictionary As Object, ByVal colorDictionaryVariableName As String, ByVal worksheetName As String", "Repeat" & methodName, "Repetition")
        End If

        Call LogStart("Repeat" & methodName, qpcReading, operationTrace, """" & colorName & """" & ", " & """" & colorDictionaryVariableName & """" & ", " & """" & worksheetName & """")

        Dim worksheetNameIndex As Long

        For worksheetNameIndex = LBound(worksheetNames) To UBound(worksheetNames)
            worksheetName = worksheetNames(worksheetNameIndex)

            Call ColorWorksheet(colorName, colorDictionary, colorDictionaryVariableName, worksheetName)
        Next worksheetNameIndex

        Call LogCompleted(operationTrace)
        Exit Sub
    End If

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal colorName As String, Withheld ByRef colorDictionary As Object, ByVal colorDictionaryVariableName As String, ByVal worksheetName As String, Context hex As String", methodName, "Formatting")
    End If

    If Len(worksheetName) >= 3 And InStr(1, worksheetName, delimiter, vbBinaryCompare) > 0 And Left$(worksheetName, 1) = """" And Right$(worksheetName, 1) = """" Then
        worksheetName = Mid$(worksheetName, 2, Len(worksheetName) - 2)
    End If

    Dim validation As String
    Call ValidateRequiredText(colorName, "colorName", validation, 1)
    Call ValidateRequiredText(colorDictionaryVariableName, "colorDictionaryVariableName", validation, 1, 255)
    Call ValidateWorksheet(worksheetName, "worksheetName", validation)

    Call LogStart(methodName, qpcReading, operationTrace, """" & colorName & """" & ", " & """" & colorDictionaryVariableName & """" & ", " & """" & worksheetName & """" & ", " & """""", validation)

    Dim worksheet As Worksheet
    Dim hex As String
    Dim color As Long

    Set worksheet = mainWorkbook.Worksheets(worksheetName)

    If TypeName(colorDictionary) <> "Dictionary" Then
        Call LogFailed(operationTrace, "Passed in colorDictionary isn't a dictionary as expected.")
    End If

    If colorDictionary.Exists(colorName) = False Then
        Call LogFailed(operationTrace, "Color not found in colorDictionary.")
    End If

    On Error GoTo ColorWorksheetError
    hex = colorDictionary(colorName)("Hex")
    color = colorDictionary(colorName)("Long")
    worksheet.Tab.Color = color
    On Error GoTo 0

    Dim logArgumentsCell As Range
    Dim logArgumentsCellValue As String

    Set logArgumentsCell = logWorksheet.Cells(operationTrace.operationSequenceNumber, 2)
    logArgumentsCellValue = logArgumentsCell.Value

    logArgumentsCell.Value = Left$(logArgumentsCellValue, Len(logArgumentsCellValue) - 1) & hex & """"
    logArgumentsCell.Characters(Start:=Len(logArgumentsCell.Value) - 7, Length:=7).Font.Color = color

    Call LogCompleted(operationTrace)
    Exit Sub
ColorWorksheetError:
    Call LogFailed(operationTrace, "Error " & Err.Number & ": " & Err.Description)
End Sub

Sub CreateColorDictionaryFromColumnsOnWorksheet(ByRef colorDictionary As Object, ByVal colorDictionaryVariableName As String, ByVal colorColumnName As String, ByVal hexColumnName As String, ByVal worksheetName As String)
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "CreateColorDictionaryFromColumnsOnWorksheet"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("Withheld ByRef colorDictionary As Object, ByVal colorDictionaryVariableName As String, ByVal colorColumnName As String, ByVal hexColumnName As String, ByVal worksheetName As String", methodName, "Formatting")
    End If

    Dim validation As String
    Call ValidateRequiredText(colorDictionaryVariableName, "colorDictionaryVariableName", validation, 1, 255)
    Call ValidateColumnOnWorksheet(colorColumnName, "colorColumnName", worksheetName, "worksheetName", validation)
    Call ValidateColumnOnWorksheet(hexColumnName, "hexColumnName", worksheetName, "worksheetName", validation)

    Call LogStart(methodName, qpcReading, operationTrace, """" & colorDictionaryVariableName & """" & ", " & """" & colorColumnName & """" & ", " & """" & hexColumnName & """" & ", " & """" & worksheetName & """", validation)

    If colorDictionary Is Nothing = False Then
        Call LogFailed(operationTrace, "Passed in colorDictionary is already assigned, unable to proceed.")
    End If

    Dim worksheet As Worksheet
    Dim lastUsedRowNumber As Long
    Dim colorColumnLetter As String
    Dim hexColumnLetter As String
    Dim colorDataRange As Range
    Dim hexDataRange As Range
    Dim colorValues As Variant
    Dim hexValues As Variant

    Set worksheet = mainWorkbook.Worksheets(worksheetName)
    lastUsedRowNumber = LastUsedRowNumberOnWorksheet(worksheetName)
    colorColumnLetter = FindColumnLetterOnWorksheet(colorColumnName, worksheetName)
    hexColumnLetter = FindColumnLetterOnWorksheet(hexColumnName, worksheetName)

    If lastUsedRowNumber = 1 Then
        Call LogFailed(operationTrace, "No data available in worksheet.")
    End If

    Set colorDataRange = worksheet.Range(colorColumnLetter & "2:" & colorColumnLetter & lastUsedRowNumber)
    Set hexDataRange = worksheet.Range(hexColumnLetter & "2:" & hexColumnLetter & lastUsedRowNumber)

    colorValues = colorDataRange.Value
    hexValues = hexDataRange.Value

    If IsArray(colorValues) = False Then
        Dim colorValuesWrapped(1 To 1, 1 To 1) As Variant
        colorValuesWrapped(1, 1) = colorValues
        colorValues = colorValuesWrapped
    End If

    If IsArray(hexValues) = False Then
        Dim hexValuesWrapped(1 To 1, 1 To 1) As Variant
        hexValuesWrapped(1, 1) = hexValues
        hexValues = hexValuesWrapped
    End If

    Set colorDictionary = CreateObject("Scripting.Dictionary")
    colorDictionary.CompareMode = vbTextCompare

    Dim rowIndex As Long
    For rowIndex = 1 To UBound(colorValues, 1)
        Dim colorLabel As String
        Dim hexadecimalColor As String

        colorLabel = CStr(colorValues(rowIndex, 1))
        hexadecimalColor = CStr(hexValues(rowIndex, 1))

        If Len(colorLabel) = 0 And Len(hexadecimalColor) = 0 Then
            ' Sheet last row is below these columns. '
        ElseIf Len(colorLabel) = 0 Then
            Call LogFailed(operationTrace, "Row " & CStr(rowIndex + 1) & " Color is missing data.")
        ElseIf Len(hexadecimalColor) = 0 Then
            Call LogFailed(operationTrace, "Row " & CStr(rowIndex + 1) & " Hex is missing data.")
        ElseIf Left$(colorLabel, 1) = " " Then
            Call LogFailed(operationTrace, "Row " & CStr(rowIndex + 1) & " Color starts with a space.")
        ElseIf Right$(colorLabel, 1) = " " Then
            Call LogFailed(operationTrace, "Row " & CStr(rowIndex + 1) & " Color ends with a space.")
        Else
            Dim redComponent As Long
            Dim greenComponent As Long
            Dim blueComponent As Long
            Dim excelColorValue As Long
            Dim colorDefinition As Object

            Call ValidateHexColor(hexadecimalColor, "hexadecimalColor", validation)

            If Len(validation) > 0 Then
                validation = Replace(validation, "Parameter """, "Variable """)
                Call LogFailed(operationTrace, validation)
            End If

            If colorDictionary.Exists(colorLabel) = True Then
                Call LogFailed(operationTrace, "Duplicate color label """ & colorLabel & """.")
            End If

            redComponent = CLng("&H" & Mid$(hexadecimalColor, 2, 2))
            greenComponent = CLng("&H" & Mid$(hexadecimalColor, 4, 2))
            blueComponent = CLng("&H" & Mid$(hexadecimalColor, 6, 2))
            excelColorValue = RGB(redComponent, greenComponent, blueComponent)

            Set colorDefinition = CreateObject("Scripting.Dictionary")
            colorDefinition.CompareMode = vbTextCompare
            colorDefinition("Hex") = UCase$(hexadecimalColor)
            colorDefinition("Long") = excelColorValue
            colorDefinition("Red") = redComponent
            colorDefinition("Green") = greenComponent
            colorDefinition("Blue") = blueComponent

            Set colorDictionary(colorLabel) = colorDefinition
        End If
    Next rowIndex

    If colorDictionary.Count = 0 Then
        Call LogFailed(operationTrace, "No color rows were loaded.")
    End If

    Call LogCompleted(operationTrace)
End Sub

Sub FormatCoreWorksheet(ByVal worksheetName As String)
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "FormatCoreWorksheet"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal worksheetName As String", methodName, "Formatting")
    End If

    Dim validation As String
    Call ValidateWorksheet(worksheetName, "worksheetName", validation)
    Call ValidateWhitelist(worksheetName, "worksheetName", Array("About", "Log", "Run Status"), validation)

    Call LogStart(methodName, qpcReading, operationTrace, """" & worksheetName & """", validation)

    Dim worksheet As Worksheet

    Set worksheet = mainWorkbook.Worksheets(worksheetName)

    If worksheetName = "About" Then
        With worksheet
            .Cells.RowHeight = 16.5
            .Rows("1:4").RowHeight = 33.0
            .Columns("A:B").ColumnWidth = 67.29
            .Columns("C").ColumnWidth = 31.29

            .Range("A1:C1").WrapText = True
            .Range("B2:C2").WrapText = True
            .Range("A3:C4").WrapText = True

            .Range("B3:B4").VerticalAlignment = xlTop

            .Range("A1:C4").Font.Name = "Tahoma"
            .Range("A1:C4").Font.Size = 8
            .Range("A1:B2").Font.Size = 12

            .Range("ReportName").Font.Bold = True
            .Range("TemplateVersion").Font.Bold = True

            Call ApplyBoldBeforeFirstColon(Union(.Range("FoundationCheckpoints"), .Range("AugmentationCheckpoints"), .Range("DependenciesList"), .Range("CreationDate"), .Range("EditionName"), .Range("TotalDuration"), .Range("LogSummary")))
        End With
    End If

    If worksheetName = "Log" Then
        With worksheet
            If .Cells.RowHeight <> 16.5 Or _
            .Rows("1:1").RowHeight <> 49.5 Or _
            .AutoFilterMode <> True Then
                Call NormalizeLayoutOnWorksheet("Log")
                Call SetFrozenPanesOnWorksheet(1, 0, "Log")
            End If

            If .Columns("A").ColumnWidth <> 50.14 Or .Columns("B").ColumnWidth <> 74.14 Or .Columns("C").ColumnWidth <> 6.14 Or .Columns("D").ColumnWidth <> 10.43 Or .Columns("E").ColumnWidth <> 8.71 Or .Columns("F").ColumnWidth <> 10.43 Then
                .Columns("A").ColumnWidth = 50.14
                .Columns("B").ColumnWidth = 74.14
                .Columns("C").ColumnWidth = 6.14
                .Columns("D").ColumnWidth = 10.43
                .Columns("E").ColumnWidth = 8.71
                .Columns("F").ColumnWidth = 10.43
            End If
        End With

        If worksheet.Range("C2").Style <> "Integer" Then
            Call ApplyCellStyleToColumnOnWorksheet("Integer", "Depth", "Log")
        End If

        If worksheet.Range("D2").Style <> "Integer" Then
            Call ApplyCellStyleToColumnOnWorksheet("Integer", "Elapsed", "Log")
        End If

        If worksheet.Range("E2").Style <> "Integer" Then
            Call ApplyCellStyleToColumnOnWorksheet("Integer", "Duration", "Log")
        End If
    End If

    If worksheetName = "Run Status" Then
        With worksheet
            .Cells.Font.Name = "Segoe UI"
            .Cells.Font.Size = 10
            .Cells.RowHeight = 16.5
            .Cells.HorizontalAlignment = xlCenter
            .Range("A1:A28").HorizontalAlignment = xlLeft
            .Columns("A").ColumnWidth = 74.71
            .Columns("B:E").ColumnWidth = 22.43

            .Range("A4:A8").VerticalAlignment = xlTop
            .Range("A1:A12").WrapText = True

            Call ApplyBoldBeforeFirstColon(.Range("A1:A28"))
            Call ApplyConsolasAfterFirstColonAndSpace(Union(.Range("A20"), .Range("A23:A25"), .Range("A27")))

            .Range("A8").Characters(Start:=InStrRev(.Range("A8").Value, " ") + 1).Font.Name = "Consolas"
            Union(.Range("C11"), .Range("C12"), .Range("C17"), .Range("C20"), .Range("C23"), .Range("E4"), .Range("E13"), .Range("E17")).Style = "Integer"
            With Union(.Range("B1"), .Range("B10"), .Range("B14"), .Range("B24"), .Range("D1"), .Range("D19"), .Range("D22"))
                    .Font.Bold = True
                    .Font.Name = "Segoe UI"
                    .Font.Size = 12
            End With
        End With
    End If

    Call LogCompleted(operationTrace)
End Sub

Sub NormalizeLayoutOnWorksheet(ByVal worksheetName As String) ' Repeat Support: worksheetName. '
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "NormalizeLayoutOnWorksheet"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    Dim worksheetNames As Variant
    Dim worksheetNamesHasMultipleValues As Boolean

    If Len(worksheetName) <> 0 And InStr(1, worksheetName, delimiter, vbBinaryCompare) > 0 Then
        worksheetNames = ParseMethodArgumentsIntoValues(worksheetName)
        If LBound(worksheetNames) < UBound(worksheetNames) Then worksheetNamesHasMultipleValues = True
    End If

    If worksheetNamesHasMultipleValues = True Then
        If methodRegistry.Exists("Repeat" & methodName) = True Then If methodRegistry("Repeat" & methodName).Exists("Registered") = True Then isRegistered = True
        If isRegistered = False Then
            Call RegisterMethod("ByVal worksheetNames As String", "Repeat" & methodName, "Repetition")
        End If

        Call LogStart("Repeat" & methodName, qpcReading, operationTrace, """" & worksheetName & """")

        Dim worksheetNameIndex As Long

        For worksheetNameIndex = LBound(worksheetNames) To UBound(worksheetNames)
            worksheetName = worksheetNames(worksheetNameIndex)

            Call NormalizeLayoutOnWorksheet(worksheetName)
        Next worksheetNameIndex

        Call LogCompleted(operationTrace)
        Exit Sub
    End If

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal worksheetName As String", methodName, "Formatting")

        Call ConfigureMethodSetting(methodName, "Apply Auto Filter", 1, 0, 1)
        Call ConfigureMethodSetting(methodName, "Header Style", 1, 0, 1)
    End If

    If Len(worksheetName) >= 3 And InStr(1, worksheetName, delimiter, vbBinaryCompare) > 0 And Left$(worksheetName, 1) = """" And Right$(worksheetName, 1) = """" Then
        worksheetName = Mid$(worksheetName, 2, Len(worksheetName) - 2)
    End If

    Dim validation As String
    Call ValidateWorksheet(worksheetName, "worksheetName", validation)

    Call LogStart(methodName, qpcReading, operationTrace, """" & worksheetName & """", validation)

    Dim settings As Object
    Dim worksheet As Worksheet
    Dim lastUsedColumnLetter As String

    Set settings = methodRegistry(methodName)("Settings")
    Set worksheet = mainWorkbook.Worksheets(worksheetName)
    lastUsedColumnLetter = LastUsedColumnLetterOnWorksheet(worksheetName)

    With worksheet
        .Cells.RowHeight = 16.5
        .Rows("1:1").RowHeight = 49.5
    End With

    If settings("Apply Auto Filter")("Value") = True Then
        worksheet.AutoFilterMode = False

        If worksheet.Range(lastUsedColumnLetter & "1").Value <> "" Then
            worksheet.Range("A1:" & lastUsedColumnLetter & "1").AutoFilter
        End If
    End If

    If settings("Header Style")("Value") = True Then
        If CellStyleExists("Header") = False Then
            Call LogFailed(operationTrace, "Cell style Header not found.")
        End If

        If worksheet.Range(lastUsedColumnLetter & "1").Value <> "" Then
            With worksheet.Range("A1:" & lastUsedColumnLetter & "1")
                .Style = "Header"
            End With
        End If
    End If

    Call LogCompleted(operationTrace)
End Sub

Sub SetFrozenPanesOnWorksheet(ByVal frozenRowCount As Long, ByVal frozenColumnCount As Long, ByVal worksheetName As String) ' Repeat Support: worksheetName. '
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "SetFrozenPanesOnWorksheet"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    Dim worksheetNames As Variant
    Dim worksheetNamesHasMultipleValues As Boolean

    If Len(worksheetName) <> 0 And InStr(1, worksheetName, delimiter, vbBinaryCompare) > 0 Then
        worksheetNames = ParseMethodArgumentsIntoValues(worksheetName)
        If LBound(worksheetNames) < UBound(worksheetNames) Then worksheetNamesHasMultipleValues = True
    End If

    If worksheetNamesHasMultipleValues = True Then
        If methodRegistry.Exists("Repeat" & methodName) = True Then If methodRegistry("Repeat" & methodName).Exists("Registered") = True Then isRegistered = True
        If isRegistered = False Then
            Call RegisterMethod("ByVal frozenRowCount As Long, ByVal frozenColumnCount As Long, ByVal worksheetNames As String", "Repeat" & methodName, "Repetition")
        End If

        Call LogStart("Repeat" & methodName, qpcReading, operationTrace, frozenRowCount & ", " & frozenColumnCount & ", " & """" & worksheetName & """")

        Dim worksheetNameIndex As Long

        For worksheetNameIndex = LBound(worksheetNames) To UBound(worksheetNames)
            worksheetName = worksheetNames(worksheetNameIndex)

            Call SetFrozenPanesOnWorksheet(frozenRowCount, frozenColumnCount, worksheetName)
        Next worksheetNameIndex

        Call LogCompleted(operationTrace)
        Exit Sub
    End If

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal frozenRowCount As Long, ByVal frozenColumnCount As Long, ByVal worksheetName As String", methodName, "Formatting")
    End If

    If Len(worksheetName) >= 3 And InStr(1, worksheetName, delimiter, vbBinaryCompare) > 0 And Left$(worksheetName, 1) = """" And Right$(worksheetName, 1) = """" Then
        worksheetName = Mid$(worksheetName, 2, Len(worksheetName) - 2)
    End If

    Dim validation As String
    Call ValidateNumeric(Array(frozenRowCount), "Long", Array(CLng(0)), Array(maximumNumberOfRowsInWorksheet - 1), "frozenRowCount", validation)
    Call ValidateNumeric(Array(frozenColumnCount), "Long", Array(CLng(0)), Array(maximumNumberOfColumnsInWorksheet - 1), "frozenColumnCount", validation)
    Call ValidateWorksheet(worksheetName, "worksheetName", validation)

    Call LogStart(methodName, qpcReading, operationTrace, frozenRowCount & ", " & frozenColumnCount & ", " & """" & worksheetName & """", validation)

    Dim worksheet As Worksheet

    Set worksheet = mainWorkbook.Worksheets(worksheetName)

    mainWorkbook.Activate
    worksheet.Activate

    Dim targetWindow As Window
    Set targetWindow = ActiveWindow

    If targetWindow.WindowState = xlMinimized Then
        targetWindow.WindowState = xlNormal
    End If

    targetWindow.ScrollRow = 1
    targetWindow.ScrollColumn = 1

    If targetWindow.View <> xlNormalView Then
        targetWindow.View = xlNormalView
    End If

    If targetWindow.FreezePanes = True Then
        targetWindow.FreezePanes = False

        If targetWindow.Split = True Then
            targetWindow.Split = False
        End If
    End If

    If frozenRowCount > 0 Or frozenColumnCount > 0 Then
        targetWindow.SplitRow = frozenRowCount
        targetWindow.SplitColumn = frozenColumnCount
        targetWindow.FreezePanes = True

        If targetWindow.FreezePanes = False Then
            Call LogFailed(operationTrace, "Freeze Panes wasn't set.")
        End If
    End If

    Call LogCompleted(operationTrace)
End Sub

' Functions: Formatting '

' ************ '
' Logging      '
' ************ '

Sub CreateAboutWorksheet()
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "CreateAboutWorksheet"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("", methodName, "Logging")
    End If

    Call LogStart(methodName, qpcReading, operationTrace, "")

    Dim namedRanges As Object
    Set namedRanges = CreateObject("Scripting.Dictionary")

    namedRanges("ReportDetails")       = NamedRangeExists("ReportDetails")
    namedRanges("TemplateDetails")     = NamedRangeExists("TemplateDetails")
    namedRanges("ProgressionStatus")   = NamedRangeExists("ProgressionStatus")
    namedRanges("AugmentationModules") = NamedRangeExists("AugmentationModules")
    namedRanges("RetrievedDate")       = NamedRangeExists("RetrievedDate")
    namedRanges("ScriptDuration")      = NamedRangeExists("ScriptDuration")

    namedRanges("ReportName")              = NamedRangeExists("ReportName")
    namedRanges("TemplateVersion")         = NamedRangeExists("TemplateVersion")
    namedRanges("FoundationCheckpoints")   = NamedRangeExists("FoundationCheckpoints")
    namedRanges("AugmentationCheckpoints") = NamedRangeExists("AugmentationCheckpoints")
    namedRanges("ReportVision")            = NamedRangeExists("ReportVision")
    namedRanges("DependenciesList")        = NamedRangeExists("DependenciesList")
    namedRanges("CreationDate")            = NamedRangeExists("CreationDate")
    namedRanges("EditionName")             = NamedRangeExists("EditionName")
    namedRanges("TotalDuration")           = NamedRangeExists("TotalDuration")
    namedRanges("LogSummary")              = NamedRangeExists("LogSummary")

    If WorksheetExists("About") = False Then
        If namedRanges("ReportDetails") = True Then mainWorkbook.Names("ReportDetails").Delete
        If namedRanges("TemplateDetails") = True Then mainWorkbook.Names("TemplateDetails").Delete
        If namedRanges("ProgressionStatus") = True Then mainWorkbook.Names("ProgressionStatus").Delete
        If namedRanges("AugmentationModules") = True Then mainWorkbook.Names("AugmentationModules").Delete
        If namedRanges("RetrievedDate") = True Then mainWorkbook.Names("RetrievedDate").Delete
        If namedRanges("ScriptDuration") = True Then mainWorkbook.Names("ScriptDuration").Delete

        If namedRanges("ReportName") = True Then mainWorkbook.Names("ReportName").Delete
        If namedRanges("TemplateVersion") = True Then mainWorkbook.Names("TemplateVersion").Delete
        If namedRanges("FoundationCheckpoints") = True Then mainWorkbook.Names("FoundationCheckpoints").Delete
        If namedRanges("AugmentationCheckpoints") = True Then mainWorkbook.Names("AugmentationCheckpoints").Delete
        If namedRanges("ReportVision") = True Then mainWorkbook.Names("ReportVision").Delete
        If namedRanges("DependenciesList") = True Then mainWorkbook.Names("DependenciesList").Delete
        If namedRanges("CreationDate") = True Then mainWorkbook.Names("CreationDate").Delete
        If namedRanges("EditionName") = True Then mainWorkbook.Names("EditionName").Delete
        If namedRanges("TotalDuration") = True Then mainWorkbook.Names("TotalDuration").Delete
        If namedRanges("LogSummary") = True Then mainWorkbook.Names("LogSummary").Delete

        Set aboutWorksheet = mainWorkbook.Worksheets.Add(Before:=mainWorkbook.Worksheets(mainWorkbook.Worksheets.Count))
        aboutWorksheet.Name = "About"
    Else
        Set aboutWorksheet = mainWorkbook.Worksheets("About")

        If namedRanges("ReportName") = True And namedRanges("TemplateVersion") = True And namedRanges("FoundationCheckpoints") = True And namedRanges("AugmentationCheckpoints") = True And _
        namedRanges("ReportVision") = True And NamedRangeExists("DependenciesList") = True And namedRanges("CreationDate") = True And namedRanges("EditionName") = True And _
        namedRanges("TotalDuration") = True And namedRanges("LogSummary") = True And namedRanges("ReportDetails") = False And namedRanges("TemplateDetails") = False And _
        namedRanges("ProgressionStatus") = False And namedRanges("AugmentationModules") = False And namedRanges("RetrievedDate") = False And namedRanges("ScriptDuration") = False Then

            If aboutWorksheet.Range("TemplateVersion").Value = "Spreadsheet Operations Template (" & templateVersion & ")" Then
                If aboutWorksheet.Visible = xlSheetHidden Then
                    aboutWorksheet.Visible = xlSheetVisible
                End If

                Call LogSkipped(operationTrace)
                Exit Sub
            End If
        End If
    End If

    If namedRanges("ReportDetails") = True Then mainWorkbook.Names("ReportDetails").Delete
    If namedRanges("TemplateDetails") = True Then mainWorkbook.Names("TemplateDetails").Delete
    If namedRanges("ProgressionStatus") = True Then mainWorkbook.Names("ProgressionStatus").Delete
    If namedRanges("AugmentationModules") = True Then mainWorkbook.Names("AugmentationModules").Delete
    If namedRanges("RetrievedDate") = True Then mainWorkbook.Names("RetrievedDate").Delete
    If namedRanges("ScriptDuration") = True Then mainWorkbook.Names("ScriptDuration").Delete

    If namedRanges("ReportName") = False Then mainWorkbook.Names.Add Name:="ReportName", RefersTo:="=About!$A$1"
    If namedRanges("TemplateVersion") = False Then mainWorkbook.Names.Add Name:="TemplateVersion", RefersTo:="=About!$A$2"
    If namedRanges("FoundationCheckpoints") = False Then mainWorkbook.Names.Add Name:="FoundationCheckpoints", RefersTo:="=About!$A$3"
    If namedRanges("AugmentationCheckpoints") = False Then mainWorkbook.Names.Add Name:="AugmentationCheckpoints", RefersTo:="=About!$A$4"
    If namedRanges("ReportVision") = False Then mainWorkbook.Names.Add Name:="ReportVision", RefersTo:="=About!$B$1"
    If namedRanges("DependenciesList") = False Then mainWorkbook.Names.Add Name:="DependenciesList", RefersTo:="=About!$B$3"
    If namedRanges("CreationDate") = False Then mainWorkbook.Names.Add Name:="CreationDate", RefersTo:="=About!$C$1"
    If namedRanges("EditionName") = False Then mainWorkbook.Names.Add Name:="EditionName", RefersTo:="=About!$C$2"
    If namedRanges("TotalDuration") = False Then mainWorkbook.Names.Add Name:="TotalDuration", RefersTo:="=About!$C$3"
    If namedRanges("LogSummary") = False Then mainWorkbook.Names.Add Name:="LogSummary", RefersTo:="=About!$C$4"

    With aboutWorksheet
        If .Range("TemplateVersion").Value = "Spreadsheet Operations Template (v0.39, 16.02.2024)" Then
            Dim legacyRetrievedDate As String

            .Range("FoundationCheckpoints").Value = Replace(.Range("FoundationCheckpoints").Value, "Progression Status: ", "Foundation Checkpoints: ")
            .Range("AugmentationCheckpoints").Value = Replace(.Range("AugmentationCheckpoints").Value, "Augmentation Modules: ", "Augmentation Checkpoints: ")

            .Range("CreationDate").Value = Replace(.Range("CreationDate").Value, "Retrieved", "Creation")
            legacyRetrievedDate = GetAboutNamedRange("Creation Date")
            Call SetAboutNamedRange(Right$(legacyRetrievedDate, 4) & "-" & Mid$(legacyRetrievedDate, 4, 2) & "-" & Left$(legacyRetrievedDate, 2), "Creation Date")

            .Range("TotalDuration").Value = "Total Duration: 00:00:00.000000."
            .Range("LogSummary").Value = "Log Summary: 0 Runs. 0 Checkpoints. 0 Rows."
        End If

        If .Visible = xlSheetHidden Then
            .Visible = xlSheetVisible
        End If

        If report.Exists("Name") = True Then
            If .Range("ReportName").Value = "" Then .Range("ReportName").Value = report("Name")
        Else
            If .Range("ReportName").Value = "" Then .Range("ReportName").Value = "N/A"
        End If

        .Range("TemplateVersion").Value = "Spreadsheet Operations Template (" & templateVersion & ")"

        If .Range("FoundationCheckpoints").Value = "" Then .Range("FoundationCheckpoints").Value = "Foundation Checkpoints: N/A."
        If .Range("AugmentationCheckpoints").Value = "" Then .Range("AugmentationCheckpoints").Value = "Augmentation Checkpoints: N/A."

        If report.Exists("Vision") = True Then
            If .Range("ReportVision").Value = "" Then .Range("ReportVision").Value = report("Vision")
        Else
            If .Range("ReportVision").Value = "" Then .Range("ReportVision").Value = "N/A."
        End If

        If report.Exists("Dependencies") = True Then
            If .Range("DependenciesList").Value = "" Then .Range("DependenciesList").Value = "Dependencies List: " & report("Dependencies") & "."
        Else
            If .Range("DependenciesList").Value = "" Then .Range("DependenciesList").Value = "Dependencies List: N/A."
        End If

        If report.Exists("Creation Date") = True Then
            If .Range("CreationDate").Value = "" Then .Range("CreationDate").Value = "Creation Date: " & report("Creation Date") & "."
        End If

        If report.Exists("Edition") = True Then
            If .Range("EditionName").Value = "" Then .Range("EditionName").Value = "Edition Name: " & report("Edition") & "."
        Else
            If .Range("EditionName").Value = "" Then .Range("EditionName").Value = "Edition Name: N/A."
        End If

        If .Range("TotalDuration").Value = "" Then .Range("TotalDuration").Value = "Total Duration: 00:00:00.000000."
        If .Range("LogSummary").Value = "" Then .Range("LogSummary").Value = "Log Summary: 0 Runs. 0 Checkpoints. 0 Rows."

        If .Range("B2").MergeArea.Cells.Count = 1 Then
            .Range("B1:B2").Merge
        End If

        If .Range("B4").MergeArea.Cells.Count = 1 Then
            .Range("B3:B4").Merge
        End If
    End With

    Call LogCompleted(operationTrace)
End Sub

Sub CreateRunStatusWorksheet()
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "CreateRunStatusWorksheet"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("", methodName, "Logging")
    End If

    Call LogStart(methodName, qpcReading, operationTrace, "")

    If WorksheetExists("Run Status") = True Then
        mainWorkbook.Worksheets("Run Status").Delete
    End if

    Set runStatusWorksheet = mainWorkbook.Worksheets.Add(Before:=mainWorkbook.Worksheets("About"))
    runStatusWorksheet.Name = "Run Status"

    With runStatusWorksheet
        .Range("A7").Value = "Checkpoints: N/A"
        .Range("A8").Value = "Date Runtime: N/A"

        .Range("A13").Resize(16).Value = Application.Transpose(Array( _
            "Run Identifier: " & environment("Run Identifier"), "Computer Name: " & environment("Computer Name"), "Username: " & environment("Username"), "Display Resolution: " & environment("Display Resolution"), _
            "DPI Scale: " & environment("DPI Scale"), "Operating System: " & environment("Operating System"), "Excel Version: " & environment("Excel Version"), "User Interface Language Code Identifier: " & environment("User Interface Language Code Identifier"), _
            "Time Zone Key Name: " & environment("Time Zone Key Name"), "Time Zone UTC Offset: " & environment("Time Zone UTC Offset"), "QPC Frequency: " & qpcFrequency, "Telemetry Sequence Number: " & telemetry("Telemetry Sequence Number"), _
            "Telemetry QPC: " & telemetry("QPC Midpoint Timestamp"), "Telemetry UTC Timestamp: " & telemetry("UTC Timestamp Precise"), "Base QPC: " & baseQpc, "Base UTC Timestamp: " & baseUtcTimestamp))

        .Range("B1").Resize(28).Value = Application.Transpose(Array( _
            "Brackets and Braces", "Left Brace", "Left Bracket", "Lower Case Column Letter", "Lower Case Row Letter", "Right Brace", "Right Bracket", "Upper Case Column Letter", "Upper Case Row Letter", _
            "Country/Region Settings", "Country Code", "Country Setting", "General Format Name", _
            "Currency", "Currency Before", "Currency Code", "Currency Digits", "Currency Leading Zeros", "Currency Minus Sign", "Currency Negative", "Currency Space Before", "Currency Trailing Zeros", "Noncurrency Digits", _
            "Windows Locale Settings", "Display Language", "Regional Format", "Input Language", "Keyboard Layout"))

        .Range("C1").Resize(28).Value = Application.Transpose(Array( _
            "", international("Left Brace"), international("Left Bracket"), international("Lower Case Column Letter"), international("Lower Case Row Letter"), _
            international("Right Brace"), international("Right Bracket"), international("Upper Case Column Letter"), international("Upper Case Row Letter"), _
            "", international("Country Code"), international("Country Setting"), international("General Format Name"), _
            "", IIf(international("Currency Before"), "TRUE", "FALSE"), international("Currency Code"), international("Currency Digits"), IIf(international("Currency Leading Zeros"), "TRUE", "FALSE"), IIf(international("Currency Minus Sign"), "TRUE", "FALSE"), _
            international("Currency Negative"), IIf(international("Currency Space Before"), "TRUE", "FALSE"), IIf(international("Currency Trailing Zeros"), "TRUE", "FALSE"), international("Noncurrency Digits"), _
            "", environment("Display Language"), environment("Regional Format"), environment("Input Language"), environment("Keyboard Layout")))

        .Range("D1").Resize(28).Value = Application.Transpose(Array( _
            "Date and Time", "24 Hour Clock", "4 Digit Years", "Date Order", "Date Separator", "Day Code", "Day Leading Zero", "Hour Code", "MDY", "Minute Code", _
            "Month Code", "Month Leading Zero", "Month Name Chars", "Second Code", "Time Separator", "Time Leading Zero", "Weekday Name Chars", "Year Code", _
            "Measurement Systems", "Metric", "Non English Functions", _
            "Separators", "Alternate Array Separator", "Column Separator", "Decimal Separator", "List Separator", "Row Separator", "Thousands Separator"))

        .Range("E1").Resize(28).Value = Application.Transpose(Array( _
            "", IIf(international("24 Hour Clock"), "TRUE", "FALSE"), IIf(international("4 Digit Years"), "TRUE", "FALSE"), international("Date Order"), international("Date Separator"), international("Day Code"), _
            IIf(international("Day Leading Zero"), "TRUE", "FALSE"), international("Hour Code"), IIf(international("MDY"), "TRUE", "FALSE"), international("Minute Code"), international("Month Code"), IIf(international("Month Leading Zero"), "TRUE", "FALSE"), _
            international("Month Name Chars"), international("Second Code"), international("Time Separator"), IIf(international("Time Leading Zero"), "TRUE", "FALSE"), international("Weekday Name Chars"), international("Year Code"), _
            "", IIf(international("Metric"), "TRUE", "FALSE"), IIf(international("Non English Functions"), "TRUE", "FALSE"), _
            "", international("Alternate Array Separator"), international("Column Separator"), international("Decimal Separator"), international("List Separator"), international("Row Separator"), international("Thousands Separator")))

        If .Range("A1").MergeArea.Cells.Count = 1 Then .Range("A1:A3").Merge
        If .Range("A5").MergeArea.Cells.Count = 1 Then .Range("A5:A6").Merge
        If .Range("A9").MergeArea.Cells.Count = 1 Then .Range("A9:A12").Merge
        If .Range("B1").MergeArea.Cells.Count = 1 Then .Range("B1:C1").Merge
        If .Range("B10").MergeArea.Cells.Count = 1 Then .Range("B10:C10").Merge
        If .Range("B14").MergeArea.Cells.Count = 1 Then .Range("B14:C14").Merge
        If .Range("B24").MergeArea.Cells.Count = 1 Then .Range("B24:C24").Merge
        If .Range("D1").MergeArea.Cells.Count = 1 Then .Range("D1:E1").Merge
        If .Range("D19").MergeArea.Cells.Count = 1 Then .Range("D19:E19").Merge
        If .Range("D22").MergeArea.Cells.Count = 1 Then .Range("D22:E22").Merge
    End With

    Dim cellAddresses As Variant
    cellAddresses = Array("B1", "B10", "B14", "D1", "D19", "D22")

    Dim cellAddressIndex As Long
    For cellAddressIndex = LBound(cellAddresses) To UBound(cellAddresses)
        Call runStatusWorksheet.Hyperlinks.Add(Anchor:=runStatusWorksheet.Range(cellAddresses(cellAddressIndex)), Address:="https://learn.microsoft.com/en-us/office/vba/api/excel.application.international#remarks")
    Next cellAddressIndex

    Call LogCompleted(operationTrace)
End Sub

Sub LogCheckpoint(ByVal checkpointType As String, ByVal checkpointName As String, ByVal checkpointStatus As String, ByVal reportName As String)
    Dim qpcReading As LongLong
    Const methodName As String = "LogCheckpoint"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace
    Dim utcTimestamp As String

    Call CaptureQpcAndUtcTimestamp(qpcReading, utcTimestamp)

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal checkpointType As String, ByVal checkpointName As String, ByVal checkpointStatus As String, ByVal reportName As String, Context qpcReading As LongLong, Context utcTimestamp As String", methodName, "Logging")
    End If

    If checkpointStatus = "Conclusion" Then
        Dim worksheetCount As Long
        worksheetCount = mainWorkbook.Worksheets.Count

        Dim lastWorksheetName As String
        Dim secondToLastWorksheetName As String

        lastWorksheetName = mainWorkbook.Worksheets(worksheetCount).Name
        If worksheetCount >= 2 Then
            secondToLastWorksheetName = mainWorkbook.Worksheets(worksheetCount - 1).Name
        End If

        If worksheetCount >= 2 Then
            If lastWorksheetName = "About" And secondToLastWorksheetName = "Log" Then
                Call MoveWorksheetToEnd("Log")
            ElseIf lastWorksheetName <> "Log" And secondToLastWorksheetName <> "About" Then
                Call MoveWorksheetToEnd("About")
                Call MoveWorksheetToEnd("Log")
            End If
        End If
    End If

    Dim validation As String
    Call ValidateWhitelist(checkpointType, "checkpointType", Array("Foundation", "Augmentation"), validation)
    Call ValidateWhitelist(checkpointStatus, "checkpointStatus", Array("Beginning", "Conclusion"), validation)

    Call LogStart(methodName, qpcReading, operationTrace, """" & checkpointType & """" & ", " & """" & checkpointName & """" & ", " & """" & checkpointStatus & """" & ", " & """" & reportName & """" & ", " & qpcReading & ", " & """" & utcTimestamp & """", validation)

    With runStatusWorksheet
        .Range("A1").Value = "Declaration: " & methodRegistry(operationTrace.methodName)("Declaration")
        .Range("A4").Value = "Parameters: " & methodRegistry(operationTrace.methodName)("Parameters")
        .Range("A5").Value = "Arguments: " & operationTrace.arguments
        .Range("A8").Value = "Date Runtime: " & utcTimestamp & " (UTC), " & qpcReading

        .Range("A4").Font.Size = 10
        .Range("A4").Characters(Start:=13).Font.Size = 8

        Call ApplyBoldBeforeFirstColon(.Range("A1:A8"))

        Dim lastSpacePosition As Long

        lastSpacePosition = InStrRev(.Range("A8").Value, " ")
        If lastSpacePosition > 0 Then
            .Range("A8").Characters(Start:=lastSpacePosition + 1).Font.Name = "Consolas"
        End If
    End With

    If checkpointStatus = "Beginning" Then
        report("Checkpoint Beginning QPC") = qpcReading

        With runStatusWorksheet
            If .Range("A7").Value = "Checkpoints: N/A" Then
                .Range("A7").Value = "Checkpoints: " & checkpointName
            Else
                .Range("A7").Value = Left$(.Range("A7").Value, Len(.Range("A7").Value) - 1) & ", " & checkpointName
            End If

            Call ApplyBoldBeforeFirstColon(.Range("A7"))

            .Range("A9").Value = ""
            .Range("A9").Font.Bold = False
        End With

        mainWorkbook.Worksheets("Log").Visible = xlSheetVisible

        Application.ScreenUpdating = False
        Application.DisplayAlerts = False
        Application.EnableEvents = False
    End If

    Dim checkpointColorCode As Long

    If checkpointStatus = "Beginning" And checkpointType = "Foundation" Then checkpointColorCode = -16737281
    If checkpointStatus = "Conclusion" And checkpointType = "Foundation" Then checkpointColorCode = -10040320

    If checkpointStatus = "Beginning" And checkpointType = "Augmentation" Then checkpointColorCode = -13056
    If checkpointStatus = "Conclusion" And checkpointType = "Augmentation" Then checkpointColorCode = -1897831

    mainWorkbook.Activate
    logWorksheet.Activate

    With mainWorkbook.Worksheets("Log").Range("A" & operationTrace.operationSequenceNumber & ":B" & operationTrace.operationSequenceNumber)
        .Font.Color = checkpointColorCode
        .Select
    End With

    ActiveWindow.ScrollRow = operationTrace.operationSequenceNumber - ActiveWindow.VisibleRange.Rows.Count + 2
    If ActiveWindow.ScrollRow < 1 Then ActiveWindow.ScrollRow = 1

    If checkpointStatus = "Conclusion" Then
        If checkpointType = "Foundation" Then
            Call SetAboutNamedRange(checkpointName, "Foundation Checkpoints")
        ElseIf checkpointType = "Augmentation" Then
            Call SetAboutNamedRange(checkpointName, "Augmentation Checkpoints")
        End If

        Call SetAboutNamedRange("0 Runs. 1 Checkpoint. 0 Rows.", "Log Summary")

        With runStatusWorksheet
            .Range("A7").Value = .Range("A7").Value & "."

            Call ApplyBoldBeforeFirstColon(.Range("A7"))
        End With
    End If

    Call LogCompleted(operationTrace)

    If checkpointStatus = "Conclusion" Then
        Dim checkpointEndQpc As LongLong
        Dim checkpointEndUtcTimestamp As String
        Dim durationMicroseconds As LongLong
        Dim totalRunMicroseconds As LongLong

        Call CaptureQpcAndUtcTimestamp(checkpointEndQpc, checkpointEndUtcTimestamp)
        durationMicroseconds = ((checkpointEndQpc - report("Checkpoint Beginning QPC")) * 1000000^) \ qpcFrequency
        totalRunMicroseconds = ((checkpointEndQpc - baseQpc) * 1000000^) \ qpcFrequency

        Call SetAboutNamedRange(CStr(durationMicroseconds), "Total Duration")

        With runStatusWorksheet
            .Range("A9").Value = "Success Output: The run started at " & baseUtcTimestamp & " (UTC) and finished successfully at " & checkpointEndUtcTimestamp & " (UTC). Run duration: " & ConvertMicrosecondsToDuration(totalRunMicroseconds) & "."

            Call ApplyBoldBeforeFirstColon(.Range("A9"))
        End With

        mainWorkbook.Worksheets("Log").Visible = xlSheetHidden

        report("Checkpoint Beginning QPC") = 0^

        Application.ScreenUpdating = True
        Application.DisplayAlerts = True
        Application.EnableEvents = True
    End If

    With logWorksheet
        .Rows(operationTrace.operationSequenceNumber).RowHeight = 33
        .Cells(operationTrace.operationSequenceNumber, 2).WrapText = True
    End With
End Sub

Sub LogEngine()
If logEngineIsActive = True Then Exit Sub

    Const methodName As String = "LogEngine"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("Context templateVersion As String, Context runIdentifier As String, Context qpcFrequency As LongLong, Context baseQpc As LongLong, Context baseUtcTimestamp As String", methodName, "Logging")

        Call ConfigureMethodSetting(methodName, "Configure Core Cell Styles", 1, 0, 1)
        Call ConfigureMethodSetting(methodName, "Add Custom Cell Styles", 1, 0, 1)
        Call ConfigureMethodSetting(methodName, "Delete Empty Worksheets", 1, 0, 1)
        Call ConfigureMethodSetting(methodName, "Format Log Worksheet", 1, 0, 1)
        Call ConfigureMethodSetting(methodName, "Format About Worksheet", 1, 0, 1)
        Call ConfigureMethodSetting(methodName, "Format Run Status Worksheet", 1, 0, 1)
        Call ConfigureMethodSetting(methodName, "Delete Unnecessary Cell Styles", 1, 0, 1)
    End If

    Dim logWorksheetAlreadyExists As Boolean

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False

    If WorksheetExists("Log") = True Then
        With mainWorkbook.Worksheets("Log")
            Dim legacyLogHeaderValues As Variant
            legacyLogHeaderValues = Array("Task", "Arguments", "Category", "Status", "Active Worksheet", "Original Order", "Date Time Start", "Date Time End", "Stopwatch Start", "Stopwatch End")

            If Join(Application.Index(.Range("A1:J1").Value, 1, 0), "|") = Join(legacyLogHeaderValues, "|") Then
                .Delete
            Else
                Dim logHeaderValues As Variant
                logHeaderValues = Array("Method", "Arguments", "Depth", "Elapsed", "Duration", "Status")

                If Join(Application.Index(.Range("A1:F1").Value, 1, 0), "|") = Join(logHeaderValues, "|") Then
                    operationSequenceNumber = CDbl(LastUsedRowNumberOnWorksheet("Log"))
                    logWorksheetAlreadyExists = True
                Else
                    .Delete
                End If
            End If
        End With
    End If

    If logWorksheetAlreadyExists = True Then
        Set logWorksheet = mainWorkbook.Worksheets("Log")
    Else
        Set logWorksheet = mainWorkbook.Worksheets.Add(After:=mainWorkbook.Worksheets(mainWorkbook.Worksheets.Count))
        logWorksheet.Name = "Log"

        logWorksheet.Cells(1, 1).Resize(1, 6).Value = Array("Method", "Arguments", "Depth", "Elapsed", "Duration", "Status")
        operationSequenceNumber = 1&
        depth = 0
    End If

    Call LogStart(methodName, baseQpc, operationTrace, """" & templateVersion & """" & ", " & """" & environment("Run Identifier") & """" & ", " & qpcFrequency & ", " & baseQpc & ", " & """" & baseUtcTimestamp & """")

    Dim settings As Object

    Set settings = methodRegistry(methodName)("Settings")

    If report("Settings").Count <> 0 Then
        Dim settingArray As Variant
        For Each settingArray In report("Settings")
            Call SetMethodSetting(settingArray(0), settingArray(1), settingArray(2))
        Next settingArray
    End If

    If settings("Configure Core Cell Styles")("Value") = True Then
        Dim normalCellStyle As String: normalCellStyle = cellStyles("Normal")
        If CellStyleExists(normalCellStyle) = False Then
            normalCellStyle = "Normal"
        End If

        With mainWorkbook.Styles(normalCellStyle)
            .Font.ColorIndex = xlAutomatic
            .Font.Name = "Arial"
            .Font.Size = 10
            .IncludeBorder = False
            .IncludePatterns = False
            .IncludeProtection = False
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
        End With
        mainWorkbook.Styles(normalCellStyle).NumberFormat = "@"

        Dim percentCellStyle As String: percentCellStyle = "Percent"
        If CellStyleExists(percentCellStyle) = False Then
            percentCellStyle = cellStyles("Percent")
        End If

        If CellStyleExists(percentCellStyle) = False Then
            Call mainWorkbook.Styles.Add(Name:=percentCellStyle)
        End If

        With mainWorkbook.Styles(percentCellStyle)
            .IncludeAlignment = True
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .ReadingOrder = xlContext
        End With
        mainWorkbook.Styles(percentCellStyle).NumberFormat = "0.00 %"

        Dim hyperlinkCellStyle As String: hyperlinkCellStyle = "Hyperlink"
        If CellStyleExists(hyperlinkCellStyle) = False And CellStyleExists(cellStyles("Hyperlink")) = False Then
            Call logWorksheet.Hyperlinks.Add(logWorksheet.Range("B1"), "", "'" & logWorksheet.Name & "'!A1")
        End If

        If CellStyleExists(hyperlinkCellStyle) = False Then
            hyperlinkCellStyle = cellStyles("Hyperlink")
        End If

        With mainWorkbook.Styles(hyperlinkCellStyle)
            .IncludeAlignment = True
            .IncludeNumber = True
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .ReadingOrder = xlContext
        End With
        mainWorkbook.Styles(hyperlinkCellStyle).NumberFormat = "@"

        Call logWorksheet.Range("B1").ClearHyperlinks

        If CellStyleExists("Followed Hyperlink") = False And CellStyleExists(cellStyles("Followed Hyperlink")) = False Then
            Dim cellStyleEntry As Style

            Dim cellStyleIndex As Long
            For cellStyleIndex = mainWorkbook.Styles.Count To 1 Step -1
                Set cellStyleEntry = mainWorkbook.Styles(cellStyleIndex)

                If cellStyleEntry.Font.Color = 8216726 And cellStyleEntry.Font.Underline = 2 Then
                    Call DeleteCellStyle(cellStyleEntry)

                    Exit For
                End If
            Next cellStyleIndex

            With mainWorkbook.Styles.Add(Name:=cellStyles("Followed Hyperlink"))
                .Font.Color = 8216726
                .Font.Underline = 2
            End With
        End If
    End If

    If settings("Add Custom Cell Styles")("Value") = True Then
        Dim customCellStylesArray As Variant: customCellStylesArray = Array("Date", "Date Time", "Decimal", "Formula", "Header", "Integer")
        Dim customCellStyle As String

        Dim customCellStyleIndex As Long
        For customCellStyleIndex = LBound(customCellStylesArray) To UBound(customCellStylesArray)
            customCellStyle = customCellStylesArray(customCellStyleIndex)

            If CellStyleExists(customCellStyle) = False Then
                Call mainWorkbook.Styles.Add(Name:=customCellStyle)

                If customCellStyle = "Date" Then
                    mainWorkbook.Styles("Date").NumberFormat = "yyyy-mm-dd"
                End If

                If customCellStyle = "Date Time" Then
                    mainWorkbook.Styles("Date Time").NumberFormat = "yyyy-mm-dd HH:mm:ss"
                End If

                If customCellStyle = "Decimal" Then
                    mainWorkbook.Styles("Decimal").NumberFormat = "0.00"
                End If

                If customCellStyle = "Formula" Then
                    mainWorkbook.Styles("Formula").NumberFormat = "General"
                End If

                If customCellStyle = "Header" Then
                    With mainWorkbook.Styles("Header")
                        .Font.Bold = True
                        .WrapText = True
                    End With
                End If

                If customCellStyle = "Integer" Then
                    With mainWorkbook.Styles("Integer").Font
                        .Name = "Consolas"
                    End With
                    mainWorkbook.Styles("Integer").NumberFormat = "0"
                End If
            End If
        Next customCellStyleIndex
    End If

    If settings("Delete Empty Worksheets")("Value") = True Then
        Dim worksheetEntry As Worksheet

        For Each worksheetEntry In mainWorkbook.Worksheets
            If WorksheetIsEmpty(worksheetEntry.Name) = True Then
                mainWorkbook.Worksheets(worksheetEntry.Name).Delete
            End If
        Next worksheetEntry
    End If

    If WorksheetExists("About") = False Then
        Call CreateAboutWorksheet()
    Else
        Dim namedRanges As Object
        Set namedRanges = CreateObject("Scripting.Dictionary")

        namedRanges("ReportName")              = NamedRangeExists("ReportName")
        namedRanges("TemplateVersion")         = NamedRangeExists("TemplateVersion")
        namedRanges("FoundationCheckpoints")   = NamedRangeExists("FoundationCheckpoints")
        namedRanges("AugmentationCheckpoints") = NamedRangeExists("AugmentationCheckpoints")
        namedRanges("ReportVision")            = NamedRangeExists("ReportVision")
        namedRanges("DependenciesList")        = NamedRangeExists("DependenciesList")
        namedRanges("CreationDate")            = NamedRangeExists("CreationDate")
        namedRanges("EditionName")             = NamedRangeExists("EditionName")
        namedRanges("TotalDuration")           = NamedRangeExists("TotalDuration")
        namedRanges("LogSummary")              = NamedRangeExists("LogSummary")

        Dim currentNamedRangeName As Variant
        For Each currentNamedRangeName In namedRanges.Keys
            If namedRanges(currentNamedRangeName) = False Then
                Call CreateAboutWorksheet()
                Exit For
            End If
        Next currentNamedRangeName

        If mainWorkbook.Worksheets("About").Range("TemplateVersion").Value <> "Spreadsheet Operations Template (" & templateVersion & ")" Then
            Call CreateAboutWorksheet()
        End If
    End If

    Set aboutWorksheet = mainWorkbook.Worksheets("About")
    Call SetAboutNamedRange("1 Run. 0 Checkpoints. 0 Rows.", "Log Summary")

    Call CreateRunStatusWorksheet()
    Set runStatusWorksheet = mainWorkbook.Worksheets("Run Status")
    With runStatusWorksheet
        .Range("A1").Value = "Declaration: " & methodRegistry(operationTrace.methodName)("Declaration")
        .Range("A4").Value = "Parameters: " & methodRegistry(operationTrace.methodName)("Parameters")
        .Range("A5").Value = "Arguments: " & operationTrace.arguments
        .Range("A8").Value = "Date Runtime: " & baseUtcTimestamp & " (UTC), " & baseQpc
    End With

    If settings("Format Log Worksheet")("Value") = True Then
        If logWorksheetAlreadyExists = False Then
            Call FormatCoreWorksheet("Log")
        End If
    End If

    If settings("Format About Worksheet")("Value") = True Then
        Call FormatCoreWorksheet("About")
    End If

    If settings("Format Run Status Worksheet")("Value") = True Then
        Call FormatCoreWorksheet("Run Status")
    End If

    If Len(delimiter) = 0 Then
        Call LogFailed(operationTrace, "Variable ""delimiter"" failed validation. Delimiter can't be blank.")
    ElseIf Len(delimiter) > 1 Then
        Call LogFailed(operationTrace, "Variable ""delimiter"" failed validation. Delimiter must be a single character.")
    ElseIf delimiter = """" Then
        Call LogFailed(operationTrace, "Variable ""delimiter"" failed validation. Delimiter can't be a double quote.")
    ElseIf (AscW(delimiter) >= 0 And AscW(delimiter) <= 32) Or AscW(delimiter) = 160 Then
        Call LogFailed(operationTrace, "Variable ""delimiter"" failed validation. Delimiter can't be a whitespace or control character.")
    End If

    If settings("Delete Unnecessary Cell Styles")("Value") = True Then
        Dim cellStyleKey As Variant
        For Each cellStyleKey In cellStyles.Keys
            Select Case cellStyleKey
                Case "Followed Hyperlink", "Hyperlink", "Normal", "Percent"
                    ' Core styles to keep. '
                Case Else
                    If CellStyleExists(cellStyleKey) = True Or CellStyleExists(cellStyles(cellStyleKey)) = True Then
                        Call DeleteCellStyle(cellStyleKey)
                    End If
            End Select
        Next cellStyleKey
    End If

    logEngineIsActive = True

    Call LogCompleted(operationTrace)

    Call SetAboutNamedRange(CStr(logWorksheet.Cells(operationTrace.operationSequenceNumber, 5).Value), "Total Duration")

    With logWorksheet
        .Rows(operationTrace.operationSequenceNumber).RowHeight = 33
        .Cells(operationTrace.operationSequenceNumber, 2).WrapText = True
    End With
End Sub

' Functions: Logging '

Function ParseMethodArgumentsIntoValues(ByVal argument As String) As Variant
    Const methodName As String = "ParseMethodArgumentsIntoValues"
    Dim isRegistered As Boolean

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal argument As String", methodName, "Logging")
    End If

    If logEngineIsActive = True Then
        If Len(delimiter) = 0 Then
            Call LogOnFailure(methodName, "Variable ""delimiter"" failed validation. Delimiter can't be blank.", """" & argument & """")
        ElseIf Len(delimiter) > 1 Then
            Call LogOnFailure(methodName, "Variable ""delimiter"" failed validation. Delimiter must be a single character.", """" & argument & """")
        ElseIf delimiter = """" Then
            Call LogOnFailure(methodName, "Variable ""delimiter"" failed validation. Delimiter can't be a double quote.", """" & argument & """")
        ElseIf (AscW(delimiter) >= 0 And AscW(delimiter) <= 32) Or AscW(delimiter) = 160 Then
            Call LogOnFailure(methodName, "Variable ""delimiter"" failed validation. Delimiter can't be a whitespace or control character.", """" & argument & """")
        End If
    End If

    Dim textQualifier As String
    Dim argumentLength As Long
    Dim argumentValues() As String
    Dim unquotedParts() As String
    Dim partIndex As Long
    Dim valueCount As Long
    Dim valueCapacity As Long
    Dim characterIndex As Long
    Dim scanIndex As Long
    Dim nextQuoteIndex As Long
    Dim nextCharacter As String
    Dim qualifierCloseIndex As Long
    Dim delimiterPosition As Long
    Dim currentValue As String
    Dim usedQuotedValue As Boolean

    textQualifier = """"
    argumentLength = Len(argument)

    If argumentLength = 0 Then
        ReDim argumentValues(1 To 1)
        argumentValues(1) = ""
    ElseIf InStr(1, argument, textQualifier, vbBinaryCompare) = 0 Then
        unquotedParts = Split(argument, delimiter, -1, vbBinaryCompare)
        valueCount = UBound(unquotedParts) + 1
        ReDim argumentValues(1 To valueCount)
        For partIndex = 0 To valueCount - 1
            argumentValues(partIndex + 1) = unquotedParts(partIndex)
        Next partIndex
    Else
        valueCapacity = 8
        ReDim argumentValues(1 To valueCapacity)
        valueCount = 0

        characterIndex = 1
        Do While characterIndex <= argumentLength
            usedQuotedValue = False
            qualifierCloseIndex = 0

            If Mid$(argument, characterIndex, 1) = textQualifier Then
                scanIndex = characterIndex + 1
                Do While scanIndex <= argumentLength
                    nextQuoteIndex = InStr(scanIndex, argument, textQualifier, vbBinaryCompare)
                    If nextQuoteIndex = 0 Then
                        Exit Do
                    End If

                    If nextQuoteIndex < argumentLength Then
                        nextCharacter = Mid$(argument, nextQuoteIndex + 1, 1)
                        If nextCharacter = textQualifier Then
                            scanIndex = nextQuoteIndex + 2
                        ElseIf StrComp(nextCharacter, delimiter, vbBinaryCompare) = 0 Then
                            qualifierCloseIndex = nextQuoteIndex
                            Exit Do
                        Else
                            scanIndex = nextQuoteIndex + 1
                        End If
                    Else
                        qualifierCloseIndex = nextQuoteIndex
                        Exit Do
                    End If
                Loop
            End If

            If qualifierCloseIndex > 0 Then
                currentValue = Mid$(argument, characterIndex, qualifierCloseIndex - characterIndex + 1)

                valueCount = valueCount + 1
                If valueCount > valueCapacity Then
                    valueCapacity = valueCapacity * 2
                    ReDim Preserve argumentValues(1 To valueCapacity)
                End If
                argumentValues(valueCount) = currentValue

                characterIndex = qualifierCloseIndex + 1
                usedQuotedValue = True

                If characterIndex <= argumentLength Then
                    If StrComp(Mid$(argument, characterIndex, 1), delimiter, vbBinaryCompare) = 0 Then
                        characterIndex = characterIndex + 1
                        If characterIndex > argumentLength Then
                            valueCount = valueCount + 1
                            If valueCount > valueCapacity Then
                                valueCapacity = valueCapacity * 2
                                ReDim Preserve argumentValues(1 To valueCapacity)
                            End If
                            argumentValues(valueCount) = ""
                        End If
                    End If
                End If
            End If

            If usedQuotedValue = False Then
                delimiterPosition = InStr(characterIndex, argument, delimiter, vbBinaryCompare)
                If delimiterPosition > 0 Then
                    currentValue = Mid$(argument, characterIndex, delimiterPosition - characterIndex)

                    valueCount = valueCount + 1
                    If valueCount > valueCapacity Then
                        valueCapacity = valueCapacity * 2
                        ReDim Preserve argumentValues(1 To valueCapacity)
                    End If
                    argumentValues(valueCount) = currentValue

                    characterIndex = delimiterPosition + 1
                    If characterIndex > argumentLength Then
                        valueCount = valueCount + 1
                        If valueCount > valueCapacity Then
                            valueCapacity = valueCapacity * 2
                            ReDim Preserve argumentValues(1 To valueCapacity)
                        End If
                        argumentValues(valueCount) = ""
                    End If
                Else
                    currentValue = Mid$(argument, characterIndex)

                    valueCount = valueCount + 1
                    If valueCount > valueCapacity Then
                        valueCapacity = valueCapacity * 2
                        ReDim Preserve argumentValues(1 To valueCapacity)
                    End If
                    argumentValues(valueCount) = currentValue

                    characterIndex = argumentLength + 1
                End If
            End If
        Loop

        ReDim Preserve argumentValues(1 To valueCount)
    End If

    ParseMethodArgumentsIntoValues = argumentValues
End Function

' Core: Logging '

Private Sub LogStart(ByVal methodName As String, ByVal qpcReading As LongLong, ByRef operationTrace As OperationTrace, ByVal arguments As String, Optional ByVal errorMessage As String)
    Const statusName As String = "Running"
    Dim elapsedMicroseconds As LongLong

    operationSequenceNumber = operationSequenceNumber + 1

    operationTrace.operationSequenceNumber = operationSequenceNumber
    operationTrace.methodName = methodName
    operationTrace.arguments = arguments
    operationTrace.qpcDelta = qpcReading - baseQpc

    elapsedMicroseconds = (operationTrace.qpcDelta * 1000000^) \ qpcFrequency

    logWorksheet.Cells(operationTrace.operationSequenceNumber, 1).Resize(1, 6).Value = Array(operationTrace.methodName, operationTrace.arguments, depth, elapsedMicroseconds, "", statusName)
    depth = depth + 1

    If errorMessage <> "" Then
        Call LogFailed(operationTrace, errorMessage)
    End If
End Sub

Private Sub LogCompleted(ByRef operationTrace As OperationTrace)
    Const statusName As String = "Completed"
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Dim durationMicroseconds As LongLong

    durationMicroseconds = (((qpcReading - baseQpc) - operationTrace.qpcDelta) * 1000000^) \ qpcFrequency
    logWorksheet.Cells(operationTrace.operationSequenceNumber, 5).Resize(1, 2).Value = Array(durationMicroseconds, statusName)

    depth = depth - 1
End Sub

Private Sub LogFailed(ByRef operationTrace As OperationTrace, ByVal errorMessage As String)
    Const statusName As String = "Failed"
    Dim qpcReading As LongLong
    Dim durationMicroseconds As LongLong
    Dim utcTimestamp As String

    Call CaptureQpcAndUtcTimestamp(qpcReading, utcTimestamp)

    durationMicroseconds = (((qpcReading - baseQpc) - operationTrace.qpcDelta) * 1000000^) \ qpcFrequency
    logWorksheet.Cells(operationTrace.operationSequenceNumber, 5).Resize(1, 2).Value = Array(durationMicroseconds, statusName)

    Call SetAboutNamedRange("0 Runs. 0 Checkpoint. 0 Rows.", "Log Summary")

    Dim horizontalRange As Range
    Dim firstRowRunning As Long
    Dim verticalRange As Range
    Dim finalSelection As Range

    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True

    mainWorkbook.Activate
    logWorksheet.Activate

    ActiveWindow.ScrollRow = operationTrace.operationSequenceNumber - ActiveWindow.VisibleRange.Rows.Count + 2
    If ActiveWindow.ScrollRow < 1 Then ActiveWindow.ScrollRow = 1

    Set horizontalRange = logWorksheet.Range("A" & operationTrace.operationSequenceNumber & ":F" & operationTrace.operationSequenceNumber)

    Dim currentRowNumber As Long
    For currentRowNumber = 2 To operationTrace.operationSequenceNumber
        If StrComp(CStr(logWorksheet.Cells(currentRowNumber, "F").Value), "Running", vbBinaryCompare) = 0 Then
            firstRowRunning = logWorksheet.Cells(currentRowNumber, "F").Row
            Exit For
        End If
    Next currentRowNumber

    If firstRowRunning <> 0 Then
        Set verticalRange = logWorksheet.Range("F" & firstRowRunning & ":F" & operationTrace.operationSequenceNumber)

        Set finalSelection = Union(horizontalRange, verticalRange)
    Else
        Set finalSelection = horizontalRange
    End If

    finalSelection.Select
    finalSelection.Font.Color = RGB(244, 28, 80)

    With runStatusWorksheet
        .Tab.Color = RGB(244, 28, 80)

        .Range("A1").Value = "Declaration: " & methodRegistry(operationTrace.methodName)("Declaration")

        If methodRegistry(operationTrace.methodName).Exists("Contract") Then
            .Range("A4").Value = "Parameters: " & methodRegistry(operationTrace.methodName)("Parameters")
            .Range("A5").Value = "Arguments: " & operationTrace.arguments
        Else
            .Range("A4").Value = "Parameters: N/A"
            .Range("A5").Value = "Arguments: N/A"
        End If

        .Range("A8").Value = "Date Runtime: " & utcTimestamp & " (UTC), " & qpcReading
        .Range("A9").Value = "Error Output: " & errorMessage

        .Range("A4").Font.Size = 10
        .Range("A4").Characters(Start:=13).Font.Size = 8

        Call ApplyBoldBeforeFirstColon(.Range("A1:A12"))

        Dim lastSpacePosition As Long

        lastSpacePosition = InStrRev(.Range("A8").Value, " ")
        If lastSpacePosition > 0 Then
            .Range("A8").Characters(Start:=lastSpacePosition + 1).Font.Name = "Consolas"
        End If
    End With

    Call mainWorkbook.Worksheets("Run Status").Move(After:=mainWorkbook.Worksheets("Log"))

    errorMessage = methodRegistry(operationTrace.methodName)("Declaration") & ". " & errorMessage
    Err.Raise 1000, Description:=errorMessage
End Sub

Private Sub LogOnFailure(ByVal methodName As String, ByVal errorMessage As String, Optional ByVal arguments As String)
    Dim qpcReading As LongLong
    Dim operationTrace As OperationTrace

    Call QueryPerformanceCounter(qpcReading)
    Call LogStart(methodName, qpcReading, operationTrace, arguments, errorMessage)
End Sub

Private Sub LogSkipped(ByRef operationTrace As OperationTrace)
    Const statusName As String = "Skipped"
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Dim durationMicroseconds As LongLong

    durationMicroseconds = (((qpcReading - baseQpc) - operationTrace.qpcDelta) * 1000000^) \ qpcFrequency
    logWorksheet.Cells(operationTrace.operationSequenceNumber, 5).Resize(1, 2).Value = Array(durationMicroseconds, statusName)

    depth = depth - 1
End Sub

' ************ '
' Sequencing   '
' ************ '

Sub AppendGroupBasedOnFormulaOnColumnOnWorksheet(ByVal groupName As String, ByVal formulaToApply As String, ByVal useLocalFormula As Boolean, ByVal columnName As String, ByVal worksheetName As String)
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "AppendGroupBasedOnFormulaOnColumnOnWorksheet"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal groupName As String, ByVal formulaToApply As String, ByVal useLocalFormula As Boolean, ByVal columnName As String, ByVal worksheetName As String", methodName, "Sequencing")
    End If

    Dim validation As String
    Call ValidateRequiredText(groupName, "groupName", validation, 1)
    Call ValidateColumnOnWorksheet(columnName, "columnName", worksheetName, "worksheetName", validation)

    Call LogStart(methodName, qpcReading, operationTrace, """" & groupName & """" & ", " & """" & formulaToApply & """" & ", " & IIf(useLocalFormula, "TRUE", "FALSE") & ", " & """" & columnName & """" & ", " & """" & worksheetName & """", validation)

    Dim worksheet As Worksheet
    Dim groupColumnLetter As String
    Dim lastUsedRowNumber As Long
    Dim formulaColumnLetter As String
    Dim groupColumnRange As Range
    Dim formulaColumnRange As Range
    Dim groupListValues As Variant
    Dim formulaResultValues As Variant
    Dim temporarySingleCellValues(1 To 1, 1 To 1) As Variant
    Dim rowIndex As Long
    Dim formulaResultValue As Variant
    Dim isRowSelected As Boolean
    Dim currentGroupList As String

    Set worksheet = mainWorkbook.Worksheets(worksheetName)
    groupColumnLetter = FindColumnLetterOnWorksheet(columnName, worksheetName)
    lastUsedRowNumber = LastUsedRowNumberOnWorksheet(worksheetName)

    If lastUsedRowNumber = 1 Then
        Call LogFailed(operationTrace, "No data available in worksheet.")
    End If

    Call AddColumnOnWorksheet(formulaColumn, 7.00, worksheetName)
    Call ApplyFormulaToColumnOnWorksheet(formulaToApply, useLocalFormula, formulaColumn, worksheetName)
    formulaColumnLetter = FindColumnLetterOnWorksheet(formulaColumn, worksheetName)

    Set groupColumnRange = worksheet.Range(groupColumnLetter & "2:" & groupColumnLetter & lastUsedRowNumber)
    Set formulaColumnRange = worksheet.Range(formulaColumnLetter & "2:" & formulaColumnLetter & lastUsedRowNumber)

    groupListValues = groupColumnRange.Value
    formulaResultValues = formulaColumnRange.Value

    If IsArray(groupListValues) = False Then
        temporarySingleCellValues(1, 1) = groupListValues
        groupListValues = temporarySingleCellValues
    End If
    If IsArray(formulaResultValues) = False Then
        temporarySingleCellValues(1, 1) = formulaResultValues
        formulaResultValues = temporarySingleCellValues
    End If

    For rowIndex = 1 To UBound(formulaResultValues, 1)
        formulaResultValue = formulaResultValues(rowIndex, 1)
        isRowSelected = False

        If IsError(formulaResultValue) = False Then
            If VarType(formulaResultValue) = vbBoolean Then
                isRowSelected = formulaResultValue
            ElseIf IsNumeric(formulaResultValue) = True Then
                isRowSelected = (CDbl(formulaResultValue) <> 0)
            End If
        End If

        If isRowSelected = True Then
            If IsError(groupListValues(rowIndex, 1)) = False Then
                If IsNull(groupListValues(rowIndex, 1)) = True Then
                    currentGroupList = ""
                Else
                    currentGroupList = CStr(groupListValues(rowIndex, 1))
                End If

                If Len(currentGroupList) = 0 Then
                    groupListValues(rowIndex, 1) = ";" & groupName & ";"
                ElseIf Right$(currentGroupList, 1) = ";" Then
                    groupListValues(rowIndex, 1) = currentGroupList & groupName & ";"
                Else
                    groupListValues(rowIndex, 1) = currentGroupList & ";" & groupName & ";"
                End If
            End If
        End If
    Next rowIndex

    groupColumnRange.Value = groupListValues
    Call DeleteColumnOnWorksheet(formulaColumn, worksheetName)

    Call LogCompleted(operationTrace)
End Sub

Sub AssignGroupBasedOnFormulaOnColumnOnWorksheet(ByVal groupName As String, ByVal formulaToApply As String, ByVal useLocalFormula As Boolean, ByVal columnName As String, ByVal worksheetName As String)
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "AssignGroupBasedOnFormulaOnColumnOnWorksheet"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal groupName As String, ByVal formulaToApply As String, ByVal useLocalFormula As Boolean, ByVal columnName As String, ByVal worksheetName As String", methodName, "Sequencing")
    End If

    Dim validation As String
    Call ValidateRequiredText(groupName, "groupName", validation, 1)
    Call ValidateColumnOnWorksheet(columnName, "columnName", worksheetName, "worksheetName", validation)

    Call LogStart(methodName, qpcReading, operationTrace, """" & groupName & """" & ", " & """" & formulaToApply & """" & ", " & IIf(useLocalFormula, "TRUE", "FALSE") & ", " & """" & columnName & """" & ", " & """" & worksheetName & """", validation)

    Dim worksheet As Worksheet
    Dim groupColumnLetter As String
    Dim lastUsedRowNumber As Long
    Dim formulaColumnLetter As String
    Dim groupColumnRange As Range
    Dim formulaColumnRange As Range
    Dim groupColumnValues As Variant
    Dim formulaResultValues As Variant
    Dim temporarySingleCellValues(1 To 1, 1 To 1) As Variant
    Dim rowIndex As Long
    Dim formulaResultValue As Variant
    Dim isRowSelected As Boolean

    Set worksheet = mainWorkbook.Worksheets(worksheetName)
    groupColumnLetter = FindColumnLetterOnWorksheet(columnName, worksheetName)
    lastUsedRowNumber = LastUsedRowNumberOnWorksheet(worksheetName)

    If lastUsedRowNumber = 1 Then
        Call LogFailed(operationTrace, "No data available in worksheet.")
    End If

    Call AddColumnOnWorksheet(formulaColumn, 7.00, worksheetName)
    Call ApplyFormulaToColumnOnWorksheet(formulaToApply, useLocalFormula, formulaColumn, worksheetName)
    formulaColumnLetter = FindColumnLetterOnWorksheet(formulaColumn, worksheetName)

    Set groupColumnRange = worksheet.Range(groupColumnLetter & "2:" & groupColumnLetter & lastUsedRowNumber)
    Set formulaColumnRange = worksheet.Range(formulaColumnLetter & "2:" & formulaColumnLetter & lastUsedRowNumber)

    groupColumnValues = groupColumnRange.Value
    formulaResultValues = formulaColumnRange.Value

    If IsArray(groupColumnValues) = False Then
        temporarySingleCellValues(1, 1) = groupColumnValues
        groupColumnValues = temporarySingleCellValues
    End If
    If IsArray(formulaResultValues) = False Then
        temporarySingleCellValues(1, 1) = formulaResultValues
        formulaResultValues = temporarySingleCellValues
    End If

    For rowIndex = 1 To UBound(formulaResultValues, 1)
        formulaResultValue = formulaResultValues(rowIndex, 1)
        isRowSelected = False

        If IsError(formulaResultValue) = False Then
            If VarType(formulaResultValue) = vbBoolean Then
                isRowSelected = formulaResultValue
            ElseIf IsNumeric(formulaResultValue) = True Then
                isRowSelected = (CDbl(formulaResultValue) <> 0)
            End If
        End If

        If isRowSelected = True Then
            If IsError(groupColumnValues(rowIndex, 1)) = False Then
                If IsNull(groupColumnValues(rowIndex, 1)) = True Then
                    groupColumnValues(rowIndex, 1) = groupName
                ElseIf Len(CStr(groupColumnValues(rowIndex, 1))) = 0 Then
                    groupColumnValues(rowIndex, 1) = groupName
                End If
            End If
        End If
    Next rowIndex

    groupColumnRange.Value = groupColumnValues
    Call DeleteColumnOnWorksheet(formulaColumn, worksheetName)

    Call LogCompleted(operationTrace)
End Sub

Sub DeleteRowsBasedOnFormulaOnWorksheet(ByVal formulaToApply As String, ByVal useLocalFormula As Boolean, ByVal worksheetName As String)
    Dim qpcReading As LongLong: Call QueryPerformanceCounter(qpcReading)
    Const methodName As String = "DeleteRowsBasedOnFormulaOnWorksheet"
    Dim isRegistered As Boolean
    Dim operationTrace As OperationTrace

    If methodRegistry.Exists(methodName) = True Then If methodRegistry(methodName).Exists("Registered") = True Then isRegistered = True
    If isRegistered = False Then
        Call RegisterMethod("ByVal formulaToApply As String, ByVal useLocalFormula As Boolean, ByVal worksheetName As String", methodName, "Sequencing")

        Call ConfigureMethodSetting(methodName, "Number of Rows per Delete Batch", 8192, 1, 81920)
    End If

    Dim validation As String
    Call ValidateWorksheet(worksheetName, "worksheetName", validation)

    Call LogStart(methodName, qpcReading, operationTrace, """" & formulaToApply & """" & ", " & IIf(useLocalFormula, "TRUE", "FALSE") & ", " & """" & worksheetName & """", validation)

    Call ValidateColumnOnWorksheet(sortingColumn, "sortingColumn", worksheetName, "worksheetName", validation, True)
    validation = Replace(validation, "Parameter """, "Variable """)

    If validation <> "" Then
        Call LogFailed(operationTrace, validation)
    End If

    Dim settings As Object
    Dim worksheet As Worksheet
    Dim lastUsedRowNumber As Long

    Set settings = methodRegistry(methodName)("Settings")
    Set worksheet = mainWorkbook.Worksheets(worksheetName)
    lastUsedRowNumber = LastUsedRowNumberOnWorksheet(worksheetName)

    If lastUsedRowNumber = 1 Then
        Call LogSkipped(operationTrace)
    Else
        Dim dataRowCount As Long
        Dim formulaColumnLetter As String
        Dim formulaColumnRange As Range
        Dim formulaValues As Variant
        Dim singleCellValues(1 To 1, 1 To 1) As Variant
        Dim rowIndex As Long
        Dim cellValue As Variant
        Dim trueCount As Long
        Dim deleteBatchSize As Long
        Dim firstOneRowNumber As Long
        Dim lastOneRowNumber As Long
        Dim batchTopRowNumber As Long

        dataRowCount = lastUsedRowNumber - 1
        deleteBatchSize = settings("Number of Rows per Delete Batch")("Value")

        Call AddColumnOnWorksheet(formulaColumn, 7#, worksheetName)
        formulaColumnLetter = FindColumnLetterOnWorksheet(formulaColumn, worksheetName)
        Call ApplyFormulaToColumnOnWorksheet(formulaToApply, useLocalFormula, formulaColumn, worksheetName)

        Set formulaColumnRange = worksheet.Range(formulaColumnLetter & "2:" & formulaColumnLetter & lastUsedRowNumber)
        formulaValues = formulaColumnRange.Value
        If IsArray(formulaValues) = False Then
            singleCellValues(1, 1) = formulaValues
            formulaValues = singleCellValues
        End If

        For rowIndex = 1 To dataRowCount
            cellValue = formulaValues(rowIndex, 1)
            If IsError(cellValue) = False Then
                If VarType(cellValue) = vbBoolean Then
                    If cellValue = True Then
                        formulaValues(rowIndex, 1) = 1
                        trueCount = trueCount + 1
                    Else
                        formulaValues(rowIndex, 1) = 0
                    End If
                ElseIf IsNumeric(cellValue) = True Then
                    If CDbl(cellValue) <> 0# Then
                        formulaValues(rowIndex, 1) = 1
                        trueCount = trueCount + 1
                    Else
                        formulaValues(rowIndex, 1) = 0
                    End If
                Else
                    formulaValues(rowIndex, 1) = 0
                End If
            Else
                formulaValues(rowIndex, 1) = 0
            End If
        Next rowIndex

        If trueCount = dataRowCount Then
            firstOneRowNumber = 2
            lastOneRowNumber = lastUsedRowNumber

            Do While lastOneRowNumber >= firstOneRowNumber
                batchTopRowNumber = lastOneRowNumber - deleteBatchSize + 1
                If batchTopRowNumber < firstOneRowNumber Then
                    batchTopRowNumber = firstOneRowNumber
                End If

                worksheet.Rows(batchTopRowNumber & ":" & lastOneRowNumber).Delete
                lastOneRowNumber = batchTopRowNumber - 1
            Loop

            Call DeleteColumnOnWorksheet(formulaColumn, worksheetName)
        ElseIf trueCount >= 1 Then
            Dim sortingColumnLetter As String
            Dim sequenceValues() As Long

            formulaColumnRange.Value = formulaValues

            Call AddColumnOnWorksheet(sortingColumn, 7#, worksheetName)
            sortingColumnLetter = FindColumnLetterOnWorksheet(sortingColumn, worksheetName)

            ReDim sequenceValues(1 To dataRowCount, 1 To 1)
            For rowIndex = 1 To dataRowCount
                sequenceValues(rowIndex, 1) = rowIndex
            Next rowIndex
            worksheet.Range(sortingColumnLetter & "2:" & sortingColumnLetter & lastUsedRowNumber).Value = sequenceValues

            Call SortColumnByOrderOnWorksheet(formulaColumn, "Ascending", worksheetName)

            firstOneRowNumber = lastUsedRowNumber - trueCount + 1
            lastOneRowNumber = lastUsedRowNumber

            Do While lastOneRowNumber >= firstOneRowNumber
                batchTopRowNumber = lastOneRowNumber - deleteBatchSize + 1
                If batchTopRowNumber < firstOneRowNumber Then
                    batchTopRowNumber = firstOneRowNumber
                End If

                worksheet.Rows(batchTopRowNumber & ":" & lastOneRowNumber).Delete
                lastOneRowNumber = batchTopRowNumber - 1
            Loop

            Call SortColumnByOrderOnWorksheet(sortingColumn, "Ascending", worksheetName)
            Call DeleteColumnOnWorksheet(formulaColumn & delimiter & sortingColumn, worksheetName)
        Else
            Call DeleteColumnOnWorksheet(formulaColumn, worksheetName)
        End If

        Call LogCompleted(operationTrace)
    End If
End Sub

' Functions: Sequencing '

' ************ '
' Background   '
' ************ '

Sub ConfigureMethodSetting(ByVal methodName As String, ByVal settingName As String, ByVal settingValue As Long, Optional ByVal floor As Long, Optional ByVal ceiling As Long)
    Dim setMethodSettingOnly As Boolean
    Dim methodDictionary As Object
    Dim methodSettingsDictionary As Object
    Dim methodSubSettingDictionary As Object

    If floor = 0 And ceiling = 0 Then
        setMethodSettingOnly = True
    End If

    If methodRegistry.Exists(methodName) = False Then
        Set methodDictionary = CreateObject("Scripting.Dictionary")
        Set methodRegistry(methodName) = methodDictionary
    Else
        Set methodDictionary = methodRegistry(methodName)
    End If

    If methodDictionary.Exists("Settings") = False Then
        Set methodSettingsDictionary = CreateObject("Scripting.Dictionary")
        Set methodDictionary("Settings") = methodSettingsDictionary
    Else
        Set methodSettingsDictionary = methodDictionary("Settings")
    End If

    If methodSettingsDictionary.Exists(settingName) = False Then
        Set methodSubSettingDictionary = CreateObject("Scripting.Dictionary")
        Set methodSettingsDictionary(settingName) = methodSubSettingDictionary
    Else
        Set methodSubSettingDictionary = methodSettingsDictionary(settingName)
    End If

    If setMethodSettingOnly = False Then
        methodSubSettingDictionary("Default") = settingValue
        methodSubSettingDictionary("Floor")   = floor
        methodSubSettingDictionary("Ceiling") = ceiling
    End If

    If methodSubSettingDictionary.Exists("Value") = False Then
        methodSubSettingDictionary("Value") = settingValue
    Else
        If setMethodSettingOnly = True Then
            methodSubSettingDictionary("Value") = settingValue
        End If
    End If

    If methodSubSettingDictionary.Exists("Default") = True Then
        If VarType(methodSubSettingDictionary("Default")) = vbBoolean Then
            methodSubSettingDictionary("Default") = Abs(CLng(methodSubSettingDictionary("Default")))
        End If

        If VarType(methodSubSettingDictionary("Floor")) = vbBoolean Then
            methodSubSettingDictionary("Floor") = Abs(CLng(methodSubSettingDictionary("Floor")))
        End If

        If VarType(methodSubSettingDictionary("Ceiling")) = vbBoolean Then
            methodSubSettingDictionary("Ceiling") = Abs(CLng(methodSubSettingDictionary("Ceiling")))
        End If

        If VarType(methodSubSettingDictionary("Value")) = vbBoolean Then
            methodSubSettingDictionary("Value") = Abs(CLng(methodSubSettingDictionary("Value")))
        End If

        If methodSubSettingDictionary("Value") > methodSubSettingDictionary("Ceiling") Then
            methodSubSettingDictionary("Value") = methodSubSettingDictionary("Ceiling")
        ElseIf methodSubSettingDictionary("Value") < methodSubSettingDictionary("Floor") Then
            methodSubSettingDictionary("Value") = methodSubSettingDictionary("Floor")
        End If
    End If

    If methodSubSettingDictionary.Exists("Default") = True Then
        If methodSubSettingDictionary("Floor") = 0 And methodSubSettingDictionary("Ceiling") = 1 Then
            methodSubSettingDictionary("Default") = CBool(methodSubSettingDictionary("Default"))
            methodSubSettingDictionary("Floor") = CBool(methodSubSettingDictionary("Floor"))
            methodSubSettingDictionary("Ceiling") = CBool(methodSubSettingDictionary("Ceiling"))
            methodSubSettingDictionary("Value") = CBool(methodSubSettingDictionary("Value"))
        End If
    End If
End Sub

Sub Intermission(ByVal intermissionsArray As Variant, ByVal checkpointName As String)
If IsArray(intermissionsArray) = False Then Exit Sub

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False

    ' https://learn.microsoft.com/en-us/office/vba/api/excel.range.replace
    If mainWorkbook Is Nothing = False Then
        If WorksheetExists("About") = True Then
            mainWorkbook.Worksheets("About").Range("A1").Replace What:="", Replacement:="", LookAt:=xlPart
        Else
            mainWorkbook.Worksheets(1).Range("A1").Replace What:="", Replacement:="", LookAt:=xlPart
        End If
    End If

    Dim intermissionState As String

    Dim index As Long
    For index = LBound(intermissionsArray) To UBound(intermissionsArray)
        intermissionState = intermissionsArray(index)

        Select Case intermissionState
            Case "Close Workbook"
                If mainWorkbook Is Nothing = False Then
                    mainWorkbook.Close
                    Set mainWorkbook = Nothing
                    Set aboutWorksheet = Nothing
                    Set logWorksheet = Nothing
                    Set runStatusWorksheet = Nothing
                    logEngineIsActive = False
                    operationSequenceNumber = 1&
                    depth = 0
                End If
            Case "Delete About Named Ranges", "Delete About Worksheet"
                Dim aboutNamedRanges As String: aboutNamedRanges = "AugmentationCheckpoints|AugmentationModules|CreationDate|DependenciesList|EditionName|FoundationCheckpoints|" & _
                    "LogSummary|ProgressionStatus|ReportDetails|ReportName|ReportVision|RetrievedDate|ScriptDuration|TemplateDetails|TemplateVersion|TotalDuration"
                Dim aboutNamedRangesArray() As String: aboutNamedRangesArray = Split(aboutNamedRanges, "|")
                Dim aboutNamedRange As String

                Dim aboutNameIndex As Long
                For aboutNameIndex = LBound(aboutNamedRangesArray) To UBound(aboutNamedRangesArray)
                    aboutNamedRange = aboutNamedRangesArray(aboutNameIndex)

                    If NamedRangeExists(aboutNamedRange) = True Then
                        mainWorkbook.Names(aboutNamedRange).Delete
                    End If
                Next aboutNameIndex

                If intermissionState = "Delete About Worksheet" Then
                    If WorksheetExists("About") = True Then
                        mainWorkbook.Worksheets("About").Delete
                        Set aboutWorksheet = Nothing
                    End If
                End If
            Case "Delete Log Worksheet"
                If WorksheetExists("Log") = True Then
                    mainWorkbook.Worksheets("Log").Delete
                    Set logWorksheet = Nothing
                    logEngineIsActive = False
                    operationSequenceNumber = 1&
                    depth = 0
                End If
            Case "Delete Run Status Worksheet"
                If WorksheetExists("Run Status") = True Then
                    mainWorkbook.Worksheets("Run Status").Delete
                    Set runStatusWorksheet = Nothing
                End If
            Case "Duplicate Workbook"
                Call mainWorkbook.SaveCopyAs(Left$(mainWorkbook.FullName, Len(mainWorkbook.FullName) - 5) & " (" & checkpointName & ")" & ".xlsx")
            Case "End Script"
                End
            Case "Open Original Workbook"
                If report.Exists("Original Workbook") = True Then
                    If Dir$(report("Original Workbook")) <> "" Then
                        If mainWorkbook Is Nothing = False Then
                            mainWorkbook.Close
                            Set mainWorkbook = Nothing
                        End If

                        Set mainWorkbook = Workbooks.Open(Filename:=report("Original Workbook"))
                        If WorksheetExists("About") = True Then
                            Set aboutWorksheet = mainWorkbook.Worksheets("About")
                        Else
                            Set aboutWorksheet = Nothing
                        End If
                        Set logWorksheet = Nothing
                        Set runStatusWorksheet = Nothing
                        logEngineIsActive = False
                        operationSequenceNumber = 1&
                        depth = 0
                    End If
                End If
            Case "Quit Excel"
                Excel.Application.Quit
                Call Workbooks(2).Close(SaveChanges:=False)
                Call Workbooks(1).Close(SaveChanges:=False)
            Case "Reset Checkpoints"
                If NamedRangeExists("FoundationCheckpoints") = True Then
                    Call SetAboutNamedRange("N/A", "Foundation Checkpoints", True)
                End If

                If NamedRangeExists("AugmentationCheckpoints") = True Then
                    Call SetAboutNamedRange("N/A", "Augmentation Checkpoints", True)
                End If
            Case "Reset View"
                Dim worksheetCount As Long: worksheetCount = mainWorkbook.Worksheets.Count
                Dim worksheetVisibility As XlSheetVisibility

                Dim indexResetView As Long
                For indexResetView = 1 To worksheetCount
                    If mainWorkbook.Worksheets(indexResetView).Name <> "Log" Then
                        worksheetVisibility = mainWorkbook.Worksheets(indexResetView).Visible

                        If worksheetVisibility <> xlSheetVisible Then
                            mainWorkbook.Worksheets(indexResetView).Visible = xlSheetVisible
                        End If

                        mainWorkbook.Worksheets(indexResetView).Select
                        Call Application.Goto(Reference:=ActiveSheet.Cells.SpecialCells(xlCellTypeVisible).Range("A1"), Scroll:=True)

                        If worksheetVisibility <> xlSheetVisible Then
                            mainWorkbook.Worksheets(indexResetView).Visible = worksheetVisibility
                        End If
                    End If
                Next indexResetView

                mainWorkbook.Activate
                If WorksheetExists("About") = True Then
                    mainWorkbook.Worksheets("About").Select
                    mainWorkbook.Worksheets("About").Activate
                Else
                    For indexResetView = 1 To worksheetCount
                        If mainWorkbook.Worksheets(indexResetView).Visible = xlSheetVisible Then
                            mainWorkbook.Worksheets(indexResetView).Select
                            mainWorkbook.Worksheets(indexResetView).Activate
                            Exit For
                        End If
                    Next indexResetView
                End If
            Case "Save Workbook"
                mainWorkbook.Save
        End Select
    Next index
End Sub

Sub RegisterMethod(ByVal contract As String, ByVal methodName As String, ByVal categoryName As String)
    Dim methodDictionary As Object

    If methodRegistry.Exists(methodName) = False Then
        Set methodDictionary = CreateObject("Scripting.Dictionary")
        Set methodRegistry(methodName) = methodDictionary
    Else
        Set methodDictionary = methodRegistry(methodName)
    End If

    methodDictionary("Category")    = categoryName
    methodDictionary("Declaration") = methodName & "(" & contract & ") @ " & categoryName & " (" & templateVersion & ")"
    methodDictionary("Registered")  = True

    If contract <> "" Then
        methodDictionary("Contract") = contract
    Else
        Exit Sub
    End If

    Dim parameters() As String
    Dim parameter As String
    Dim positionOfAs As Long
    Dim result As String

    parameters = Split(contract, ",")

    Dim index As Long
    For index = LBound(parameters) To UBound(parameters)
        parameter = Trim$(parameters(index))

        If Left$(parameter, 8) = "Context " Then
            parameter = Trim$(Mid$(parameter, 9))
        End If

        If Left$(parameter, 9) = "Withheld " Then
            parameter = Trim$(Mid$(parameter, 10))
        End If

        If Left$(parameter, 9) = "Optional " Then
            parameter = Trim$(Mid$(parameter, 10))
        End If

        If Left$(parameter, 6) = "ByVal " Then
            parameter = Trim$(Mid$(parameter, 7))
        End If

        If Left$(parameter, 6) = "ByRef " Then
            parameter = Trim$(Mid$(parameter, 7))
        End If

        If Left$(parameter, 11) = "ParamArray " Then
            parameter = Trim$(Mid$(parameter, 12))
        End If

        positionOfAs = InStr(1, parameter, " As ", vbTextCompare)
        parameter = Left$(parameter, positionOfAs - 1)

        result = result & parameter & ", "

        If index = UBound(parameters) Then
            result = Left$(result, Len(result) - 2)
        End If
    Next index

    methodDictionary("Parameters") = result
End Sub

Sub SaveWorkbook(ByVal workbookName As String, ByVal directoryPath As String)
    Dim fullFilePath As String
    Dim previousDisplayAlerts As Boolean: previousDisplayAlerts = Application.DisplayAlerts

    If Right$(directoryPath, 1) <> "\" Then
        directoryPath = directoryPath & "\"
    End If

    fullFilePath = directoryPath & workbookName & ".xlsx"

    If Dir$(fullFilePath) <> "" Then
        Application.DisplayAlerts = False
    End If

    Call mainWorkbook.SaveAs(Filename:=fullFilePath, FileFormat:=xlOpenXMLWorkbook)

    Application.DisplayAlerts = previousDisplayAlerts
End Sub

Sub SetAboutNamedRange(ByVal namedRangeValue As String, ByVal aboutNamedRange As String, Optional ByVal overwrite As Boolean)
    Dim currentNamedRangeValue As String

    With mainWorkbook.Worksheets("About")
        Select Case aboutNamedRange
            Case "ReportName", "ReportName", "Report", "Name"
                If NamedRangeExists("ReportName") = True Then
                    .Range("ReportName").Value = namedRangeValue
                    .Range("ReportName").Font.Bold = True
                End If
            Case "TemplateVersion", "Template Version", "Template", "Version"
                If NamedRangeExists("TemplateVersion") = True Then
                    .Range("TemplateVersion").Value = "Spreadsheet Operations Template (" & namedRangeValue & ")"
                    .Range("TemplateVersion").Font.Bold = True
                End If
            Case "FoundationCheckpoints", "Foundation Checkpoints", "Foundation"
                If NamedRangeExists("FoundationCheckpoints") = True Then
                    currentNamedRangeValue = GetAboutNamedRange("Foundation Checkpoints")

                    If overwrite = True Or currentNamedRangeValue = "N/A" Then
                        .Range("FoundationCheckpoints").Value = "Foundation Checkpoints: " & namedRangeValue & "."
                    Else
                        .Range("FoundationCheckpoints").Value = "Foundation Checkpoints: " & currentNamedRangeValue & ", " & namedRangeValue & "."
                    End If

                    Call ApplyBoldBeforeFirstColon(.Range("FoundationCheckpoints"))
                End If
            Case "AugmentationCheckpoints", "Augmentation Checkpoints", "Augmentation"
                If NamedRangeExists("AugmentationCheckpoints") = True Then
                    currentNamedRangeValue = GetAboutNamedRange("Augmentation Checkpoints")

                    If overwrite = True Or currentNamedRangeValue = "N/A" Then
                        .Range("AugmentationCheckpoints").Value = "Augmentation Checkpoints: " & namedRangeValue & "."
                    Else
                        .Range("AugmentationCheckpoints").Value = "Augmentation Checkpoints: " & currentNamedRangeValue & ", " & namedRangeValue & "."
                    End If

                    Call ApplyBoldBeforeFirstColon(.Range("AugmentationCheckpoints"))
                End If
            Case "ReportVision", "Report Vision", "Vision"
                If NamedRangeExists("ReportVision") = True Then
                    .Range("ReportVision").Value = namedRangeValue
                    .Range("ReportVision").Font.Bold = False
                End If
            Case "DependenciesList", "Dependencies List", "Dependencies"
                If NamedRangeExists("DependenciesList") = True Then
                    currentNamedRangeValue = GetAboutNamedRange("Dependencies List")

                    If overwrite = True Or currentNamedRangeValue = "N/A" Then
                        .Range("DependenciesList").Value = "Dependencies List: " & namedRangeValue & "."
                    Else
                        .Range("DependenciesList").Value = "Dependencies List: " & currentNamedRangeValue & ", " & namedRangeValue & "."
                    End If

                    Call ApplyBoldBeforeFirstColon(.Range("DependenciesList"))
                End If
            Case "CreationDate", "Creation Date", "Creation", "CD"
                If NamedRangeExists("CreationDate") = True Then
                    .Range("CreationDate").Value = "Creation Date: " & namedRangeValue & "."

                    Call ApplyBoldBeforeFirstColon(.Range("CreationDate"))
                End If
            Case "EditionName", "Edition Name", "Edition"
                If NamedRangeExists("EditionName") = True Then
                    .Range("EditionName").Value = "Edition Name: " & namedRangeValue & "."

                    Call ApplyBoldBeforeFirstColon(.Range("EditionName"))
                End If
            Case "TotalDuration", "Total Duration", "Duration Total", "Duration"
                If NamedRangeExists("TotalDuration") = True Then
                    Dim incomingMicroseconds As LongLong
                    Dim combinedMicroseconds As LongLong

                    incomingMicroseconds = ConvertDurationToMicroseconds(namedRangeValue)

                    If overwrite = True Then
                        combinedMicroseconds = incomingMicroseconds
                    Else
                        currentNamedRangeValue = GetAboutNamedRange("Total Duration")
                        combinedMicroseconds = ConvertDurationToMicroseconds(currentNamedRangeValue) + incomingMicroseconds
                    End If

                    .Range("TotalDuration").Value = "Total Duration: " & ConvertMicrosecondsToDuration(combinedMicroseconds) & "."

                    Call ApplyBoldBeforeFirstColon(.Range("TotalDuration"))
                End If
            Case "LogSummary", "Log Summary", "Summary"
                If NamedRangeExists("LogSummary") = True Then
                    currentNamedRangeValue = GetAboutNamedRange("Log Summary")

                    Dim logRows As Long
                    Dim logRowsSummary As String

                    If WorksheetExists("Log") = False Then
                        logRows = 0
                        logRowsSummary = logRows & " Rows."
                    Else
                        Dim logWorksheet As Worksheet: Set logWorksheet = mainWorkbook.Worksheets("Log")
                        logRows = logWorksheet.Cells(maximumNumberOfRowsInWorksheet, 1).End(xlUp).Row - 1

                        If logRows = 1 Then
                            logRowsSummary = logRows & " Row."
                        Else
                            logRowsSummary = logRows & " Rows."
                        End If
                    End If

                    Dim currentRunsValue As Long
                    Dim currentCheckpointsValue As Long

                    Dim argumentRunsValue As Long
                    Dim argumentCheckpointsValue As Long

                    Dim currentParts() As String
                    Dim argumentParts() As String

                    If currentNamedRangeValue = "N/A" Then
                        currentNamedRangeValue = "0 Runs. 0 Checkpoints. 0 Rows."
                    End If

                    currentParts  = Split(currentNamedRangeValue, ". ")
                    argumentParts = Split(namedRangeValue, ". ")

                    currentRunsValue        = CLng(Val(currentParts(0)))
                    currentCheckpointsValue = CLng(Val(currentParts(1)))

                    argumentRunsValue        = CLng(Val(argumentParts(0)))
                    argumentCheckpointsValue = CLng(Val(argumentParts(1)))

                    Dim combinedRunsValue As Long: combinedRunsValue = currentRunsValue + argumentRunsValue
                    Dim runsSummary As String

                    If combinedRunsValue = 1 Then
                        runsSummary = combinedRunsValue & " Run. "
                    Else
                        runsSummary = combinedRunsValue & " Runs. "
                    End If

                    Dim combinedCheckpointsValue As Long: combinedCheckpointsValue = currentCheckpointsValue + argumentCheckpointsValue
                    Dim checkpointsSummary As String

                    If combinedCheckpointsValue = 1 Then
                        checkpointsSummary = combinedCheckpointsValue & " Checkpoint. "
                    Else
                        checkpointsSummary = combinedCheckpointsValue & " Checkpoints. "
                    End If

                    .Range("LogSummary").Value = "Log Summary: " & runsSummary & checkpointsSummary & logRowsSummary

                    Call ApplyBoldBeforeFirstColon(.Range("LogSummary"))
                End If
        End Select
    End With
End Sub

' Functions: Background '

Function CheckpointIsNew(ByVal checkpointName As String) As Boolean
    If WorksheetExists("About") = False Then
        CheckpointIsNew = True

        Exit Function
    End If

    Dim foundationCheckpointsValue As String
    Dim augmentationCheckpointsValue As String

    foundationCheckpointsValue = mainWorkbook.Worksheets("About").Range("A3").Value
    foundationCheckpointsValue = Replace(foundationCheckpointsValue, "Progression Status: ", "")
    foundationCheckpointsValue = Replace(foundationCheckpointsValue, "Foundation Checkpoints: ", "")

    augmentationCheckpointsValue = mainWorkbook.Worksheets("About").Range("A4").Value
    augmentationCheckpointsValue = Replace(augmentationCheckpointsValue, "Augmentation Modules: ", "")
    augmentationCheckpointsValue = Replace(augmentationCheckpointsValue, "Augmentation Checkpoints: ", "")

    If InStr(foundationCheckpointsValue, checkpointName) Or InStr(augmentationCheckpointsValue, checkpointName) Then
        CheckpointIsNew = False
    Else
        CheckpointIsNew = True
    End If
End Function

Function GetAboutNamedRange(ByVal aboutNamedRange As String) As String
    Dim namedRangeValue As String

    Select Case aboutNamedRange
        Case "ReportDetails", "Report Details", "ReportName", "ReportName", "Report", "Name"
            If NamedRangeExists("ReportDetails") = True Then
                namedRangeValue = aboutWorksheet.Range("ReportDetails").Value
            ElseIf NamedRangeExists("ReportName") = True Then
                namedRangeValue = aboutWorksheet.Range("ReportName").Value
            End If
        Case "TemplateDetails", "Template Details", "TemplateVersion", "Template Version", "Template", "Version"
            If NamedRangeExists("TemplateDetails") = True Then
                namedRangeValue = aboutWorksheet.Range("TemplateDetails").Value
            ElseIf NamedRangeExists("TemplateVersion") = True Then
                namedRangeValue = aboutWorksheet.Range("TemplateVersion").Value
            End If

            namedRangeValue = Mid$(namedRangeValue, InStr(namedRangeValue, "(") + 1)
            namedRangeValue = Left$(namedRangeValue, Len(namedRangeValue) - 1)
        Case "FoundationCheckpoints", "Foundation Checkpoints", "Foundation", "ProgressionStatus", "Progression Status", "Progression"
            If NamedRangeExists("FoundationCheckpoints") = True Then
                namedRangeValue = aboutWorksheet.Range("FoundationCheckpoints").Value
            ElseIf NamedRangeExists("ProgressionStatus") = True Then
                namedRangeValue = aboutWorksheet.Range("ProgressionStatus").Value
            End If

            namedRangeValue = Mid$(namedRangeValue, InStr(namedRangeValue, ":") + 2)
            namedRangeValue = Left$(namedRangeValue, Len(namedRangeValue) - 1)
        Case "AugmentationCheckpoints", "Augmentation Checkpoints", "Augmentation", "AugmentationModules", "Augmentation Modules"
            If NamedRangeExists("AugmentationCheckpoints") = True Then
                namedRangeValue = aboutWorksheet.Range("AugmentationCheckpoints").Value
            ElseIf NamedRangeExists("AugmentationModules") = True Then
                namedRangeValue = aboutWorksheet.Range("AugmentationModules").Value
            End If

            namedRangeValue = Mid$(namedRangeValue, InStr(namedRangeValue, ":") + 2)
            namedRangeValue = Left$(namedRangeValue, Len(namedRangeValue) - 1)
        Case "ReportVision", "Report Vision", "Vision"
            namedRangeValue = aboutWorksheet.Range("ReportVision").Value
        Case "DependenciesList", "Dependencies List", "Dependencies"
            namedRangeValue = aboutWorksheet.Range("DependenciesList").Value
            namedRangeValue = Mid$(namedRangeValue, InStr(namedRangeValue, ":") + 2)
            namedRangeValue = Left$(namedRangeValue, Len(namedRangeValue) - 1)
        Case "CreationDate", "Creation Date", "Creation", "CD", "RetrievedDate", "Retrieved Date", "Retrieved"
            If NamedRangeExists("CreationDate") = True Then
                namedRangeValue = aboutWorksheet.Range("CreationDate").Value
            ElseIf NamedRangeExists("RetrievedDate") = True Then
                namedRangeValue = aboutWorksheet.Range("RetrievedDate").Value
            End If

            namedRangeValue = Mid$(namedRangeValue, InStr(namedRangeValue, ":") + 2)
            namedRangeValue = Left$(namedRangeValue, Len(namedRangeValue) - 1)
        Case "EditionName", "Edition Name", "Edition"
            namedRangeValue = aboutWorksheet.Range("EditionName").Value
            namedRangeValue = Mid$(namedRangeValue, InStr(namedRangeValue, ":") + 2)
            namedRangeValue = Left$(namedRangeValue, Len(namedRangeValue) - 1)
        Case "ScriptDuration", "Script Duration", "TotalDuration", "Total Duration", "Duration Total", "Duration"
            namedRangeValue = aboutWorksheet.Range("TotalDuration").Value
            namedRangeValue = Mid$(namedRangeValue, InStr(namedRangeValue, ":") + 2)
            namedRangeValue = Left$(namedRangeValue, Len(namedRangeValue) - 1)
        Case "LogSummary", "Log Summary", "Summary"
            namedRangeValue = aboutWorksheet.Range("LogSummary").Value
            namedRangeValue = Mid$(namedRangeValue, InStr(namedRangeValue, ":") + 2)
            namedRangeValue = Left$(namedRangeValue, Len(namedRangeValue) - 1)
        Case Else
            namedRangeValue = ""
    End Select

    GetAboutNamedRange = namedRangeValue
End Function

' ************ '
' Validation   '
' ************ '

Sub ValidateCellStyle(ByVal cellStyle As String, ByVal parameterName As String, ByRef validation As String)
    Dim validationMessage As String

    If Len(cellStyle) = 0 Then
        validationMessage = "Cell style can't be blank."
    ElseIf Len(Trim$(cellStyle)) = 0 Then
        validationMessage = "Cell style can't consist only of spaces."
    ElseIf CellStyleExists(cellStyle) = False Then
        If cellStyles.Exists(cellStyle) = True Then
            If CellStyleExists(cellStyles(cellStyle)) = False Then
                validationMessage = "Cell style can't be found."
            End If
        Else
            validationMessage = "Cell style can't be found."
        End If
    End If

    If validationMessage <> "" Then
        validationMessage = "Parameter """ & parameterName & """ failed validation. " & validationMessage

        If validation = "" Then
            validation = validationMessage
        Else
            validation = validation & " " & validationMessage
        End If
    End If
End Sub

Sub ValidateColumnLetter(ByVal columnLetter As String, ByVal parameterName As String, ByRef validation As String)
    Dim validationMessage As String
    Dim characterIndex As Long
    Dim currentCharacter As String
    Dim characterCode As Long
    Dim letterValue As Long
    Dim columnNumber As Long

    If Len(columnLetter) = 0 Then
        validationMessage = "Column letter can't be blank."
    ElseIf Len(Trim$(columnLetter)) = 0 Then
        validationMessage = "Column letter can't consist only of spaces."
    Else
        For characterIndex = 1 To Len(columnLetter)
            currentCharacter = Mid$(columnLetter, characterIndex, 1)
            characterCode = AscW(currentCharacter)

            If characterCode >= 65 And characterCode <= 90 Then
                letterValue = characterCode - 64
            ElseIf characterCode >= 97 And characterCode <= 122 Then
                letterValue = characterCode - 96
            Else
                validationMessage = "Column letter contains the invalid character """ & currentCharacter & """ at position " & CStr(characterIndex) & "."
                Exit For
            End If

            If columnNumber <= maximumNumberOfColumnsInWorksheet Then
                columnNumber = columnNumber * 26 + letterValue
            End If
        Next characterIndex

        If validationMessage = "" And columnNumber > maximumNumberOfColumnsInWorksheet Then
            validationMessage = "Column letter exceeds Excel's maximum supported column (XFD)."
        End If
    End If

    If validationMessage <> "" Then
        validationMessage = "Parameter """ & parameterName & """ failed validation. " & validationMessage

        If validation = "" Then
            validation = validationMessage
        Else
            validation = validation & " " & validationMessage
        End If
    End If
End Sub

Sub ValidateColumnOnWorksheet(ByVal columnName As String, ByVal columnParameterName As String, ByVal worksheetName As String, ByVal worksheetParameterName As String, ByRef validation As String, Optional ByVal validColumn As Boolean)
    Dim validationMessage As String
    Dim worksheet As Worksheet
    Dim lastColumn As Long
    Dim headerRowRange As Range
    Dim occurrenceCount As Long

    Call ValidateWorksheet(worksheetName, worksheetParameterName, validationMessage)

    If validationMessage <> "" Then
        If validation = "" Then
            validation = validationMessage
        Else
            validation = validation & " " & validationMessage
        End If

        Exit Sub
    End If

    Set worksheet = mainWorkbook.Worksheets(worksheetName)

    If Len(columnName) = 0 Then
        validationMessage = "Column name can't be blank."
    ElseIf Len(Trim$(columnName)) = 0 Then
        validationMessage = "Column name can't consist only of spaces."
    ElseIf Len(columnName) > 255 Then
        validationMessage = "Column name can't be longer than 255 characters."
    ElseIf InStr(columnName, "*") > 0 Then
        validationMessage = "Column name can't contain an asterisk."
    ElseIf InStr(columnName, "?") > 0 Then
        validationMessage = "Column name can't contain a question mark."
    ElseIf InStr(columnName, "~") > 0 Then
        validationMessage = "Column name can't contain a tilde."
    ElseIf worksheet.Range("A1").Value = "" And validColumn = False Then
        validationMessage = "First column doesn't have a header."
    End If

    If validationMessage = "" Then
        lastColumn = worksheet.Cells(1, maximumNumberOfColumnsInWorksheet).End(xlToLeft).Column
        Set headerRowRange = worksheet.Range(worksheet.Cells(1, 1), worksheet.Cells(1, lastColumn))
        occurrenceCount = Application.WorksheetFunction.CountIf(headerRowRange, "=" & columnName)

        If occurrenceCount = 0 And validColumn = False Then
            validationMessage = "Column name doesn't exist on the worksheet."
        ElseIf occurrenceCount = 1 And validColumn = True Then
            validationMessage = "Column name already exists on the worksheet."
        ElseIf occurrenceCount >= 2 Then
            validationMessage = "Column name appears more than once on the worksheet."
        End If
    End If

    If validationMessage <> "" Then
        validationMessage = "Parameter """ & columnParameterName & """ failed validation. " & validationMessage

        If validation = "" Then
            validation = validationMessage
        Else
            validation = validation & " " & validationMessage
        End If
    End If
End Sub

Sub ValidateDirectory(ByVal directoryPath As String, ByVal parameterName As String, ByRef validation As String, Optional ByVal validDirectoryPath As Boolean)
    Dim validationMessage As String
    Const invalidDirectoryCharacters As String = "/*?""<>|"
    Dim currentInvalidCharacter As String
    Dim foundPosition As Long
    Dim earliestPosition As Long
    Dim matchedInvalidCharacter As String
    Dim isLegalDriveColon As Boolean
    Dim firstPathCharacter As String
    Dim currentComponentStart As Long
    Dim currentDirectoryPosition As Long
    Dim firstUncSeparator As Long
    Dim isComponentBoundary As Boolean
    Dim currentComponent As String
    Dim isLeadingSeparator As Boolean
    Dim isUncSecondSeparator As Boolean
    Dim isTrailingSeparator As Boolean
    Dim isDrivePrefixComponent As Boolean
    Dim directoryComponentUpperCase As String
    Dim reservedDeviceNames As Variant
    Dim reservedDeviceName As String
    Dim lastCharacter As String
    Dim currentDirectoryCharacterCode As Long
    Dim fileSystemObject As Object

    reservedDeviceNames = Array("CON", "PRN", "AUX", "NUL", "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9", "COM" & ChrW(&HB9), "COM" & ChrW(&HB2), "COM" & ChrW(&HB3), _
        "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9", "LPT" & ChrW(&HB9), "LPT" & ChrW(&HB2), "LPT" & ChrW(&HB3))

    If Len(directoryPath) = 0 Then
        validationMessage = "Directory Path can't be blank."
    ElseIf Right$(directoryPath, 1) <> "\" Then
        validationMessage = "Directory Path must end with a backslash."
    Else
        Dim invalidDirectoryIndex As Long
        For invalidDirectoryIndex = 1 To Len(invalidDirectoryCharacters)
            currentInvalidCharacter = Mid$(invalidDirectoryCharacters, invalidDirectoryIndex, 1)
            foundPosition = InStr(1, directoryPath, currentInvalidCharacter, vbBinaryCompare)

            If foundPosition > 0 Then
                If earliestPosition = 0 Or foundPosition < earliestPosition Then
                    earliestPosition = foundPosition
                    matchedInvalidCharacter = currentInvalidCharacter
                End If
            End If
        Next invalidDirectoryIndex

        foundPosition = InStr(1, directoryPath, ":", vbBinaryCompare)
        Do While foundPosition > 0
            isLegalDriveColon = False

            If foundPosition = 2 Then
                firstPathCharacter = UCase$(Left$(directoryPath, 1))
                If firstPathCharacter >= "A" And firstPathCharacter <= "Z" Then
                    If Mid$(directoryPath, 3, 1) = "\" Then
                        isLegalDriveColon = True
                    End If
                End If
            End If

            If isLegalDriveColon = False Then
                If earliestPosition = 0 Or foundPosition < earliestPosition Then
                    earliestPosition = foundPosition
                    matchedInvalidCharacter = ":"
                End If
            End If

            foundPosition = InStr(foundPosition + 1, directoryPath, ":", vbBinaryCompare)
        Loop

        If earliestPosition > 0 Then
            validationMessage = "Directory Path contains the invalid character """ & matchedInvalidCharacter & """ at position " & CStr(earliestPosition) & "."
        ElseIf Left$(directoryPath, 2) = "\\" Then
            firstUncSeparator = InStr(3, directoryPath, "\", vbBinaryCompare)

            If firstUncSeparator <= 3 Or InStr(firstUncSeparator + 1, directoryPath, "\", vbBinaryCompare) = 0 Then
                validationMessage = "Directory Path must include both a server and share name."
            End If
        End If

        If validationMessage = "" Then
            currentComponentStart = 1
            For currentDirectoryPosition = 1 To Len(directoryPath) + 1
                If validationMessage <> "" Then
                    Exit For
                End If

                isComponentBoundary = False
                If currentDirectoryPosition > Len(directoryPath) Then
                    isComponentBoundary = True
                    currentComponent = Mid$(directoryPath, currentComponentStart)
                ElseIf Mid$(directoryPath, currentDirectoryPosition, 1) = "\" Then
                    isComponentBoundary = True
                    currentComponent = Mid$(directoryPath, currentComponentStart, currentDirectoryPosition - currentComponentStart)
                End If

                If isComponentBoundary = True Then
                    If Len(currentComponent) = 0 Then
                        isLeadingSeparator = (currentDirectoryPosition = 1)
                        isUncSecondSeparator = (currentDirectoryPosition = 2 And Left$(directoryPath, 2) = "\\")
                        isTrailingSeparator = (currentDirectoryPosition > Len(directoryPath))

                        If isLeadingSeparator = False And isUncSecondSeparator = False And isTrailingSeparator = False Then
                            validationMessage = "Directory Path contains an empty component."
                        End If
                    Else
                        isDrivePrefixComponent = (currentComponentStart = 1 And Len(currentComponent) = 2 And Right$(currentComponent, 1) = ":")

                        If isDrivePrefixComponent = False Then
                            directoryComponentUpperCase = UCase$(currentComponent)

                            Dim reservedDeviceNameIndex As Long
                            For reservedDeviceNameIndex = LBound(reservedDeviceNames) To UBound(reservedDeviceNames)
                                reservedDeviceName = CStr(reservedDeviceNames(reservedDeviceNameIndex))

                                If directoryComponentUpperCase = reservedDeviceName Then
                                    validationMessage = "Directory Path uses the reserved device name """ & currentComponent & """."
                                    Exit For
                                ElseIf Left$(directoryComponentUpperCase, Len(reservedDeviceName) + 1) = reservedDeviceName & "." Then
                                    validationMessage = "Directory Path uses the reserved device name """ & Left$(currentComponent, Len(reservedDeviceName)) & """."
                                    Exit For
                                End If
                            Next reservedDeviceNameIndex
                        End If
                    End If

                    currentComponentStart = currentDirectoryPosition + 1
                End If
            Next currentDirectoryPosition
        End If
    End If

    If validationMessage = "" Then
        currentComponentStart = 1
        For currentDirectoryPosition = 1 To Len(directoryPath) + 1
            If validationMessage <> "" Then
                Exit For
            End If

            isComponentBoundary = False
            If currentDirectoryPosition > Len(directoryPath) Then
                isComponentBoundary = True
                currentComponent = Mid$(directoryPath, currentComponentStart)
            ElseIf Mid$(directoryPath, currentDirectoryPosition, 1) = "\" Then
                isComponentBoundary = True
                currentComponent = Mid$(directoryPath, currentComponentStart, currentDirectoryPosition - currentComponentStart)
            End If

            If isComponentBoundary = True Then
                If Len(currentComponent) > 0 And currentComponent <> "." And currentComponent <> ".." Then
                    lastCharacter = Right$(currentComponent, 1)

                    If lastCharacter = "." Then
                        validationMessage = "Directory Path can't end with a period."
                    ElseIf lastCharacter = " " Then
                        validationMessage = "Directory Path can't end with a space."
                    End If
                End If

                currentComponentStart = currentDirectoryPosition + 1
            End If
        Next currentDirectoryPosition
    End If

    If validationMessage = "" Then
        For currentDirectoryPosition = 1 To Len(directoryPath)
            currentDirectoryCharacterCode = AscW(Mid$(directoryPath, currentDirectoryPosition, 1))

            If currentDirectoryCharacterCode >= 0 And currentDirectoryCharacterCode <= 31 Then
                validationMessage = "Directory Path contains an invalid control character " & CStr(currentDirectoryCharacterCode) & " at position " & CStr(currentDirectoryPosition) & "."
                Exit For
            End If
        Next currentDirectoryPosition
    End If

    If validationMessage = "" And validDirectoryPath = False Then
        Set fileSystemObject = CreateObject("Scripting.FileSystemObject")

        If fileSystemObject.FolderExists(directoryPath) = False Then
            validationMessage = "Directory Path doesn't exist."
        End If

        Set fileSystemObject = Nothing
    End If

    If validationMessage <> "" Then
        validationMessage = "Parameter """ & parameterName & """ failed validation. " & validationMessage

        If validation = "" Then
            validation = validationMessage
        Else
            validation = validation & " " & validationMessage
        End If
    End If
End Sub

Sub ValidateFilename(ByVal filename As String, ByVal parameterName As String, ByRef validation As String, Optional ByVal extension As String)
    Dim validationMessage As String
    Const invalidFilenameCharacters As String = "\/:*?""<>|"
    Dim currentInvalidCharacter As String
    Dim foundPosition As Long
    Dim earliestPosition As Long
    Dim matchedInvalidCharacter As String
    Dim filenameUpperCase As String
    Dim reservedDeviceNames As Variant
    Dim reservedDeviceName As String
    Dim lastCharacter As String
    Dim currentFilenameCharacterCode As Long

    reservedDeviceNames = Array("CON", "PRN", "AUX", "NUL", "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9", "COM" & ChrW(&HB9), "COM" & ChrW(&HB2), "COM" & ChrW(&HB3), _
        "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9", "LPT" & ChrW(&HB9), "LPT" & ChrW(&HB2), "LPT" & ChrW(&HB3))

    If Len(filename) = 0 Then
        validationMessage = "Filename can't be blank."
    Else
        Dim invalidFilenameIndex As Long
        For invalidFilenameIndex = 1 To Len(invalidFilenameCharacters)
            currentInvalidCharacter = Mid$(invalidFilenameCharacters, invalidFilenameIndex, 1)
            foundPosition = InStr(1, filename, currentInvalidCharacter, vbBinaryCompare)

            If foundPosition > 0 Then
                If earliestPosition = 0 Or foundPosition < earliestPosition Then
                    earliestPosition = foundPosition
                    matchedInvalidCharacter = currentInvalidCharacter
                End If
            End If
        Next invalidFilenameIndex

        If earliestPosition > 0 Then
            validationMessage = "Filename contains the invalid character """ & matchedInvalidCharacter & """ at position " & CStr(earliestPosition) & "."
        Else
            filenameUpperCase = UCase$(filename)

            Dim reservedDeviceNameIndex As Long
            For reservedDeviceNameIndex = LBound(reservedDeviceNames) To UBound(reservedDeviceNames)
                reservedDeviceName = UCase$(CStr(reservedDeviceNames(reservedDeviceNameIndex)))

                If filenameUpperCase = reservedDeviceName Then
                    validationMessage = "Filename uses the reserved device name """ & filename & """."
                    Exit For
                ElseIf Left$(filenameUpperCase, Len(reservedDeviceName) + 1) = reservedDeviceName & "." Then
                    validationMessage = "Filename uses the reserved device name """ & Left$(filename, Len(reservedDeviceName)) & """."
                    Exit For
                End If
            Next reservedDeviceNameIndex
        End If
    End If

    If validationMessage = "" Then
        lastCharacter = Right$(filename, 1)

        If lastCharacter = "." Then
            validationMessage = "Filename can't end with a period."
        ElseIf lastCharacter = " " Then
            validationMessage = "Filename can't end with a space."
        End If
    End If

    If validationMessage = "" Then
        Dim currentFilenamePosition As Long
        For currentFilenamePosition = 1 To Len(filename)
            currentFilenameCharacterCode = AscW(Mid$(filename, currentFilenamePosition, 1))

            If currentFilenameCharacterCode >= 0 And currentFilenameCharacterCode <= 31 Then
                validationMessage = "Filename contains an invalid control character " & CStr(currentFilenameCharacterCode) & " at position " & CStr(currentFilenamePosition) & "."
                Exit For
            End If
        Next currentFilenamePosition
    End If

    If validationMessage = "" And Len(extension) > 0 Then
        If Left$(extension, 1) = "." Then
            validationMessage = "Filename extension can't start with a period."
        ElseIf StrComp(Right$(filename, Len(extension) + 1), "." & extension, vbTextCompare) <> 0 Then
            validationMessage = "Filename doesn't end with the required extension ""." & extension & """."
        End If
    End If

    If validationMessage <> "" Then
        validationMessage = "Parameter """ & parameterName & """ failed validation. " & validationMessage

        If validation = "" Then
            validation = validationMessage
        Else
            validation = validation & " " & validationMessage
        End If
    End If
End Sub

Sub ValidateFilePath(ByVal filePath As String, ByVal parameterName As String, ByRef validation As String, Optional ByVal extension As String)
    Dim validationMessage As String
    Dim lastSeparator As Long
    Dim directoryPath As String
    Dim filename As String
    Dim fileSystemObject As Object

    lastSeparator = InStrRev(filePath, "\")

    If Len(filePath) = 0 Then
        validationMessage = "File Path can't be blank."
    ElseIf lastSeparator = 0 Then
        validationMessage = "File Path has no separator character (\)."
    End If

    If validationMessage = "" Then
        directoryPath = Left$(filePath, lastSeparator - 1)

        If directoryPath = "" Then
            directoryPath = "\"
        Else
            directoryPath = directoryPath & "\"
        End If

        Call ValidateDirectory(directoryPath, parameterName, validationMessage)

        If validationMessage <> "" Then
            If validation = "" Then
                validation = validationMessage
            Else
                validation = validation & " " & validationMessage
            End If

            Exit Sub
        End If
    End If

    If validationMessage = "" Then
        filename = Mid$(filePath, lastSeparator + 1)

        Call ValidateFilename(filename, parameterName, validationMessage, extension)

        If validationMessage <> "" Then
            If validation = "" Then
                validation = validationMessage
            Else
                validation = validation & " " & validationMessage
            End If

            Exit Sub
        End If
    End If

    If validationMessage = "" Then
        Set fileSystemObject = CreateObject("Scripting.FileSystemObject")

        If fileSystemObject.FileExists(filePath) = False Then
            validationMessage = "File Path doesn't refer to an existing file."
        End If

        Set fileSystemObject = Nothing
    End If

    If validationMessage <> "" Then
        validationMessage = "Parameter """ & parameterName & """ failed validation. " & validationMessage

        If validation = "" Then
            validation = validationMessage
        Else
            validation = validation & " " & validationMessage
        End If
    End If
End Sub

Sub ValidateHexColor(ByVal hexColor As String, ByVal parameterName As String, ByRef validation As String)
    Dim validationMessage As String
    Dim hexadecimalBody As String
    Dim characterIndex As Long
    Dim currentCharacter As String
    Const validHexadecimalCharacters As String = "0123456789ABCDEFabcdef"

    If Len(hexColor) = 0 Then
        validationMessage = "Hex Color can't be blank."
    ElseIf Left$(hexColor, 1) <> "#" Then
        validationMessage = "Hex Color must start with the hash character (#)."
    ElseIf Len(hexColor) <> 7 Then
        validationMessage = "Hex Color must be 7 characters long, including the leading hash character (#)."
    End If

    If validationMessage = "" Then
        hexadecimalBody = Mid$(hexColor, 2)

        For characterIndex = 1 To Len(hexadecimalBody)
            currentCharacter = Mid$(hexadecimalBody, characterIndex, 1)

            If InStr(1, validHexadecimalCharacters, currentCharacter, vbBinaryCompare) = 0 Then
                validationMessage = "Hex Color contains the invalid character """ & currentCharacter & """ at position " & CStr(characterIndex + 1) & "."
                Exit For
            End If
        Next characterIndex
    End If

    If validationMessage <> "" Then
        validationMessage = "Parameter """ & parameterName & """ failed validation. " & validationMessage

        If validation = "" Then
            validation = validationMessage
        Else
            validation = validation & " " & validationMessage
        End If
    End If
End Sub

Sub ValidateNumeric(ByVal numeric As Variant, ByVal numericDataType As String, ByVal floor As Variant, ByVal ceiling As Variant, ByVal parameterName As String, ByRef validation As String)
    Dim validationMessage As String
    Dim actualNumericDataType As String
    Dim actualFloorDataType As String
    Dim actualCeilingDataType As String
    Dim numericValue As Variant
    Dim floorValue As Variant
    Dim ceilingValue As Variant

    Call ValidateWhitelist(numericDataType, parameterName, Array("Byte", "Integer", "Long", "LongLong", "Single", "Double", "Currency", "Decimal"), validationMessage)

    If validationMessage <> "" Then
        If validation = "" Then
            validation = validationMessage
        Else
            validation = validation & " " & validationMessage
        End If

        Exit Sub
    End If

    If IsArray(numeric) = False Or IsArray(floor) = False Or IsArray(ceiling) = False Then
        If IsArray(numeric) = False Then
            validationMessage = "Numeric isn't passed in via an array."
        ElseIf IsArray(floor) = False Then
            validationMessage = "Floor isn't passed in via an array."
        ElseIf IsArray(ceiling) = False Then
            validationMessage = "Ceiling isn't passed in via an array."
        End If
    Else
        If UBound(numeric) < LBound(numeric) Then
            validationMessage = "Numeric array is empty."
        ElseIf UBound(floor) < LBound(floor) Then
            validationMessage = "Floor array is empty."
        ElseIf UBound(ceiling) < LBound(ceiling) Then
            validationMessage = "Ceiling array is empty."
        ElseIf UBound(numeric) > LBound(numeric) Then
            validationMessage = "Numeric array has more than one entry."
        ElseIf UBound(floor) > LBound(floor) Then
            validationMessage = "Floor array has more than one entry."
        ElseIf UBound(ceiling) > LBound(ceiling) Then
            validationMessage = "Ceiling array has more than one entry."
        End If
    End If

    If validationMessage <> "" Then
        validationMessage = "Parameter """ & parameterName & """ failed validation. " & validationMessage

        If validation = "" Then
            validation = validationMessage
        Else
            validation = validation & " " & validationMessage
        End If

        Exit Sub
    End If

    numericValue = numeric(LBound(numeric))
    floorValue = floor(LBound(floor))
    ceilingValue = ceiling(LBound(ceiling))

    Select Case VarType(numericValue)
        Case vbByte
            actualNumericDataType = "Byte"
        Case vbInteger
            actualNumericDataType = "Integer"
        Case vbLong
            actualNumericDataType = "Long"
        Case vbLongLong
            actualNumericDataType = "LongLong"
        Case vbSingle
            actualNumericDataType = "Single"
        Case vbDouble
            actualNumericDataType = "Double"
        Case vbCurrency
            actualNumericDataType = "Currency"
        Case vbDecimal
            actualNumericDataType = "Decimal"
    End Select

    Select Case VarType(floorValue)
        Case vbByte
            actualFloorDataType = "Byte"
        Case vbInteger
            actualFloorDataType = "Integer"
        Case vbLong
            actualFloorDataType = "Long"
        Case vbLongLong
            actualFloorDataType = "LongLong"
        Case vbSingle
            actualFloorDataType = "Single"
        Case vbDouble
            actualFloorDataType = "Double"
        Case vbCurrency
            actualFloorDataType = "Currency"
        Case vbDecimal
            actualFloorDataType = "Decimal"
    End Select

    Select Case VarType(ceilingValue)
        Case vbByte
            actualCeilingDataType = "Byte"
        Case vbInteger
            actualCeilingDataType = "Integer"
        Case vbLong
            actualCeilingDataType = "Long"
        Case vbLongLong
            actualCeilingDataType = "LongLong"
        Case vbSingle
            actualCeilingDataType = "Single"
        Case vbDouble
            actualCeilingDataType = "Double"
        Case vbCurrency
            actualCeilingDataType = "Currency"
        Case vbDecimal
            actualCeilingDataType = "Decimal"
    End Select

    If actualNumericDataType <> numericDataType Then
        validationMessage = "Mismatch between numeric and expected data type."
    ElseIf actualFloorDataType <> numericDataType Then
        validationMessage = "Mismatch between floor and expected data type."
    ElseIf actualCeilingDataType <> numericDataType Then
        validationMessage = "Mismatch between ceiling and expected data type."
    End If

    If validationMessage = "" Then
        If floorValue > ceilingValue Then
            validationMessage = "Floor can't be greater than ceiling."
        ElseIf numericValue < floorValue Then
            validationMessage = "Numeric must be equal to or greater than " & floorValue & "."
        ElseIf numericValue > ceilingValue Then
            validationMessage = "Numeric must be equal to or less than " & ceilingValue & "."
        End If
    End If

    If validationMessage <> "" Then
        validationMessage = "Parameter """ & parameterName & """ failed validation. " & validationMessage

        If validation = "" Then
            validation = validationMessage
        Else
            validation = validation & " " & validationMessage
        End If
    End If
End Sub

Sub ValidateRequiredText(ByVal requiredText As String, ByVal parameterName As String, ByRef validation As String, Optional ByVal floor As Long, Optional ByVal ceiling As Long)
    Dim validationMessage As String
    Dim isWhitespaceOnly As Boolean
    Dim characterIndex As Long
    Dim characterCode As Long

    If Len(requiredText) = 0 Then
        validationMessage = "Required Text can't be blank."
    Else
        isWhitespaceOnly = True
        For characterIndex = 1 To Len(requiredText)
            characterCode = AscW(Mid$(requiredText, characterIndex, 1))

            Select Case characterCode
                Case 9, 10, 11, 12, 13, 32, 160
                Case Else
                    isWhitespaceOnly = False
                    Exit For
            End Select
        Next characterIndex

        If isWhitespaceOnly = True Then
            validationMessage = "Required Text can't be whitespace only."
        ElseIf floor < 0 Then
            validationMessage = "Floor can't be less than 0."
        ElseIf ceiling < 0 Then
            validationMessage = "Ceiling can't be less than 0."
        ElseIf floor > 0 And ceiling > 0 And floor > ceiling Then
            validationMessage = "Floor can't be greater than ceiling."
        ElseIf floor > 0 And Len(requiredText) < floor Then
            validationMessage = "Required Text is shorter than " & CStr(floor) & " character" & IIf(floor = 1, ".", "s.")
        ElseIf ceiling > 0 And Len(requiredText) > ceiling Then
            validationMessage = "Required Text is longer than " & CStr(ceiling) & " character" & IIf(ceiling = 1, ".", "s.")
        End If
    End If

    If validationMessage <> "" Then
        validationMessage = "Parameter """ & parameterName & """ failed validation. " & validationMessage

        If validation = "" Then
            validation = validationMessage
        Else
            validation = validation & " " & validationMessage
        End If
    End If
End Sub

Sub ValidateWhitelist(ByVal argument As String, ByVal parameterName As String, ByVal whitelist As Variant, ByRef validation As String)
    Dim validationMessage As String
    Dim argumentIsWhitelisted As Boolean
    Dim currentWhitelistedWord As String
    Dim whitelistValues As String

    If IsArray(whitelist) = False Then
        validationMessage = "Whitelist isn't passed in via an array."
    ElseIf UBound(whitelist) < LBound(whitelist) Then
        validationMessage = "Whitelist array is empty."
    Else
        Dim index As Long
        For index = LBound(whitelist) To UBound(whitelist)
            currentWhitelistedWord = CStr(whitelist(index))

            If StrComp(currentWhitelistedWord, argument, vbBinaryCompare) = 0 Then
                argumentIsWhitelisted = True
                Exit For
            End If
        Next index

        If argumentIsWhitelisted = False Then
            whitelistValues = Join(whitelist, ", ")

            validationMessage = "Value isn't in the whitelist (" & whitelistValues & ")."
        End If
    End If

    If validationMessage <> "" Then
        validationMessage = "Parameter """ & parameterName & """ failed validation. " & validationMessage

        If validation = "" Then
            validation = validationMessage
        Else
            validation = validation & " " & validationMessage
        End If
    End If
End Sub

Sub ValidateWorkbook(ByVal workbook As Variant, ByVal parameterName As String, ByRef validation As String, Optional ByVal validWorkbook As Boolean)
    Dim validationMessage As String
    Dim workbookName As String

    If IsObject(workbook) = False Then
        validationMessage = "Workbook isn't an object."
    ElseIf workbook Is Nothing = True Then
        If validWorkbook = False Then
            validationMessage = "Workbook isn't assigned."
        End If
    ElseIf validWorkbook = True Then
        validationMessage = "Workbook is already assigned."
    ElseIf TypeName(workbook) <> "Workbook" Then
        validationMessage = "Workbook isn't a valid open workbook."
    Else
        On Error Resume Next
        workbookName = workbook.Name
        If Err.Number <> 0 Or Len(workbookName) = 0 Then
            validationMessage = "Workbook isn't a valid open workbook."
        End If
        On Error GoTo 0
    End If

    If validationMessage <> "" Then
        validationMessage = "Parameter """ & parameterName & """ failed validation. " & validationMessage

        If validation = "" Then
            validation = validationMessage
        Else
            validation = validation & " " & validationMessage
        End If
    End If
End Sub

Sub ValidateWorksheet(ByVal worksheetName As String, ByVal parameterName As String, ByRef validation As String, Optional ByVal validWorksheet As Boolean)
    Dim validationMessage As String
    Dim worksheetNameExists As Boolean
    Const invalidWorksheetCharacters As String = "/\?*:[]"
    Dim currentInvalidCharacter As String
    Dim foundPosition As Long
    Dim earliestPosition As Long
    Dim matchedInvalidCharacter As String

    worksheetNameExists = WorksheetExists(worksheetName)

    If worksheetNameExists = True And validWorksheet = True Then
        validationMessage = "Worksheet already exists."
    ElseIf Len(worksheetName) >= 27 Then
        validationMessage = "Worksheet name is too long, unable to process further."
    ElseIf Len(worksheetName) = 0 Then
        validationMessage = "Worksheet name can't be blank."
    ElseIf Left$(worksheetName, 1) = "'" Then
        validationMessage = "Worksheet name can't start with the apostrophe character (')."
    ElseIf Right$(worksheetName, 1) = "'" Then
        validationMessage = "Worksheet name can't end with the apostrophe character (')."
    ElseIf StrComp(worksheetName, "History", vbTextCompare) = 0 Then
        validationMessage = "Worksheet name is reserved."
    End If

    If validationMessage = "" Then
        Dim index As Long
        For index = 1 To Len(invalidWorksheetCharacters)
            currentInvalidCharacter = Mid$(invalidWorksheetCharacters, index, 1)
            foundPosition = InStr(1, worksheetName, currentInvalidCharacter, vbBinaryCompare)

            If foundPosition > 0 Then
                If earliestPosition = 0 Or foundPosition < earliestPosition Then
                    earliestPosition = foundPosition
                    matchedInvalidCharacter = currentInvalidCharacter
                End If
            End If
        Next index

        If earliestPosition > 0 Then
            validationMessage = "Worksheet name contains the invalid character """ & matchedInvalidCharacter & """ at position " & CStr(earliestPosition) & "."
        End If
    End If

    If validationMessage = "" And worksheetNameExists = False And validWorksheet = False Then
        validationMessage = "Worksheet name not found."
    End If

    If validationMessage <> "" Then
        validationMessage = "Parameter """ & parameterName & """ failed validation. " & validationMessage

        If validation = "" Then
            validation = validationMessage
        Else
            validation = validation & " " & validationMessage
        End If
    End If
End Sub

' Functions: Validation '

Function CellStyleExists(ByVal cellStyleName As String) As Boolean
    Dim cellStyleEntry As Style

    On Error Resume Next
    Set cellStyleEntry = mainWorkbook.Styles(cellStyleName)
    On Error GoTo 0

    If cellStyleEntry Is Nothing = False Then
        CellStyleExists = (StrComp(cellStyleEntry.Name, cellStyleName, vbTextCompare) = 0)
    End If
End Function

Function NamedRangeExists(ByVal namedRange As String) As Boolean
    Dim workbookNamedRange As Name

    On Error Resume Next
    Set workbookNamedRange = mainWorkbook.Names(namedRange)
    On Error GoTo 0

    If workbookNamedRange Is Nothing = False Then
        NamedRangeExists = (StrComp(workbookNamedRange.Name, namedRange, vbTextCompare) = 0)
    End If
End Function

Function WorksheetExists(ByVal worksheetName As String) As Boolean
    Dim worksheetEntry As Worksheet

    On Error Resume Next
    Set worksheetEntry = mainWorkbook.Worksheets(worksheetName)
    On Error GoTo 0

    If worksheetEntry Is Nothing = False Then
        WorksheetExists = (StrComp(worksheetEntry.Name, worksheetName, vbTextCompare) = 0)
    End If
End Function

Function WorksheetIsEmpty(ByVal worksheetName As String) As Variant
    Dim worksheet As Worksheet

    On Error Resume Next
    Set worksheet = mainWorkbook.Worksheets(worksheetName)
    On Error GoTo 0

    If worksheet Is Nothing = True Then
        WorksheetIsEmpty = Null
        Exit Function
    End If

    If StrComp(worksheet.Name, worksheetName, vbTextCompare) <> 0 Then
        WorksheetIsEmpty = Null
        Exit Function
    End If

    If IsEmpty(worksheet.Range("A1").Value) = False Then
        WorksheetIsEmpty = False
        Exit Function
    End If

    If worksheet.Shapes.Count > 0 Then
        WorksheetIsEmpty = False
        Exit Function
    End If

    WorksheetIsEmpty = (Application.WorksheetFunction.CountA(worksheet.UsedRange) = 0)
End Function

' ************ '
' ************ '

Sub Run()
    Call CaptureQpcAndUtcTimestamp(baseQpc, baseUtcTimestamp)
    Call QueryPerformanceFrequency(qpcFrequency)

    Set mainWorkbook = ActiveWorkbook

    Set cellStyles = CreateObject("Scripting.Dictionary")
    Set directories = CreateObject("Scripting.Dictionary")
    Set environment = CreateObject("Scripting.Dictionary")
    Set international = CreateObject("Scripting.Dictionary")
    Set methodRegistry = CreateObject("Scripting.Dictionary")
    Set report = CreateObject("Scripting.Dictionary")
    Set telemetry = CreateObject("Scripting.Dictionary")

    operationSequenceNumber = 1&
    logEngineIsActive = False
    delimiter = "|"
    helperColumn = "Helper Column"
    formulaColumn = "Formula Column"
    sortingColumn = "Sorting Column"
    templateVersion = "v0.40, 2026-08-06"

    report("Creation Date") = Format$(Date, "yyyy-mm-dd")
    report("Original Workbook") = mainWorkbook.FullName

    Set report("Settings") = New Collection

    Call Startup()
    Call Master()
End Sub

' Script is finished when "About" is placed last. '
' When saving the document, choose yes at prompt. '