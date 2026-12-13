Attribute VB_Name = "modImport"
Option Explicit


Private Const EXPECTED_COLUMN_COUNT As Long = 22
Private Const EXPECTED_FILE_COUNT As Long = 5
Private Const EXPECTED_RECORD_COUNT As Long = 10000
Private Const RAW_TABLE_NAME As String = "tblRawData"

Public Sub ImportSalesData()

    Dim wsRaw As Worksheet
    Dim tempWb As Workbook
    Dim tempWs As Worksheet
    Dim backupWb As Workbook
    Dim backupWs As Worksheet
    Dim sourceWb As Workbook
    Dim sourceWs As Worksheet

    Dim folderPath As String
    Dim fileName As String
    Dim fullPath As String

    Dim sourceLastRow As Long
    Dim sourceLastCol As Long
    Dim tempLastRow As Long
    Dim oldLastRow As Long
    Dim oldLastCol As Long
    Dim finalLastCol As Long

    Dim importedFiles As Long
    Dim importedRows As Long

    Dim firstFile As Boolean
    Dim rawDataBackedUp As Boolean
    Dim rawDataChanged As Boolean
    Dim importCommitted As Boolean

    Dim errorDescription As String
    Dim previousScreenUpdating As Boolean
    Dim previousEnableEvents As Boolean
    Dim previousDisplayAlerts As Boolean
    Dim previousCalculation As XlCalculation

    On Error GoTo ErrorHandler

    previousScreenUpdating = Application.ScreenUpdating
    previousEnableEvents = Application.EnableEvents
    previousDisplayAlerts = Application.DisplayAlerts
    previousCalculation = Application.Calculation

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual

    Set wsRaw = ThisWorkbook.Worksheets("RAW_DATA")

    With Application.FileDialog(msoFileDialogFolderPicker)
        .title = "Select Retail Sales Dataset Folder"
        .AllowMultiSelect = False

        If .Show <> -1 Then
            SetStepResult "CANCELLED", _
                "User cancelled the dataset folder selection."
            GoTo SafeExit
        End If

        folderPath = .SelectedItems(1) & Application.PathSeparator
    End With

    Set tempWb = Workbooks.Add(xlWBATWorksheet)
    Set tempWs = tempWb.Worksheets(1)
    tempWs.Name = "IMPORT_STAGING"

    fileName = Dir(folderPath & "*.csv")
    firstFile = True

    Do While Len(fileName) > 0

        fullPath = folderPath & fileName

        Workbooks.OpenText _
            fileName:=fullPath, _
            DataType:=xlDelimited, _
            TextQualifier:=xlTextQualifierDoubleQuote, _
            ConsecutiveDelimiter:=False, _
            Tab:=False, _
            Semicolon:=False, _
            Comma:=True, _
            Space:=False, _
            Other:=False, _
            DecimalSeparator:=".", _
            ThousandsSeparator:=",", _
            Local:=False

        Set sourceWb = ActiveWorkbook
        Set sourceWs = sourceWb.Worksheets(1)

        sourceLastRow = sourceWs.Cells( _
            sourceWs.Rows.Count, 1).End(xlUp).Row

        sourceLastCol = sourceWs.Cells( _
            1, sourceWs.Columns.Count).End(xlToLeft).Column

        If sourceLastRow < 1 Or sourceLastCol <> EXPECTED_COLUMN_COUNT Then
            Err.Raise vbObjectError + 100, "ImportSalesData", _
                "Invalid structure in " & fileName & _
                ". Expected " & EXPECTED_COLUMN_COUNT & _
                " columns; found " & sourceLastCol & "."
        End If

        If firstFile Then

            If Not ValidateHeaderRow(sourceWs, EXPECTED_COLUMN_COUNT) Then
                Err.Raise vbObjectError + 101, "ImportSalesData", _
                    "The first CSV file has blank or duplicate column headers: " & fileName
            End If

            tempWs.Cells(1, 1).Resize( _
                sourceLastRow, sourceLastCol).Value = _
                sourceWs.Cells(1, 1).Resize( _
                sourceLastRow, sourceLastCol).Value

            finalLastCol = sourceLastCol
            firstFile = False

        Else

            If Not HeadersMatch(tempWs, sourceWs, finalLastCol) Then
                Err.Raise vbObjectError + 102, "ImportSalesData", _
                    "Header mismatch in " & fileName
            End If

            If sourceLastRow > 1 Then
                tempLastRow = tempWs.Cells( _
                    tempWs.Rows.Count, 1).End(xlUp).Row

                tempWs.Cells(tempLastRow + 1, 1).Resize( _
                    sourceLastRow - 1, finalLastCol).Value = _
                    sourceWs.Cells(2, 1).Resize( _
                    sourceLastRow - 1, finalLastCol).Value
            End If

        End If

        If sourceLastRow > 1 Then
            importedRows = importedRows + sourceLastRow - 1
        End If

        importedFiles = importedFiles + 1

        sourceWb.Close SaveChanges:=False
        Set sourceWb = Nothing
        Set sourceWs = Nothing

        fileName = Dir()

    Loop

    If importedFiles = 0 Then
        Err.Raise vbObjectError + 103, "ImportSalesData", _
            "No CSV files were found in the selected folder."
    End If

    If importedFiles <> EXPECTED_FILE_COUNT Then
        Err.Raise vbObjectError + 104, "ImportSalesData", _
            "Expected " & EXPECTED_FILE_COUNT & " CSV files, but found " & importedFiles & "."
    End If

    If importedRows <> EXPECTED_RECORD_COUNT Then
        Err.Raise vbObjectError + 105, "ImportSalesData", _
            "Expected " & Format(EXPECTED_RECORD_COUNT, "#,##0") & _
            " transaction records, but found " & _
            Format(importedRows, "#,##0") & "."
    End If

    tempLastRow = tempWs.Cells( _
        tempWs.Rows.Count, 1).End(xlUp).Row

    If tempLastRow <> importedRows + 1 Then
        Err.Raise vbObjectError + 106, "ImportSalesData", _
            "Staging row count does not match the imported record count."
    End If

    Set backupWb = Workbooks.Add(xlWBATWorksheet)
    Set backupWs = backupWb.Worksheets(1)
    backupWs.Name = "RAW_BACKUP"

    oldLastRow = LastUsedRow(wsRaw)
    oldLastCol = LastUsedColumn(wsRaw)

    If oldLastRow > 0 And oldLastCol > 0 Then
        backupWs.Cells(1, 1).Resize(oldLastRow, oldLastCol).Value = _
            wsRaw.Cells(1, 1).Resize(oldLastRow, oldLastCol).Value
        rawDataBackedUp = True
    End If

    rawDataChanged = True

    Do While wsRaw.ListObjects.Count > 0
        wsRaw.ListObjects(1).Unlist
    Loop

    wsRaw.Cells.Clear

    wsRaw.Cells(1, 1).Resize( _
        tempLastRow, finalLastCol).Value = _
        tempWs.Cells(1, 1).Resize( _
        tempLastRow, finalLastCol).Value

    wsRaw.ListObjects.Add( _
        SourceType:=xlSrcRange, _
        Source:=wsRaw.Range( _
            wsRaw.Cells(1, 1), _
            wsRaw.Cells(tempLastRow, finalLastCol)), _
        XlListObjectHasHeaders:=xlYes).Name = RAW_TABLE_NAME

    wsRaw.ListObjects(RAW_TABLE_NAME).TableStyle = "TableStyleMedium4"
    wsRaw.Columns.AutoFit

    importCommitted = True

    SetStepResult "SUCCESS", _
        Format(importedFiles, "#,##0") & " CSV files imported. " & _
        Format(importedRows, "#,##0") & " transactions imported."

    GoTo SafeExit

ErrorHandler:

    errorDescription = Err.description

    On Error Resume Next

    If rawDataChanged And Not importCommitted Then

        Do While wsRaw.ListObjects.Count > 0
            wsRaw.ListObjects(1).Unlist
        Loop

        wsRaw.Cells.Clear

        If rawDataBackedUp Then
            wsRaw.Cells(1, 1).Resize(oldLastRow, oldLastCol).Value = _
                backupWs.Cells(1, 1).Resize(oldLastRow, oldLastCol).Value

            If oldLastRow >= 1 And oldLastCol >= 1 Then
                If Len(Trim$(CStr(wsRaw.Cells(1, 1).Value))) > 0 Then
                    wsRaw.ListObjects.Add( _
                        SourceType:=xlSrcRange, _
                        Source:=wsRaw.Range( _
                            wsRaw.Cells(1, 1), _
                            wsRaw.Cells(oldLastRow, oldLastCol)), _
                        XlListObjectHasHeaders:=xlYes).Name = RAW_TABLE_NAME
                End If
            End If
        End If

    End If

    On Error GoTo 0

    SetStepResult "FAILED", errorDescription

SafeExit:

    On Error Resume Next

    If Not sourceWb Is Nothing Then sourceWb.Close SaveChanges:=False
    If Not tempWb Is Nothing Then tempWb.Close SaveChanges:=False
    If Not backupWb Is Nothing Then backupWb.Close SaveChanges:=False

    Application.ScreenUpdating = previousScreenUpdating
    Application.EnableEvents = previousEnableEvents
    Application.DisplayAlerts = previousDisplayAlerts
    Application.Calculation = previousCalculation

    On Error GoTo 0

End Sub


Private Function ValidateHeaderRow( _
    ByVal sourceWs As Worksheet, _
    ByVal columnCount As Long) As Boolean

    Dim col As Long
    Dim headerText As String
    Dim priorCol As Long
    Dim priorHeader As String

    ValidateHeaderRow = False

    For col = 1 To columnCount

        headerText = Trim$(CStr(sourceWs.Cells(1, col).Value))

        If Len(headerText) = 0 Then Exit Function

        For priorCol = 1 To col - 1
            priorHeader = Trim$(CStr(sourceWs.Cells(1, priorCol).Value))

            If StrComp(headerText, priorHeader, vbTextCompare) = 0 Then
                Exit Function
            End If
        Next priorCol

    Next col

    ValidateHeaderRow = True

End Function


Private Function HeadersMatch( _
    ByVal targetWs As Worksheet, _
    ByVal sourceWs As Worksheet, _
    ByVal columnCount As Long) As Boolean

    Dim col As Long
    Dim targetHeader As String
    Dim sourceHeader As String

    HeadersMatch = False

    For col = 1 To columnCount

        targetHeader = Trim$(CStr(targetWs.Cells(1, col).Value))
        sourceHeader = Trim$(CStr(sourceWs.Cells(1, col).Value))

        If StrComp(targetHeader, sourceHeader, vbTextCompare) <> 0 Then
            Exit Function
        End If

    Next col

    HeadersMatch = True

End Function


Private Function LastUsedRow(ByVal ws As Worksheet) As Long

    Dim foundCell As Range

    Set foundCell = ws.Cells.Find( _
        What:="*", _
        After:=ws.Cells(1, 1), _
        LookIn:=xlFormulas, _
        LookAt:=xlPart, _
        SearchOrder:=xlByRows, _
        SearchDirection:=xlPrevious, _
        MatchCase:=False)

    If foundCell Is Nothing Then
        LastUsedRow = 0
    Else
        LastUsedRow = foundCell.Row
    End If

End Function


Private Function LastUsedColumn(ByVal ws As Worksheet) As Long

    Dim foundCell As Range

    Set foundCell = ws.Cells.Find( _
        What:="*", _
        After:=ws.Cells(1, 1), _
        LookIn:=xlFormulas, _
        LookAt:=xlPart, _
        SearchOrder:=xlByColumns, _
        SearchDirection:=xlPrevious, _
        MatchCase:=False)

    If foundCell Is Nothing Then
        LastUsedColumn = 0
    Else
        LastUsedColumn = foundCell.Column
    End If

End Function

