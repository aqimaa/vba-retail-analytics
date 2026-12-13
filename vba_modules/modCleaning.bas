Attribute VB_Name = "modCleaning"
Option Explicit


Public Sub CleanSalesData()

    Dim wsRaw As Worksheet
    Dim wsClean As Worksheet
    Dim wsLog As Worksheet

    Dim lastRow As Long
    Dim lastCol As Long
    Dim outputRow As Long
    Dim logRow As Long

    Dim colID As Long
    Dim colDate As Long
    Dim colQuantity As Long
    Dim colDiscount As Long
    Dim colCategory As Long

    Dim transactionID As String
    Dim dateValue As Variant
    Dim quantityValue As Variant
    Dim discountValue As Variant
    Dim categoryValue As Variant

    Dim seenIDs As Object

    Dim cleanedRows As Long
    Dim excludedRows As Long
    Dim duplicateRows As Long
    Dim invalidDateRows As Long
    Dim invalidQuantityRows As Long
    Dim invalidDiscountRows As Long
    Dim missingIDRows As Long

    Dim r As Long
    Dim isEligible As Boolean

    Dim previousScreenUpdating As Boolean
    Dim previousEnableEvents As Boolean
    Dim errorDescription As String

    On Error GoTo ErrorHandler

    previousScreenUpdating = Application.ScreenUpdating
    previousEnableEvents = Application.EnableEvents

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    Set wsRaw = ThisWorkbook.Worksheets("RAW_DATA")
    Set wsClean = ThisWorkbook.Worksheets("CLEAN_DATA")


    colID = DR_GetHeaderColumn(wsRaw, "transaction_id")
    colDate = DR_GetHeaderColumn(wsRaw, "transaction_date")
    colQuantity = DR_GetHeaderColumn(wsRaw, "quantity")
    colDiscount = DR_GetHeaderColumn(wsRaw, "discount_pct")
    colCategory = DR_GetHeaderColumn(wsRaw, "category")

    If colID = 0 Or colDate = 0 Or _
       colQuantity = 0 Or colDiscount = 0 Or _
       colCategory = 0 Then

        Err.Raise vbObjectError + 200, _
            "CleanSalesData", _
            "One or more required column headers are missing."

    End If

    lastRow = wsRaw.Cells( _
        wsRaw.Rows.Count, colID).End(xlUp).Row

    lastCol = wsRaw.Cells( _
        1, wsRaw.Columns.Count).End(xlToLeft).Column

    If lastRow < 2 Then

        Err.Raise vbObjectError + 201, _
            "CleanSalesData", _
            "No transaction data found in RAW_DATA."

    End If


    Do While wsClean.ListObjects.Count > 0
        wsClean.ListObjects(1).Unlist
    Loop

    wsClean.Cells.Clear

    wsClean.Cells(1, 1).Resize(1, lastCol).Value = _
        wsRaw.Cells(1, 1).Resize(1, lastCol).Value

    Set wsLog = GetOrCreateCleaningLog()

    Do While wsLog.ListObjects.Count > 0
        wsLog.ListObjects(1).Unlist
    Loop

    wsLog.Cells.Clear

    wsLog.Range("A1:F1").Value = Array( _
        "Source Row", _
        "Transaction ID", _
        "Issue Type", _
        "Field", _
        "Original Value", _
        "Action")

    logRow = 2
    outputRow = 2

    Set seenIDs = CreateObject("Scripting.Dictionary")
    seenIDs.CompareMode = vbTextCompare


    For r = 2 To lastRow

        transactionID = SafeCleaningText( _
            wsRaw.Cells(r, colID).Value)

        dateValue = wsRaw.Cells(r, colDate).Value
        quantityValue = wsRaw.Cells(r, colQuantity).Value
        discountValue = wsRaw.Cells(r, colDiscount).Value

        isEligible = True

        If DR_IsBlank(wsRaw.Cells(r, colID).Value) Then

            AddCleaningLog wsLog, logRow, r, _
                transactionID, "MISSING_VALUE", _
                "transaction_id", _
                wsRaw.Cells(r, colID).Value, _
                "EXCLUDED"

            missingIDRows = missingIDRows + 1
            isEligible = False

        End If

        If Not DR_IsValidDate(dateValue) Then

            AddCleaningLog wsLog, logRow, r, _
                transactionID, "INVALID_DATE", _
                "transaction_date", dateValue, _
                "EXCLUDED"

            invalidDateRows = invalidDateRows + 1
            isEligible = False

        End If

        If Not DR_IsPositiveNumber(quantityValue) Then

            AddCleaningLog wsLog, logRow, r, _
                transactionID, "INVALID_QUANTITY", _
                "quantity", quantityValue, _
                "EXCLUDED"

            invalidQuantityRows = invalidQuantityRows + 1
            isEligible = False

        End If

        If Not DR_IsValidDiscount(discountValue) Then

            AddCleaningLog wsLog, logRow, r, _
                transactionID, "INVALID_DISCOUNT", _
                "discount_pct", discountValue, _
                "EXCLUDED"

            invalidDiscountRows = invalidDiscountRows + 1
            isEligible = False

        End If

        If Not isEligible Then

            excludedRows = excludedRows + 1
            GoTo NextRecord

        End If

        If seenIDs.Exists(transactionID) Then

            AddCleaningLog wsLog, logRow, r, _
                transactionID, "DUPLICATE_ID", _
                "transaction_id", transactionID, _
                "EXCLUDED"

            duplicateRows = duplicateRows + 1
            excludedRows = excludedRows + 1

            GoTo NextRecord

        End If

        seenIDs.Add transactionID, r

        wsClean.Cells(outputRow, 1).Resize( _
            1, lastCol).Value = _
            wsRaw.Cells(r, 1).Resize( _
            1, lastCol).Value

        categoryValue = wsClean.Cells( _
            outputRow, colCategory).Value

        If Not DR_IsBlank(categoryValue) Then

            wsClean.Cells(outputRow, colCategory).Value = _
                DR_NormalizeCategory(categoryValue)

        End If

        cleanedRows = cleanedRows + 1
        outputRow = outputRow + 1

NextRecord:

    Next r

    If cleanedRows = 0 Then

        Err.Raise vbObjectError + 202, _
            "CleanSalesData", _
            "Cleaning produced no valid transaction records."

    End If


    wsClean.ListObjects.Add( _
        SourceType:=xlSrcRange, _
        Source:=wsClean.Range( _
            wsClean.Cells(1, 1), _
            wsClean.Cells(cleanedRows + 1, lastCol)), _
        XlListObjectHasHeaders:=xlYes).Name = "tblCleanData"

    wsClean.ListObjects("tblCleanData").TableStyle = _
        "TableStyleMedium4"


    If logRow > 2 Then

        wsLog.ListObjects.Add( _
            SourceType:=xlSrcRange, _
            Source:=wsLog.Range("A1:F" & logRow - 1), _
            XlListObjectHasHeaders:=xlYes).Name = _
            "tblCleaningLog"

        wsLog.ListObjects("tblCleaningLog").TableStyle = _
            "TableStyleMedium4"

    Else

        wsLog.Range("A2").Value = _
            "No records excluded."

    End If

    With wsClean
        .Rows(1).Font.Bold = True
        .Columns.AutoFit
    End With

    With wsLog
        .Rows(1).Font.Bold = True
        .Rows(1).Font.Color = RGB(255, 255, 255)
        .Rows(1).Interior.Color = RGB(37, 75, 58)
        .Columns.AutoFit
    End With


    SetStepResult "SUCCESS", _
        Format(cleanedRows, "#,##0") & _
        " valid records retained. " & _
        Format(excludedRows, "#,##0") & _
        " records excluded. " & _
        Format(duplicateRows, "#,##0") & _
        " duplicates, " & _
        Format(invalidDateRows, "#,##0") & _
        " invalid dates, " & _
        Format(invalidQuantityRows, "#,##0") & _
        " invalid quantities, " & _
        Format(invalidDiscountRows, "#,##0") & _
        " invalid discounts."

SafeExit:

    Application.ScreenUpdating = previousScreenUpdating
    Application.EnableEvents = previousEnableEvents

    Exit Sub

ErrorHandler:

    errorDescription = Err.description

    SetStepResult "FAILED", errorDescription

    Resume SafeExit

End Sub


Private Function GetOrCreateCleaningLog() As Worksheet

    On Error Resume Next

    Set GetOrCreateCleaningLog = _
        ThisWorkbook.Worksheets("CLEANING_LOG")

    On Error GoTo 0

    If GetOrCreateCleaningLog Is Nothing Then

        Set GetOrCreateCleaningLog = _
            ThisWorkbook.Worksheets.Add( _
                After:=ThisWorkbook.Worksheets( _
                    ThisWorkbook.Worksheets.Count))

        GetOrCreateCleaningLog.Name = "CLEANING_LOG"

    End If

End Function


Private Sub AddCleaningLog( _
    ByVal ws As Worksheet, _
    ByRef logRow As Long, _
    ByVal sourceRow As Long, _
    ByVal transactionID As String, _
    ByVal issueType As String, _
    ByVal fieldName As String, _
    ByVal originalValue As Variant, _
    ByVal action As String)

    ws.Cells(logRow, 1).Value = sourceRow
    ws.Cells(logRow, 2).Value = transactionID
    ws.Cells(logRow, 3).Value = issueType
    ws.Cells(logRow, 4).Value = fieldName
    ws.Cells(logRow, 5).Value = SafeCleaningText(originalValue)
    ws.Cells(logRow, 6).Value = action

    logRow = logRow + 1

End Sub


Private Function SafeCleaningText( _
    ByVal cellValue As Variant) As String

    If IsError(cellValue) Then

        SafeCleaningText = "[Cell Error]"

    ElseIf IsNull(cellValue) Or IsEmpty(cellValue) Then

        SafeCleaningText = ""

    Else

        SafeCleaningText = Trim$(CStr(cellValue))

    End If

End Function

