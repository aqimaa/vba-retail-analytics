Attribute VB_Name = "modValidation"
Option Explicit


Public Sub ValidateSalesData()

    Dim wsRaw As Worksheet
    Dim wsQuality As Worksheet

    Dim lastRow As Long
    Dim rowNum As Long
    Dim issueRow As Long
    Dim issueCount As Long

    Dim colTransactionID As Long
    Dim colTransactionDate As Long
    Dim colCustomerID As Long
    Dim colCategory As Long
    Dim colQuantity As Long
    Dim colDiscount As Long
    Dim colPaymentMethod As Long
    Dim colSalespersonID As Long

    Dim transactionID As String
    Dim categoryName As String

    Dim duplicateIDs As Object
    Dim lastCell As Range

    Dim transactionValue As Variant
    Dim customerValue As Variant
    Dim paymentValue As Variant
    Dim salespersonValue As Variant
    Dim dateValue As Variant
    Dim quantityValue As Variant
    Dim discountValue As Variant
    Dim categoryValue As Variant

    Dim previousScreenUpdating As Boolean
    Dim errorDescription As String

    On Error GoTo ErrorHandler

    previousScreenUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False

    Set wsRaw = ThisWorkbook.Worksheets("RAW_DATA")
    Set wsQuality = ThisWorkbook.Worksheets("DATA_QUALITY")


    Set lastCell = wsRaw.Cells.Find( _
        What:="*", _
        After:=wsRaw.Cells(1, 1), _
        LookIn:=xlFormulas, _
        LookAt:=xlPart, _
        SearchOrder:=xlByRows, _
        SearchDirection:=xlPrevious)

    If lastCell Is Nothing Then

        Err.Raise vbObjectError + 400, _
            "ValidateSalesData", _
            "No transaction data found in RAW_DATA."

    End If

    lastRow = lastCell.Row

    If lastRow < 2 Then

        Err.Raise vbObjectError + 401, _
            "ValidateSalesData", _
            "RAW_DATA does not contain transaction records."

    End If


    colTransactionID = DR_GetHeaderColumn(wsRaw, "transaction_id")
    colTransactionDate = DR_GetHeaderColumn(wsRaw, "transaction_date")
    colCustomerID = DR_GetHeaderColumn(wsRaw, "customer_id")
    colCategory = DR_GetHeaderColumn(wsRaw, "category")
    colQuantity = DR_GetHeaderColumn(wsRaw, "quantity")
    colDiscount = DR_GetHeaderColumn(wsRaw, "discount_pct")
    colPaymentMethod = DR_GetHeaderColumn(wsRaw, "payment_method")
    colSalespersonID = DR_GetHeaderColumn(wsRaw, "salesperson_id")

    If colTransactionID = 0 Or _
       colTransactionDate = 0 Or _
       colCustomerID = 0 Or _
       colCategory = 0 Or _
       colQuantity = 0 Or _
       colDiscount = 0 Or _
       colPaymentMethod = 0 Or _
       colSalespersonID = 0 Then

        Err.Raise vbObjectError + 402, _
            "ValidateSalesData", _
            "One or more required column headers are missing."

    End If


    Do While wsQuality.ListObjects.Count > 0
        wsQuality.ListObjects(1).Unlist
    Loop

    wsQuality.Cells.Clear

    wsQuality.Range("A1:H1").Value = Array( _
        "Source Row", _
        "Transaction ID", _
        "Issue Type", _
        "Field", _
        "Original Value", _
        "Severity", _
        "Recommended Action", _
        "Review Status")

    issueRow = 2
    issueCount = 0

    Set duplicateIDs = CreateObject("Scripting.Dictionary")
    duplicateIDs.CompareMode = vbTextCompare


    For rowNum = 2 To lastRow

        transactionValue = wsRaw.Cells( _
            rowNum, colTransactionID).Value

        customerValue = wsRaw.Cells( _
            rowNum, colCustomerID).Value

        paymentValue = wsRaw.Cells( _
            rowNum, colPaymentMethod).Value

        salespersonValue = wsRaw.Cells( _
            rowNum, colSalespersonID).Value

        dateValue = wsRaw.Cells( _
            rowNum, colTransactionDate).Value

        quantityValue = wsRaw.Cells( _
            rowNum, colQuantity).Value

        discountValue = wsRaw.Cells( _
            rowNum, colDiscount).Value

        categoryValue = wsRaw.Cells( _
            rowNum, colCategory).Value

        transactionID = SafeValueText(transactionValue)

        If DR_IsBlank(transactionValue) Then

            AddQualityIssue wsQuality, issueRow, issueCount, _
                rowNum, "", "MISSING_VALUE", _
                "transaction_id", transactionValue

        Else

            If duplicateIDs.Exists(transactionID) Then

                AddQualityIssue wsQuality, issueRow, issueCount, _
                    rowNum, transactionID, "DUPLICATE_ID", _
                    "transaction_id", transactionValue

            Else

                duplicateIDs.Add transactionID, rowNum

            End If

        End If

        If DR_IsBlank(customerValue) Then

            AddQualityIssue wsQuality, issueRow, issueCount, _
                rowNum, transactionID, "MISSING_VALUE", _
                "customer_id", customerValue

        End If

        If DR_IsBlank(paymentValue) Then

            AddQualityIssue wsQuality, issueRow, issueCount, _
                rowNum, transactionID, "MISSING_VALUE", _
                "payment_method", paymentValue

        End If

        If DR_IsBlank(salespersonValue) Then

            AddQualityIssue wsQuality, issueRow, issueCount, _
                rowNum, transactionID, "MISSING_VALUE", _
                "salesperson_id", salespersonValue

        End If

        If Not DR_IsValidDate(dateValue) Then

            AddQualityIssue wsQuality, issueRow, issueCount, _
                rowNum, transactionID, "INVALID_DATE", _
                "transaction_date", dateValue

        End If

        If Not DR_IsPositiveNumber(quantityValue) Then

            AddQualityIssue wsQuality, issueRow, issueCount, _
                rowNum, transactionID, "INVALID_QUANTITY", _
                "quantity", quantityValue

        End If

        If Not DR_IsValidDiscount(discountValue) Then

            AddQualityIssue wsQuality, issueRow, issueCount, _
                rowNum, transactionID, "INVALID_DISCOUNT", _
                "discount_pct", discountValue

        End If

        If Not DR_IsBlank(categoryValue) Then

            categoryName = SafeValueText(categoryValue)

            If StrComp( _
                categoryName, _
                DR_NormalizeCategory(categoryName), _
                vbBinaryCompare) <> 0 Then

                AddQualityIssue wsQuality, issueRow, issueCount, _
                    rowNum, transactionID, _
                    "INCONSISTENT_CATEGORY", _
                    "category", categoryValue

            End If

        End If

    Next rowNum


    With wsQuality

        .Rows(1).Font.Bold = True
        .Rows(1).Font.Color = RGB(255, 255, 255)
        .Rows(1).Interior.Color = RGB(37, 75, 58)

        If issueCount > 0 Then

            .ListObjects.Add( _
                SourceType:=xlSrcRange, _
                Source:=.Range("A1:H" & issueRow - 1), _
                XlListObjectHasHeaders:=xlYes).Name = _
                "tblDataQuality"

            .ListObjects("tblDataQuality").TableStyle = _
                "TableStyleMedium4"

        Else

            .Range("A2").Value = _
                "No data quality issues found."

        End If

        .Columns("A:H").AutoFit

    End With


    SetStepResult "SUCCESS", _
        Format(lastRow - 1, "#,##0") & _
        " transactions validated. " & _
        Format(issueCount, "#,##0") & _
        " data quality issues detected."

SafeExit:

    Application.ScreenUpdating = previousScreenUpdating

    Exit Sub

ErrorHandler:

    errorDescription = Err.description

    SetStepResult "FAILED", errorDescription

    Resume SafeExit

End Sub


Private Sub AddQualityIssue( _
    ByVal ws As Worksheet, _
    ByRef issueRow As Long, _
    ByRef issueCount As Long, _
    ByVal sourceRow As Long, _
    ByVal transactionID As String, _
    ByVal issueType As String, _
    ByVal fieldName As String, _
    ByVal originalValue As Variant)

    ws.Cells(issueRow, 1).Value = sourceRow
    ws.Cells(issueRow, 2).Value = transactionID
    ws.Cells(issueRow, 3).Value = issueType
    ws.Cells(issueRow, 4).Value = fieldName
    ws.Cells(issueRow, 5).Value = SafeValueText(originalValue)
    ws.Cells(issueRow, 6).Value = DR_GetSeverity(issueType)
    ws.Cells(issueRow, 7).Value = DR_GetRecommendedAction(issueType)
    ws.Cells(issueRow, 8).Value = "PENDING"

    issueRow = issueRow + 1
    issueCount = issueCount + 1

End Sub


Private Function SafeValueText( _
    ByVal cellValue As Variant) As String

    If IsError(cellValue) Then

        SafeValueText = "[Cell Error]"

    ElseIf IsNull(cellValue) Or IsEmpty(cellValue) Then

        SafeValueText = ""

    Else

        SafeValueText = Trim$(CStr(cellValue))

    End If

End Function

