Attribute VB_Name = "modTransformation"
Option Explicit


Public Sub TransformSalesData()

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim lastCol As Long
    Dim r As Long
    Dim i As Long

    Dim colQuantity As Long
    Dim colUnitPrice As Long
    Dim colUnitCost As Long
    Dim colDiscount As Long
    Dim colRevenue As Long
    Dim colGrossProfit As Long
    Dim colOrderStatus As Long

    Dim outputHeaders As Variant
    Dim outputColumns(1 To 11) As Long

    Dim quantityValue As Variant
    Dim unitPriceValue As Variant
    Dim unitCostValue As Variant
    Dim discountValue As Variant
    Dim sourceRevenue As Variant
    Dim sourceGrossProfit As Variant
    Dim orderStatus As String

    Dim grossSales As Double
    Dim discountAmount As Double
    Dim calculatedRevenue As Double
    Dim totalCost As Double
    Dim calculatedGrossProfit As Double

    Dim recognizedRevenue As Double
    Dim returnedValue As Double
    Dim cancelledValue As Double

    Dim calculationStatus As String

    Dim validCount As Long
    Dim invalidInputCount As Long
    Dim invalidSourceCount As Long
    Dim unknownStatusCount As Long

    Dim previousScreenUpdating As Boolean
    Dim previousEnableEvents As Boolean
    Dim settingsSaved As Boolean

    Dim errorDescription As String
    Dim resultMessage As String

    On Error GoTo ErrorHandler

    previousScreenUpdating = Application.ScreenUpdating
    previousEnableEvents = Application.EnableEvents
    settingsSaved = True

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    Set ws = ThisWorkbook.Worksheets("CLEAN_DATA")

    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    If lastRow < 2 Then
        Err.Raise vbObjectError + 300, _
            "TransformSalesData", _
            "No clean transaction data found."
    End If

    colQuantity = DR_GetHeaderColumn(ws, "quantity")
    colUnitPrice = DR_GetHeaderColumn(ws, "unit_price")
    colUnitCost = DR_GetHeaderColumn(ws, "unit_cost")
    colDiscount = DR_GetHeaderColumn(ws, "discount_pct")
    colRevenue = DR_GetHeaderColumn(ws, "revenue")
    colGrossProfit = DR_GetHeaderColumn(ws, "gross_profit")
    colOrderStatus = DR_GetHeaderColumn(ws, "order_status")

    If colQuantity = 0 Or colUnitPrice = 0 Or _
       colUnitCost = 0 Or colDiscount = 0 Or _
       colRevenue = 0 Or colGrossProfit = 0 Or _
       colOrderStatus = 0 Then

        Err.Raise vbObjectError + 301, _
            "TransformSalesData", _
            "One or more required source columns are missing."

    End If

    outputHeaders = Array( _
        "gross_sales_calc", _
        "discount_amount_calc", _
        "calculated_revenue", _
        "total_cost_calc", _
        "calculated_gross_profit", _
        "revenue_variance", _
        "gross_profit_variance", _
        "recognized_revenue", _
        "returned_revenue_value", _
        "cancelled_order_value", _
        "calculation_status")

    For i = 0 To UBound(outputHeaders)

        outputColumns(i + 1) = _
            DR_GetHeaderColumn(ws, CStr(outputHeaders(i)))

        If outputColumns(i + 1) = 0 Then

            lastCol = lastCol + 1
            outputColumns(i + 1) = lastCol

            ws.Cells(1, lastCol).Value = CStr(outputHeaders(i))

        End If

    Next i

    For i = 1 To 11
        ws.Range( _
            ws.Cells(2, outputColumns(i)), _
            ws.Cells(lastRow, outputColumns(i)) _
        ).ClearContents
    Next i

    For r = 2 To lastRow

        grossSales = 0
        discountAmount = 0
        calculatedRevenue = 0
        totalCost = 0
        calculatedGrossProfit = 0

        recognizedRevenue = 0
        returnedValue = 0
        cancelledValue = 0

        quantityValue = ws.Cells(r, colQuantity).Value
        unitPriceValue = ws.Cells(r, colUnitPrice).Value
        unitCostValue = ws.Cells(r, colUnitCost).Value
        discountValue = ws.Cells(r, colDiscount).Value

        sourceRevenue = ws.Cells(r, colRevenue).Value
        sourceGrossProfit = ws.Cells(r, colGrossProfit).Value

        If IsError(ws.Cells(r, colOrderStatus).Value) Or _
           IsNull(ws.Cells(r, colOrderStatus).Value) Then

            orderStatus = ""

        Else
            orderStatus = UCase$(Trim$( _
                CStr(ws.Cells(r, colOrderStatus).Value)))
        End If

        calculationStatus = "VALID"

        If Not IsUsableNumber(quantityValue) Or _
           Not IsUsableNumber(unitPriceValue) Or _
           Not IsUsableNumber(unitCostValue) Or _
           Not DR_IsValidDiscount(discountValue) Then

            calculationStatus = "INVALID INPUT"

        ElseIf CDbl(quantityValue) <= 0 Or _
               CDbl(unitPriceValue) < 0 Or _
               CDbl(unitCostValue) < 0 Then

            calculationStatus = "INVALID INPUT"

        ElseIf Not IsUsableNumber(sourceRevenue) Or _
               Not IsUsableNumber(sourceGrossProfit) Then

            calculationStatus = "INVALID SOURCE VALUE"

        Else

            grossSales = CDbl(quantityValue) * _
                         CDbl(unitPriceValue)

            discountAmount = grossSales * CDbl(discountValue)

            calculatedRevenue = grossSales - discountAmount

            totalCost = CDbl(quantityValue) * _
                        CDbl(unitCostValue)

            calculatedGrossProfit = calculatedRevenue - totalCost

            ws.Cells(r, outputColumns(1)).Value = grossSales
            ws.Cells(r, outputColumns(2)).Value = discountAmount
            ws.Cells(r, outputColumns(3)).Value = calculatedRevenue
            ws.Cells(r, outputColumns(4)).Value = totalCost
            ws.Cells(r, outputColumns(5)).Value = calculatedGrossProfit

            ws.Cells(r, outputColumns(6)).Value = _
                calculatedRevenue - CDbl(sourceRevenue)

            ws.Cells(r, outputColumns(7)).Value = _
                calculatedGrossProfit - CDbl(sourceGrossProfit)

            Select Case orderStatus

                Case "COMPLETED"
                    recognizedRevenue = calculatedRevenue

                Case "RETURNED"
                    returnedValue = calculatedRevenue

                Case "CANCELLED"
                    cancelledValue = calculatedRevenue

                Case Else
                    calculationStatus = "UNKNOWN ORDER STATUS"

            End Select

            ws.Cells(r, outputColumns(8)).Value = recognizedRevenue
            ws.Cells(r, outputColumns(9)).Value = returnedValue
            ws.Cells(r, outputColumns(10)).Value = cancelledValue

        End If

        ws.Cells(r, outputColumns(11)).Value = calculationStatus

        Select Case calculationStatus

            Case "VALID"
                validCount = validCount + 1

            Case "INVALID INPUT"
                invalidInputCount = invalidInputCount + 1

            Case "INVALID SOURCE VALUE"
                invalidSourceCount = invalidSourceCount + 1

            Case "UNKNOWN ORDER STATUS"
                unknownStatusCount = unknownStatusCount + 1

        End Select

    Next r

    For i = 1 To 10
        ws.Columns(outputColumns(i)).NumberFormat = "#,##0.00"
    Next i

    ws.Rows(1).Font.Bold = True
    ws.Columns.AutoFit

    resultMessage = _
        "Transactions processed: " & Format$(lastRow - 1, "#,##0") & _
        " | Valid: " & Format$(validCount, "#,##0") & _
        " | Invalid input: " & Format$(invalidInputCount, "#,##0") & _
        " | Invalid source: " & Format$(invalidSourceCount, "#,##0") & _
        " | Unknown status: " & Format$(unknownStatusCount, "#,##0")

    If invalidInputCount > 0 Or invalidSourceCount > 0 Or _
       unknownStatusCount > 0 Then

        SetStepResult "FAILED", _
            "Transformation completed with exceptions. " & resultMessage & _
            ". Review calculation_status in CLEAN_DATA."

    Else

        SetStepResult "SUCCESS", resultMessage

    End If

SafeExit:

    If settingsSaved Then
        Application.ScreenUpdating = previousScreenUpdating
        Application.EnableEvents = previousEnableEvents
    End If

    Exit Sub

ErrorHandler:

    errorDescription = Err.description

    SetStepResult "FAILED", _
        "Transformation failed: " & errorDescription

    Resume SafeExit

End Sub


Private Function IsUsableNumber( _
    ByVal inputValue As Variant) As Boolean

    If IsError(inputValue) Then Exit Function
    If IsNull(inputValue) Then Exit Function
    If IsEmpty(inputValue) Then Exit Function

    If VarType(inputValue) = vbString Then
        If Trim$(CStr(inputValue)) = "" Then Exit Function
    End If

    If IsNumeric(inputValue) Then
        IsUsableNumber = True
    End If

End Function

