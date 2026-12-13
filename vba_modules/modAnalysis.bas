Attribute VB_Name = "modAnalysis"
Option Explicit

Public Sub RunSalesAnalysis()

    Dim wsData As Worksheet
    Dim wsAnalysis As Worksheet

    Dim lastRow As Long
    Dim r As Long

    Dim colTransactionDate As Long
    Dim colBranch As Long
    Dim colCategory As Long
    Dim colChannel As Long
    Dim colStatus As Long
    Dim colRevenue As Long
    Dim colProfit As Long
    Dim colQuantity As Long
    Dim colCalculationStatus As Long
    Dim colCalculatedRevenue As Long
    Dim colProductName As Long
    Dim colCustomerSegment As Long
    Dim colPaymentMethod As Long
    Dim colSalesperson As Long

    Dim branchDict As Object
    Dim categoryDict As Object
    Dim channelDict As Object
    Dim monthDict As Object
    Dim statusDict As Object
    Dim productDict As Object
    Dim segmentDict As Object
    Dim paymentDict As Object
    Dim salespersonDict As Object

    Dim orderStatus As String
    Dim branchName As String
    Dim categoryName As String
    Dim channelName As String
    Dim monthKey As String
    Dim productName As String
    Dim customerSegment As String
    Dim paymentMethod As String
    Dim salespersonID As String

    Dim revenue As Double
    Dim profit As Double
    Dim quantity As Double
    Dim transactionRevenue As Double

    Dim completedOrders As Long
    Dim cancelledOrders As Long
    Dim returnedOrders As Long
    Dim totalOrders As Long

    Dim totalRevenue As Double
    Dim totalProfit As Double
    Dim totalQuantity As Double

    Dim grossMargin As Double
    Dim averageOrderValue As Double

    Dim previousScreenUpdating As Boolean
    Dim previousEnableEvents As Boolean
    Dim settingsSaved As Boolean
    Dim errorDescription As String

    On Error GoTo ErrorHandler

    previousScreenUpdating = Application.ScreenUpdating
    previousEnableEvents = Application.EnableEvents
    settingsSaved = True

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    Set wsData = ThisWorkbook.Worksheets("CLEAN_DATA")
    Set wsAnalysis = ThisWorkbook.Worksheets("ANALYSIS")

    lastRow = wsData.Cells( _
        wsData.Rows.Count, 1).End(xlUp).Row

    If lastRow < 2 Then

        Err.Raise vbObjectError + 400, _
            "RunSalesAnalysis", _
            "No clean transaction data found."

    End If

    colTransactionDate = DR_GetHeaderColumn( _
        wsData, "transaction_date")

    colBranch = DR_GetHeaderColumn( _
        wsData, "branch_name")

    colCategory = DR_GetHeaderColumn( _
        wsData, "category")

    colChannel = DR_GetHeaderColumn( _
        wsData, "sales_channel")

    colStatus = DR_GetHeaderColumn( _
        wsData, "order_status")

    colRevenue = DR_GetHeaderColumn( _
        wsData, "recognized_revenue")

    colProfit = DR_GetHeaderColumn( _
        wsData, "calculated_gross_profit")

    colQuantity = DR_GetHeaderColumn( _
        wsData, "quantity")

    colCalculationStatus = DR_GetHeaderColumn( _
        wsData, "calculation_status")

    colCalculatedRevenue = DR_GetHeaderColumn( _
        wsData, "calculated_revenue")

    colProductName = DR_GetHeaderColumn( _
        wsData, "product_name")

    colCustomerSegment = DR_GetHeaderColumn( _
        wsData, "customer_segment")

    colPaymentMethod = DR_GetHeaderColumn( _
        wsData, "payment_method")

    colSalesperson = DR_GetHeaderColumn( _
        wsData, "salesperson_id")

    If colTransactionDate = 0 Or _
       colBranch = 0 Or _
       colCategory = 0 Or _
       colChannel = 0 Or _
       colStatus = 0 Or _
       colRevenue = 0 Or _
       colProfit = 0 Or _
       colQuantity = 0 Or _
       colCalculationStatus = 0 Or _
       colCalculatedRevenue = 0 Or _
       colProductName = 0 Or _
       colCustomerSegment = 0 Or _
       colPaymentMethod = 0 Or _
       colSalesperson = 0 Then

        Err.Raise vbObjectError + 400, _
            "RunSalesAnalysis", _
            "One or more required analysis columns are missing."

    End If

    Set branchDict = CreateObject("Scripting.Dictionary")
    Set categoryDict = CreateObject("Scripting.Dictionary")
    Set channelDict = CreateObject("Scripting.Dictionary")
    Set monthDict = CreateObject("Scripting.Dictionary")
    Set statusDict = CreateObject("Scripting.Dictionary")

    Set productDict = CreateObject("Scripting.Dictionary")
    Set segmentDict = CreateObject("Scripting.Dictionary")
    Set paymentDict = CreateObject("Scripting.Dictionary")
    Set salespersonDict = CreateObject("Scripting.Dictionary")

    branchDict.CompareMode = vbTextCompare
    categoryDict.CompareMode = vbTextCompare
    channelDict.CompareMode = vbTextCompare
    monthDict.CompareMode = vbTextCompare
    statusDict.CompareMode = vbTextCompare

    productDict.CompareMode = vbTextCompare
    segmentDict.CompareMode = vbTextCompare
    paymentDict.CompareMode = vbTextCompare
    salespersonDict.CompareMode = vbTextCompare

    For r = 2 To lastRow

        If UCase(Trim(CStr( _
            wsData.Cells(r, colCalculationStatus).Value))) <> "VALID" Then

            Err.Raise vbObjectError + 401, _
                "RunSalesAnalysis", _
                "Invalid calculation status at CLEAN_DATA row " & r

        End If

        orderStatus = UCase(Trim(CStr( _
            wsData.Cells(r, colStatus).Value)))

        If Not IsNumeric(wsData.Cells(r, colRevenue).Value) Or _
           Not IsNumeric(wsData.Cells(r, colProfit).Value) Or _
           Not IsNumeric(wsData.Cells(r, colQuantity).Value) Or _
           Not IsNumeric(wsData.Cells(r, colCalculatedRevenue).Value) Then

            Err.Raise vbObjectError + 402, _
                "RunSalesAnalysis", _
                "Invalid numeric value at CLEAN_DATA row " & r

        End If

        revenue = CDbl(wsData.Cells(r, colRevenue).Value)
        profit = CDbl(wsData.Cells(r, colProfit).Value)
        quantity = CDbl(wsData.Cells(r, colQuantity).Value)

        transactionRevenue = CDbl( _
            wsData.Cells(r, colCalculatedRevenue).Value)

        totalOrders = totalOrders + 1

        AddAnalysisAggregate statusDict, orderStatus, _
            transactionRevenue, profit, 1, quantity

        Select Case orderStatus

            Case "COMPLETED"

                completedOrders = completedOrders + 1

                totalRevenue = totalRevenue + revenue
                totalProfit = totalProfit + profit
                totalQuantity = totalQuantity + quantity

                branchName = Trim(CStr( _
                    wsData.Cells(r, colBranch).Value))

                categoryName = Trim(CStr( _
                    wsData.Cells(r, colCategory).Value))

                channelName = Trim(CStr( _
                    wsData.Cells(r, colChannel).Value))

                productName = Trim(CStr( _
                    wsData.Cells(r, colProductName).Value))

                customerSegment = Trim(CStr( _
                    wsData.Cells(r, colCustomerSegment).Value))

                paymentMethod = Trim(CStr( _
                    wsData.Cells(r, colPaymentMethod).Value))

                salespersonID = Trim(CStr( _
                    wsData.Cells(r, colSalesperson).Value))

                If IsDate(wsData.Cells( _
                    r, colTransactionDate).Value) Then

                    monthKey = Format( _
                        CDate(wsData.Cells( _
                        r, colTransactionDate).Value), "yyyy-mm")

                    AddAnalysisAggregate monthDict, monthKey, _
                        revenue, profit, 1, quantity

                End If

                AddAnalysisAggregate branchDict, branchName, _
                    revenue, profit, 1, quantity

                AddAnalysisAggregate categoryDict, categoryName, _
                    revenue, profit, 1, quantity

                AddAnalysisAggregate channelDict, channelName, _
                    revenue, profit, 1, quantity

                AddAnalysisAggregate productDict, productName, _
                    revenue, profit, 1, quantity

                AddAnalysisAggregate segmentDict, customerSegment, _
                    revenue, profit, 1, quantity

                AddAnalysisAggregate paymentDict, paymentMethod, _
                    revenue, profit, 1, quantity

                AddAnalysisAggregate salespersonDict, salespersonID, _
                    revenue, profit, 1, quantity

            Case "CANCELLED"

                cancelledOrders = cancelledOrders + 1

            Case "RETURNED"

                returnedOrders = returnedOrders + 1

            Case Else

                Err.Raise vbObjectError + 403, _
                    "RunSalesAnalysis", _
                    "Unknown order status at row " & r

        End Select

    Next r

    If totalOrders <> lastRow - 1 Then

        Err.Raise vbObjectError + 404, _
            "RunSalesAnalysis", _
            "Transaction count reconciliation failed."

    End If

    If completedOrders + cancelledOrders + returnedOrders _
        <> totalOrders Then

        Err.Raise vbObjectError + 405, _
            "RunSalesAnalysis", _
            "Order status reconciliation failed."

    End If

    If totalRevenue <> 0 Then
        grossMargin = totalProfit / totalRevenue
    Else
        grossMargin = 0
    End If

    If completedOrders > 0 Then
        averageOrderValue = totalRevenue / completedOrders
    Else
        averageOrderValue = 0
    End If

    wsAnalysis.Cells.Clear

    wsAnalysis.Range("A1").Value = _
        "RETAIL SALES & PROFITABILITY"

    wsAnalysis.Range("A2").Value = _
        "BUSINESS PERFORMANCE ANALYSIS"

    wsAnalysis.Range("A4").Value = _
        "KEY PERFORMANCE INDICATORS"

    wsAnalysis.Range("B4").Value = "VALUE"

    wsAnalysis.Range("A5").Value = "Recognized Revenue"
    wsAnalysis.Range("B5").Value = totalRevenue

    wsAnalysis.Range("A6").Value = "Gross Profit"
    wsAnalysis.Range("B6").Value = totalProfit

    wsAnalysis.Range("A7").Value = "Gross Margin"
    wsAnalysis.Range("B7").Value = grossMargin

    wsAnalysis.Range("A8").Value = "Completed Orders"
    wsAnalysis.Range("B8").Value = completedOrders

    wsAnalysis.Range("A9").Value = "Cancelled Orders"
    wsAnalysis.Range("B9").Value = cancelledOrders

    wsAnalysis.Range("A10").Value = "Returned Orders"
    wsAnalysis.Range("B10").Value = returnedOrders

    wsAnalysis.Range("A11").Value = "Average Order Value"
    wsAnalysis.Range("B11").Value = averageOrderValue

    WriteAnalysisTable wsAnalysis, branchDict, _
        "BRANCH PERFORMANCE", 14, 1

    WriteAnalysisTable wsAnalysis, categoryDict, _
        "CATEGORY PERFORMANCE", 14, 7

    WriteAnalysisTable wsAnalysis, channelDict, _
        "SALES CHANNEL PERFORMANCE", 30, 1

    WriteAnalysisTable wsAnalysis, monthDict, _
        "MONTHLY PERFORMANCE", 30, 7

    WriteAnalysisTable wsAnalysis, statusDict, _
        "ORDER STATUS SUMMARY", 46, 1

    SortMonthlyPerformance wsAnalysis

    WriteDetailedAnalysisTable wsAnalysis, productDict, _
        "TOP 10 PRODUCTS BY REVENUE", 54, 10

    WriteDetailedAnalysisTable wsAnalysis, productDict, _
        "PRODUCT PROFITABILITY", 68, 0

    WriteDetailedAnalysisTable wsAnalysis, segmentDict, _
        "CUSTOMER SEGMENT ANALYSIS", 112, 0

    WriteDetailedAnalysisTable wsAnalysis, paymentDict, _
        "PAYMENT METHOD ANALYSIS", 120, 0

    WriteDetailedAnalysisTable wsAnalysis, salespersonDict, _
        "SALESPERSON PERFORMANCE", 130, 0

    With wsAnalysis

        .Range("A1").Font.Size = 18
        .Range("A1").Font.Bold = True

        .Range("A2").Font.Italic = True

        .Range("A4:B4").Font.Bold = True

        .Range("B5:B6").NumberFormat = _
            """IDR ""#,##0.00"

        .Range("B7").NumberFormat = "0.00%"

        .Range("B8:B10").NumberFormat = "#,##0"

        .Range("B11").NumberFormat = _
            """IDR ""#,##0.00"

        .Columns.AutoFit

    End With

    SetStepResult "SUCCESS", _
        "Sales analysis completed. " & _
        "Total transactions: " & Format(totalOrders, "#,##0") & _
        " | Completed: " & Format(completedOrders, "#,##0") & _
        " | Cancelled: " & Format(cancelledOrders, "#,##0") & _
        " | Returned: " & Format(returnedOrders, "#,##0") & _
        " | Revenue: IDR " & Format(totalRevenue, "#,##0.00") & _
        " | Gross Profit: IDR " & Format(totalProfit, "#,##0.00")

SafeExit:

    If settingsSaved Then
        Application.ScreenUpdating = previousScreenUpdating
        Application.EnableEvents = previousEnableEvents
    End If

    Exit Sub

ErrorHandler:

    errorDescription = Err.description

    SetStepResult "FAILED", _
        "Sales analysis failed: " & errorDescription

    Resume SafeExit

End Sub


Private Sub AddAnalysisAggregate( _
    ByVal dict As Object, _
    ByVal key As String, _
    ByVal revenue As Double, _
    ByVal profit As Double, _
    ByVal orders As Double, _
    ByVal quantity As Double)

    Dim values As Variant

    If Len(Trim(key)) = 0 Then
        key = "Unknown"
    End If

    If dict.Exists(key) Then

        values = dict(key)

    Else

        values = Array(0#, 0#, 0#, 0#)

    End If

    values(0) = values(0) + revenue
    values(1) = values(1) + profit
    values(2) = values(2) + orders
    values(3) = values(3) + quantity

    dict(key) = values

End Sub


Private Sub WriteAnalysisTable( _
    ByVal ws As Worksheet, _
    ByVal dict As Object, _
    ByVal tableTitle As String, _
    ByVal startRow As Long, _
    ByVal startCol As Long)

    Dim key As Variant
    Dim values As Variant
    Dim outputRow As Long

    ws.Cells(startRow, startCol).Value = tableTitle

    ws.Cells(startRow + 1, startCol).Resize(1, 5).Value = _
        Array( _
            "Dimension", _
            "Revenue", _
            "Gross Profit", _
            "Orders", _
            "Quantity")

    outputRow = startRow + 2

    For Each key In dict.keys

        values = dict(key)

        ws.Cells(outputRow, startCol).Value = key
        ws.Cells(outputRow, startCol + 1).Value = values(0)
        ws.Cells(outputRow, startCol + 2).Value = values(1)
        ws.Cells(outputRow, startCol + 3).Value = values(2)
        ws.Cells(outputRow, startCol + 4).Value = values(3)

        outputRow = outputRow + 1

    Next key

    ws.Range( _
        ws.Cells(startRow, startCol), _
        ws.Cells(startRow, startCol + 4) _
    ).Font.Bold = True

    ws.Range( _
        ws.Cells(startRow + 1, startCol), _
        ws.Cells(startRow + 1, startCol + 4) _
    ).Font.Bold = True

    If outputRow > startRow + 2 Then

        ws.Range( _
            ws.Cells(startRow + 2, startCol + 1), _
            ws.Cells(outputRow - 1, startCol + 2) _
        ).NumberFormat = "#,##0.00"

        ws.Range( _
            ws.Cells(startRow + 2, startCol + 3), _
            ws.Cells(outputRow - 1, startCol + 4) _
        ).NumberFormat = "#,##0"

    End If

End Sub


Private Sub WriteDetailedAnalysisTable( _
    ByVal ws As Worksheet, _
    ByVal dict As Object, _
    ByVal tableTitle As String, _
    ByVal startRow As Long, _
    ByVal maxItems As Long)

    Dim keys() As Variant
    Dim keyCount As Long
    Dim outputCount As Long

    Dim i As Long
    Dim j As Long

    Dim tempKey As Variant
    Dim values As Variant
    Dim comparisonValues As Variant

    Dim outputRow As Long
    Dim grossMargin As Double

    ws.Cells(startRow, 1).Value = tableTitle

    ws.Cells(startRow + 1, 1).Resize(1, 6).Value = _
        Array( _
            "Dimension", _
            "Revenue", _
            "Gross Profit", _
            "Gross Margin", _
            "Orders", _
            "Quantity")

    keyCount = dict.Count

    If keyCount = 0 Then Exit Sub

    ReDim keys(0 To keyCount - 1)

    For i = 0 To keyCount - 1
        keys(i) = dict.keys()(i)
    Next i

    For i = 0 To keyCount - 2

        For j = i + 1 To keyCount - 1

            values = dict(keys(i))
            comparisonValues = dict(keys(j))

            If comparisonValues(0) > values(0) Then

                tempKey = keys(i)
                keys(i) = keys(j)
                keys(j) = tempKey

            End If

        Next j

    Next i

    outputCount = keyCount

    If maxItems > 0 And maxItems < keyCount Then
        outputCount = maxItems
    End If

    outputRow = startRow + 2

    For i = 0 To outputCount - 1

        values = dict(keys(i))

        If values(0) <> 0 Then
            grossMargin = values(1) / values(0)
        Else
            grossMargin = 0
        End If

        ws.Cells(outputRow, 1).Value = keys(i)
        ws.Cells(outputRow, 2).Value = values(0)
        ws.Cells(outputRow, 3).Value = values(1)
        ws.Cells(outputRow, 4).Value = grossMargin
        ws.Cells(outputRow, 5).Value = values(2)
        ws.Cells(outputRow, 6).Value = values(3)

        outputRow = outputRow + 1

    Next i

    ws.Range( _
        ws.Cells(startRow, 1), _
        ws.Cells(startRow, 6) _
    ).Font.Bold = True

    ws.Range( _
        ws.Cells(startRow + 1, 1), _
        ws.Cells(startRow + 1, 6) _
    ).Font.Bold = True

    If outputRow > startRow + 2 Then

        ws.Range( _
            ws.Cells(startRow + 2, 2), _
            ws.Cells(outputRow - 1, 3) _
        ).NumberFormat = "#,##0.00"

        ws.Range( _
            ws.Cells(startRow + 2, 4), _
            ws.Cells(outputRow - 1, 4) _
        ).NumberFormat = "0.00%"

        ws.Range( _
            ws.Cells(startRow + 2, 5), _
            ws.Cells(outputRow - 1, 6) _
        ).NumberFormat = "#,##0"

    End If

End Sub


Private Sub SortMonthlyPerformance( _
    ByVal ws As Worksheet)

    Dim titleCell As Range
    Dim headerRow As Long
    Dim firstDataRow As Long
    Dim lastDataRow As Long
    Dim startCol As Long
    Dim endCol As Long

    Set titleCell = ws.Cells.Find( _
        What:="MONTHLY PERFORMANCE", _
        After:=ws.Cells(1, 1), _
        LookIn:=xlValues, _
        LookAt:=xlWhole, _
        SearchOrder:=xlByRows, _
        SearchDirection:=xlNext, _
        MatchCase:=False)

    If titleCell Is Nothing Then Exit Sub

    startCol = titleCell.Column
    headerRow = titleCell.Row + 1
    firstDataRow = headerRow + 1

    lastDataRow = firstDataRow

    Do While Len(Trim(CStr( _
        ws.Cells(lastDataRow, startCol).Value))) > 0

        lastDataRow = lastDataRow + 1

    Loop

    lastDataRow = lastDataRow - 1

    endCol = startCol + 4

    If lastDataRow < firstDataRow Then Exit Sub

    With ws.Sort

        .SortFields.Clear

        .SortFields.Add _
            key:=ws.Range( _
                ws.Cells(firstDataRow, startCol), _
                ws.Cells(lastDataRow, startCol)), _
            SortOn:=xlSortOnValues, _
            Order:=xlAscending, _
            DataOption:=xlSortNormal

        .SetRange ws.Range( _
            ws.Cells(headerRow, startCol), _
            ws.Cells(lastDataRow, endCol))

        .Header = xlYes
        .MatchCase = False
        .Orientation = xlTopToBottom
        .Apply

    End With

End Sub




