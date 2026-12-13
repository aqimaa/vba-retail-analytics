Attribute VB_Name = "ModDashboard"
Option Explicit

Private Const DASH_LEFT As Double = 24
Private Const DASH_GAP As Double = 16
Private Const DASH_CONTENT_W As Double = 944
Private Const DASH_CANVAS_W As Double = 992
Private Const KPI_WIDTH As Double = 224
Private Const COL2_WIDTH As Double = 464
Private Const WIDE_WIDTH As Double = 576
Private Const NARROW_WIDTH As Double = 352


Public Sub GenerateDashboard()

    Dim wsAnalysis As Worksheet
    Dim wsDashboard As Worksheet
    Dim wsClean As Worksheet

    Dim previousScreenUpdating As Boolean
    Dim previousEnableEvents As Boolean
    Dim settingsSaved As Boolean
    Dim errorDescription As String

    Dim colEqual2 As Double
    Dim colNarrowRight As Double

    On Error GoTo ErrorHandler

    previousScreenUpdating = Application.ScreenUpdating
    previousEnableEvents = Application.EnableEvents
    settingsSaved = True

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    Set wsAnalysis = ThisWorkbook.Worksheets("ANALYSIS")
    Set wsDashboard = ThisWorkbook.Worksheets("DASHBOARD")
    Set wsClean = ThisWorkbook.Worksheets("CLEAN_DATA")

    If DR_GetHeaderColumn(wsClean, "recognized_revenue") = 0 Then
        Err.Raise vbObjectError + 500, _
            "GenerateDashboard", _
            "Transformation data is not available."
    End If

    If Not IsNumeric(wsAnalysis.Range("B5").Value) Or _
       Not IsNumeric(wsAnalysis.Range("B6").Value) Or _
       Not IsNumeric(wsAnalysis.Range("B7").Value) Or _
       Not IsNumeric(wsAnalysis.Range("B8").Value) Then

        Err.Raise vbObjectError + 501, _
            "GenerateDashboard", _
            "Analysis KPI data is incomplete."
    End If

    ResetDashboard wsDashboard

    With wsDashboard
        .Cells.Interior.Color = RGB(244, 247, 244)
        .Columns("A:P").ColumnWidth = 12
        .Rows("1:85").RowHeight = 18

        .Range("A1:P85").Font.Name = "Aptos"
        .Range("A1:P85").Font.Color = RGB(28, 46, 36)

        .Activate
        ActiveWindow.DisplayGridlines = False
        ActiveWindow.ScrollRow = 1
        ActiveWindow.ScrollColumn = 1
    End With

    colEqual2 = DASH_LEFT + COL2_WIDTH + DASH_GAP
    colNarrowRight = DASH_LEFT + WIDE_WIDTH + DASH_GAP

    CreateDashboardHeader wsDashboard

    CreateKPICard wsDashboard, _
        "RECOGNIZED REVENUE", _
        FormatCurrencyValue(CDbl(wsAnalysis.Range("B5").Value)), _
        DASH_LEFT + 0 * (KPI_WIDTH + DASH_GAP), 96, KPI_WIDTH, 84, _
        RGB(27, 67, 50)

    CreateKPICard wsDashboard, _
        "GROSS PROFIT", _
        FormatCurrencyValue(CDbl(wsAnalysis.Range("B6").Value)), _
        DASH_LEFT + 1 * (KPI_WIDTH + DASH_GAP), 96, KPI_WIDTH, 84, _
        RGB(45, 106, 79)

    CreateKPICard wsDashboard, _
        "GROSS MARGIN", _
        FormatPercentValue(CDbl(wsAnalysis.Range("B7").Value)), _
        DASH_LEFT + 2 * (KPI_WIDTH + DASH_GAP), 96, KPI_WIDTH, 84, _
        RGB(217, 119, 6)

    CreateKPICard wsDashboard, _
        "COMPLETED ORDERS", _
        FormatNumberValue(CDbl(wsAnalysis.Range("B8").Value)), _
        DASH_LEFT + 3 * (KPI_WIDTH + DASH_GAP), 96, KPI_WIDTH, 84, _
        RGB(30, 64, 105)

    CreateExecutiveSummary wsDashboard, wsAnalysis, 196, 104

    CreateAnalysisChart wsDashboard, wsAnalysis, _
        "MONTHLY PERFORMANCE", _
        "MONTHLY REVENUE TREND", _
        DASH_LEFT, 316, WIDE_WIDTH, 240, _
        xlLineMarkers, 1

    CreateAnalysisChart wsDashboard, wsAnalysis, _
        "SALES CHANNEL PERFORMANCE", _
        "REVENUE BY SALES CHANNEL", _
        colNarrowRight, 316, NARROW_WIDTH, 240, _
        xlDoughnut, 1

    CreateAnalysisChart wsDashboard, wsAnalysis, _
        "BRANCH PERFORMANCE", _
        "REVENUE BY BRANCH", _
        DASH_LEFT, 572, COL2_WIDTH, 225, _
        xlBarClustered, 1

    CreateAnalysisChart wsDashboard, wsAnalysis, _
        "CATEGORY PERFORMANCE", _
        "REVENUE BY CATEGORY", _
        colEqual2, 572, COL2_WIDTH, 225, _
        xlBarClustered, 1

    CreateAnalysisChart wsDashboard, wsAnalysis, _
        "TOP 10 PRODUCTS BY REVENUE", _
        "TOP 10 PRODUCTS BY REVENUE", _
        DASH_LEFT, 813, WIDE_WIDTH, 275, _
        xlBarClustered, 1, True

    CreateAnalysisChart wsDashboard, wsAnalysis, _
        "ORDER STATUS SUMMARY", _
        "ORDER DISTRIBUTION BY STATUS", _
        colNarrowRight, 813, NARROW_WIDTH, 275, _
        xlDoughnut, 3

    CreateDashboardFooter wsDashboard, 1104

    With wsDashboard
        .Activate
        .Range("A1").Select
    End With

    SetStepResult "SUCCESS", _
        "Dashboard generated successfully. " & _
        "Four KPI cards, executive summary, and six charts created."

SafeExit:

    If settingsSaved Then
        Application.ScreenUpdating = previousScreenUpdating
        Application.EnableEvents = previousEnableEvents
    End If

    Exit Sub

ErrorHandler:

    errorDescription = Err.description

    SetStepResult "FAILED", _
        "Dashboard generation failed: " & errorDescription

    Resume SafeExit

End Sub


Private Sub ResetDashboard(ByVal ws As Worksheet)

    Dim i As Long

    For i = ws.ChartObjects.Count To 1 Step -1
        ws.ChartObjects(i).Delete
    Next i

    For i = ws.Shapes.Count To 1 Step -1
        ws.Shapes(i).Delete
    Next i

    ws.Range("A1:Z120").UnMerge
    ws.Range("A1:Z120").Clear

End Sub


Private Sub CreateDashboardHeader(ByVal ws As Worksheet)

    Dim titleShape As Shape
    Dim subtitleShape As Shape
    Dim accentLine As Shape

    Set titleShape = ws.Shapes.AddShape( _
        msoShapeRectangle, _
        0, 0, DASH_CANVAS_W, 52)

    With titleShape
        .Name = "Dashboard_Main_Title"
        .Fill.ForeColor.RGB = RGB(27, 67, 50)
        .Line.Visible = msoFalse

        .TextFrame2.TextRange.Text = "RETAIL SALES & PROFITABILITY"
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
        .TextFrame2.HorizontalAnchor = msoAnchorNone
        .TextFrame2.MarginLeft = 10
        .TextFrame2.MarginRight = 10
        .TextFrame2.MarginTop = 2
        .TextFrame2.MarginBottom = 0
        .TextFrame2.WordWrap = msoFalse

        With .TextFrame2.TextRange
            .ParagraphFormat.Alignment = msoAlignCenter
            With .Font
                .Name = "Aptos Display"
                .Size = 22
                .Bold = msoTrue
                .Fill.ForeColor.RGB = RGB(255, 255, 255)
            End With
        End With
    End With

    Set subtitleShape = ws.Shapes.AddShape( _
        msoShapeRectangle, _
        0, 52, DASH_CANVAS_W, 24)

    With subtitleShape
        .Name = "Dashboard_Subtitle"
        .Fill.ForeColor.RGB = RGB(223, 235, 226)
        .Line.Visible = msoFalse

        .TextFrame2.TextRange.Text = "EXECUTIVE PERFORMANCE OVERVIEW  |  AUTOMATED ANALYTICS SYSTEM"
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
        .TextFrame2.HorizontalAnchor = msoAnchorNone
        .TextFrame2.MarginLeft = 10
        .TextFrame2.MarginRight = 10
        .TextFrame2.MarginTop = 0
        .TextFrame2.MarginBottom = 0
        .TextFrame2.WordWrap = msoFalse

        With .TextFrame2.TextRange
            .ParagraphFormat.Alignment = msoAlignCenter
            With .Font
                .Name = "Aptos"
                .Size = 9.5
                .Bold = msoTrue
                .Fill.ForeColor.RGB = RGB(45, 78, 58)
            End With
        End With
    End With

    Set accentLine = ws.Shapes.AddShape( _
        msoShapeRectangle, _
        0, 76, DASH_CANVAS_W, 2)

    With accentLine
        .Name = "Dashboard_Header_Accent"
        .Fill.ForeColor.RGB = RGB(64, 145, 108)
        .Line.Visible = msoFalse
    End With

End Sub


Private Sub CreateKPICard( _
    ByVal ws As Worksheet, _
    ByVal cardTitle As String, _
    ByVal cardValue As String, _
    ByVal leftPosition As Double, _
    ByVal topPosition As Double, _
    ByVal cardWidth As Double, _
    ByVal cardHeight As Double, _
    ByVal cardColor As Long)

    Dim cardShape As Shape
    Dim accentShape As Shape
    Dim titleShape As Shape
    Dim valueShape As Shape
    Dim shapeKey As String

    shapeKey = Replace(cardTitle, " ", "_")
    shapeKey = Replace(shapeKey, "&", "AND")

    Set cardShape = ws.Shapes.AddShape( _
        msoShapeRoundedRectangle, _
        leftPosition, topPosition, cardWidth, cardHeight)

    With cardShape
        .Name = "KPI_Card_" & shapeKey
        .Adjustments(1) = 0.06
        .Fill.ForeColor.RGB = RGB(255, 255, 255)
        .Line.Visible = msoTrue
        .Line.ForeColor.RGB = RGB(214, 224, 218)
        .Line.Weight = 0.85
    End With

    Set accentShape = ws.Shapes.AddShape( _
        msoShapeRoundedRectangle, _
        leftPosition + (cardWidth - 48) / 2, topPosition + 11, 48, 3.5)

    With accentShape
        .Name = "KPI_Accent_" & shapeKey
        .Adjustments(1) = 0.5
        .Fill.ForeColor.RGB = cardColor
        .Line.Visible = msoFalse
    End With

    Set titleShape = ws.Shapes.AddTextbox( _
        msoTextOrientationHorizontal, _
        leftPosition + 8, topPosition + 20, cardWidth - 16, 17)

    With titleShape
        .Name = "KPI_Title_" & shapeKey
        .Fill.Visible = msoFalse
        .Line.Visible = msoFalse
        .TextFrame2.MarginLeft = 0
        .TextFrame2.MarginRight = 0
        .TextFrame2.MarginTop = 0
        .TextFrame2.MarginBottom = 0
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
        .TextFrame2.TextRange.Text = UCase$(cardTitle)
        .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
        With .TextFrame2.TextRange.Font
            .Name = "Aptos"
            .Size = 9.5
            .Bold = msoTrue
            .Fill.ForeColor.RGB = RGB(90, 110, 100)
        End With
    End With

    Set valueShape = ws.Shapes.AddTextbox( _
        msoTextOrientationHorizontal, _
        leftPosition + 8, topPosition + 39, cardWidth - 16, 34)

    With valueShape
        .Name = "KPI_Value_" & shapeKey
        .Fill.Visible = msoFalse
        .Line.Visible = msoFalse
        .TextFrame2.MarginLeft = 0
        .TextFrame2.MarginRight = 0
        .TextFrame2.MarginTop = 0
        .TextFrame2.MarginBottom = 0
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
        .TextFrame2.TextRange.Text = cardValue
        .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
        With .TextFrame2.TextRange.Font
            .Name = "Aptos Display"
            .Size = 21
            .Bold = msoTrue
            .Fill.ForeColor.RGB = RGB(28, 46, 36)
        End With
    End With

End Sub


Private Sub CreateExecutiveSummary( _
    ByVal wsDashboard As Worksheet, _
    ByVal wsAnalysis As Worksheet, _
    ByVal topPosition As Double, _
    ByVal cardHeight As Double)

    Dim topProduct As String
    Dim bestMarginProduct As String
    Dim topCustomerSegment As String

    Dim topRevenue As Double
    Dim bestMargin As Double
    Dim segmentRevenue As Double

    Dim revenue As Double
    Dim profit As Double
    Dim grossMargin As Double
    Dim completedOrders As Long

    Dim metricValue As Double
    Dim i As Long

    Dim overviewText As String
    Dim insightText As String
    Dim colLeft1 As Double
    Dim colLeft2 As Double

    colLeft1 = DASH_LEFT
    colLeft2 = DASH_LEFT + COL2_WIDTH + DASH_GAP

    revenue = CDbl(wsAnalysis.Range("B5").Value)
    profit = CDbl(wsAnalysis.Range("B6").Value)
    grossMargin = CDbl(wsAnalysis.Range("B7").Value)
    completedOrders = CLng(wsAnalysis.Range("B8").Value)

    If IsNumeric(wsAnalysis.Range("B56").Value) And _
       Len(Trim$(CStr(wsAnalysis.Range("A56").Value))) > 0 Then
        topProduct = CStr(wsAnalysis.Range("A56").Value)
        topRevenue = CDbl(wsAnalysis.Range("B56").Value)
    Else
        Err.Raise vbObjectError + 520, _
            "CreateExecutiveSummary", _
            "Top product analysis data is missing."
    End If

    bestMargin = -1
    bestMarginProduct = "N/A"

    For i = 70 To 109
        If Len(Trim$(CStr(wsAnalysis.Cells(i, 1).Value))) > 0 Then
            If IsNumeric(wsAnalysis.Cells(i, 4).Value) Then
                metricValue = CDbl(wsAnalysis.Cells(i, 4).Value)
                If metricValue > bestMargin Then
                    bestMargin = metricValue
                    bestMarginProduct = CStr(wsAnalysis.Cells(i, 1).Value)
                End If
            End If
        End If
    Next i

    If bestMargin < 0 Then
        Err.Raise vbObjectError + 521, _
            "CreateExecutiveSummary", _
            "Product profitability data is missing."
    End If

    segmentRevenue = -1
    topCustomerSegment = "N/A"

    For i = 114 To 119
        If Len(Trim$(CStr(wsAnalysis.Cells(i, 1).Value))) > 0 Then
            If IsNumeric(wsAnalysis.Cells(i, 2).Value) Then
                metricValue = CDbl(wsAnalysis.Cells(i, 2).Value)
                If metricValue > segmentRevenue Then
                    segmentRevenue = metricValue
                    topCustomerSegment = CStr(wsAnalysis.Cells(i, 1).Value)
                End If
            End If
        End If
    Next i

    If segmentRevenue < 0 Then
        Err.Raise vbObjectError + 522, _
            "CreateExecutiveSummary", _
            "Customer segment analysis data is missing."
    End If

    overviewText = _
        "FY 2025 recorded " & FormatCurrencyValue(revenue) & _
        " in recognized revenue and " & FormatCurrencyValue(profit) & _
        " in gross profit." & vbCrLf & _
        "Overall gross margin reached " & Format(grossMargin, "0.00%") & _
        " across " & Format(completedOrders, "#,##0") & " completed orders."

    insightText = _
        ChrW(8226) & "  Top Revenue Product: " & topProduct & _
        " (" & FormatCurrencyValue(topRevenue) & ")" & vbCrLf & _
        ChrW(8226) & "  Highest Margin Product: " & bestMarginProduct & _
        " (" & Format(bestMargin, "0.00%") & ")" & vbCrLf & _
        ChrW(8226) & "  Leading Segment: " & topCustomerSegment & _
        " (" & FormatCurrencyValue(segmentRevenue) & " revenue)"

    CreateSummaryCard wsDashboard, _
        "BUSINESS OVERVIEW", _
        overviewText, _
        colLeft1, topPosition, COL2_WIDTH, cardHeight, _
        RGB(27, 67, 50)

    CreateSummaryCard wsDashboard, _
        "KEY INSIGHTS", _
        insightText, _
        colLeft2, topPosition, COL2_WIDTH, cardHeight, _
        RGB(45, 106, 79)

End Sub


Private Sub CreateSummaryCard( _
    ByVal ws As Worksheet, _
    ByVal cardTitle As String, _
    ByVal cardText As String, _
    ByVal leftPosition As Double, _
    ByVal topPosition As Double, _
    ByVal cardWidth As Double, _
    ByVal cardHeight As Double, _
    ByVal accentColor As Long)

    Dim cardShape As Shape
    Dim barShape As Shape
    Dim titleShape As Shape
    Dim dividerShape As Shape
    Dim bodyShape As Shape
    Dim shapeKey As String

    shapeKey = Replace(cardTitle, " ", "_")

    Set cardShape = ws.Shapes.AddShape( _
        msoShapeRoundedRectangle, _
        leftPosition, topPosition, cardWidth, cardHeight)

    With cardShape
        .Name = "Summary_Card_" & shapeKey
        .Adjustments(1) = 0.05
        .Fill.ForeColor.RGB = RGB(255, 255, 255)
        .Line.Visible = msoTrue
        .Line.ForeColor.RGB = RGB(214, 224, 218)
        .Line.Weight = 0.85
    End With

    Set barShape = ws.Shapes.AddShape( _
        msoShapeRoundedRectangle, _
        leftPosition + 14, topPosition + 11, 3.5, 13)

    With barShape
        .Name = "Summary_Bar_" & shapeKey
        .Adjustments(1) = 0.5
        .Fill.ForeColor.RGB = accentColor
        .Line.Visible = msoFalse
    End With

    Set titleShape = ws.Shapes.AddTextbox( _
        msoTextOrientationHorizontal, _
        leftPosition + 23, topPosition + 8, cardWidth - 36, 19)

    With titleShape
        .Name = "Summary_Title_" & shapeKey
        .Fill.Visible = msoFalse
        .Line.Visible = msoFalse
        .TextFrame2.MarginLeft = 0
        .TextFrame2.MarginRight = 0
        .TextFrame2.MarginTop = 0
        .TextFrame2.MarginBottom = 0
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
        .TextFrame2.TextRange.Text = UCase$(cardTitle)
        With .TextFrame2.TextRange.Font
            .Name = "Aptos"
            .Size = 9.5
            .Bold = msoTrue
            .Fill.ForeColor.RGB = RGB(27, 67, 50)
        End With
    End With

    Set dividerShape = ws.Shapes.AddShape( _
        msoShapeRectangle, _
        leftPosition + 14, topPosition + 31, cardWidth - 28, 0.75)

    With dividerShape
        .Name = "Summary_Divider_" & shapeKey
        .Fill.ForeColor.RGB = RGB(230, 238, 232)
        .Line.Visible = msoFalse
    End With

    Set bodyShape = ws.Shapes.AddTextbox( _
        msoTextOrientationHorizontal, _
        leftPosition + 14, topPosition + 36, cardWidth - 28, cardHeight - 42)

    With bodyShape
        .Name = "Summary_Body_" & shapeKey
        .Fill.Visible = msoFalse
        .Line.Visible = msoFalse
        .TextFrame2.MarginLeft = 2
        .TextFrame2.MarginRight = 2
        .TextFrame2.MarginTop = 2
        .TextFrame2.MarginBottom = 2
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
        .TextFrame2.WordWrap = msoTrue
        .TextFrame2.TextRange.Text = cardText
        .TextFrame2.TextRange.ParagraphFormat.SpaceAfter = 4
        With .TextFrame2.TextRange.Font
            .Name = "Aptos"
            .Size = 9.5
            .Bold = msoFalse
            .Fill.ForeColor.RGB = RGB(45, 62, 52)
        End With
    End With

End Sub


Private Sub CreateDashboardFooter( _
    ByVal ws As Worksheet, _
    ByVal topPosition As Double)

    Dim footerShape As Shape

    Set footerShape = ws.Shapes.AddShape( _
        msoShapeRoundedRectangle, _
        DASH_LEFT, topPosition, DASH_CONTENT_W, 26)

    With footerShape
        .Name = "Dashboard_Footer"
        .Adjustments(1) = 0.2
        .Fill.ForeColor.RGB = RGB(223, 235, 226)
        .Line.Visible = msoTrue
        .Line.ForeColor.RGB = RGB(204, 220, 210)
        .Line.Weight = 0.6

        .TextFrame2.TextRange.Text = _
            "© 2026  AQIMA ADALAHITA"
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
        .TextFrame2.HorizontalAnchor = msoAnchorNone
        .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
        .TextFrame2.MarginLeft = 8
        .TextFrame2.MarginRight = 8
        .TextFrame2.MarginTop = 0
        .TextFrame2.MarginBottom = 0

        With .TextFrame2.TextRange.Font
            .Name = "Aptos"
            .Size = 8.5
            .Bold = msoFalse
            .Fill.ForeColor.RGB = RGB(62, 92, 73)
        End With
    End With

End Sub


Private Sub CreateAnalysisChart( _
    ByVal wsDashboard As Worksheet, _
    ByVal wsAnalysis As Worksheet, _
    ByVal sectionTitle As String, _
    ByVal chartTitle As String, _
    ByVal leftPosition As Double, _
    ByVal topPosition As Double, _
    ByVal chartWidth As Double, _
    ByVal chartHeight As Double, _
    ByVal chartType As XlChartType, _
    ByVal valueColumnOffset As Long, _
    Optional ByVal reverseCategoryOrder As Boolean = False)

    Dim chartObj As chartObject
    Dim titleCell As Range

    Dim categoryRange As Range
    Dim valueRange As Range

    Dim firstDataRow As Long
    Dim lastDataRow As Long
    Dim valueColumn As Long

    Dim i As Long
    Dim cellValue As Variant
    Dim decSep As String
    Dim thouSep As String
    Dim billionLabelFmt As String
    Dim billionAxisFmt As String
    Dim billionPlainFmt As String

    Dim maxVal As Double
    Dim minVal As Double
    Dim maxIdx As Long
    Dim minIdx As Long
    Dim totalVal As Double
    Dim pointVal As Double
    Dim catName As String
    Dim sectionKey As String
    Dim isOrderCountChart As Boolean
    Dim legendLabels() As String
    Dim pctShare As Double
    Dim axisMax As Double
    Dim axisUnit As Double

    decSep = GetExcelDecimalSeparator()
    thouSep = GetExcelThousandSeparator()
    sectionKey = UCase$(sectionTitle)
    isOrderCountChart = (sectionKey = "ORDER STATUS SUMMARY")

    billionLabelFmt = "0" & decSep & "00" & thouSep & thouSep & thouSep & """B"""
    billionAxisFmt = "0" & decSep & "0" & thouSep & thouSep & thouSep & """B"""
    billionPlainFmt = "0" & decSep & "00" & thouSep & thouSep & thouSep

    Set titleCell = wsAnalysis.Cells.Find( _
        What:=sectionTitle, _
        After:=wsAnalysis.Cells(1, 1), _
        LookIn:=xlValues, _
        LookAt:=xlWhole, _
        SearchOrder:=xlByRows, _
        SearchDirection:=xlNext, _
        MatchCase:=False)

    If titleCell Is Nothing Then
        Err.Raise vbObjectError + 530, _
            "CreateAnalysisChart", _
            "Analysis section not found: " & sectionTitle
    End If

    firstDataRow = titleCell.Row + 2
    valueColumn = titleCell.Column + valueColumnOffset
    lastDataRow = firstDataRow

    Do While lastDataRow <= wsAnalysis.Rows.Count
        cellValue = wsAnalysis.Cells(lastDataRow, titleCell.Column).Value
        If IsError(cellValue) Then Exit Do
        If Len(Trim$(CStr(cellValue))) = 0 Then Exit Do
        lastDataRow = lastDataRow + 1
    Loop

    lastDataRow = lastDataRow - 1

    If lastDataRow < firstDataRow Then
        Err.Raise vbObjectError + 531, _
            "CreateAnalysisChart", _
            "No data found for: " & sectionTitle
    End If

    Set categoryRange = wsAnalysis.Range( _
        wsAnalysis.Cells(firstDataRow, titleCell.Column), _
        wsAnalysis.Cells(lastDataRow, titleCell.Column))

    Set valueRange = wsAnalysis.Range( _
        wsAnalysis.Cells(firstDataRow, valueColumn), _
        wsAnalysis.Cells(lastDataRow, valueColumn))

    Set chartObj = wsDashboard.ChartObjects.Add( _
        leftPosition, topPosition, chartWidth, chartHeight)

    With chartObj
        .Name = "Chart_" & Replace(Replace(chartTitle, " ", "_"), "&", "AND")
        .Placement = xlMoveAndSize

        With .Chart
            .chartType = chartType
            .SeriesCollection.NewSeries

            With .SeriesCollection(1)
                If isOrderCountChart Then
                    .Name = "Total Orders"
                Else
                    .Name = "Revenue (IDR)"
                End If
                .XValues = categoryRange
                .values = valueRange
            End With

            maxVal = -1
            minVal = 1E+30
            maxIdx = 1
            minIdx = 1
            For i = 1 To valueRange.Cells.Count
                If IsNumeric(valueRange.Cells(i, 1).Value) Then
                    pointVal = CDbl(valueRange.Cells(i, 1).Value)
                    If pointVal > maxVal Then
                        maxVal = pointVal
                        maxIdx = i
                    End If
                    If pointVal < minVal Then
                        minVal = pointVal
                        minIdx = i
                    End If
                End If
            Next i
            If maxVal < 0 Then maxVal = 0

            .HasTitle = True
            .chartTitle.Text = chartTitle
            With .chartTitle.Format.TextFrame2.TextRange.Font
                .Name = "Aptos"
                .Size = 10.5
                .Bold = msoTrue
                .Fill.ForeColor.RGB = RGB(27, 67, 50)
            End With

            .HasLegend = False

            With .ChartArea
                .RoundedCorners = True
                .Format.Fill.ForeColor.RGB = RGB(255, 255, 255)
                .Format.Line.Visible = msoTrue
                .Format.Line.ForeColor.RGB = RGB(214, 224, 218)
                .Format.Line.Weight = 0.85
            End With

            With .PlotArea
                .Format.Fill.ForeColor.RGB = RGB(255, 255, 255)
                .Format.Line.Visible = msoFalse
            End With

            If chartType = xlDoughnut Then

                .HasLegend = True
                With .Legend
                    .Position = xlLegendPositionBottom
                    .Font.Name = "Aptos"
                    .Font.Size = 8.5
                    .Font.Color = RGB(45, 62, 52)
                End With

                .ChartGroups(1).DoughnutHoleSize = 55
                .ChartGroups(1).FirstSliceAngle = 45

                totalVal = 0
                For i = 1 To valueRange.Cells.Count
                    If IsNumeric(valueRange.Cells(i, 1).Value) Then
                        totalVal = totalVal + CDbl(valueRange.Cells(i, 1).Value)
                    End If
                Next i

                ReDim legendLabels(1 To valueRange.Cells.Count)
                For i = 1 To valueRange.Cells.Count
                    catName = Trim$(CStr(categoryRange.Cells(i, 1).Value))
                    pointVal = 0
                    If IsNumeric(valueRange.Cells(i, 1).Value) Then
                        pointVal = CDbl(valueRange.Cells(i, 1).Value)
                    End If
                    If totalVal > 0 Then
                        pctShare = pointVal / totalVal
                    Else
                        pctShare = 0
                    End If
                    legendLabels(i) = catName & " (" & Format(pctShare, "0.0%") & ")"
                Next i

                With .SeriesCollection(1)
                    .XValues = legendLabels
                    .HasDataLabels = True
                    With .DataLabels
                        .ShowPercentage = True
                        .ShowValue = False
                        .ShowCategoryName = False
                        .ShowSeriesName = False
                        .NumberFormatLinked = False
                        .NumberFormatLocal = "0" & decSep & "0%"
                        .Font.Name = "Aptos"
                        .Font.Size = 8.5
                        .Font.Bold = True
                    End With

                    For i = 1 To .Points.Count
                        catName = UCase$(Trim$(CStr(categoryRange.Cells(i, 1).Value)))

                        If isOrderCountChart Then
                            Select Case catName
                                Case "COMPLETED"
                                    .Points(i).Format.Fill.ForeColor.RGB = RGB(27, 67, 50)
                                Case "CANCELLED"
                                    .Points(i).Format.Fill.ForeColor.RGB = RGB(201, 86, 68)
                                Case "RETURNED"
                                    .Points(i).Format.Fill.ForeColor.RGB = RGB(217, 152, 46)
                                Case Else
                                    .Points(i).Format.Fill.ForeColor.RGB = RGB(116, 168, 138)
                            End Select
                        Else
                            Select Case catName
                                Case "ONLINE"
                                    .Points(i).Format.Fill.ForeColor.RGB = RGB(217, 119, 6)
                                Case "IN-STORE"
                                    .Points(i).Format.Fill.ForeColor.RGB = RGB(27, 67, 50)
                                Case Else
                                    .Points(i).Format.Fill.ForeColor.RGB = RGB(145, 184, 156)
                            End Select
                        End If

                        With .Points(i).Format.Line
                            .Visible = msoTrue
                            .ForeColor.RGB = RGB(255, 255, 255)
                            .Weight = 1.5
                        End With

                        pointVal = 0
                        If IsNumeric(valueRange.Cells(i, 1).Value) Then
                            pointVal = CDbl(valueRange.Cells(i, 1).Value)
                        End If
                        If totalVal > 0 And (pointVal / totalVal) < 0.06 Then
                            .Points(i).HasDataLabel = False
                        Else
                            .Points(i).DataLabel.Font.Color = RGB(255, 255, 255)
                        End If
                    Next i
                End With

            Else

                If chartType = xlLineMarkers Then

                    With .SeriesCollection(1)
                        .Format.Line.ForeColor.RGB = RGB(45, 106, 79)
                        .Format.Line.Weight = 2.5
                        .MarkerStyle = xlMarkerStyleCircle
                        .MarkerSize = 7
                        .MarkerForegroundColor = RGB(27, 67, 50)
                        .MarkerBackgroundColor = RGB(255, 255, 255)

                        .HasDataLabels = True
                        With .DataLabels
                            .Position = xlLabelPositionAbove
                            .NumberFormatLinked = False
                            .NumberFormatLocal = billionPlainFmt
                            .Font.Name = "Aptos"
                            .Font.Size = 7.5
                            .Font.Bold = True
                            .Font.Color = RGB(45, 68, 55)
                        End With

                        If maxIdx >= 1 And maxIdx <= .Points.Count Then
                            .Points(maxIdx).MarkerSize = 9
                            .Points(maxIdx).MarkerForegroundColor = RGB(180, 95, 6)
                            .Points(maxIdx).MarkerBackgroundColor = RGB(245, 158, 11)
                        End If
                        If minIdx >= 1 And minIdx <= .Points.Count And minIdx <> maxIdx Then
                            .Points(minIdx).MarkerSize = 9
                            .Points(minIdx).MarkerForegroundColor = RGB(166, 58, 43)
                            .Points(minIdx).MarkerBackgroundColor = RGB(224, 102, 82)
                        End If
                    End With

                    With .Axes(xlCategory)
                        .TickLabels.Orientation = 35
                        .TickLabels.Font.Name = "Aptos"
                        .TickLabels.Font.Size = 8
                        .TickLabels.Font.Color = RGB(62, 82, 70)
                        .Format.Line.ForeColor.RGB = RGB(205, 216, 208)
                    End With

                    ComputeNiceAxisScale maxVal, True, axisMax, axisUnit
                    With .Axes(xlValue)
                        .MinimumScale = 0
                        .MaximumScale = axisMax
                        .MajorUnit = axisUnit
                    End With

                Else

                    With .SeriesCollection(1)
                        .Format.Fill.Visible = msoTrue
                        .Format.Fill.Solid
                        .Format.Line.Visible = msoFalse

                        For i = 1 To .Points.Count
                            .Points(i).Format.Fill.ForeColor.RGB = GetBarColor(sectionKey, i, .Points.Count)
                        Next i

                        .HasDataLabels = True
                        With .DataLabels
                            .Position = xlLabelPositionOutsideEnd
                            .NumberFormatLinked = False
                            .NumberFormatLocal = billionLabelFmt
                            .Font.Name = "Aptos"
                            .Font.Size = 8
                            .Font.Bold = True
                            .Font.Color = RGB(38, 56, 45)
                        End With
                    End With

                    If reverseCategoryOrder Then
                        .ChartGroups(1).GapWidth = 58
                        .Axes(xlCategory).ReversePlotOrder = True
                        .Axes(xlCategory).Crosses = xlMaximum
                    Else
                        .ChartGroups(1).GapWidth = 80
                    End If

                    With .Axes(xlCategory)
                        .TickLabels.Font.Name = "Aptos"
                        .TickLabels.Font.Size = 8.5
                        .TickLabels.Font.Color = RGB(45, 62, 52)
                        .Format.Line.ForeColor.RGB = RGB(205, 216, 208)
                    End With

                    ComputeNiceAxisScale maxVal, False, axisMax, axisUnit
                    With .Axes(xlValue)
                        .MinimumScale = 0
                        .MaximumScale = axisMax
                        .MajorUnit = axisUnit
                    End With

                End If

                With .Axes(xlValue)
                    .TickLabels.NumberFormatLinked = False
                    .TickLabels.NumberFormatLocal = billionAxisFmt
                    .TickLabels.Font.Name = "Aptos"
                    .TickLabels.Font.Size = 8
                    .TickLabels.Font.Color = RGB(90, 112, 98)
                    .HasTitle = False
                    .HasMajorGridlines = True
                    .Format.Line.ForeColor.RGB = RGB(205, 216, 208)
                    .MajorGridlines.Format.Line.ForeColor.RGB = RGB(236, 241, 235)
                End With

            End If

        End With
    End With

End Sub


Private Function GetBarColor( _
    ByVal sectionKey As String, _
    ByVal pointIndex As Long, _
    ByVal totalPoints As Long) As Long

    Dim palette As Variant
    Dim idx As Long

    Select Case sectionKey

        Case "BRANCH PERFORMANCE"
            palette = Array( _
                RGB(27, 67, 50), _
                RGB(43, 91, 132), _
                RGB(34, 124, 112), _
                RGB(209, 138, 42), _
                RGB(92, 138, 108))
            idx = (pointIndex - 1) Mod (UBound(palette) + 1)
            GetBarColor = palette(idx)

        Case "CATEGORY PERFORMANCE"
            palette = Array( _
                RGB(38, 70, 83), _
                RGB(42, 145, 132), _
                RGB(224, 152, 48), _
                RGB(198, 102, 74))
            idx = (pointIndex - 1) Mod (UBound(palette) + 1)
            GetBarColor = palette(idx)

        Case "TOP 10 PRODUCTS BY REVENUE"
            palette = Array( _
                RGB(217, 136, 18), _
                RGB(27, 67, 50), _
                RGB(37, 92, 68), _
                RGB(49, 115, 86), _
                RGB(64, 136, 104), _
                RGB(82, 152, 120), _
                RGB(104, 166, 136), _
                RGB(128, 180, 152), _
                RGB(152, 194, 170), _
                RGB(174, 208, 188))
            If pointIndex - 1 <= UBound(palette) Then
                GetBarColor = palette(pointIndex - 1)
            Else
                GetBarColor = RGB(174, 208, 188)
            End If

        Case Else
            GetBarColor = RGB(64, 136, 104)

    End Select

End Function

Private Function GetExcelDecimalSeparator() As String
    If Application.UseSystemSeparators Then
        GetExcelDecimalSeparator = CStr(Application.International(xlDecimalSeparator))
    Else
        GetExcelDecimalSeparator = Application.DecimalSeparator
    End If
End Function

Private Function GetExcelThousandSeparator() As String
    If Application.UseSystemSeparators Then
        GetExcelThousandSeparator = CStr(Application.International(xlThousandsSeparator))
    Else
        GetExcelThousandSeparator = Application.ThousandsSeparator
    End If
End Function

Private Sub ComputeNiceAxisScale( _
    ByVal rawMax As Double, _
    ByVal isLineChart As Boolean, _
    ByRef axisMax As Double, _
    ByRef axisUnit As Double)

    Dim padded As Double
    Dim mag As Double
    Dim norm As Double

    If rawMax <= 0 Then
        axisMax = 1000000000#
        axisUnit = 200000000#
        Exit Sub
    End If

    If isLineChart Then
        padded = rawMax * 1.15
    Else
        padded = rawMax * 1.18
    End If

    mag = 10# ^ Int(Log(padded) / Log(10#))
    norm = padded / mag

    If norm <= 1.2 Then
        axisMax = 1.2 * mag
        axisUnit = 0.3 * mag
    ElseIf norm <= 1.5 Then
        axisMax = 1.5 * mag
        axisUnit = 0.5 * mag
    ElseIf norm <= 2# Then
        axisMax = 2# * mag
        axisUnit = 0.5 * mag
    ElseIf norm <= 2.5 Then
        axisMax = 2.5 * mag
        axisUnit = 0.5 * mag
    ElseIf norm <= 3# Then
        axisMax = 3# * mag
        axisUnit = 1# * mag
    ElseIf norm <= 4# Then
        axisMax = 4# * mag
        axisUnit = 1# * mag
    ElseIf norm <= 6# Then
        axisMax = 6# * mag
        axisUnit = 2# * mag
    ElseIf norm <= 8# Then
        axisMax = 8# * mag
        axisUnit = 2# * mag
    Else
        axisMax = 10# * mag
        axisUnit = 2# * mag
    End If

End Sub


Private Function FormatCurrencyValue(ByVal amount As Double) As String
    FormatCurrencyValue = "IDR " & Format(amount / 1000000000#, "0.00") & "B"
End Function

Private Function FormatPercentValue(ByVal percentage As Double) As String
    FormatPercentValue = Format(percentage, "0.00%")
End Function

Private Function FormatNumberValue(ByVal amount As Double) As String
    FormatNumberValue = Format(amount, "#,##0")
End Function

