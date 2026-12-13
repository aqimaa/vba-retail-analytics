Attribute VB_Name = "modReporting"
Option Explicit


Public Sub GenerateReport()

    Dim wsAnalysis As Worksheet
    Dim wsReport As Worksheet

    Dim nextRow As Long
    Dim maxCols As Long
    Dim sectionStarts(1 To 13) As Long
    Dim sectionEnds(1 To 13) As Long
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

    Set wsAnalysis = ThisWorkbook.Worksheets("ANALYSIS")
    Set wsReport = ThisWorkbook.Worksheets("REPORT")

    maxCols = GetMaxReportColumns(wsAnalysis)

    wsReport.Cells.UnMerge
    wsReport.Cells.Clear

    With wsReport
        .Cells.Font.Name = "Aptos"
        .Cells.Font.Size = 10
        .Cells.Font.Color = RGB(34, 48, 40)
        .Cells.Interior.Color = RGB(255, 255, 255)
    End With

    CreateReportHeader wsReport, maxCols
    nextRow = 6

    sectionStarts(1) = nextRow
    CreateReportSectionTitle wsReport, nextRow, "1. EXECUTIVE SUMMARY", maxCols
    nextRow = nextRow + 1
    nextRow = CreateExecutiveSummary(wsReport, wsAnalysis, nextRow, maxCols)
    sectionEnds(1) = nextRow - 1

    sectionStarts(2) = nextRow
    CreateReportSectionTitle wsReport, nextRow, "2. KEY PERFORMANCE INDICATORS", maxCols
    nextRow = nextRow + 1
    nextRow = CreateKPISummary(wsReport, wsAnalysis, nextRow, maxCols)
    sectionEnds(2) = nextRow - 1
    
    sectionStarts(3) = nextRow
    nextRow = CopyAnalysisSection(wsAnalysis, wsReport, "BRANCH PERFORMANCE", nextRow, "3. BRANCH PERFORMANCE", maxCols)
    sectionEnds(3) = nextRow - 1

    sectionStarts(4) = nextRow
    nextRow = CopyAnalysisSection(wsAnalysis, wsReport, "CATEGORY PERFORMANCE", nextRow, "4. CATEGORY PERFORMANCE", maxCols)
    sectionEnds(4) = nextRow - 1

    sectionStarts(5) = nextRow
    nextRow = CopyAnalysisSection(wsAnalysis, wsReport, "SALES CHANNEL PERFORMANCE", nextRow, "5. SALES CHANNEL PERFORMANCE", maxCols)
    sectionEnds(5) = nextRow - 1

    sectionStarts(6) = nextRow
    nextRow = CopyAnalysisSection(wsAnalysis, wsReport, "MONTHLY PERFORMANCE", nextRow, "6. MONTHLY PERFORMANCE", maxCols)
    sectionEnds(6) = nextRow - 1

    sectionStarts(7) = nextRow
    nextRow = CopyAnalysisSection(wsAnalysis, wsReport, "ORDER STATUS SUMMARY", nextRow, "7. ORDER STATUS SUMMARY", maxCols)
    sectionEnds(7) = nextRow - 1

    sectionStarts(8) = nextRow
    nextRow = CopyAnalysisSection(wsAnalysis, wsReport, "TOP 10 PRODUCTS BY REVENUE", nextRow, "8. TOP 10 PRODUCTS BY REVENUE", maxCols)
    sectionEnds(8) = nextRow - 1

    sectionStarts(9) = nextRow
    nextRow = CopyAnalysisSection(wsAnalysis, wsReport, "PRODUCT PROFITABILITY", nextRow, "9. PRODUCT PROFITABILITY", maxCols)
    sectionEnds(9) = nextRow - 1

    sectionStarts(10) = nextRow
    nextRow = CopyAnalysisSection(wsAnalysis, wsReport, "CUSTOMER SEGMENT ANALYSIS", nextRow, "10. CUSTOMER SEGMENT ANALYSIS", maxCols)
    sectionEnds(10) = nextRow - 1

    sectionStarts(11) = nextRow
    nextRow = CopyAnalysisSection(wsAnalysis, wsReport, "PAYMENT METHOD ANALYSIS", nextRow, "11. PAYMENT METHOD ANALYSIS", maxCols)
    sectionEnds(11) = nextRow - 1

    sectionStarts(12) = nextRow
    nextRow = CopyAnalysisSection(wsAnalysis, wsReport, "SALESPERSON PERFORMANCE", nextRow, "12. SALESPERSON PERFORMANCE", maxCols)
    sectionEnds(12) = nextRow - 1

    sectionStarts(13) = nextRow
    nextRow = CreateReportFooter(wsReport, nextRow, maxCols)
    sectionEnds(13) = nextRow

    FormatFinalReport wsReport, nextRow, maxCols, sectionStarts, sectionEnds

    wsReport.Activate
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
    wsReport.Range("A1").Select

    SetStepResult "SUCCESS", _
        "Report generated successfully. Sections: 12. " & _
        "Last report row: " & Format(nextRow, "#,##0")

SafeExit:

    If settingsSaved Then
        Application.ScreenUpdating = previousScreenUpdating
        Application.EnableEvents = previousEnableEvents
    End If

    Exit Sub

ErrorHandler:

    errorDescription = Err.description

    SetStepResult "FAILED", _
        "Report generation failed: " & errorDescription

    Resume SafeExit

End Sub


Private Sub CreateReportHeader( _
    ByVal ws As Worksheet, _
    ByVal maxCols As Long)

    With ws
        With .Range(.Cells(1, 1), .Cells(2, maxCols))
            .Merge
            .Value = "RETAIL SALES & PROFITABILITY"
            .Interior.Color = RGB(27, 67, 50)
            .Font.Name = "Aptos Display"
            .Font.Color = RGB(255, 255, 255)
            .Font.Size = 20
            .Font.Bold = True
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .IndentLevel = 1
        End With

        With .Range(.Cells(3, 1), .Cells(3, maxCols))
            .Merge
            .Value = "AUTOMATED ANALYTICS & PERFORMANCE REPORT"
            .Interior.Color = RGB(223, 235, 226)
            .Font.Name = "Aptos"
            .Font.Size = 10
            .Font.Bold = True
            .Font.Color = RGB(45, 78, 58)
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .IndentLevel = 1
            With .Borders(xlEdgeBottom)
                .LineStyle = xlContinuous
                .Weight = xlMedium
                .Color = RGB(64, 145, 108)
            End With
        End With

        .Rows("1:2").RowHeight = 24
        .Rows("3:3").RowHeight = 22
        .Rows("4:5").RowHeight = 10
    End With

End Sub


Private Sub CreateReportSectionTitle( _
    ByVal ws As Worksheet, _
    ByVal rowNumber As Long, _
    ByVal sectionTitle As String, _
    ByVal maxCols As Long)

    With ws.Range(ws.Cells(rowNumber, 1), ws.Cells(rowNumber, maxCols))
        .Merge
        .Value = sectionTitle
        .Interior.ColorIndex = xlColorIndexNone
        .Borders.LineStyle = xlNone
        .Font.Name = "Aptos"
        .Font.Color = RGB(27, 67, 50)
        .Font.Bold = True
        .Font.Size = 11
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .IndentLevel = 0
    End With

    ws.Rows(rowNumber).RowHeight = 22

End Sub


Private Function CreateExecutiveSummary( _
    ByVal wsReport As Worksheet, _
    ByVal wsAnalysis As Worksheet, _
    ByVal startRow As Long, _
    ByVal maxCols As Long) As Long

    Dim revenue As Double
    Dim profit As Double
    Dim margin As Double
    Dim orders As Long

    If Not IsNumeric(wsAnalysis.Range("B5").Value) Or _
       Not IsNumeric(wsAnalysis.Range("B6").Value) Or _
       Not IsNumeric(wsAnalysis.Range("B7").Value) Or _
       Not IsNumeric(wsAnalysis.Range("B8").Value) Then

        Err.Raise vbObjectError + 540, _
            "CreateExecutiveSummary", _
            "One or more KPI values are missing or invalid."
    End If

    revenue = CDbl(wsAnalysis.Range("B5").Value)
    profit = CDbl(wsAnalysis.Range("B6").Value)
    margin = CDbl(wsAnalysis.Range("B7").Value)
    orders = CLng(wsAnalysis.Range("B8").Value)

    With wsReport
        With .Range(.Cells(startRow, 1), .Cells(startRow, maxCols))
            .Merge
            .Value = "Business Performance Overview"
            .Interior.Color = RGB(248, 251, 249)
            .Font.Bold = True
            .Font.Size = 10
            .Font.Color = RGB(45, 106, 79)
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .IndentLevel = 1
        End With
        .Rows(startRow).RowHeight = 20

        With .Range(.Cells(startRow + 1, 1), .Cells(startRow + 2, maxCols))
            .Merge
            .Value = _
                "During FY 2025, the retail business recorded " & _
                FormatCurrencyValue(revenue) & _
                " in recognized revenue and " & _
                FormatCurrencyValue(profit) & _
                " in gross profit. The overall gross margin reached " & _
                Format(margin, "0.00%") & _
                " across " & Format(orders, "#,##0") & _
                " completed orders."
            .Interior.Color = RGB(248, 251, 249)
            .Font.Size = 10
            .Font.Color = RGB(34, 48, 40)
            .WrapText = True
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .IndentLevel = 1
        End With
        .Rows(startRow + 1).RowHeight = 22
        .Rows(startRow + 2).RowHeight = 22

        With .Range(.Cells(startRow, 1), .Cells(startRow + 2, maxCols))
            .Borders(xlEdgeTop).LineStyle = xlContinuous
            .Borders(xlEdgeTop).Color = RGB(214, 224, 218)
            .Borders(xlEdgeRight).LineStyle = xlContinuous
            .Borders(xlEdgeRight).Color = RGB(214, 224, 218)
            .Borders(xlEdgeBottom).LineStyle = xlContinuous
            .Borders(xlEdgeBottom).Color = RGB(214, 224, 218)
            With .Borders(xlEdgeLeft)
                .LineStyle = xlContinuous
                .Weight = xlMedium
                .Color = RGB(64, 145, 108)
            End With
        End With

        .Rows(startRow + 3).RowHeight = 14
    End With

    CreateExecutiveSummary = startRow + 4

End Function


Private Function CreateKPISummary( _
    ByVal wsReport As Worksheet, _
    ByVal wsAnalysis As Worksheet, _
    ByVal startRow As Long, _
    ByVal maxCols As Long) As Long

    Dim r As Long
    Dim tableRange As Range

    With wsReport
        .Cells(startRow, 1).Value = "KPI"
        .Cells(startRow, 2).Value = "Value"
        If maxCols > 3 Then
            .Range(.Cells(startRow, 3), .Cells(startRow, maxCols)).Merge
        End If
        .Cells(startRow, 3).Value = "Description"

        With .Range(.Cells(startRow, 1), .Cells(startRow, maxCols))
            .Interior.Color = RGB(27, 67, 50)
            .Font.Bold = True
            .Font.Size = 10
            .Font.Color = RGB(255, 255, 255)
            .VerticalAlignment = xlCenter
        End With
        .Cells(startRow, 1).HorizontalAlignment = xlLeft
        .Cells(startRow, 1).IndentLevel = 1
        .Cells(startRow, 2).HorizontalAlignment = xlRight
        .Cells(startRow, 3).HorizontalAlignment = xlLeft
        .Cells(startRow, 3).IndentLevel = 1
        .Rows(startRow).RowHeight = 24

        .Cells(startRow + 1, 1).Value = "Recognized Revenue"
        .Cells(startRow + 1, 2).Value = wsAnalysis.Range("B5").Value
        .Cells(startRow + 1, 3).Value = "Total recognized revenue from completed orders"

        .Cells(startRow + 2, 1).Value = "Gross Profit"
        .Cells(startRow + 2, 2).Value = wsAnalysis.Range("B6").Value
        .Cells(startRow + 2, 3).Value = "Recognized revenue net of cost of goods sold"

        .Cells(startRow + 3, 1).Value = "Gross Margin"
        .Cells(startRow + 3, 2).Value = wsAnalysis.Range("B7").Value
        .Cells(startRow + 3, 3).Value = "Overall profitability ratio (Gross Profit / Revenue)"

        .Cells(startRow + 4, 1).Value = "Completed Orders"
        .Cells(startRow + 4, 2).Value = wsAnalysis.Range("B8").Value
        .Cells(startRow + 4, 3).Value = "Total fulfilled transactions in FY 2025"

        For r = startRow + 1 To startRow + 4
            If maxCols > 3 Then
                .Range(.Cells(r, 3), .Cells(r, maxCols)).Merge
            End If

            If (r - startRow) Mod 2 = 0 Then
                .Range(.Cells(r, 1), .Cells(r, maxCols)).Interior.Color = RGB(247, 250, 248)
            Else
                .Range(.Cells(r, 1), .Cells(r, maxCols)).Interior.Color = RGB(255, 255, 255)
            End If

            .Cells(r, 1).HorizontalAlignment = xlLeft
            .Cells(r, 1).IndentLevel = 1
            .Cells(r, 1).Font.Bold = True

            .Cells(r, 2).HorizontalAlignment = xlRight
            .Cells(r, 2).Font.Bold = True
            .Cells(r, 2).Font.Color = RGB(27, 67, 50)

            .Cells(r, 3).HorizontalAlignment = xlLeft
            .Cells(r, 3).IndentLevel = 1
            .Cells(r, 3).Font.Color = RGB(75, 92, 82)

            .Rows(r).RowHeight = 21
        Next r

        .Range(.Cells(startRow + 1, 2), .Cells(startRow + 2, 2)).NumberFormat = """IDR ""#,##0"
        .Cells(startRow + 3, 2).NumberFormat = "0.00%"
        .Cells(startRow + 4, 2).NumberFormat = "#,##0"

        Set tableRange = .Range(.Cells(startRow, 1), .Cells(startRow + 4, maxCols))
        StyleTableBorders tableRange

        .Rows(startRow + 5).RowHeight = 14
    End With

    CreateKPISummary = startRow + 6

End Function


Private Function CopyAnalysisSection( _
    ByVal wsAnalysis As Worksheet, _
    ByVal wsReport As Worksheet, _
    ByVal sourceTitle As String, _
    ByVal destinationRow As Long, _
    ByVal reportTitle As String, _
    ByVal maxCols As Long) As Long

    Dim titleCell As Range
    Dim sourceRange As Range
    Dim destinationRange As Range
    Dim tableRange As Range

    Dim headerRow As Long
    Dim firstDataRow As Long
    Dim lastDataRow As Long
    Dim lastColumn As Long
    Dim numCols As Long
    Dim numRows As Long

    Dim columnNumber As Long
    Dim cellValue As Variant
    Dim r As Long
    Dim c As Long
    Dim tableStartRow As Long
    Dim tableEndRow As Long
    Dim colIsNum As Boolean
    Dim firstLabel As String
    Dim isTotalRow As Boolean

    Set titleCell = wsAnalysis.Cells.Find( _
        What:=sourceTitle, _
        After:=wsAnalysis.Cells(1, 1), _
        LookIn:=xlValues, _
        LookAt:=xlWhole, _
        SearchOrder:=xlByRows, _
        SearchDirection:=xlNext, _
        MatchCase:=False)

    If titleCell Is Nothing Then
        Err.Raise vbObjectError + 510, _
            "CopyAnalysisSection", _
            "Analysis section not found: " & sourceTitle
    End If

    headerRow = titleCell.Row + 1
    firstDataRow = titleCell.Row + 2

    lastColumn = titleCell.Column
    For columnNumber = titleCell.Column To wsAnalysis.Columns.Count
        If IsError(wsAnalysis.Cells(headerRow, columnNumber).Value) Then Exit For
        If Len(Trim$(CStr(wsAnalysis.Cells(headerRow, columnNumber).Value))) = 0 Then
            Exit For
        End If
        lastColumn = columnNumber
    Next columnNumber

    lastDataRow = firstDataRow
    Do While lastDataRow <= wsAnalysis.Rows.Count
        cellValue = wsAnalysis.Cells(lastDataRow, titleCell.Column).Value
        If IsError(cellValue) Then Exit Do
        If Len(Trim$(CStr(cellValue))) = 0 Then Exit Do
        lastDataRow = lastDataRow + 1
    Loop
    lastDataRow = lastDataRow - 1

    If lastDataRow < firstDataRow Then
        Err.Raise vbObjectError + 511, _
            "CopyAnalysisSection", _
            "No data found in section: " & sourceTitle
    End If

    CreateReportSectionTitle wsReport, destinationRow, reportTitle, maxCols
    
    Set sourceRange = wsAnalysis.Range( _
        wsAnalysis.Cells(headerRow, titleCell.Column), _
        wsAnalysis.Cells(lastDataRow, lastColumn))

    tableStartRow = destinationRow + 1
    numCols = lastColumn - titleCell.Column + 1
    numRows = lastDataRow - headerRow + 1
    tableEndRow = tableStartRow + numRows - 1

    Set destinationRange = wsReport.Cells(tableStartRow, 1)
    sourceRange.Copy
    destinationRange.PasteSpecial Paste:=xlPasteValuesAndNumberFormats
    Application.CutCopyMode = False

    With wsReport
        With .Range(.Cells(tableStartRow, 1), .Cells(tableStartRow, numCols))
            .Interior.Color = RGB(27, 67, 50)
            .Font.Name = "Aptos"
            .Font.Size = 10
            .Font.Bold = True
            .Font.Color = RGB(255, 255, 255)
            .VerticalAlignment = xlCenter
        End With
        .Rows(tableStartRow).RowHeight = 24
        
        For c = 1 To numCols
            colIsNum = False
            If c > 1 And tableEndRow > tableStartRow Then
                cellValue = .Cells(tableStartRow + 1, c).Value
                If IsNumeric(cellValue) And Not IsEmpty(cellValue) And VarType(cellValue) <> vbBoolean And Not IsDate(cellValue) Then
                    colIsNum = True
                End If
            End If

            If colIsNum Then
                .Cells(tableStartRow, c).HorizontalAlignment = xlRight
            Else
                .Cells(tableStartRow, c).HorizontalAlignment = xlLeft
                If c = 1 Then .Cells(tableStartRow, c).IndentLevel = 1
            End If

            For r = tableStartRow + 1 To tableEndRow
                If colIsNum Then
                    .Cells(r, c).HorizontalAlignment = xlRight
                Else
                    .Cells(r, c).HorizontalAlignment = xlLeft
                    If c = 1 Then .Cells(r, c).IndentLevel = 1
                End If
            Next r
        Next c

        For r = tableStartRow + 1 To tableEndRow
            firstLabel = UCase$(Trim$(CStr(.Cells(r, 1).Value)))
            isTotalRow = (Left$(firstLabel, 5) = "TOTAL" Or Left$(firstLabel, 11) = "GRAND TOTAL")

            With .Range(.Cells(r, 1), .Cells(r, numCols))
                .Font.Name = "Aptos"
                .Font.Size = 9.5
                .Font.Color = RGB(34, 48, 40)
                .VerticalAlignment = xlCenter

                If isTotalRow Then
                    .Interior.Color = RGB(228, 238, 230)
                    .Font.Bold = True
                    With .Borders(xlEdgeTop)
                        .LineStyle = xlContinuous
                        .Weight = xlMedium
                        .Color = RGB(71, 122, 91)
                    End With
                ElseIf (r - tableStartRow) Mod 2 = 0 Then
                    .Interior.Color = RGB(247, 250, 248)
                Else
                    .Interior.Color = RGB(255, 255, 255)
                End If
            End With

            .Rows(r).RowHeight = 20
        Next r

        Set tableRange = .Range(.Cells(tableStartRow, 1), .Cells(tableEndRow, numCols))
        StyleTableBorders tableRange

        .Rows(tableEndRow + 1).RowHeight = 14
    End With

    CopyAnalysisSection = tableEndRow + 2

End Function


Private Function CreateReportFooter( _
    ByVal ws As Worksheet, _
    ByVal startRow As Long, _
    ByVal maxCols As Long) As Long

    Dim r As Long
    Dim footerRange As Range

    CreateReportSectionTitle ws, startRow, "REPORT INFORMATION", maxCols

    With ws
        .Cells(startRow + 1, 1).Value = "Generated Date"
        .Cells(startRow + 1, 2).Value = Now
        .Cells(startRow + 1, 2).NumberFormat = "dd-mmm-yyyy hh:mm"

        .Cells(startRow + 2, 1).Value = "Reporting Period"
        .Cells(startRow + 2, 2).Value = "January - December 2025"

        .Cells(startRow + 3, 1).Value = "System"
        .Cells(startRow + 3, 2).Value = "Retail Sales & Profitability"

        .Cells(startRow + 4, 1).Value = "Report Status"
        .Cells(startRow + 4, 2).Value = "Generated Successfully"

        For r = startRow + 1 To startRow + 4
            If maxCols > 2 Then
                .Range(.Cells(r, 2), .Cells(r, maxCols)).Merge
            End If

            If (r - startRow) Mod 2 = 0 Then
                .Range(.Cells(r, 1), .Cells(r, maxCols)).Interior.Color = RGB(247, 250, 248)
            Else
                .Range(.Cells(r, 1), .Cells(r, maxCols)).Interior.Color = RGB(255, 255, 255)
            End If

            .Cells(r, 1).HorizontalAlignment = xlLeft
            .Cells(r, 1).IndentLevel = 1
            .Cells(r, 1).Font.Bold = True
            .Cells(r, 1).Font.Color = RGB(45, 78, 58)

            .Cells(r, 2).HorizontalAlignment = xlLeft
            .Cells(r, 2).IndentLevel = 1
            .Cells(r, 2).Font.Color = RGB(34, 48, 40)

            .Rows(r).RowHeight = 20
        Next r

        Set footerRange = .Range(.Cells(startRow + 1, 1), .Cells(startRow + 4, maxCols))
        StyleTableBorders footerRange
    End With

    CreateReportFooter = startRow + 4

End Function


Private Sub FormatFinalReport( _
    ByVal ws As Worksheet, _
    ByVal lastRow As Long, _
    ByVal maxCols As Long, _
    ByRef sectionStarts() As Long, _
    ByRef sectionEnds() As Long)

    Dim c As Long
    Dim lastColLetter As String
    Dim isLandscape As Boolean

    lastColLetter = GetColumnLetter(maxCols)
    isLandscape = (maxCols >= 8)

    With ws
        .Range("A1:" & lastColLetter & lastRow).Font.Name = "Aptos"
        .Range("A1:" & lastColLetter & lastRow).VerticalAlignment = xlCenter

        .Columns("A:" & lastColLetter).AutoFit

        .Columns("A").ColumnWidth = .Columns("A").ColumnWidth + 2
        If .Columns("A").ColumnWidth < 24 Then
            .Columns("A").ColumnWidth = 24
        ElseIf .Columns("A").ColumnWidth > 32 Then
            .Columns("A").ColumnWidth = 32
        End If

        For c = 2 To maxCols
            .Columns(c).ColumnWidth = .Columns(c).ColumnWidth + 2.5
            If .Columns(c).ColumnWidth < 13 Then
                .Columns(c).ColumnWidth = 13
            ElseIf .Columns(c).ColumnWidth > 20 Then
                .Columns(c).ColumnWidth = 20
            End If
        Next c

        With .PageSetup
            If isLandscape Then
                .Orientation = xlLandscape
            Else
                .Orientation = xlPortrait
            End If

            On Error Resume Next
            .PaperSize = xlPaperA4
            On Error GoTo 0

            .LeftMargin = Application.InchesToPoints(0.4)
            .RightMargin = Application.InchesToPoints(0.4)
            .TopMargin = Application.InchesToPoints(0.6)
            .BottomMargin = Application.InchesToPoints(0.6)
            .HeaderMargin = Application.InchesToPoints(0.28)
            .FooterMargin = Application.InchesToPoints(0.28)
            .CenterHorizontally = True

            .LeftHeader = "&""Aptos,Regular""&8Retail Sales & Profitability"
            .RightHeader = "&""Aptos,Regular""&8Automated Analytics Report"
            .LeftFooter = "&""Aptos,Regular""&8Generated: &D &T"
            .RightFooter = "&""Aptos,Bold""&8Page &P of &N"

            .PrintArea = "$A$1:$" & lastColLetter & "$" & lastRow

            On Error Resume Next
            .Zoom = False
            .FitToPagesWide = 1
            .FitToPagesTall = False
            If Err.Number <> 0 Then
                Err.Clear
                .FitToPagesTall = 0
            End If
            On Error GoTo 0
        End With

        ApplySmartPageBreaks ws, maxCols, isLandscape, sectionStarts, sectionEnds
    End With

End Sub

Private Sub ApplySmartPageBreaks( _
    ByVal ws As Worksheet, _
    ByVal maxCols As Long, _
    ByVal isLandscape As Boolean, _
    ByRef sectionStarts() As Long, _
    ByRef sectionEnds() As Long)

    Dim c As Long
    Dim r As Long
    Dim sIdx As Long
    Dim totalColsWidthPt As Double
    Dim printableWidthPt As Double
    Dim printableHeightPt As Double
    Dim scaleFactor As Double
    Dim pageCapPt As Double
    Dim usedPt As Double
    Dim secHeightPt As Double

    On Error Resume Next
    ws.ResetAllPageBreaks
    On Error GoTo 0

    totalColsWidthPt = 0
    For c = 1 To maxCols
        totalColsWidthPt = totalColsWidthPt + ws.Columns(c).Width
    Next c
    If totalColsWidthPt <= 0 Then Exit Sub

    If isLandscape Then
        printableWidthPt = 841.9 - Application.InchesToPoints(0.8)
        printableHeightPt = 595.3 - Application.InchesToPoints(1.2)
    Else
        printableWidthPt = 595.3 - Application.InchesToPoints(0.8)
        printableHeightPt = 841.9 - Application.InchesToPoints(1.2)
    End If

    scaleFactor = printableWidthPt / totalColsWidthPt
    If scaleFactor > 1# Then scaleFactor = 1#

    pageCapPt = (printableHeightPt / scaleFactor) * 0.94

    usedPt = 0
    For r = 1 To sectionStarts(1) - 1
        usedPt = usedPt + ws.Rows(r).RowHeight
    Next r

    For sIdx = LBound(sectionStarts) To UBound(sectionStarts)
        secHeightPt = 0
        For r = sectionStarts(sIdx) To sectionEnds(sIdx)
            secHeightPt = secHeightPt + ws.Rows(r).RowHeight
        Next r

        If secHeightPt <= pageCapPt * 0.72 Then
            If usedPt > 0 And (usedPt + secHeightPt) > pageCapPt Then
                On Error Resume Next
                ws.HPageBreaks.Add Before:=ws.Rows(sectionStarts(sIdx))
                On Error GoTo 0
                usedPt = secHeightPt
            Else
                usedPt = usedPt + secHeightPt
            End If
        Else
            If usedPt > 0 And (pageCapPt - usedPt) < 140# Then
                On Error Resume Next
                ws.HPageBreaks.Add Before:=ws.Rows(sectionStarts(sIdx))
                On Error GoTo 0
                usedPt = secHeightPt - Int(secHeightPt / pageCapPt) * pageCapPt
            Else
                usedPt = (usedPt + secHeightPt) - Int((usedPt + secHeightPt) / pageCapPt) * pageCapPt
            End If
        End If
    Next sIdx

End Sub


Private Function GetMaxReportColumns(ByVal wsAnalysis As Worksheet) As Long

    Dim sectionTitles As Variant
    Dim idx As Long
    Dim titleCell As Range
    Dim headerRow As Long
    Dim colNum As Long
    Dim lastCol As Long
    Dim colCount As Long
    Dim maxCount As Long

    maxCount = 6

    sectionTitles = Array( _
        "BRANCH PERFORMANCE", _
        "CATEGORY PERFORMANCE", _
        "SALES CHANNEL PERFORMANCE", _
        "MONTHLY PERFORMANCE", _
        "ORDER STATUS SUMMARY", _
        "TOP 10 PRODUCTS BY REVENUE", _
        "PRODUCT PROFITABILITY", _
        "CUSTOMER SEGMENT ANALYSIS", _
        "PAYMENT METHOD ANALYSIS", _
        "SALESPERSON PERFORMANCE")

    For idx = LBound(sectionTitles) To UBound(sectionTitles)
        Set titleCell = wsAnalysis.Cells.Find( _
            What:=CStr(sectionTitles(idx)), _
            After:=wsAnalysis.Cells(1, 1), _
            LookIn:=xlValues, _
            LookAt:=xlWhole, _
            SearchOrder:=xlByRows, _
            SearchDirection:=xlNext, _
            MatchCase:=False)

        If Not titleCell Is Nothing Then
            headerRow = titleCell.Row + 1
            lastCol = titleCell.Column
            For colNum = titleCell.Column To wsAnalysis.Columns.Count
                If IsError(wsAnalysis.Cells(headerRow, colNum).Value) Then Exit For
                If Len(Trim$(CStr(wsAnalysis.Cells(headerRow, colNum).Value))) = 0 Then
                    Exit For
                End If
                lastCol = colNum
            Next colNum
            colCount = lastCol - titleCell.Column + 1
            If colCount > maxCount Then
                maxCount = colCount
            End If
        End If
    Next idx

    GetMaxReportColumns = maxCount

End Function

Private Sub StyleTableBorders(ByVal rng As Range)

    With rng
        .Borders(xlInsideVertical).LineStyle = xlNone

        With .Borders(xlInsideHorizontal)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = RGB(224, 233, 226)
        End With

        With .Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = RGB(190, 208, 196)
        End With
        With .Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .Color = RGB(168, 192, 176)
        End With
        With .Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = RGB(190, 208, 196)
        End With
        With .Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = RGB(190, 208, 196)
        End With
    End With

End Sub

Private Function GetColumnLetter(ByVal colNum As Long) As String

    Dim n As Long
    Dim result As String

    n = colNum
    Do While n > 0
        n = n - 1
        result = Chr$(65 + (n Mod 26)) & result
        n = n \ 26
    Loop

    GetColumnLetter = result

End Function

Private Function FormatCurrencyValue(ByVal amount As Double) As String
    FormatCurrencyValue = "IDR " & Format(amount / 1000000000#, "0.00") & "B"
End Function


Public Sub ExportReportPDF()

    Dim wsReport As Worksheet

    Dim pdfPath As String
    Dim fileName As String
    Dim errorDescription As String

    On Error GoTo ErrorHandler

    Set wsReport = ThisWorkbook.Worksheets("REPORT")

    If Application.WorksheetFunction.CountA(wsReport.Cells) = 0 Then
        Err.Raise vbObjectError + 550, _
            "ExportReportPDF", _
            "Please generate the report before exporting it to PDF."
    End If

    If Len(ThisWorkbook.Path) = 0 Then
        Err.Raise vbObjectError + 551, _
            "ExportReportPDF", _
            "Please save the Excel workbook before exporting the PDF."
    End If

    fileName = "Retail_Sales_Report_" & _
        Format(Now, "yyyymmdd_hhnnss") & ".pdf"

    pdfPath = ThisWorkbook.Path & Application.PathSeparator & fileName

    wsReport.ExportAsFixedFormat _
        Type:=xlTypePDF, _
        fileName:=pdfPath, _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=True

    SetStepResult "SUCCESS", _
        "PDF exported successfully: " & pdfPath

    Exit Sub

ErrorHandler:

    errorDescription = Err.description

    SetStepResult "FAILED", _
        "PDF export failed: " & errorDescription

End Sub

