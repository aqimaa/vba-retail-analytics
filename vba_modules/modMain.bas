Attribute VB_Name = "modMain"
Option Explicit

Public gStepStatus As String
Public gStepMessage As String

Private Const HOME_SHEET As String = "HOME"

Public Sub SetStepResult( _
    ByVal resultStatus As String, _
    ByVal resultMessage As String)

    gStepStatus = UCase$(Trim$(resultStatus))
    gStepMessage = resultMessage

End Sub

Private Sub ResetStepResult()

    gStepStatus = "PENDING"
    gStepMessage = ""

End Sub

Private Function StepSucceeded() As Boolean

    StepSucceeded = (gStepStatus = "SUCCESS")

End Function

Private Sub UpdateHomeStatus( _
    ByVal applicationStatus As String, _
    ByVal dataStatus As String, _
    Optional ByVal updateTimestamp As Boolean = False)

    Dim ws As Worksheet
    Dim appDetail As String
    Dim dataDetail As String
    Dim timeDetail As String

    If Not WorksheetExists(HOME_SHEET) Then Exit Sub

    Set ws = ThisWorkbook.Worksheets(HOME_SHEET)

    Select Case UCase$(Trim$(applicationStatus))

        Case "READY"
            appDetail = "System operational"

        Case "PROCESSING"
            appDetail = "Workflow in progress"

        Case "ERROR"
            appDetail = "Action required - check PROCESS_LOG"

        Case Else
            appDetail = "System status updated"

    End Select

    Select Case UCase$(Trim$(dataStatus))

        Case "PENDING"
            dataDetail = "Awaiting data import"

        Case "IMPORTING"
            dataDetail = "Loading source CSV files"

        Case "PROCESSED"
            dataDetail = "Data cleaning and transformation completed"

        Case "ANALYZING"
            dataDetail = "Calculating business metrics"

        Case "ANALYZED"
            dataDetail = "Analytics and dashboard updated"

        Case "GENERATING REPORT"
            dataDetail = "Preparing report and PDF"

        Case "REPORT GENERATED"
            dataDetail = "Report and PDF successfully generated"

        Case "FAILED"
            dataDetail = "Data processing failed - check PROCESS_LOG"

        Case "ANALYSIS FAILED"
            dataDetail = "Analytics failed - check PROCESS_LOG"

        Case "ANALYSIS PENDING"
            dataDetail = "Analytics was cancelled or not completed"

        Case "REPORT FAILED"
            dataDetail = "Report generation failed - check PROCESS_LOG"

        Case "REPORT PENDING"
            dataDetail = "Report generation was cancelled or not completed"

        Case Else
            dataDetail = "Workflow status updated"

    End Select

    ws.Range("B9").Value = applicationStatus
    ws.Range("G9").Value = dataStatus

    ws.Range("B11").Value = appDetail
    ws.Range("G11").Value = dataDetail

    If updateTimestamp Or _
       UCase$(Trim$(applicationStatus)) <> "PROCESSING" Then

        ws.Range("K9").Value = Now
        ws.Range("K9").NumberFormat = "dd-mmm-yyyy hh:mm"

        If UCase$(Trim$(applicationStatus)) = "ERROR" Then
            timeDetail = "Last attempt ended with an error"
        Else
            timeDetail = "Last workflow activity recorded"
        End If

        ws.Range("K11").Value = timeDetail

    End If

End Sub


Private Sub RecordProcess( _
    ByVal processName As String, _
    ByVal processStatus As String, _
    ByVal description As String)

    On Error Resume Next
    LogProcess processName, processStatus, description
    On Error GoTo 0

End Sub

Private Function RunProcessStep( _
    ByVal processName As String, _
    ByVal macroName As String) As Boolean

    On Error GoTo ErrorHandler

    ResetStepResult

    Select Case macroName

    Case "ImportSalesData"
        ImportSalesData

    Case "ValidateSalesData"
        ValidateSalesData

    Case "CleanSalesData"
        CleanSalesData

    Case "TransformSalesData"
        TransformSalesData

    Case "RunSalesAnalysis"
        RunSalesAnalysis

    Case "GenerateDashboard"
        GenerateDashboard

    Case "GenerateReport"
        GenerateReport

    Case "ExportReportPDF"
        ExportReportPDF

    Case Else
        Err.Raise vbObjectError + 710, _
            "RunProcessStep", _
            "Unknown process procedure: " & macroName

End Select

    If Not StepSucceeded Then

        If gStepStatus = "PENDING" Or Len(gStepStatus) = 0 Then
            gStepStatus = "FAILED"
            gStepMessage = _
                "The procedure did not report a successful result."
        End If

        RecordProcess processName, gStepStatus, gStepMessage

        RunProcessStep = False
        Exit Function

    End If

    RecordProcess processName, "SUCCESS", gStepMessage

    RunProcessStep = True
    Exit Function

ErrorHandler:

    gStepStatus = "FAILED"
    gStepMessage = Err.description

    RecordProcess processName, "FAILED", gStepMessage

    RunProcessStep = False

End Function


Public Sub ProcessData()

    Dim errorDescription As String

    On Error GoTo ErrorHandler

    If Not ValidateWorkbookStructureSilent Then
        Err.Raise vbObjectError + 700, _
            "ProcessData", _
            "Workbook structure validation failed. Missing sheets:" & _
            vbCrLf & GetMissingSheets()
    End If

    UpdateHomeStatus "PROCESSING", "IMPORTING"

    If Not RunProcessStep("IMPORT", "ImportSalesData") Then
        GoTo ProcessStopped
    End If

    If Not RunProcessStep("VALIDATION", "ValidateSalesData") Then
        GoTo ProcessStopped
    End If

    If Not RunProcessStep("CLEANING", "CleanSalesData") Then
        GoTo ProcessStopped
    End If

    If Not RunProcessStep("TRANSFORMATION", "TransformSalesData") Then
        GoTo ProcessStopped
    End If

    UpdateHomeStatus "READY", "PROCESSED", True

    MsgBox "Data processing completed successfully.", _
        vbInformation, "Process Completed"

    Exit Sub

ProcessStopped:

    If gStepStatus = "CANCELLED" Then
        UpdateHomeStatus "READY", "PENDING"
        MsgBox "Data processing was cancelled." & vbCrLf & _
            gStepMessage, vbInformation, "Process Cancelled"
    Else
        UpdateHomeStatus "ERROR", "FAILED"
        MsgBox "Data processing stopped." & vbCrLf & _
            gStepMessage, vbCritical, "Process Failed"
    End If

    Exit Sub

ErrorHandler:

    errorDescription = Err.description

    UpdateHomeStatus "ERROR", "FAILED"
    RecordProcess "PROCESS DATA", "FAILED", errorDescription

    MsgBox "Process Data failed:" & vbCrLf & _
        errorDescription, vbCritical, "System Error"

End Sub


Public Sub RunAnalytics()

    Dim errorDescription As String
    Dim wsClean As Worksheet

    On Error GoTo ErrorHandler

    If Not WorksheetExists("CLEAN_DATA") Then
        Err.Raise vbObjectError + 701, _
            "RunAnalytics", _
            "CLEAN_DATA worksheet is missing. Please process the data first."
    End If

    Set wsClean = ThisWorkbook.Worksheets("CLEAN_DATA")

    If wsClean.Cells(wsClean.Rows.Count, 1).End(xlUp).Row < 2 Then
        Err.Raise vbObjectError + 702, _
            "RunAnalytics", _
            "CLEAN_DATA is empty. Please process the dataset first."
    End If

    If Not WorksheetExists("ANALYSIS") Or _
       Not WorksheetExists("DASHBOARD") Then
        Err.Raise vbObjectError + 703, _
            "RunAnalytics", _
            "ANALYSIS or DASHBOARD worksheet is missing."
    End If

    UpdateHomeStatus "PROCESSING", "ANALYZING"

    If Not RunProcessStep("ANALYSIS", "RunSalesAnalysis") Then
        GoTo AnalyticsStopped
    End If

    If Not RunProcessStep("DASHBOARD", "GenerateDashboard") Then
        GoTo AnalyticsStopped
    End If

    UpdateHomeStatus "READY", "ANALYZED", True

    MsgBox "Analytics and dashboard updated successfully.", _
        vbInformation, "Analytics Completed"

    Exit Sub

AnalyticsStopped:

    If gStepStatus = "CANCELLED" Then
        UpdateHomeStatus "READY", "ANALYSIS PENDING"
        MsgBox "Analytics process was cancelled." & vbCrLf & _
            gStepMessage, vbInformation, "Analytics Cancelled"
    Else
        UpdateHomeStatus "ERROR", "ANALYSIS FAILED"
        MsgBox "Analytics process stopped." & vbCrLf & _
            gStepMessage, vbCritical, "Analytics Failed"
    End If

    Exit Sub

ErrorHandler:

    errorDescription = Err.description

    UpdateHomeStatus "ERROR", "ANALYSIS FAILED"
    RecordProcess "RUN ANALYTICS", "FAILED", errorDescription

    MsgBox "Analytics failed:" & vbCrLf & _
        errorDescription, vbCritical, "System Error"

End Sub


Public Sub GenerateReportWorkflow()

    Dim errorDescription As String
    Dim wsAnalysis As Worksheet

    On Error GoTo ErrorHandler

    If Not WorksheetExists("ANALYSIS") Then
        Err.Raise vbObjectError + 704, _
            "GenerateReportWorkflow", _
            "ANALYSIS worksheet is missing. Please run analytics first."
    End If

    Set wsAnalysis = ThisWorkbook.Worksheets("ANALYSIS")

    If Len(Trim$(CStr(wsAnalysis.Range("B5").Value))) = 0 Then
        Err.Raise vbObjectError + 705, _
            "GenerateReportWorkflow", _
            "Analysis results are empty. Please run analytics first."
    End If

    If Not WorksheetExists("REPORT") Then
        Err.Raise vbObjectError + 706, _
            "GenerateReportWorkflow", _
            "REPORT worksheet is missing."
    End If

    UpdateHomeStatus "PROCESSING", "GENERATING REPORT"

    If Not RunProcessStep("REPORT GENERATION", "GenerateReport") Then
        GoTo ReportStopped
    End If

    If Not RunProcessStep("PDF EXPORT", "ExportReportPDF") Then
        GoTo ReportStopped
    End If

    UpdateHomeStatus "READY", "REPORT GENERATED", True

    MsgBox "Report and PDF generated successfully.", _
        vbInformation, "Report Completed"

    Exit Sub

ReportStopped:

    If gStepStatus = "CANCELLED" Then
        UpdateHomeStatus "READY", "REPORT PENDING"
        MsgBox "Report process was cancelled." & vbCrLf & _
            gStepMessage, vbInformation, "Report Cancelled"
    Else
        UpdateHomeStatus "ERROR", "REPORT FAILED"
        MsgBox "Report process stopped." & vbCrLf & _
            gStepMessage, vbCritical, "Report Failed"
    End If

    Exit Sub

ErrorHandler:

    errorDescription = Err.description

    UpdateHomeStatus "ERROR", "REPORT FAILED"
    RecordProcess "GENERATE REPORT", "FAILED", errorDescription

    MsgBox "Report workflow failed:" & vbCrLf & _
        errorDescription, vbCritical, "System Error"

End Sub


Public Sub ValidateWorkbookStructure()

    If ValidateWorkbookStructureSilent Then

        MsgBox "Workbook structure is valid." & vbCrLf & _
            "All required worksheets are available.", _
            vbInformation, "System Validation"

    Else

        MsgBox "Workbook structure is incomplete." & vbCrLf & _
            "Missing worksheets:" & vbCrLf & _
            GetMissingSheets(), _
            vbExclamation, "System Validation"

    End If

End Sub

Private Function ValidateWorkbookStructureSilent() As Boolean

    ValidateWorkbookStructureSilent = _
        (Len(GetMissingSheets()) = 0)

End Function

Private Function GetMissingSheets() As String

    Dim requiredSheets As Variant
    Dim sheetName As Variant
    Dim missingSheets As String

    requiredSheets = Array( _
        "HOME", "RAW_DATA", "CLEAN_DATA", _
        "DATA_QUALITY", "ANALYSIS", _
        "PIVOT_TABLE", "DASHBOARD", "REPORT")

    For Each sheetName In requiredSheets

        If Not WorksheetExists(CStr(sheetName)) Then
            missingSheets = missingSheets & _
                "- " & CStr(sheetName) & vbCrLf
        End If

    Next sheetName

    GetMissingSheets = missingSheets

End Function

Private Function WorksheetExists( _
    ByVal sheetName As String) As Boolean

    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0

    WorksheetExists = Not ws Is Nothing

End Function

