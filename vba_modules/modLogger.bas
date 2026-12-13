Attribute VB_Name = "modLogger"

Option Explicit

Public Sub LogProcess( _
    ByVal processName As String, _
    ByVal processStatus As String, _
    ByVal description As String)

    Dim ws As Worksheet
    Dim nextRow As Long

    On Error GoTo ErrorHandler

    Set ws = GetProcessLogSheet()

    If Application.WorksheetFunction.CountA(ws.Rows(1)) = 0 Then

        ws.Range("A1:D1").Value = Array( _
            "Timestamp", _
            "Process", _
            "Status", _
            "Description")

        With ws.Range("A1:D1")
            .Font.Bold = True
            .Font.Color = RGB(255, 255, 255)
            .Interior.Color = RGB(37, 75, 58)
        End With

    End If

    nextRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1

    If nextRow < 2 Then nextRow = 2

    ws.Cells(nextRow, 1).Value = Now
    ws.Cells(nextRow, 2).Value = UCase(Trim(processName))
    ws.Cells(nextRow, 3).Value = UCase(Trim(processStatus))
    ws.Cells(nextRow, 4).Value = description

    ws.Cells(nextRow, 1).NumberFormat = "dd-mmm-yyyy hh:mm:ss"
    ws.Columns("A:D").AutoFit

    Exit Sub

ErrorHandler:

    MsgBox "Unable to write process log:" & vbCrLf & _
        Err.description, _
        vbExclamation, _
        "Process Logger Error"

End Sub


Private Function GetProcessLogSheet() As Worksheet

    On Error Resume Next

    Set GetProcessLogSheet = _
        ThisWorkbook.Worksheets("PROCESS_LOG")

    On Error GoTo 0

    If GetProcessLogSheet Is Nothing Then

        Set GetProcessLogSheet = _
            ThisWorkbook.Worksheets.Add( _
                After:=ThisWorkbook.Worksheets( _
                    ThisWorkbook.Worksheets.Count))

        GetProcessLogSheet.Name = "PROCESS_LOG"

    End If

End Function


