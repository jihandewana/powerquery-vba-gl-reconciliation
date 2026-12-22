Attribute VB_Name = "Module1"
Option Explicit

Public Sub RunReconAndExport()
    Const DEFAULT_EXPECTED_ROWS As Long = 7367
    Const TOLERANCE_GBP As Double = 0.01

    Dim wsSummary As Worksheet
    Dim wsExcept As Worksheet
    Dim loSummary As ListObject
    Dim loExcept As ListObject

    Dim prevScreen As Boolean
    Dim prevAlerts As Boolean
    Dim prevCalc As XlCalculation

    Dim expectedRows As Long
    Dim colStatus As Long, colRows As Long, colGl As Long, colAp As Long

    Dim i As Long
    Dim statusVal As String
    Dim rowCnt As Long
    Dim glSum As Double
    Dim apSum As Double
    Dim totalRows As Long
    Dim matchedGl As Double
    Dim matchedAp As Double
    Dim foundMatched As Boolean

    On Error GoTo ErrHandler

    prevScreen = Application.ScreenUpdating
    prevAlerts = Application.DisplayAlerts
    prevCalc = Application.Calculation

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual

    Set wsSummary = ThisWorkbook.Worksheets("Summary")
    Set wsExcept = ThisWorkbook.Worksheets("Exceptions_Aging")

    If wsSummary.ListObjects.Count = 0 Then Err.Raise vbObjectError + 100, , "Tabel summary tidak ditemukan di sheet Summary."
    If wsExcept.ListObjects.Count = 0 Then Err.Raise vbObjectError + 101, , "Tabel exception tidak ditemukan di sheet Exceptions_Aging."

    Set loSummary = wsSummary.ListObjects(1)
    Set loExcept = wsExcept.ListObjects(1)

    expectedRows = GetExpectedRows(DEFAULT_EXPECTED_ROWS)

    DisableBackgroundRefresh
    ThisWorkbook.RefreshAll
    Application.CalculateUntilAsyncQueriesDone

    colStatus = FindColIndex(loSummary, "recon_status")
    colRows = FindColIndex(loSummary, "row_count")
    colGl = FindColIndex(loSummary, "gl_total_gbp")
    colAp = FindColIndex(loSummary, "ap_total_gbp")

    If colStatus = 0 Or colRows = 0 Or colGl = 0 Or colAp = 0 Then
        Err.Raise vbObjectError + 106, , "Header wajib di Summary tidak lengkap (recon_status, row_count, gl_total_gbp, ap_total_gbp)."
    End If

    If loSummary.DataBodyRange Is Nothing Then
        Err.Raise vbObjectError + 102, , "DataBodyRange di tabel Summary kosong."
    End If

    totalRows = 0
    For i = 1 To loSummary.DataBodyRange.Rows.Count
        statusVal = CStr(loSummary.DataBodyRange.Cells(i, colStatus).Value)
        rowCnt = CLng(NzNum(loSummary.DataBodyRange.Cells(i, colRows).Value))
        glSum = NzNum(loSummary.DataBodyRange.Cells(i, colGl).Value)
        apSum = NzNum(loSummary.DataBodyRange.Cells(i, colAp).Value)

        totalRows = totalRows + rowCnt

        If InStr(1, statusVal, "Matched", vbTextCompare) > 0 Then
            foundMatched = True
            matchedGl = glSum
            matchedAp = apSum
        End If
    Next i

    If totalRows <> expectedRows Then
        Err.Raise vbObjectError + 103, , _
            "Tie-out baris gagal! Aktual: " & totalRows & " | Ekspektasi: " & expectedRows
    End If

    If Not foundMatched Or Abs(matchedGl - matchedAp) > TOLERANCE_GBP Then
        Err.Raise vbObjectError + 104, , _
            "Tie-out Matched GL vs AP gagal! GL: " & Format(matchedGl, "#,##0.00") & _
            " | AP: " & Format(matchedAp, "#,##0.00")
    End If

    ExportTableToWorkbook loExcept, "Exception_Log"

    MsgBox "Selesai! Tie-out valid (" & totalRows & " baris) dan Exception Log sudah di-export.", _
           vbInformation, "Recon Engine"

Cleanup:
    Application.Calculation = prevCalc
    Application.DisplayAlerts = prevAlerts
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Proses dihentikan: " & Err.Description, vbExclamation, "Recon Engine Error"
    Resume Cleanup
End Sub

Private Function GetExpectedRows(ByVal defaultVal As Long) As Long
    Dim wsCfg As Worksheet
    Dim v As Variant

    On Error Resume Next
    Set wsCfg = ThisWorkbook.Worksheets("Config")
    On Error GoTo 0

    If wsCfg Is Nothing Then
        GetExpectedRows = defaultVal
        Exit Function
    End If

    v = wsCfg.Range("B2").Value
    If IsNumeric(v) And CLng(v) > 0 Then
        GetExpectedRows = CLng(v)
    Else
        GetExpectedRows = defaultVal
    End If
End Function

Private Function FindColIndex(ByVal lo As ListObject, ByVal colName As String) As Long
    Dim lc As ListColumn
    For Each lc In lo.ListColumns
        If StrComp(Trim$(lc.Name), colName, vbTextCompare) = 0 Then
            FindColIndex = lc.Index
            Exit Function
        End If
    Next lc
    FindColIndex = 0
End Function

Private Sub DisableBackgroundRefresh()
    Dim pc As WorkbookConnection
    For Each pc In ThisWorkbook.Connections
        On Error Resume Next
        If InStr(1, pc.Name, "Query -", vbTextCompare) > 0 Then
            pc.OLEDBConnection.BackgroundQuery = False
            pc.ODBCConnection.BackgroundQuery = False
        End If
        On Error GoTo 0
    Next pc
End Sub

Private Sub ExportTableToWorkbook(ByVal lo As ListObject, ByVal prefixName As String)
    Dim exportFolder As String
    Dim stamp As String
    Dim filePath As String
    Dim wbNew As Workbook
    Dim wsNew As Worksheet

    If ThisWorkbook.Path = "" Then
        Err.Raise vbObjectError + 105, , "Simpan file .xlsm terlebih dahulu sebelum export."
    End If

    exportFolder = ThisWorkbook.Path & "\Exports"
    If Dir(exportFolder, vbDirectory) = "" Then MkDir exportFolder

    stamp = Format(Now, "yyyymmdd_hhnn")
    filePath = exportFolder & "\" & prefixName & "_" & stamp & ".xlsx"

    Set wbNew = Workbooks.Add(xlWBATWorksheet)
    Set wsNew = wbNew.Worksheets(1)
    wsNew.Name = "Exceptions_Aging"

    lo.HeaderRowRange.Copy Destination:=wsNew.Range("A1")
    If Not lo.DataBodyRange Is Nothing Then
        lo.DataBodyRange.Copy Destination:=wsNew.Range("A2")
    End If

    wsNew.Columns.AutoFit
    wbNew.SaveAs Filename:=filePath, FileFormat:=xlOpenXMLWorkbook
    wbNew.Close SaveChanges:=False
End Sub

Private Function NzNum(ByVal v As Variant) As Double
    If IsError(v) Or IsEmpty(v) Or Trim$(CStr(v)) = "" Then
        NzNum = 0
    ElseIf IsNumeric(v) Then
        NzNum = CDbl(v)
    Else
        NzNum = 0
    End If
End Function
