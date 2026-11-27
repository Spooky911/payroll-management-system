Attribute VB_Name = "PayrollEngine"
Option Explicit

Private Const RUN_SHEET As String = "Run Payroll"
Private Const DETAIL_SHEET As String = "Final Summary"
Private Const TOTAL_SHEET As String = "Weekly Payroll"
Private Const RAW_SHEET As String = "Imported Hours"
Private Const TABLE_HEADER As Long = 5
Private Const FIRST_DATA As Long = 6
Private Const REPORT_BLOCK As Long = 12

Public Sub BrowseCsvFolder()
    With Application.FileDialog(4)
        .Title = "Choose the folder containing the timesheet CSV files"
        If .Show = -1 Then ControlSheet.Range("C7").Value = .SelectedItems(1)
    End With
End Sub

Public Sub OpenSummary()
    ThisWorkbook.Worksheets(DETAIL_SHEET).Activate
End Sub

Public Sub RunPayroll()
    On Error GoTo Failed
    RefreshPayroll
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, "Payroll import"
End Sub

Private Sub RefreshPayroll()
    Dim control As Worksheet, firstDay As Long, lastDay As Long, folder As String
    Dim roster As Object, seen As Object, payroll As Object, facts As Object, active As Object
    Dim ledger As Collection, fileCount As Long, last As Long
    Dim oldScreen As Boolean, oldEvents As Boolean, errorText As String
    Set control = ControlSheet
    oldScreen = Application.ScreenUpdating
    oldEvents = Application.EnableEvents
    On Error GoTo Failed

    control.Range("C13").Value = "Importing and checking source data..."
    control.Range("C20:C22").ClearContents
    ReadPeriod control, firstDay, lastDay
    folder = SourcePath(control)
    Set roster = ReadRates()
    Set seen = NewMap()
    Set payroll = NewMap()
    Set facts = NewMap()
    Set active = NewMap()
    Set ledger = New Collection

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    ReadFolder folder, firstDay, lastDay, roster, seen, ledger, payroll, facts, active, fileCount
    If ledger.Count = 0 Then Fail "No timesheet rows were found for the selected weeks."

    WriteLedger ThisWorkbook.Worksheets(RAW_SHEET), ledger
    last = WriteWeekly(ThisWorkbook.Worksheets(TOTAL_SHEET), payroll, active, roster, firstDay, lastDay)
    DrawReport ThisWorkbook.Worksheets(DETAIL_SHEET), active, roster, facts, payroll, firstDay, lastDay, False
    control.Range("C14").Value2 = ledger.Count
    control.Range("C15").Value2 = active.Count
    control.Range("C16").Formula = "=SUM('Weekly Payroll'!H6:H" & last & ")"
    control.Range("C17").Formula = "=SUM('Weekly Payroll'!L6:L" & last & ")"
    control.Range("C16:C17").Calculate
    control.Range("C18").Value = IsoDate(firstDay) & " to " & IsoDate(lastDay)
    control.Range("C19").Value = CStr(fileCount) & " CSV file(s) read"
    control.Range("C20").Value2 = firstDay
    control.Range("C21").Value2 = lastDay
    control.Range("C22").Value = SourceSetting(control)
    control.Range("C13").Value = "Ready for manager review"
    Application.EnableEvents = oldEvents
    Application.ScreenUpdating = oldScreen
    Exit Sub

Failed:
    errorText = Err.Description
    Application.EnableEvents = oldEvents
    Application.ScreenUpdating = oldScreen
    control.Range("C13").Value = "Run failed. Previous report cannot be exported."
    control.Range("C14:C22").ClearContents
    Fail errorText
End Sub

Private Function ControlSheet() As Worksheet
    Set ControlSheet = ThisWorkbook.Worksheets(RUN_SHEET)
End Function

Private Function NewMap() As Object
    Set NewMap = CreateObject("Scripting.Dictionary")
    NewMap.CompareMode = vbTextCompare
End Function

Private Sub Fail(ByVal message As String)
    Err.Raise vbObjectError + 521, "Payroll", message
End Sub

Private Sub ReadPeriod(ByVal ws As Worksheet, ByRef firstDay As Long, ByRef lastDay As Long)
    firstDay = ReadSheetDate(ws.Range("C5").Value2)
    lastDay = ReadSheetDate(ws.Range("C6").Value2)
    If Weekday(CDate(firstDay), vbMonday) <> 1 Then Fail "Start date must be a Monday."
    If lastDay - firstDay <> 6 And lastDay - firstDay <> 13 Then Fail "Select one or two complete weeks ending on Sunday."
End Sub

Private Function ReadSheetDate(ByVal value As Variant) As Long
    If IsNumeric(value) And Len(CStr(value)) > 0 Then
        If CDbl(value) >= 36526 And CDbl(value) <= 73415 And CDbl(value) = Fix(CDbl(value)) Then
            ReadSheetDate = CLng(value)
            Exit Function
        End If
    End If
    ReadSheetDate = ParseIso(Trim$(CStr(value)))
    If ReadSheetDate = 0 Then Fail "Enter dates as YYYY-MM-DD, for example 2025-11-24."
End Function

Private Function SourcePath(ByVal control As Worksheet) As String
    Dim path As String
    path = Trim$(CStr(control.Range("C7").Value2))
    If Len(path) = 0 Then
        If Len(ThisWorkbook.Path) = 0 Then Fail "Save the workbook before running payroll."
        path = ThisWorkbook.Path & Application.PathSeparator & "timesheets"
    End If
    SourcePath = path
End Function

Private Function SourceSetting(ByVal control As Worksheet) As String
    SourceSetting = Trim$(CStr(control.Range("C7").Value2))
    If Len(SourceSetting) = 0 Then SourceSetting = "(packaged timesheets folder)"
End Function

Private Function ParseIso(ByVal value As String) As Long
    Dim result As Date
    If Not value Like "####-##-##" Then Exit Function
    If Val(Left$(value, 4)) < 2000 Or Val(Left$(value, 4)) > 2100 Then Exit Function
    result = DateSerial(Val(Left$(value, 4)), Val(Mid$(value, 6, 2)), Val(Right$(value, 2)))
    If Format$(result, "yyyy-mm-dd") = value Then ParseIso = CLng(result)
End Function

Private Function IsoDate(ByVal serial As Long) As String
    IsoDate = Format$(CDate(serial), "yyyy-mm-dd")
End Function

Private Function ReadRates() As Object
    Dim ws As Worksheet, result As Object, inputRows As Variant, row As Long, col As Long, id As String
    Dim last As Long
    Set ws = ThisWorkbook.Worksheets("Rates")
    Set result = NewMap()
    last = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If last < FIRST_DATA Then Fail "The Rates sheet is empty."
    inputRows = ws.Range(ws.Cells(FIRST_DATA, 1), ws.Cells(last, 5)).Value2
    For row = 1 To UBound(inputRows, 1)
        id = UCase$(Trim$(CStr(inputRows(row, 1))))
        If Len(id) > 0 Then
            If Not ValidId(id) Or result.Exists(id) Then Fail "Invalid or duplicate technician ID in Rates: " & id
            If Len(Trim$(CStr(inputRows(row, 2)))) = 0 Then Fail "Missing technician name in Rates: " & id
            For col = 3 To 5
                If Not IsNumeric(inputRows(row, col)) Then Fail "Missing or invalid rate for " & id
                If CDbl(inputRows(row, col)) <= 0 Then Fail "Rates must be positive for " & id
            Next col
            result.Add id, Array(CStr(inputRows(row, 2)), CDbl(inputRows(row, 3)), CDbl(inputRows(row, 4)), CDbl(inputRows(row, 5)))
        End If
    Next row
    If result.Count = 0 Then Fail "No technician rates were found."
    Set ReadRates = result
End Function

Private Function ValidId(ByVal value As String) As Boolean
    If Len(value) < 1 Or Len(value) > 64 Then Exit Function
    If Not Left$(value, 1) Like "[A-Za-z0-9]" Then Exit Function
    ValidId = Not value Like "*[!A-Za-z0-9_.-]*"
End Function

Private Sub ReadFolder(ByVal path As String, ByVal firstDay As Long, ByVal lastDay As Long, ByVal roster As Object, ByVal seen As Object, ByVal ledger As Collection, ByVal payroll As Object, ByVal facts As Object, ByVal active As Object, ByRef fileCount As Long)
    Dim fso As Object, folder As Object, file As Object, label As String, monday As Long
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(path) Then Fail "CSV folder was not found: " & path
    Set folder = fso.GetFolder(path)
    For Each file In folder.Files
        label = LCase$(file.Name)
        If Right$(label, 4) = ".csv" Then
            monday = 0
            If label Like "timesheet_####-##-##.csv" Then monday = ParseIso(Mid$(label, 11, 10))
            If monday = 0 Or (monday <= lastDay And monday + 6 >= firstDay) Then
                ReadCsv file.Path, file.Name, firstDay, lastDay, monday, roster, seen, ledger, payroll, facts, active
                fileCount = fileCount + 1
            End If
        End If
    Next file
    If fileCount = 0 Then Fail "No CSV files cover the selected period."
End Sub

Private Sub ReadCsv(ByVal path As String, ByVal filename As String, ByVal firstDay As Long, ByVal lastDay As Long, ByVal fileMonday As Long, ByVal roster As Object, ByVal seen As Object, ByVal ledger As Collection, ByVal payroll As Object, ByVal facts As Object, ByVal active As Object)
    Dim handle As Integer, lineText As String, parts As Variant, serial As Long, rowNumber As Long
    Dim reported As String, id As String, tech As String, location As String, kind As String
    Dim hours As Double, category As Long, profile As Variant, fingerprint As String
    On Error GoTo Failed
    handle = FreeFile
    Open path For Input Access Read As #handle
    rowNumber = 1
    If EOF(handle) Then Fail "CSV file is empty."
    Line Input #handle, lineText
    If Left$(lineText, 3) = Chr$(239) & Chr$(187) & Chr$(191) Then lineText = Mid$(lineText, 4)
    parts = CsvFields(lineText)
    If LCase$(Join(parts, ",")) <> "entry_id,technician_id,work_date,location,hours,pay_type" Then Fail "Unexpected CSV column names or order."
    Do While Not EOF(handle)
        Line Input #handle, lineText
        rowNumber = rowNumber + 1
        If Len(Trim$(lineText)) > 0 Then
            parts = CsvFields(lineText)
            If UBound(parts) <> 5 Then Fail "Expected six CSV columns."
            serial = ParseIso(CStr(parts(2)))
            If serial = 0 Then Fail "Invalid work date. Use YYYY-MM-DD."
            If fileMonday <> 0 And (serial < fileMonday Or serial > fileMonday + 6) Then Fail "Work date is outside the week in the file name."
            If serial >= firstDay And serial <= lastDay Then
                id = CStr(parts(0))
                tech = UCase$(CStr(parts(1)))
                location = UCase$(CStr(parts(3)))
                kind = UCase$(CStr(parts(5)))
                hours = ParseHours(CStr(parts(4)))
                If Not ValidId(id) Then Fail "Invalid entry ID."
                If Not roster.Exists(tech) Then Fail "Technician is missing from Rates: " & tech
                If location <> "SHOP" And location <> "FIELD" And location <> "TRAVEL" Then Fail "Unknown location: " & location
                category = KindIndex(kind)
                If category = 0 Then Fail "Unknown pay type: " & kind
                fingerprint = tech & "|" & serial & "|" & location & "|" & hours & "|" & kind
                If seen.Exists(id) Then
                    If seen(id) <> fingerprint Then Fail "Conflicting records share entry ID " & id
                Else
                    seen.Add id, fingerprint
                    profile = roster(tech)
                    ledger.Add Array(id, tech, serial, location, hours, kind, profile(category), filename)
                    AddHours payroll, facts, active, tech, serial, location, hours, kind, category
                End If
            End If
        End If
    Loop
    Close #handle
    Exit Sub
Failed:
    reported = Err.Description
    On Error Resume Next
    If handle > 0 Then Close #handle
    On Error GoTo 0
    Fail filename & ", line " & rowNumber & ": " & reported
End Sub

Private Function CsvFields(ByVal textLine As String) As Variant
    Dim fields() As String, position As Long, field As Long, character As String, token As String, quoted As Boolean
    If InStr(1, textLine, """") = 0 Then
        fields = Split(textLine, ",")
        For position = LBound(fields) To UBound(fields)
            fields(position) = Trim$(fields(position))
        Next position
        CsvFields = fields
        Exit Function
    End If
    ReDim fields(0 To 0)
    For position = 1 To Len(textLine)
        character = Mid$(textLine, position, 1)
        If character = """" Then
            If quoted And Mid$(textLine, position + 1, 1) = """" Then
                token = token & character
                position = position + 1
            Else
                quoted = Not quoted
            End If
        ElseIf character = "," And Not quoted Then
            fields(field) = Trim$(token)
            token = vbNullString
            field = field + 1
            ReDim Preserve fields(0 To field)
        Else
            token = token & character
        End If
    Next position
    If quoted Then Fail "Unclosed quoted value in CSV."
    fields(field) = Trim$(token)
    CsvFields = fields
End Function

Private Function ParseHours(ByVal value As String) As Double
    Dim parts As Variant, token As Variant, number As Double
    parts = Split(value, ".")
    If UBound(parts) > 1 Then Fail "Hours must use decimal notation, for example 1.50."
    For Each token In parts
        If Len(token) = 0 Or CStr(token) Like "*[!0-9]*" Then Fail "Invalid hours: " & value
    Next token
    number = Val(value)
    If number <= 0 Or number > 24 Then Fail "Hours per entry must be greater than 0 and at most 24."
    ParseHours = number
End Function

Private Function KindIndex(ByVal kind As String) As Long
    Select Case kind
        Case "ST": KindIndex = 1
        Case "OT": KindIndex = 2
        Case "DT": KindIndex = 3
    End Select
End Function

Private Function DayKey(ByVal tech As String, ByVal serial As Long, ByVal location As String, ByVal kind As String) As String
    DayKey = tech & "|" & serial & "|" & location & "|" & kind
End Function

Private Function WeekKey(ByVal tech As String, ByVal serial As Long) As String
    WeekKey = tech & "|" & (serial + 1 - Weekday(CDate(serial), vbMonday))
End Function

Private Sub AddHours(ByVal payroll As Object, ByVal facts As Object, ByVal active As Object, ByVal tech As String, ByVal serial As Long, ByVal location As String, ByVal hours As Double, ByVal kind As String, ByVal category As Long)
    Dim dayIndex As String, weekIndex As String, totals As Variant
    If Not active.Exists(tech) Then active.Add tech, True
    dayIndex = DayKey(tech, serial, location, kind)
    If facts.Exists(dayIndex) Then
        facts(dayIndex) = facts(dayIndex) + hours
    Else
        facts.Add dayIndex, hours
    End If
    weekIndex = WeekKey(tech, serial)
    If payroll.Exists(weekIndex) Then
        totals = payroll(weekIndex)
    Else
        totals = Array(0&, 0#, 0#, 0#)
    End If
    totals(0) = totals(0) + 1
    totals(category) = totals(category) + hours
    payroll(weekIndex) = totals
End Sub

Private Sub ClearTable(ByVal ws As Worksheet, ByVal columns As Long)
    Dim last As Long
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    last = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If last >= FIRST_DATA Then ws.Range(ws.Cells(FIRST_DATA, 1), ws.Cells(last, columns)).ClearContents
End Sub

Private Sub WriteLedger(ByVal ws As Worksheet, ByVal ledger As Collection)
    Dim values() As Variant, item As Variant, row As Long, col As Long, last As Long
    ClearTable ws, 9
    ReDim values(1 To ledger.Count, 1 To 8)
    For Each item In ledger
        row = row + 1
        For col = 1 To 8
            values(row, col) = item(col - 1)
        Next col
    Next item
    last = TABLE_HEADER + ledger.Count
    ws.Range("A6:B" & last).NumberFormat = "@"
    ws.Range("H6:H" & last).NumberFormat = "@"
    ws.Range("A6:H" & last).Value2 = values
    ws.Range("I6:I" & last).FormulaR1C1 = "=RC[-4]*RC[-2]"
    ws.Range("C6:C" & last).NumberFormat = "yyyy-mm-dd"
    ws.Range("E6:E" & last).NumberFormat = "0.00"
    ws.Range("G6:G" & last).NumberFormat = "#,##0.00"
    ws.Range("I6:I" & last).NumberFormat = "#,##0.000"
    ws.Range("A5:I" & last).AutoFilter
    ws.Range("I6:I" & last).Calculate
End Sub

Private Function WriteWeekly(ByVal ws As Worksheet, ByVal payroll As Object, ByVal active As Object, ByVal roster As Object, ByVal firstDay As Long, ByVal lastDay As Long) As Long
    Dim key As Variant, values() As Variant, totals As Variant, profile As Variant
    Dim week As Long, row As Long, last As Long, index As String
    ClearTable ws, 12
    ReDim values(1 To payroll.Count, 1 To 11)
    For week = firstDay To lastDay Step 7
        For Each key In roster.Keys
            If active.Exists(key) Then
                index = WeekKey(CStr(key), week)
                If payroll.Exists(index) Then
                    row = row + 1
                    totals = payroll(index)
                    profile = roster(key)
                    values(row, 1) = key
                    values(row, 2) = profile(0)
                    values(row, 3) = week
                    values(row, 4) = totals(0)
                    values(row, 5) = totals(1)
                    values(row, 6) = totals(2)
                    values(row, 7) = totals(3)
                    values(row, 9) = profile(1)
                    values(row, 10) = profile(2)
                    values(row, 11) = profile(3)
                End If
            End If
        Next key
    Next week
    last = TABLE_HEADER + row
    ws.Range("A6:B" & last).NumberFormat = "@"
    ws.Range("A6:K" & last).Value2 = values
    ws.Range("H6:H" & last).FormulaR1C1 = "=SUM(RC[-3]:RC[-1])"
    ws.Range("L6:L" & last).FormulaR1C1 = "=ROUND(SUMPRODUCT(RC[-7]:RC[-5],RC[-3]:RC[-1]),2)"
    ws.Range("C6:C" & last).NumberFormat = "yyyy-mm-dd"
    ws.Range("E6:L" & last).NumberFormat = "#,##0.00"
    ws.Range("A5:L" & last).AutoFilter
    ws.Range("H6:L" & last).Calculate
    WriteWeekly = last
End Function

Private Sub DrawReport(ByVal ws As Worksheet, ByVal active As Object, ByVal roster As Object, ByVal facts As Object, ByVal payroll As Object, ByVal firstDay As Long, ByVal lastDay As Long, ByVal singleTechnician As Boolean)
    Dim locations As Variant, kinds As Variant, serial As Long, row As Long, col As Long, n As Long
    Dim code As Variant, tech As String, idx As String, profile As Variant, key As String, parts As Variant
    Dim week As Long, allHours As Double, gross As Double, todayHours As Double, current As Variant
    Dim block As Long, lastRow As Long, finalCol As Long, data() As Variant, dayCount As Long, used As Range
    ws.UsedRange.UnMerge
    ws.UsedRange.Clear
    locations = Array("SHOP", "TRAVEL", "FIELD")
    kinds = Array("ST", "OT", "DT")
    dayCount = lastDay - firstDay + 1
    finalCol = 1 + dayCount * 3
    lastRow = 4 + active.Count * REPORT_BLOCK
    ReDim data(1 To lastRow, 1 To finalCol)
    data(1, 1) = "Technician Hours & Payroll"
    data(2, 1) = "Period  " & IsoDate(firstDay) & " to " & IsoDate(lastDay)
    For Each code In roster.Keys
        If active.Exists(code) Then
            tech = CStr(code)
            profile = roster(tech)
            row = 5 + block * REPORT_BLOCK
            data(row + 1, 1) = "Technician"
            data(row + 2, 1) = profile(0)
            data(row + 3, 1) = tech
            allHours = 0
            gross = 0
            For week = firstDay To lastDay Step 7
                idx = WeekKey(tech, week)
                If payroll.Exists(idx) Then
                    parts = payroll(idx)
                    allHours = allHours + parts(1) + parts(2) + parts(3)
                    gross = gross + Application.WorksheetFunction.Round(parts(1) * profile(1) + parts(2) * profile(2) + parts(3) * profile(3), 2)
                End If
            Next week
            data(row + 6, 1) = "Hours  " & Format$(allHours, "0.00")
            data(row + 8, 1) = "Gross (EGP)"
            data(row + 9, 1) = gross
            data(row + 11, 1) = "Daily total"
            For serial = firstDay To lastDay
                col = 2 + (serial - firstDay) * 3
                data(row, col) = serial
                data(row + 1, col) = "Location"
                data(row + 1, col + 1) = "Hours"
                data(row + 1, col + 2) = "Type"
                todayHours = 0
                For n = 0 To 8
                    data(row + 2 + n, col) = locations(n \ 3)
                    data(row + 2 + n, col + 2) = kinds(n Mod 3)
                    key = DayKey(tech, serial, CStr(locations(n \ 3)), CStr(kinds(n Mod 3)))
                    If facts.Exists(key) Then
                        current = facts(key)
                        data(row + 2 + n, col + 1) = current
                        todayHours = todayHours + current
                    End If
                Next n
                If todayHours > 0 Then data(row + 11, col + 1) = todayHours
            Next serial
            block = block + 1
        End If
    Next code

    Set used = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, finalCol))
    ws.Columns(1).ColumnWidth = 26
    ws.Range(ws.Columns(2), ws.Columns(finalCol)).ColumnWidth = 9
    For col = 4 To finalCol Step 3
        ws.Columns(col).ColumnWidth = 6
    Next col
    used.Font.Name = "Calibri"
    used.Font.Size = 10
    used.RowHeight = 15
    used.VerticalAlignment = xlCenter
    used.Font.Color = RGB(27, 47, 66)
    used.Value2 = data
    With ws.Range(ws.Cells(1, 1), ws.Cells(1, finalCol))
        .Interior.Color = RGB(22, 48, 66)
        .Font.Color = vbWhite
        .Font.Bold = True
        .Font.Size = 16
        .RowHeight = 27
    End With
    ws.Range("A2").Font.Bold = True
    ws.Range("A2").RowHeight = 21
    For row = 5 To lastRow Step REPORT_BLOCK
        With ws.Range(ws.Cells(row, 1), ws.Cells(row, finalCol))
            .Interior.Color = RGB(189, 222, 218)
            .Font.Bold = True
            .NumberFormat = "ddd, dd mmm yyyy"
            .RowHeight = 19
        End With
        For col = 2 To finalCol Step 3
            With ws.Range(ws.Cells(row, col), ws.Cells(row, col + 2))
                .HorizontalAlignment = xlCenterAcrossSelection
            End With
            ws.Range(ws.Cells(row + 2, col + 1), ws.Cells(row + 11, col + 1)).NumberFormat = "0.00"
        Next col
        With ws.Range(ws.Cells(row + 1, 1), ws.Cells(row + 1, finalCol))
            .Interior.Color = RGB(232, 240, 245)
            .Font.Bold = True
        End With
        ws.Cells(row + 2, 1).Font.Bold = True
        ws.Cells(row + 9, 1).NumberFormat = "#,##0.00"
        ws.Cells(row + 9, 1).Font.Bold = True
        ws.Range(ws.Cells(row + 5, 1), ws.Cells(row + 7, finalCol)).Interior.Color = RGB(246, 249, 251)
        With ws.Range(ws.Cells(row + 11, 1), ws.Cells(row + 11, finalCol))
            .Interior.Color = RGB(224, 237, 236)
            .Font.Bold = True
        End With
    Next row
    If singleTechnician Then SetPrintLayout ws, used, True
End Sub

Private Sub SetPrintLayout(ByVal ws As Worksheet, ByVal area As Range, ByVal onePage As Boolean)
    With ws.PageSetup
        .PrintArea = area.Address
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        If onePage Then
            .FitToPagesTall = 1
        Else
            .FitToPagesTall = False
            .PrintTitleRows = "$1:$5"
        End If
        .CenterHorizontally = True
        .LeftMargin = Application.InchesToPoints(0.28)
        .RightMargin = Application.InchesToPoints(0.28)
    End With
End Sub

Public Sub ExportTechnicians()
    On Error GoTo Failed
    ExportReports
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, "Technician export"
End Sub

Private Sub ExportReports()
    Dim control As Worksheet, ws As Worksheet, book As Workbook, target As String, targetBase As String
    Dim firstDay As Long, lastDay As Long, roster As Object, payroll As Object, facts As Object, active As Object
    Dim one As Object, selected As String, code As Variant, data As Variant, row As Long, last As Long
    Dim oldAlerts As Boolean, oldScreen As Boolean, errorText As String, count As Long, week As Long
    Set control = ControlSheet
    oldAlerts = Application.DisplayAlerts
    oldScreen = Application.ScreenUpdating
    On Error GoTo Failed
    RequireReview control, firstDay, lastDay
    selected = UCase$(Trim$(CStr(control.Range("C8").Value2)))
    Set roster = NewMap()
    Set payroll = NewMap()
    Set facts = NewMap()
    Set active = NewMap()
    Set ws = ThisWorkbook.Worksheets(TOTAL_SHEET)
    last = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If last < FIRST_DATA Then Fail "Run payroll before exporting."
    data = ws.Range("A6:L" & last).Value2
    For row = 1 To UBound(data, 1)
        code = CStr(data(row, 1))
        If Not roster.Exists(code) Then roster.Add code, Array(data(row, 2), data(row, 9), data(row, 10), data(row, 11))
    Next row
    Set ws = ThisWorkbook.Worksheets(RAW_SHEET)
    last = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    data = ws.Range("A6:H" & last).Value2
    For row = 1 To UBound(data, 1)
        code = CStr(data(row, 2))
        If Len(selected) = 0 Or code = selected Then
            AddHours payroll, facts, active, CStr(code), CLng(data(row, 3)), CStr(data(row, 4)), CDbl(data(row, 5)), CStr(data(row, 6)), KindIndex(CStr(data(row, 6)))
        End If
    Next row
    If active.Count = 0 Then Fail "No hours in this report for technician " & selected & "."
    target = MakeExportFolder(firstDay, lastDay, "technicians")
    Application.DisplayAlerts = False
    Application.ScreenUpdating = False
    For Each code In roster.Keys
        If active.Exists(code) Then
            Set one = NewMap()
            one.Add code, True
            Set book = Application.Workbooks.Add(xlWBATWorksheet)
            For week = firstDay To lastDay Step 7
                If week = firstDay Then
                    Set ws = book.Worksheets(1)
                Else
                    Set ws = book.Worksheets.Add(After:=book.Worksheets(book.Worksheets.Count))
                End If
                ws.Name = "Week " & IsoDate(week)
                DrawReport ws, one, roster, facts, payroll, week, week + 6, True
                book.Windows(1).DisplayGridlines = False
            Next week
            book.Worksheets(1).Activate
            targetBase = target & Application.PathSeparator & "Payroll_" & code & "_" & IsoDate(firstDay)
            book.SaveAs targetBase & ".xlsx", xlOpenXMLWorkbook
            book.ExportAsFixedFormat xlTypePDF, targetBase & ".pdf"
            book.Close False
            Set book = Nothing
            count = count + 1
        End If
    Next code
    Application.DisplayAlerts = oldAlerts
    Application.ScreenUpdating = oldScreen
    control.Range("C23").Value = count & " PDF + Excel pair(s): " & target
    Exit Sub
Failed:
    errorText = Err.Description
    On Error Resume Next
    If Not book Is Nothing Then book.Close False
    Application.DisplayAlerts = oldAlerts
    Application.ScreenUpdating = oldScreen
    If Len(target) > 0 Then control.Range("C23").Value = count & " complete pair(s) before export stopped: " & target
    On Error GoTo 0
    Fail errorText
End Sub

Public Sub ExportManagerPdf()
    Dim control As Worksheet, ws As Worksheet, firstDay As Long, lastDay As Long, target As String, last As Long
    On Error GoTo Failed
    Set control = ControlSheet
    RequireReview control, firstDay, lastDay
    Set ws = ThisWorkbook.Worksheets(TOTAL_SHEET)
    last = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If ws.FilterMode Then ws.ShowAllData
    SetPrintLayout ws, ws.Range("A1:L" & last), False
    target = MakeExportFolder(firstDay, lastDay, "manager") & Application.PathSeparator & "Weekly_Payroll.pdf"
    ws.ExportAsFixedFormat xlTypePDF, target
    control.Range("C23").Value = target
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, "Manager PDF export"
End Sub

Private Sub RequireReview(ByVal control As Worksheet, ByRef firstDay As Long, ByRef lastDay As Long)
    ReadPeriod control, firstDay, lastDay
    If Val(control.Range("C20").Value2) <> firstDay Or Val(control.Range("C21").Value2) <> lastDay Then Fail "Run payroll for the selected period before exporting."
    If StrComp(CStr(control.Range("C22").Value2), SourceSetting(control), vbTextCompare) <> 0 Then Fail "Run payroll after changing the CSV folder."
End Sub

Private Function MakeExportFolder(ByVal firstDay As Long, ByVal lastDay As Long, ByVal suffix As String) As String
    Dim fso As Object, root As String, base As String, path As String, serial As Long
    Set fso = CreateObject("Scripting.FileSystemObject")
    root = ThisWorkbook.Path & Application.PathSeparator & "exports"
    If Not fso.FolderExists(root) Then fso.CreateFolder root
    base = root & Application.PathSeparator & IsoDate(firstDay) & "_" & IsoDate(lastDay) & "_" & suffix & "_" & Format$(Now, "yyyymmdd_hhnnss")
    path = base
    Do While fso.FolderExists(path)
        serial = serial + 1
        path = base & "_" & serial
    Loop
    fso.CreateFolder path
    MakeExportFolder = path
End Function

Public Sub PreparePayrollWorkbook()
    Dim control As Worksheet, filename As String
    On Error GoTo Failed
    Set control = ControlSheet
    AddButton control, "run", "Run payroll", "E5:H6", "RunPayroll", RGB(20, 99, 94)
    AddButton control, "folder", "Choose CSV folder", "E7:H8", "BrowseCsvFolder", RGB(41, 69, 93)
    AddButton control, "summary", "Open detailed summary", "E9:H10", "OpenSummary", RGB(41, 69, 93)
    AddButton control, "tech", "Export technician PDF + Excel", "E13:H14", "ExportTechnicians", RGB(20, 99, 94)
    AddButton control, "manager", "Export manager PDF", "E15:H16", "ExportManagerPdf", RGB(41, 69, 93)
    RefreshPayroll
    ThisWorkbook.Worksheets(DETAIL_SHEET).Activate
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.Zoom = 85
    ActiveWindow.FreezePanes = False
    ActiveWindow.SplitColumn = 1
    ActiveWindow.SplitRow = 4
    ActiveWindow.FreezePanes = True
    control.Activate
    control.Range("C5").Select
    filename = ThisWorkbook.Path & Application.PathSeparator & "Payroll Management.xlsm"
    ThisWorkbook.SaveAs filename, xlOpenXMLWorkbookMacroEnabled
    Exit Sub
Failed:
    MsgBox Err.Number & " " & Err.Description, vbExclamation, "Prepare payroll workbook"
End Sub

Private Sub AddButton(ByVal ws As Worksheet, ByVal key As String, ByVal caption As String, ByVal address As String, ByVal macroName As String, ByVal color As Long)
    Dim location As Range, button As Shape
    Set location = ws.Range(address)
    For Each button In ws.Shapes
        If button.Name = "payroll_" & key Then
            button.Delete
            Exit For
        End If
    Next button
    Set button = ws.Shapes.AddShape(msoShapeRoundedRectangle, location.Left + 5, location.Top + 3, location.Width - 10, location.Height - 6)
    With button
        .Name = "payroll_" & key
        .OnAction = macroName
        .Fill.ForeColor.RGB = color
        .Line.Visible = msoFalse
        .TextFrame2.TextRange.Text = caption
        .TextFrame2.TextRange.Font.Name = "Calibri"
        .TextFrame2.TextRange.Font.Size = 11
        .TextFrame2.TextRange.Font.Bold = msoTrue
        .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = vbWhite
        .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
        .Placement = xlFreeFloating
    End With
End Sub
