Attribute VB_Name = "GapMunisModule"
Option Explicit

'==============================================================================
' GAP BILLING / MUNIS TAX EXPORT
'   Import  : ImportGapMonth (active tab)  /  ImportAllGapMonths (July..June)
'   Export  : TaxExportFile  (sheet "Final" -> Munis fixed-width .txt)
'==============================================================================

' ---- Settings ---------------------------------------------------------------
Private Const EXPORT_SHEET As String = "Final"
Private Const TRIM_IMPORT_FIELDS As Boolean = True   ' trim spaces around each imported field

' Optional filter: keep only rows where a field equals a value (tax district).
' Set FILTER_COL to the 1-based column number holding the district; 0 = no filter.
Private Const FILTER_COL As Long = 0
Private Const FILTER_VALUE As String = "CO2"

' Start position of each field in the VTS text file (from the instructions)
Private Const IMPORT_BREAKS As String = _
    "0,2,7,19,44,48,51,53,57,63,69,84,92,100,125,145,165,168,171,172,197,217,237,240," & _
    "243,244,269,294,314,316,325,350,375,395,397,406,431,456,476,478,487,495,499,507," & _
    "515,521,524,527,528,531,538,539,540,541,542,543,544,545,546,547,548,549,558,573," & _
    "598,618,638,641,645,670,695,715,717,726,751,771,791,794,798,823,848,868,870,879," & _
    "904,924,944,947,951,976,1001,1021,1023,1032,1041,1042,1051,1055,1056,1057,1067," & _
    "1068,1069,1071,1100,1106,1160,1170,1180,1190,1200,1210,1220,1230,1240,1250,1260"

' Field widths of the Munis export file (94 columns)
Private Const EXPORT_WIDTHS As String = _
    "51,8,31,11,5,7,7,7,16,51,51,51,51,51,5,54,54,54,54,54,54,17,11,13,12,21,5,31,101," & _
    "11,5,12,12,11,54,54,54,54,54,54,54,54,13,7,5,5,7,31,7,7,11,54,54,54,14,17,5,12,13," & _
    "11,11,13,51,51,5,7,54,54,5,5,7,7,54,7,54,7,6,5,54,54,5,54,8,7,7,7,5,5,10,5,55,51,51,9"

'==============================================================================
' IMPORT
'==============================================================================

' Import one text file into the ACTIVE worksheet (all cells stored as text).
Public Sub ImportGapMonth()
    Dim ws As Worksheet
    Set ws = ActiveSheet
    If ws Is Nothing Then Exit Sub

    Dim sFile As Variant
    sFile = Application.GetOpenFilename("Text Files (*.txt;*.csv;*.prn;*.dat),*.txt;*.csv;*.prn;*.dat," & _
                                        "All Files (*.*),*.*", , "Select GAP file for " & ws.Name)
    If VarType(sFile) = vbBoolean Then Exit Sub

    If Application.WorksheetFunction.CountA(ws.Cells) > 0 Then
        If MsgBox("Sheet '" & ws.Name & "' already has data. Replace it?", _
                  vbYesNo + vbQuestion, "Import GAP file") <> vbYes Then Exit Sub
    End If

    Dim n As Long
    n = ImportFixedWidthToSheet(CStr(sFile), ws)
    If n >= 0 Then MsgBox n & " records imported into '" & ws.Name & "'.", vbInformation, "Import GAP file"
End Sub

' Prompt for one file per month tab (July..June). Cancel skips that month.
Public Sub ImportAllGapMonths()
    Dim months As Variant, m As Variant
    months = Array("July", "August", "September", "October", "November", "December", _
                   "January", "February", "March", "April", "May", "June")

    Dim ws As Worksheet, sFile As Variant, n As Long, summary As String

    For Each m In months
        Set ws = Nothing
        On Error Resume Next
        Set ws = ActiveWorkbook.Worksheets(CStr(m))
        On Error GoTo 0

        If ws Is Nothing Then
            summary = summary & m & ": tab not found" & vbCrLf
        Else
            sFile = Application.GetOpenFilename("Text Files (*.txt;*.csv;*.prn;*.dat),*.txt;*.csv;*.prn;*.dat," & _
                                                "All Files (*.*),*.*", , "Select GAP file for " & m & " (Cancel = skip)")
            If VarType(sFile) = vbBoolean Then
                summary = summary & m & ": skipped" & vbCrLf
            Else
                n = ImportFixedWidthToSheet(CStr(sFile), ws)
                If n >= 0 Then
                    summary = summary & m & ": " & n & " records" & vbCrLf
                Else
                    summary = summary & m & ": FAILED" & vbCrLf
                End If
            End If
        End If
    Next m

    MsgBox summary, vbInformation, "GAP import summary"
End Sub

' Reads a fixed-width text file and writes every field to ws as TEXT.
' Returns the number of records written, or -1 on error.
Private Function ImportFixedWidthToSheet(ByVal strFile As String, ws As Worksheet) As Long
    Dim fNum As Long, content As String
    Dim lines() As String, nLines As Long
    Dim starts() As String, nCols As Long
    Dim data() As String
    Dim i As Long, j As Long, r As Long
    Dim p As Long, w As Long, v As String
    Dim prevCalc As XlCalculation

    On Error GoTo Fail
    ImportFixedWidthToSheet = -1

    starts = Split(IMPORT_BREAKS, ",")
    nCols = UBound(starts) + 1

    Dim pos() As Long
    ReDim pos(0 To nCols - 1)
    For j = 0 To nCols - 1
        pos(j) = CLng(Trim$(starts(j)))
    Next j

    ' Read the whole file in one go
    fNum = FreeFile
    Open strFile For Input As #fNum
    If LOF(fNum) = 0 Then Close #fNum: MsgBox "File is empty:" & vbCrLf & strFile, vbExclamation: Exit Function
    content = Input$(LOF(fNum), #fNum)
    Close #fNum
    fNum = 0

    content = Replace(content, vbCrLf, vbLf)
    content = Replace(content, vbCr, vbLf)
    lines = Split(content, vbLf)
    nLines = UBound(lines) + 1
    If nLines > 0 Then If Len(lines(nLines - 1)) = 0 Then nLines = nLines - 1   ' trailing newline

    If nLines > ws.Rows.Count Then
        MsgBox "File has " & nLines & " lines, more than a worksheet can hold.", vbExclamation
        Exit Function
    End If

    ReDim data(1 To IIf(nLines < 1, 1, nLines), 1 To nCols)

    r = 0
    For i = 0 To nLines - 1
        If Len(lines(i)) > 0 Then
            ' Optional district filter
            If FILTER_COL >= 1 And FILTER_COL <= nCols Then
                p = pos(FILTER_COL - 1) + 1
                If FILTER_COL < nCols Then w = pos(FILTER_COL) - pos(FILTER_COL - 1) Else w = Len(lines(i))
                If StrComp(Trim$(Mid$(lines(i), p, w)), FILTER_VALUE, vbTextCompare) <> 0 Then GoTo NextLine
            End If

            r = r + 1
            For j = 0 To nCols - 1
                p = pos(j) + 1
                If j < nCols - 1 Then
                    v = Mid$(lines(i), p, pos(j + 1) - pos(j))
                Else
                    v = Mid$(lines(i), p)                    ' last field runs to end of line
                End If
                If TRIM_IMPORT_FIELDS Then v = Trim$(v)
                data(r, j + 1) = v
            Next j
        End If
NextLine:
    Next i

    prevCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    ws.Cells.Clear
    ws.Range(ws.Cells(1, 1), ws.Cells(ws.Rows.Count, nCols)).NumberFormat = "@"   ' text, keeps leading zeros
    If r > 0 Then ws.Range(ws.Cells(1, 1), ws.Cells(r, nCols)).Value = data

    Application.Calculation = prevCalc
    Application.ScreenUpdating = True
    ImportFixedWidthToSheet = r
    Exit Function

Fail:
    Dim msg As String
    msg = "Import failed: " & Err.Description
    If fNum <> 0 Then Close #fNum
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    MsgBox msg, vbCritical, "Import GAP file"
    ImportFixedWidthToSheet = -1
End Function

'==============================================================================
' EXPORT
'==============================================================================

' Export final worksheet as Munis fixed-width format
Public Sub TaxExportFile()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ActiveWorkbook.Worksheets(EXPORT_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then
        MsgBox "Worksheet '" & EXPORT_SHEET & "' was not found.", vbExclamation
        Exit Sub
    End If

    Dim sPath As Variant
    sPath = Application.GetSaveAsFilename("", "Text Files (*.txt),*.txt")
    If VarType(sPath) = vbBoolean Then Exit Sub        ' user cancelled

    ' Field widths, starting at column 1
    Dim parts() As String, s() As Long, k As Long
    parts = Split(EXPORT_WIDTHS, ",")
    ReDim s(0 To UBound(parts))
    For k = 0 To UBound(parts)
        s(k) = CLng(parts(k))
    Next k

    CreateFixedWidthFile CStr(sPath), ws, s
End Sub

' Writes columns A.. of ws to a fixed-width text file; s(j) = width of column j+1.
Public Sub CreateFixedWidthFile(ByVal strFile As String, ws As Worksheet, s() As Long)
    Dim fNum As Long
    Dim lastRow As Long, nCols As Long
    Dim vals As Variant
    Dim i As Long, j As Long
    Dim strCell As String, strLine As String
    Dim truncated As Long, lineLen As Long

    On Error GoTo Fail

    nCols = UBound(s) - LBound(s) + 1

    ' Last row containing anything (column A may have gaps)
    Dim f As Range
    Set f = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, _
                          SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If f Is Nothing Then
        MsgBox "Sheet '" & ws.Name & "' is empty - nothing to export.", vbExclamation
        Exit Sub
    End If
    lastRow = f.Row

    ' Read the whole block into memory once (much faster than cell-by-cell)
    vals = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, nCols)).Value2

    For j = LBound(s) To UBound(s)
        lineLen = lineLen + s(j)
    Next j

    fNum = FreeFile
    Open strFile For Output As #fNum

    For i = 1 To lastRow
        strLine = vbNullString
        For j = 1 To nCols
            If IsError(vals(i, j)) Then
                strCell = vbNullString
            Else
                strCell = CStr(vals(i, j))              ' Empty/Null -> ""
            End If

            If Len(strCell) > s(LBound(s) + j - 1) Then
                strCell = Left$(strCell, s(LBound(s) + j - 1))
                truncated = truncated + 1
            End If

            ' Left-justify and pad with spaces to the field width
            strLine = strLine & strCell & Space$(s(LBound(s) + j - 1) - Len(strCell))
        Next j
        Print #fNum, strLine
    Next i

    Close #fNum
    fNum = 0

    Dim msg As String
    msg = "Export complete." & vbCrLf & vbCrLf & _
          "Records written: " & Format$(lastRow, "#,##0") & vbCrLf & _
          "Line length: " & lineLen & " characters" & vbCrLf & _
          "File: " & strFile
    If truncated > 0 Then msg = msg & vbCrLf & vbCrLf & "WARNING: " & truncated & _
                                " value(s) were longer than their field and were cut off."
    MsgBox msg, IIf(truncated > 0, vbExclamation, vbInformation), "Munis export"
    Exit Sub

Fail:
    Dim errMsg As String
    errMsg = "Export failed: " & Err.Description
    If fNum <> 0 Then Close #fNum
    MsgBox errMsg, vbCritical, "Munis export"
End Sub
