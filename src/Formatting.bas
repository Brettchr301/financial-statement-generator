Attribute VB_Name = "Formatting"
Option Explicit

' ============================================================================
' Formatting
' Shared formatting utilities used by all statement generators
' ============================================================================

' Formatting constants
Public Const FMT_FONT_NAME As String = "Calibri"
Public Const FMT_FONT_SIZE As Long = 10
Public Const FMT_HEADER_SIZE As Long = 11
Public Const FMT_TITLE_SIZE As Long = 12
Public Const FMT_NUMBER_FORMAT As String = "#,##0"       ' no decimals for most FS
Public Const FMT_NUMBER_FORMAT_DEC As String = "#,##0.00" ' with decimals when needed
Public Const FMT_ACCT_FORMAT As String = "_(* #,##0_);_(* (#,##0);_(* ""-""_);_(@_)"  ' accounting format
Public Const FMT_COLOR_HEADER As Long = 1   ' black
Public Const FMT_COLOR_NEGATIVE As Long = 255  ' red

' page setup
Private Const PRINT_TOP_MARGIN As Double = 0.75
Private Const PRINT_BOTTOM_MARGIN As Double = 0.75
Private Const PRINT_LEFT_MARGIN As Double = 0.5
Private Const PRINT_RIGHT_MARGIN As Double = 0.5

' ----------------------------------------------------------------------------
' ApplyFinancialFormat
' Applies standard accounting number format to a column
' Dollar signs on first and last data rows, parentheses for negatives
' ----------------------------------------------------------------------------
Public Sub ApplyFinancialFormat(ws As Worksheet, col As Long, startRow As Long, endRow As Long)
    Dim r As Long
    Dim firstDataRow As Long, lastDataRow As Long
    Dim foundFirst As Boolean

    ' set font for whole sheet
    ws.Cells.Font.Name = FMT_FONT_NAME
    ws.Cells.Font.Size = FMT_FONT_SIZE

    ' find first and last rows with numeric data in this column
    For r = startRow To endRow
        If IsNumeric(ws.Cells(r, col).Value) And ws.Cells(r, col).Value <> "" Then
            If Not foundFirst Then
                firstDataRow = r
                foundFirst = True
            End If
            lastDataRow = r
        End If
    Next r

    If Not foundFirst Then Exit Sub

    ' apply number format to the range
    For r = startRow To endRow
        If IsNumeric(ws.Cells(r, col).Value) And ws.Cells(r, col).Value <> "" Then
            ' first row and total rows get accounting format (with $ sign)
            If r = firstDataRow Or ws.Cells(r, col).Borders(xlEdgeBottom).LineStyle = xlDouble Then
                ws.Cells(r, col).NumberFormat = FMT_ACCT_FORMAT
            Else
                ' regular rows get plain number format with parens for negatives
                ws.Cells(r, col).NumberFormat = "#,##0_);(#,##0)"
            End If

            ' negative values in red (optional - some firms prefer all black)
            'If ws.Cells(r, col).Value < 0 Then
            '    ws.Cells(r, col).Font.Color = FMT_COLOR_NEGATIVE
            'End If
        End If
    Next r

    ' single underline above double-underline totals
    For r = startRow To endRow
        If ws.Cells(r, col).Borders(xlEdgeBottom).LineStyle = xlDouble Then
            If r > startRow Then
                ws.Cells(r - 1, col).Borders(xlEdgeBottom).LineStyle = xlContinuous
            End If
        End If
    Next r
End Sub

' Kept for backward compat
Public Sub AddSectionHeaders(ws As Worksheet, headerRow As Long, headerText As String)
    ws.Cells(headerRow, 1).Value = headerText
    ws.Cells(headerRow, 1).Font.Bold = True
    ws.Cells(headerRow, 1).Font.Size = FMT_HEADER_SIZE
End Sub

' ----------------------------------------------------------------------------
' AddFootnoteReferences - adds superscript footnote markers
' Pass the cell and footnote number
' ----------------------------------------------------------------------------
Public Sub AddFootnoteReferences(ws As Worksheet, row As Long, col As Long, footnoteNum As Long)
    Dim cellVal As String
    Dim fnRef As String

    cellVal = CStr(ws.Cells(row, col).Value)
    fnRef = " (" & CStr(footnoteNum) & ")"

    ws.Cells(row, col).Value = cellVal & fnRef

    ' make the footnote ref superscript
    Dim startPos As Long
    startPos = Len(cellVal) + 2   ' after the space and open paren
    Dim refLen As Long
    refLen = Len(CStr(footnoteNum))

    On Error Resume Next  ' superscript doesn't work on all cell types
    ws.Cells(row, col).Characters(Start:=startPos, Length:=refLen).Font.Superscript = True
    On Error GoTo 0
End Sub

' ----------------------------------------------------------------------------
' SetPrintArea - configure for clean printing/PDF
' ----------------------------------------------------------------------------
Public Sub SetPrintArea(ws As Worksheet, lastRow As Long, lastCol As Long)
    Dim printAddr As String
    printAddr = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow + 2, lastCol)).Address

    ws.PageSetup.PrintArea = printAddr
    ws.PageSetup.Orientation = xlPortrait
    ws.PageSetup.FitToPagesWide = 1
    ws.PageSetup.FitToPagesTall = False  ' let it flow to multiple pages if needed
    ws.PageSetup.TopMargin = Application.InchesToPoints(PRINT_TOP_MARGIN)
    ws.PageSetup.BottomMargin = Application.InchesToPoints(PRINT_BOTTOM_MARGIN)
    ws.PageSetup.LeftMargin = Application.InchesToPoints(PRINT_LEFT_MARGIN)
    ws.PageSetup.RightMargin = Application.InchesToPoints(PRINT_RIGHT_MARGIN)
    ws.PageSetup.CenterHorizontally = True

    ' footer with page number
    ws.PageSetup.CenterFooter = "Page &P of &N"
End Sub

' ----------------------------------------------------------------------------
' AddStatementHeader - company name, statement title, period
' Standard 3-line centered header you see on all financial statements
' ----------------------------------------------------------------------------
Public Sub AddStatementHeader(ws As Worksheet, stmtTitle As String, periodEnd As String)
    Dim entityName As String
    Dim periodLabel As String

    entityName = GetConfigValue("EntityName")
    If entityName = "" Then entityName = "[Entity Name]"

    ' figure out if it's "as of" (BS) or "for the period/year ended" (IS/CF/SOC)
    If InStr(LCase(stmtTitle), "assets") > 0 Or InStr(LCase(stmtTitle), "balance") > 0 Then
        periodLabel = "As of " & FormatPeriodEnd(periodEnd)
    Else
        ' determine if it's a full year or partial
        If Right(periodEnd, 5) = "12/31" Or Right(periodEnd, 5) = "12-31" Then
            periodLabel = "For the Year Ended " & FormatPeriodEnd(periodEnd)
        Else
            periodLabel = "For the Period Ended " & FormatPeriodEnd(periodEnd)
        End If
    End If

    ' row 1: entity name
    ws.Cells(1, 1).Value = entityName
    ws.Cells(1, 1).Font.Bold = True
    ws.Cells(1, 1).Font.Size = FMT_TITLE_SIZE

    ' row 2: statement title
    ws.Cells(2, 1).Value = stmtTitle
    ws.Cells(2, 1).Font.Bold = True
    ws.Cells(2, 1).Font.Size = FMT_HEADER_SIZE

    ' row 3: period
    ws.Cells(3, 1).Value = periodLabel
    ws.Cells(3, 1).Font.Size = FMT_HEADER_SIZE

    ' center all three
    Dim r As Long
    For r = 1 To 3
        ws.Range(ws.Cells(r, 1), ws.Cells(r, 7)).Merge
        ws.Cells(r, 1).HorizontalAlignment = xlCenter
    Next r
End Sub

' format a date string nicely
Private Function FormatPeriodEnd(dt As String) As String
    On Error GoTo UseRaw
    If IsDate(dt) Then
        FormatPeriodEnd = Format(CDate(dt), "mmmm d, yyyy")
    Else
        FormatPeriodEnd = dt
    End If
    Exit Function
UseRaw:
    FormatPeriodEnd = dt
End Function

' ----------------------------------------------------------------------------
' GetOrCreateSheet - returns existing sheet or creates new one
' ----------------------------------------------------------------------------
Public Function GetOrCreateSheet(sheetName As String) As Worksheet
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = sheetName
    End If

    Set GetOrCreateSheet = ws
End Function

' ----------------------------------------------------------------------------
' GetConfigValue - reads a value from the Config sheet
' Expects col A = key, col B = value
' ----------------------------------------------------------------------------
Public Function GetConfigValue(key As String) As String
    Dim wsConfig As Worksheet
    Dim lastRow As Long
    Dim i As Long

    On Error GoTo NotFound
    Set wsConfig = ThisWorkbook.Worksheets("Config")
    lastRow = wsConfig.Cells(wsConfig.Rows.Count, 1).End(xlUp).Row

    For i = 1 To lastRow
        If CStr(wsConfig.Cells(i, 1).Value) = key Then
            GetConfigValue = CStr(wsConfig.Cells(i, 2).Value)
            Exit Function
        End If
    Next i

NotFound:
    GetConfigValue = ""
End Function

' ----------------------------------------------------------------------------
' GenerateAllStatements - convenience sub to run everything
' ----------------------------------------------------------------------------
Public Sub GenerateAllStatements()
    Call LoadTrialBalance

    If Not g_TBLoaded Then Exit Sub

    Call GenerateBalanceSheet
    Call GenerateIncomeStatement
    Call GenerateCashFlow
    Call GenerateSOC

    MsgBox "All financial statements generated.", vbInformation
End Sub
