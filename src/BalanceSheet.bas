Attribute VB_Name = "BalanceSheet"
Option Explicit

' ============================================================================
' BalanceSheet
' Generates a formatted balance sheet from the loaded trial balance
' Standard GAAP presentation - investment company or operating company
' ============================================================================

Private Const BS_SHEET_NAME As String = "Balance Sheet"
Private Const START_ROW As Long = 6       ' first data row (after header)
Private Const COL_LABEL As Long = 1       ' A - line item descriptions
Private Const COL_AMOUNT As Long = 3      ' C - current period amounts
Private Const COL_PRIOR As Long = 5       ' E - prior period (if comparative)

Private m_CurrentRow As Long
Private m_wsBS As Worksheet

' ----------------------------------------------------------------------------
' GenerateBalanceSheet - main entry point
' Creates the BS sheet (or clears it), builds all sections, formats
' ----------------------------------------------------------------------------
Public Sub GenerateBalanceSheet()
    Dim entityType As String

    If Not g_TBLoaded Then
        MsgBox "Load the trial balance first.", vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False

    Set m_wsBS = GetOrCreateSheet(BS_SHEET_NAME)
    m_wsBS.Cells.Clear

    entityType = GetConfigValue("EntityType")
    If entityType = "" Then entityType = "InvestmentCompany"

    Call AddStatementHeader(m_wsBS, "Statement of Assets and Liabilities", _
                            GetConfigValue("PeriodEndDate"))
    m_CurrentRow = START_ROW

    ' build each section
    Call BuildAssetsSection
    Call BuildLiabilitiesSection
    Call BuildEquitySection(entityType)

    ' balance check
    Call BalanceCheck

    ' format
    Call FormatBalanceSheet

    Application.ScreenUpdating = True
    m_wsBS.Activate

    MsgBox "Balance Sheet generated.", vbInformation
End Sub

' ----------------------------------------------------------------------------
' BuildAssetsSection
' ----------------------------------------------------------------------------
Private Sub BuildAssetsSection()
    Dim totalAssets As Double

    ' section header
    WriteLineItem "ASSETS", "", True
    m_CurrentRow = m_CurrentRow + 1

    ' Cash and equivalents
    WriteLineItem "Cash and cash equivalents", GetLineItemTotal("Cash and Cash Equivalents")

    ' investment company specific
    If GetConfigValue("EntityType") = "InvestmentCompany" Or GetConfigValue("EntityType") = "" Then
        ' Investments at fair value
        WriteLineItem "Investments, at fair value (cost $" & _
                      Format(GetLineItemTotal("Investment Cost Basis"), "#,##0") & ")", _
                      GetLineItemTotal("Investments at Fair Value")
    Else
        ' operating company - receivables, inventory, etc.
        WriteLineItem "Accounts receivable", GetLineItemTotal("Accounts Receivable")
        WriteLineItem "Inventory", GetLineItemTotal("Inventory")
        WriteLineItem "Prepaid expenses", GetLineItemTotal("Prepaid Expenses")
    End If

    ' these show up on both
    WriteLineItem "Interest receivable", GetLineItemTotal("Interest Receivable")
    WriteLineItem "Dividends receivable", GetLineItemTotal("Dividends Receivable")
    WriteLineItem "Due from broker", GetLineItemTotal("Due from Broker")
    WriteLineItem "Other assets", GetLineItemTotal("Other Assets")

    ' Fixed assets (operating company)
    If GetConfigValue("EntityType") = "OperatingCompany" Then
        Dim ppeCost As Double, accumDepr As Double
        ppeCost = GetLineItemTotal("Property Plant and Equipment")
        accumDepr = GetLineItemTotal("Accumulated Depreciation")
        WriteLineItem "Property, plant and equipment, net", ppeCost - accumDepr
    End If

    ' Total assets line
    m_CurrentRow = m_CurrentRow + 1
    totalAssets = CalcTotalAssets()
    WriteLineItem "Total assets", totalAssets, True, True  ' bold + underline
    m_CurrentRow = m_CurrentRow + 2
End Sub

' ----------------------------------------------------------------------------
' BuildLiabilitiesSection
' ----------------------------------------------------------------------------
Private Sub BuildLiabilitiesSection()
    Dim totalLiab As Double

    WriteLineItem "LIABILITIES", "", True
    m_CurrentRow = m_CurrentRow + 1

    ' Current liabilities
    WriteLineItem "Accounts payable and accrued expenses", GetLineItemTotal("Accounts Payable")
    WriteLineItem "Management fee payable", GetLineItemTotal("Management Fee Payable")
    WriteLineItem "Administration fee payable", GetLineItemTotal("Admin Fee Payable")
    WriteLineItem "Professional fees payable", GetLineItemTotal("Professional Fees Payable")
    WriteLineItem "Due to broker", GetLineItemTotal("Due to Broker")
    WriteLineItem "Interest payable", GetLineItemTotal("Interest Payable")

    ' Long term
    WriteLineItem "Credit facility", GetLineItemTotal("Credit Facility")
    WriteLineItem "Notes payable", GetLineItemTotal("Notes Payable")
    WriteLineItem "Other liabilities", GetLineItemTotal("Other Liabilities")

    ' Securities sold short (investment company)
    If GetConfigValue("EntityType") = "InvestmentCompany" Or GetConfigValue("EntityType") = "" Then
        Dim shortVal As Double
        shortVal = GetLineItemTotal("Securities Sold Short")
        If shortVal <> 0 Then
            WriteLineItem "Securities sold short, at fair value", shortVal
        End If
    End If

    m_CurrentRow = m_CurrentRow + 1
    totalLiab = CalcTotalLiabilities()
    WriteLineItem "Total liabilities", totalLiab, True
    m_CurrentRow = m_CurrentRow + 2
End Sub

' ----------------------------------------------------------------------------
' BuildEquitySection
' For partnerships: "Partners' Capital"
' For investment companies: "Net Assets"
' For operating companies: "Shareholders' Equity"
' ----------------------------------------------------------------------------
Private Sub BuildEquitySection(entityType As String)
    Dim totalEquity As Double
    Dim sectionTitle As String

    Select Case entityType
        Case "Partnership"
            sectionTitle = "PARTNERS' CAPITAL"
        Case "InvestmentCompany", ""
            sectionTitle = "NET ASSETS"
        Case "OperatingCompany"
            sectionTitle = "SHAREHOLDERS' EQUITY"
        Case Else
            sectionTitle = "EQUITY"
    End Select

    WriteLineItem sectionTitle, "", True
    m_CurrentRow = m_CurrentRow + 1

    If entityType = "Partnership" Then
        WriteLineItem "General Partner", GetLineItemTotal("General Partner Capital")
        WriteLineItem "Limited Partners - Class A", GetLineItemTotal("LP Class A Capital")
        WriteLineItem "Limited Partners - Class B", GetLineItemTotal("LP Class B Capital")
    ElseIf entityType = "OperatingCompany" Then
        WriteLineItem "Common stock", GetLineItemTotal("Common Stock")
        WriteLineItem "Additional paid-in capital", GetLineItemTotal("APIC")
        WriteLineItem "Retained earnings", GetLineItemTotal("Retained Earnings")
    Else
        ' investment company - just net assets
        WriteLineItem "Net assets", CalcTotalAssets() - CalcTotalLiabilities()
    End If

    m_CurrentRow = m_CurrentRow + 1
    totalEquity = CalcTotalAssets() - CalcTotalLiabilities()  ' should match equity from TB
    WriteLineItem "Total " & LCase(sectionTitle), totalEquity, True, True

    m_CurrentRow = m_CurrentRow + 1
    ' total liabilities and equity
    WriteLineItem "Total liabilities and " & LCase(sectionTitle), _
                  CalcTotalLiabilities() + totalEquity, True, True
End Sub

' ----------------------------------------------------------------------------
' CalcTotalAssets - sum of all asset accounts
' ----------------------------------------------------------------------------
Public Function CalcTotalAssets() As Double
    CalcTotalAssets = GetAccountBalance("1000-1999", True)
End Function

' ----------------------------------------------------------------------------
' CalcTotalLiabilities - sum of all liability accounts
' ----------------------------------------------------------------------------
Public Function CalcTotalLiabilities() As Double
    CalcTotalLiabilities = GetAccountBalance("2000-2999", True)
End Function

' ----------------------------------------------------------------------------
' BalanceCheck - verify A = L + E
' ----------------------------------------------------------------------------
Public Sub BalanceCheck()
    Dim assets As Double, liabilities As Double, equity As Double
    Dim diff As Double

    assets = CalcTotalAssets()
    liabilities = CalcTotalLiabilities()
    equity = GetAccountBalance("3000-3999", True)

    diff = assets - liabilities - equity

    If Abs(diff) > 0.01 Then
        m_CurrentRow = m_CurrentRow + 2
        m_wsBS.Cells(m_CurrentRow, COL_LABEL).Value = "*** BALANCE CHECK FAILED ***"
        m_wsBS.Cells(m_CurrentRow, COL_LABEL).Font.Color = RGB(255, 0, 0)
        m_wsBS.Cells(m_CurrentRow, COL_LABEL).Font.Bold = True
        m_CurrentRow = m_CurrentRow + 1
        m_wsBS.Cells(m_CurrentRow, COL_LABEL).Value = "Difference: " & Format(diff, "#,##0.00")
        m_wsBS.Cells(m_CurrentRow, COL_LABEL).Font.Color = RGB(255, 0, 0)
    End If
End Sub

' ----------------------------------------------------------------------------
' FormatBalanceSheet - apply professional formatting
' ----------------------------------------------------------------------------
Private Sub FormatBalanceSheet()
    Call ApplyFinancialFormat(m_wsBS, COL_AMOUNT, START_ROW, m_CurrentRow)
    Call SetPrintArea(m_wsBS, m_CurrentRow, 5)

    m_wsBS.Columns(COL_LABEL).ColumnWidth = 45
    m_wsBS.Columns(COL_LABEL + 1).ColumnWidth = 3
    m_wsBS.Columns(COL_AMOUNT).ColumnWidth = 18
    m_wsBS.Columns(COL_AMOUNT + 1).ColumnWidth = 3
    m_wsBS.Columns(COL_PRIOR).ColumnWidth = 18
    ' TODO: add comparative period column population if I had time
End Sub

' ----------------------------------------------------------------------------
' WriteLineItem - helper to write a row
' ----------------------------------------------------------------------------
Private Sub WriteLineItem(label As String, amount As Variant, _
                           Optional isBold As Boolean = False, _
                           Optional hasUnderline As Boolean = False)

    m_wsBS.Cells(m_CurrentRow, COL_LABEL).Value = label

    If isBold Then
        m_wsBS.Cells(m_CurrentRow, COL_LABEL).Font.Bold = True
    End If

    ' indent non-header lines
    If Not isBold Or hasUnderline Then
        m_wsBS.Cells(m_CurrentRow, COL_LABEL).IndentLevel = 2
    End If

    If IsNumeric(amount) And amount <> "" Then
        m_wsBS.Cells(m_CurrentRow, COL_AMOUNT).Value = CDbl(amount)
        If isBold Then m_wsBS.Cells(m_CurrentRow, COL_AMOUNT).Font.Bold = True
    End If

    ' double underline on total lines
    If hasUnderline Then
        m_wsBS.Cells(m_CurrentRow, COL_AMOUNT).Borders(xlEdgeBottom).LineStyle = xlDouble
        m_wsBS.Cells(m_CurrentRow, COL_AMOUNT).Font.Bold = True
    End If

    m_CurrentRow = m_CurrentRow + 1
End Sub
