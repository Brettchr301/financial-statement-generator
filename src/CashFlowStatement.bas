Attribute VB_Name = "CashFlowStatement"
Option Explicit

' ============================================================================
' CashFlowStatement
' Generates statement of cash flows using indirect method
' ============================================================================

Private Const CF_SHEET_NAME As String = "Cash Flow Statement"
Private Const START_ROW As Long = 6
Private Const COL_LBL As Long = 1
Private Const COL_AMT As Long = 3
Private Const COL_PRIOR_AMT As Long = 5

Private m_row As Long
Private m_ws As Worksheet

' ----------------------------------------------------------------------------
' GenerateCashFlow - main entry
' ----------------------------------------------------------------------------
Public Sub GenerateCashFlow()

    If Not g_TBLoaded Then
        MsgBox "Load the trial balance first.", vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False

    Set m_ws = GetOrCreateSheet(CF_SHEET_NAME)
    m_ws.Cells.Clear

    Call AddStatementHeader(m_ws, "Statement of Cash Flows", GetConfigValue("PeriodEndDate"))
    m_row = START_ROW

    Dim opTotal As Double, invTotal As Double, finTotal As Double

    Call BuildOperatingSection(opTotal)
    Call BuildInvestingSection(invTotal)
    Call BuildFinancingSection(finTotal)

    ' net change in cash
    Dim netChange As Double
    netChange = opTotal + invTotal + finTotal

    m_row = m_row + 1
    WriteCFRow "Net increase (decrease) in cash and cash equivalents", netChange, True, True

    ' reconciliation
    Call ReconcileCash(netChange)

    ' format
    Call FormatCF

    Application.ScreenUpdating = True
    m_ws.Activate
    MsgBox "Cash Flow Statement generated.", vbInformation
End Sub

' ----------------------------------------------------------------------------
' BuildOperatingSection - start with net income, adjust
' ----------------------------------------------------------------------------
Private Sub BuildOperatingSection(ByRef sectionTotal As Double)
    Dim netIncome As Double
    Dim adjustments As Double
    Dim wcChanges As Double

    WriteCFRow "CASH FLOWS FROM OPERATING ACTIVITIES", "", True
    m_row = m_row + 1

    ' start with net income
    netIncome = CalcNetIncome()
    WriteCFRow "Net income (loss)", netIncome

    ' adjustments for non-cash items
    m_row = m_row + 1
    WriteCFRow "Adjustments to reconcile net income to net cash", ""
    WriteCFRow "  provided by operating activities:", ""

    ' depreciation
    Dim deprAdj As Double
    deprAdj = GetLineItemTotal("Depreciation Expense")
    If deprAdj <> 0 Then WriteCFRow "    Depreciation and amortization", deprAdj
    adjustments = adjustments + deprAdj

    ' unrealized gains - reverse them (non-cash)
    Dim unrealGains As Double
    unrealGains = GetLineItemTotal("Unrealized Gain on Equity Securities") + _
                  GetLineItemTotal("Unrealized Gain on Debt Securities") + _
                  GetLineItemTotal("Unrealized Gain on Other Investments")
    If unrealGains <> 0 Then
        WriteCFRow "    Net unrealized (appreciation) depreciation on investments", unrealGains * -1
        adjustments = adjustments + (unrealGains * -1)
    End If

    ' realized gains - also non-cash in operating section for investment companies
    ' TODO: check if this is right for operating companies - think realized gains
    '       from sale of investments might go in investing section instead
    Dim realGains As Double
    realGains = GetLineItemTotal("Net Realized Gain on Investments")
    If realGains <> 0 Then
        WriteCFRow "    Net realized (gain) loss on investments", realGains * -1
        adjustments = adjustments + (realGains * -1)
    End If

    ' working capital changes
    m_row = m_row + 1
    WriteCFRow "  Changes in operating assets and liabilities:", ""
    wcChanges = CalcWorkingCapitalChanges()

    m_row = m_row + 1
    sectionTotal = netIncome + adjustments + wcChanges
    WriteCFRow "Net cash provided by (used in) operating activities", sectionTotal, True, True

    m_row = m_row + 2
End Sub

' ----------------------------------------------------------------------------
' BuildInvestingSection
' ----------------------------------------------------------------------------
Private Sub BuildInvestingSection(ByRef sectionTotal As Double)
    Dim purchases As Double, proceeds As Double
    Dim capex As Double

    WriteCFRow "CASH FLOWS FROM INVESTING ACTIVITIES", "", True
    m_row = m_row + 1

    ' Investment purchases (cash out - should be negative)
    purchases = GetLineItemTotal("Purchases of Investments")
    If purchases <> 0 Then
        WriteCFRow "Purchases of investments", purchases * -1   ' show as negative cash flow
        sectionTotal = sectionTotal + (purchases * -1)
    End If

    ' Proceeds from sales
    proceeds = GetLineItemTotal("Proceeds from Sales of Investments")
    If proceeds <> 0 Then
        WriteCFRow "Proceeds from sales of investments", proceeds
        sectionTotal = sectionTotal + proceeds
    End If

    ' Capital expenditures (operating company)
    capex = GetLineItemTotal("Capital Expenditures")
    If capex <> 0 Then
        WriteCFRow "Capital expenditures", capex * -1
        sectionTotal = sectionTotal + (capex * -1)
    End If

    m_row = m_row + 1
    WriteCFRow "Net cash provided by (used in) investing activities", sectionTotal, True, True

    m_row = m_row + 2
End Sub

' ----------------------------------------------------------------------------
' BuildFinancingSection
' ----------------------------------------------------------------------------
Private Sub BuildFinancingSection(ByRef sectionTotal As Double)
    Dim contributions As Double, distributions As Double
    Dim borrowings As Double, repayments As Double

    WriteCFRow "CASH FLOWS FROM FINANCING ACTIVITIES", "", True
    m_row = m_row + 1

    ' Capital contributions
    contributions = GetLineItemTotal("Capital Contributions")
    If contributions <> 0 Then
        WriteCFRow "Capital contributions received", contributions
        sectionTotal = sectionTotal + contributions
    End If

    ' Distributions
    distributions = GetLineItemTotal("Distributions Paid")
    If distributions <> 0 Then
        WriteCFRow "Distributions to partners/shareholders", distributions * -1
        sectionTotal = sectionTotal + (distributions * -1)
    End If

    ' Borrowings
    borrowings = GetLineItemTotal("Borrowings on Credit Facility")
    If borrowings <> 0 Then
        WriteCFRow "Proceeds from borrowings", borrowings
        sectionTotal = sectionTotal + borrowings
    End If

    ' Repayments
    repayments = GetLineItemTotal("Repayments on Credit Facility")
    If repayments <> 0 Then
        WriteCFRow "Repayments of borrowings", repayments * -1
        sectionTotal = sectionTotal + (repayments * -1)
    End If

    m_row = m_row + 1
    WriteCFRow "Net cash provided by (used in) financing activities", sectionTotal, True, True

    m_row = m_row + 2
End Sub

' ----------------------------------------------------------------------------
' CalcWorkingCapitalChanges
' Changes in operating receivables, payables, etc.
' Writes each line item and returns total
' ----------------------------------------------------------------------------
Public Function CalcWorkingCapitalChanges() As Double
    Dim total As Double
    Dim chgRecv As Double, chgPrepaids As Double
    Dim chgPayables As Double, chgAccrued As Double
    Dim chgIntRecv As Double, chgDivRecv As Double

    ' these would ideally come from comparing current vs prior TB
    ' for now we use the current balances as a proxy
    ' (in practice you'd load prior period TB too)

    chgIntRecv = GetLineItemTotal("Interest Receivable") * -1   ' increase in asset = use of cash
    chgDivRecv = GetLineItemTotal("Dividends Receivable") * -1
    chgRecv = GetLineItemTotal("Accounts Receivable") * -1
    chgPrepaids = GetLineItemTotal("Prepaid Expenses") * -1
    chgPayables = GetLineItemTotal("Accounts Payable")          ' increase in liability = source
    chgAccrued = GetLineItemTotal("Management Fee Payable") + _
                 GetLineItemTotal("Admin Fee Payable") + _
                 GetLineItemTotal("Professional Fees Payable") + _
                 GetLineItemTotal("Interest Payable")

    If chgIntRecv <> 0 Then WriteCFRow "    (Increase) decrease in interest receivable", chgIntRecv
    If chgDivRecv <> 0 Then WriteCFRow "    (Increase) decrease in dividends receivable", chgDivRecv
    If chgRecv <> 0 Then WriteCFRow "    (Increase) decrease in accounts receivable", chgRecv
    If chgPrepaids <> 0 Then WriteCFRow "    (Increase) decrease in prepaid expenses", chgPrepaids
    If chgPayables <> 0 Then WriteCFRow "    Increase (decrease) in accounts payable", chgPayables
    If chgAccrued <> 0 Then WriteCFRow "    Increase (decrease) in accrued expenses", chgAccrued

    total = chgIntRecv + chgDivRecv + chgRecv + chgPrepaids + chgPayables + chgAccrued
    CalcWorkingCapitalChanges = total
End Function

' ----------------------------------------------------------------------------
' ReconcileCash - show beginning + change = ending
' ----------------------------------------------------------------------------
Public Sub ReconcileCash(netChange As Double)
    Dim beginCash As Double, endCash As Double

    ' beginning cash would come from prior period or config
    beginCash = CDblSafe(GetConfigValue("BeginningCash"))
    endCash = beginCash + netChange

    m_row = m_row + 2
    WriteCFRow "Cash and cash equivalents, beginning of period", beginCash
    WriteCFRow "Net increase (decrease) in cash", netChange
    m_row = m_row + 1
    WriteCFRow "Cash and cash equivalents, end of period", endCash, True, True

    ' check against TB
    Dim tbCash As Double
    tbCash = GetLineItemTotal("Cash and Cash Equivalents")

    If Abs(endCash - tbCash) > 0.01 Then
        m_row = m_row + 2
        m_ws.Cells(m_row, COL_LBL).Value = "*** CASH RECONCILIATION DIFFERENCE: " & _
                                            Format(endCash - tbCash, "#,##0.00") & " ***"
        m_ws.Cells(m_row, COL_LBL).Font.Color = RGB(255, 0, 0)
        m_ws.Cells(m_row, COL_LBL).Font.Bold = True
    End If
End Sub

' safe CDbl for config values
Private Function CDblSafe(v As Variant) As Double
    If IsNumeric(v) Then
        CDblSafe = CDbl(v)
    Else
        CDblSafe = 0
    End If
End Function

' ----------------------------------------------------------------------------
' FormatCF
' ----------------------------------------------------------------------------
Private Sub FormatCF()
    Call ApplyFinancialFormat(m_ws, COL_AMT, START_ROW, m_row)
    Call SetPrintArea(m_ws, m_row, 5)

    m_ws.Columns(COL_LBL).ColumnWidth = 55
    m_ws.Columns(COL_LBL + 1).ColumnWidth = 3
    m_ws.Columns(COL_AMT).ColumnWidth = 18
    m_ws.Columns(COL_AMT + 1).ColumnWidth = 3
    m_ws.Columns(COL_PRIOR_AMT).ColumnWidth = 18
End Sub

' write helper - copy/pasted from BalanceSheet, same pattern
Private Sub WriteCFRow(label As String, amount As Variant, _
                        Optional isBold As Boolean = False, _
                        Optional dblUnderline As Boolean = False)

    m_ws.Cells(m_row, COL_LBL).Value = label
    If isBold Then m_ws.Cells(m_row, COL_LBL).Font.Bold = True

    If Not isBold Or dblUnderline Then
        m_ws.Cells(m_row, COL_LBL).IndentLevel = 2
    End If

    If IsNumeric(amount) And amount <> "" Then
        m_ws.Cells(m_row, COL_AMT).Value = CDbl(amount)
        If isBold Then m_ws.Cells(m_row, COL_AMT).Font.Bold = True
    End If

    If dblUnderline Then
        m_ws.Cells(m_row, COL_AMT).Borders(xlEdgeBottom).LineStyle = xlDouble
        m_ws.Cells(m_row, COL_AMT).Font.Bold = True
    End If

    m_row = m_row + 1
End Sub
