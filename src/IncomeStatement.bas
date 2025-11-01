Attribute VB_Name = "IncomeStatement"
Option Explicit

' ============================================================================
' IncomeStatement
' Generates formatted income statement / statement of operations
' Handles investment company (ASC 946) and operating company formats
' ============================================================================

Private Const IS_SHEET_NAME As String = "Income Statement"
Private Const START_ROW As Long = 6
Private Const COL_LABEL As Long = 1
Private Const COL_AMOUNT As Long = 3
Private Const COL_PRIOR As Long = 5

Private m_Row As Long
Private m_ws As Worksheet

' ----------------------------------------------------------------------------
' GenerateIncomeStatement
' ----------------------------------------------------------------------------
Public Sub GenerateIncomeStatement()
    Dim entityType As String

    If Not g_TBLoaded Then
        MsgBox "Load the trial balance first.", vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False

    Set m_ws = GetOrCreateSheet(IS_SHEET_NAME)
    m_ws.Cells.Clear

    entityType = GetConfigValue("EntityType")
    If entityType = "" Then entityType = "InvestmentCompany"

    ' statement title depends on type
    Dim stmtTitle As String
    If entityType = "InvestmentCompany" Or entityType = "Partnership" Then
        stmtTitle = "Statement of Operations"
    Else
        stmtTitle = "Income Statement"
    End If

    Call AddStatementHeader(m_ws, stmtTitle, GetConfigValue("PeriodEndDate"))
    m_Row = START_ROW

    If entityType = "InvestmentCompany" Or entityType = "" Then
        Call BuildInvestmentCompanyIS
    Else
        Call BuildStandardIS
    End If

    Call FormatIS

    Application.ScreenUpdating = True
    m_ws.Activate

    MsgBox "Income Statement generated.", vbInformation
End Sub

' ----------------------------------------------------------------------------
' BuildInvestmentCompanyIS - ASC 946 format
' Investment income -> Expenses -> Net investment income ->
' Realized gains -> Unrealized gains -> Net increase in net assets
' ----------------------------------------------------------------------------
Private Sub BuildInvestmentCompanyIS()
    Dim netInvIncome As Double
    Dim totalRevenue As Double
    Dim totalExpenses As Double
    Dim netRealized As Double
    Dim netUnrealized As Double

    ' --- Investment Income ---
    WriteRow "INVESTMENT INCOME", "", True
    m_Row = m_Row + 1

    Dim intIncome As Double, divIncome As Double, otherInvInc As Double
    intIncome = GetLineItemTotal("Interest Income")
    divIncome = GetLineItemTotal("Dividend Income")
    otherInvInc = GetLineItemTotal("Other Investment Income")

    WriteRow "Interest income", intIncome
    WriteRow "Dividend income", divIncome
    If otherInvInc <> 0 Then WriteRow "Other investment income", otherInvInc

    totalRevenue = intIncome + divIncome + otherInvInc
    m_Row = m_Row + 1
    WriteRow "Total investment income", totalRevenue, True, True

    m_Row = m_Row + 2

    ' --- Expenses ---
    WriteRow "EXPENSES", "", True
    m_Row = m_Row + 1

    Dim mgmtFee As Double, adminFee As Double, profFee As Double
    Dim custFee As Double, intExp As Double, otherExp As Double
    Dim perfFee As Double

    mgmtFee = GetLineItemTotal("Management Fees")
    perfFee = GetLineItemTotal("Performance Fee")     ' incentive allocation for some funds
    adminFee = GetLineItemTotal("Administration Fees")
    profFee = GetLineItemTotal("Professional Fees")
    custFee = GetLineItemTotal("Custodian Fees")
    intExp = GetLineItemTotal("Interest Expense")
    otherExp = GetLineItemTotal("Other Expenses")

    WriteRow "Management fees", mgmtFee
    If perfFee <> 0 Then WriteRow "Performance fees", perfFee
    WriteRow "Administration fees", adminFee
    WriteRow "Professional fees", profFee
    WriteRow "Custodian fees", custFee
    If intExp <> 0 Then WriteRow "Interest expense", intExp
    WriteRow "Other expenses", otherExp

    totalExpenses = mgmtFee + perfFee + adminFee + profFee + custFee + intExp + otherExp

    ' fee waivers / expense reimbursements
    Dim feeWaiver As Double
    feeWaiver = GetLineItemTotal("Fee Waiver")
    If feeWaiver <> 0 Then
        m_Row = m_Row + 1
        WriteRow "Total expenses before waivers", totalExpenses, True
        WriteRow "Less: Fee waiver/expense reimbursement", feeWaiver * -1   ' show as negative
        totalExpenses = totalExpenses - feeWaiver
    End If

    m_Row = m_Row + 1
    WriteRow "Total expenses" & IIf(feeWaiver <> 0, ", net", ""), totalExpenses, True, True

    m_Row = m_Row + 2
    netInvIncome = totalRevenue - totalExpenses
    WriteRow "Net investment income (loss)", netInvIncome, True, True

    m_Row = m_Row + 2
    WriteRow "REALIZED AND UNREALIZED GAINS (LOSSES) ON INVESTMENTS", "", True
    m_Row = m_Row + 1

    netRealized = GetLineItemTotal("Net Realized Gain on Investments")
    WriteRow "Net realized gain (loss) on investments", netRealized

    m_Row = m_Row + 1
    Call BuildUnrealizedSection(netUnrealized)

    ' net realized and unrealized
    m_Row = m_Row + 1
    WriteRow "Net realized and unrealized gain (loss)", netRealized + netUnrealized, True, True

    ' --- Net increase in net assets ---
    m_Row = m_Row + 2
    Dim netIncrease As Double
    netIncrease = netInvIncome + netRealized + netUnrealized
    WriteRow "Net increase (decrease) in net assets resulting from operations", _
             netIncrease, True, True
End Sub

' ----------------------------------------------------------------------------
' BuildStandardIS - operating company format
' ----------------------------------------------------------------------------
Private Sub BuildStandardIS()
    Dim totalRev As Double, totalExp As Double

    ' Revenue
    WriteRow "REVENUE", "", True
    m_Row = m_Row + 1

    Call BuildRevenueSection(totalRev)

    m_Row = m_Row + 1
    WriteRow "Total revenue", totalRev, True, True

    ' Expenses
    m_Row = m_Row + 2
    WriteRow "EXPENSES", "", True
    m_Row = m_Row + 1

    Call BuildExpenseSection(totalExp)

    m_Row = m_Row + 1
    WriteRow "Total expenses", totalExp, True, True

    ' Net income
    m_Row = m_Row + 2
    WriteRow "Net income (loss)", totalRev - totalExp, True, True
End Sub

' ----------------------------------------------------------------------------
' BuildRevenueSection
' ----------------------------------------------------------------------------
Private Sub BuildRevenueSection(ByRef totalOut As Double)
    Dim salesRev As Double, svcRev As Double, otherRev As Double

    salesRev = GetLineItemTotal("Sales Revenue")
    svcRev = GetLineItemTotal("Service Revenue")
    otherRev = GetLineItemTotal("Other Revenue")

    If salesRev <> 0 Then WriteRow "Net sales", salesRev
    If svcRev <> 0 Then WriteRow "Service revenue", svcRev
    If otherRev <> 0 Then WriteRow "Other revenue", otherRev

    ' investment income for operating co
    Dim intInc As Double, divInc As Double
    intInc = GetLineItemTotal("Interest Income")
    divInc = GetLineItemTotal("Dividend Income")
    If intInc <> 0 Then WriteRow "Interest income", intInc
    If divInc <> 0 Then WriteRow "Dividend income", divInc

    totalOut = salesRev + svcRev + otherRev + intInc + divInc
End Sub

' ----------------------------------------------------------------------------
' BuildExpenseSection
' ----------------------------------------------------------------------------
Private Sub BuildExpenseSection(ByRef totalOut As Double)
    Dim cogs As Double, sga As Double, depr As Double
    Dim intExp As Double, otherExp As Double

    cogs = GetLineItemTotal("Cost of Goods Sold")
    sga = GetLineItemTotal("SG&A Expenses")
    depr = GetLineItemTotal("Depreciation Expense")
    intExp = GetLineItemTotal("Interest Expense")
    otherExp = GetLineItemTotal("Other Expenses")

    If cogs <> 0 Then WriteRow "Cost of goods sold", cogs
    If sga <> 0 Then WriteRow "Selling, general and administrative", sga
    If depr <> 0 Then WriteRow "Depreciation and amortization", depr
    If intExp <> 0 Then WriteRow "Interest expense", intExp
    If otherExp <> 0 Then WriteRow "Other expenses", otherExp

    totalOut = cogs + sga + depr + intExp + otherExp
End Sub

' ----------------------------------------------------------------------------
' BuildUnrealizedSection - change in unrealized gains/losses
' ----------------------------------------------------------------------------
Public Sub BuildUnrealizedSection(ByRef netUnrealizedOut As Double)
    Dim unrealEquity As Double, unrealDebt As Double, unrealOther As Double

    unrealEquity = GetLineItemTotal("Unrealized Gain on Equity Securities")
    unrealDebt = GetLineItemTotal("Unrealized Gain on Debt Securities")
    unrealOther = GetLineItemTotal("Unrealized Gain on Other Investments")

    WriteRow "Net change in unrealized appreciation (depreciation) on:", ""
    If unrealEquity <> 0 Then WriteRow "  Equity securities", unrealEquity
    If unrealDebt <> 0 Then WriteRow "  Debt securities", unrealDebt
    If unrealOther <> 0 Then WriteRow "  Other investments", unrealOther

    netUnrealizedOut = unrealEquity + unrealDebt + unrealOther

    m_Row = m_Row + 1
    WriteRow "Net change in unrealized appreciation (depreciation)", netUnrealizedOut, True
End Sub

' ----------------------------------------------------------------------------
' CalcNetInvestmentIncome
' Revenue minus expenses (no realized/unrealized)
' ----------------------------------------------------------------------------
Public Function CalcNetInvestmentIncome() As Double
    Dim rev As Double, exp As Double

    rev = GetCategoryTotal("Investment Income")
    exp = GetCategoryTotal("Expenses")

    CalcNetInvestmentIncome = rev - exp
End Function

' ----------------------------------------------------------------------------
' CalcNetIncome - total net income including all components
' ----------------------------------------------------------------------------
Public Function CalcNetIncome() As Double
    Dim rev As Double, exp As Double
    rev = GetAccountBalance("4000-4999", True)
    exp = GetAccountBalance("5000-6999", True)

    ' add realized and unrealized
    Dim gains As Double
    gains = GetAccountBalance("7000-7999", True)

    CalcNetIncome = rev - exp + gains
End Function

' ----------------------------------------------------------------------------
' FormatIS
' ----------------------------------------------------------------------------
Private Sub FormatIS()
    Call ApplyFinancialFormat(m_ws, COL_AMOUNT, START_ROW, m_Row)
    Call SetPrintArea(m_ws, m_Row, 5)

    m_ws.Columns(COL_LABEL).ColumnWidth = 55
    m_ws.Columns(COL_LABEL + 1).ColumnWidth = 3
    m_ws.Columns(COL_AMOUNT).ColumnWidth = 18
    m_ws.Columns(COL_AMOUNT + 1).ColumnWidth = 3
    m_ws.Columns(COL_PRIOR).ColumnWidth = 18
    ' TODO: add per-share data section for 40-Act funds if I had time
End Sub

' helper - same pattern as BS
Private Sub WriteRow(label As String, amount As Variant, _
                      Optional isBold As Boolean = False, _
                      Optional hasUnderline As Boolean = False)

    m_ws.Cells(m_Row, COL_LABEL).Value = label

    If isBold Then
        m_ws.Cells(m_Row, COL_LABEL).Font.Bold = True
    End If

    If Not isBold Or hasUnderline Then
        m_ws.Cells(m_Row, COL_LABEL).IndentLevel = 2
    End If

    If IsNumeric(amount) And amount <> "" Then
        m_ws.Cells(m_Row, COL_AMOUNT).Value = CDbl(amount)
        If isBold Then m_ws.Cells(m_Row, COL_AMOUNT).Font.Bold = True
    End If

    If hasUnderline Then
        m_ws.Cells(m_Row, COL_AMOUNT).Borders(xlEdgeBottom).LineStyle = xlDouble
        m_ws.Cells(m_Row, COL_AMOUNT).Font.Bold = True
    End If

    m_Row = m_Row + 1
End Sub
