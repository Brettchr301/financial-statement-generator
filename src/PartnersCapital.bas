Attribute VB_Name = "PartnersCapital"
Option Explicit

' ============================================================================
' PartnersCapital
' Statement of Changes in Partners' Capital
' Handles GP + multiple LP classes
' ============================================================================

Private Const SOC_SHEET_NAME As String = "Partners Capital"
Private Const START_ROW As Long = 7
Private Const COL_LABEL As Long = 1
Private Const COL_GP As Long = 3
Private Const COL_LP_A As Long = 4
Private Const COL_LP_B As Long = 5
Private Const COL_TOTAL As Long = 7

Private m_row As Long
Private m_ws As Worksheet

' partner class info
Private Type TPartnerClass
    ClassName As String
    ColIndex As Long
    BeginningBal As Double
    Contributions As Double
    Distributions As Double
    IncomeAlloc As Double
    EndingBal As Double
    OwnershipPct As Double
End Type

' ----------------------------------------------------------------------------
' GenerateSOC - main entry
' ----------------------------------------------------------------------------
Public Sub GenerateSOC()

    If Not g_TBLoaded Then
        MsgBox "Load the trial balance first.", vbExclamation
        Exit Sub
    End If

    Dim entityType As String
    entityType = GetConfigValue("EntityType")

    ' only makes sense for partnerships
    If entityType <> "Partnership" And entityType <> "" And entityType <> "InvestmentCompany" Then
        MsgBox "Statement of Partners' Capital only applies to partnership entities.", vbInformation
        Exit Sub
    End If

    Application.ScreenUpdating = False

    Set m_ws = GetOrCreateSheet(SOC_SHEET_NAME)
    m_ws.Cells.Clear

    Call AddStatementHeader(m_ws, "Statement of Changes in Partners' Capital", _
                            GetConfigValue("PeriodEndDate"))
    m_row = START_ROW

    ' build column headers
    Call BuildPartnerColumns

    ' build the rollforward rows
    Dim gp As TPartnerClass, lpA As TPartnerClass, lpB As TPartnerClass
    Call SetupPartnerClasses(gp, lpA, lpB)
    Call CalcAllocations(gp, lpA, lpB)
    Call WriteRollforward(gp, lpA, lpB)
    Call ReconcileCapital(gp, lpA, lpB)

    ' format
    Call FormatSOC

    Application.ScreenUpdating = True
    m_ws.Activate
    MsgBox "Statement of Partners' Capital generated.", vbInformation
End Sub

' ----------------------------------------------------------------------------
' BuildPartnerColumns - set up the column headers for each partner class
' ----------------------------------------------------------------------------
Public Sub BuildPartnerColumns()
    Dim headerRow As Long
    headerRow = START_ROW - 1

    m_ws.Cells(headerRow, COL_LABEL).Value = ""
    m_ws.Cells(headerRow, COL_GP).Value = "General" & vbLf & "Partner"
    m_ws.Cells(headerRow, COL_LP_A).Value = "Limited Partners" & vbLf & "Class A"
    m_ws.Cells(headerRow, COL_LP_B).Value = "Limited Partners" & vbLf & "Class B"
    m_ws.Cells(headerRow, COL_TOTAL).Value = "Total"

    ' format headers
    Dim c As Long
    For c = COL_GP To COL_TOTAL
        With m_ws.Cells(headerRow, c)
            .Font.Bold = True
            .HorizontalAlignment = xlCenter
            .Borders(xlEdgeBottom).LineStyle = xlContinuous
            .WrapText = True
        End With
    Next c

    m_ws.Rows(headerRow).RowHeight = 30
End Sub

' ----------------------------------------------------------------------------
' SetupPartnerClasses - load beginning balances from TB/config
' ----------------------------------------------------------------------------
Private Sub SetupPartnerClasses(ByRef gp As TPartnerClass, ByRef lpA As TPartnerClass, ByRef lpB As TPartnerClass)

    gp.ClassName = "General Partner"
    gp.ColIndex = COL_GP
    gp.BeginningBal = GetLineItemTotal("General Partner Capital - Beginning")
    If gp.BeginningBal = 0 Then gp.BeginningBal = GetLineItemTotal("General Partner Capital") ' fallback

    lpA.ClassName = "LP Class A"
    lpA.ColIndex = COL_LP_A
    lpA.BeginningBal = GetLineItemTotal("LP Class A Capital - Beginning")
    If lpA.BeginningBal = 0 Then lpA.BeginningBal = GetLineItemTotal("LP Class A Capital")

    lpB.ClassName = "LP Class B"
    lpB.ColIndex = COL_LP_B
    lpB.BeginningBal = GetLineItemTotal("LP Class B Capital - Beginning")
    If lpB.BeginningBal = 0 Then lpB.BeginningBal = GetLineItemTotal("LP Class B Capital")

    ' contributions and distributions
    gp.Contributions = GetLineItemTotal("GP Contributions")
    gp.Distributions = GetLineItemTotal("GP Distributions")

    lpA.Contributions = GetLineItemTotal("LP Class A Contributions")
    lpA.Distributions = GetLineItemTotal("LP Class A Distributions")

    lpB.Contributions = GetLineItemTotal("LP Class B Contributions")
    lpB.Distributions = GetLineItemTotal("LP Class B Distributions")

    ' calc ownership percentages (simplified - based on beginning capital)
    Dim totalCap As Double
    totalCap = gp.BeginningBal + lpA.BeginningBal + lpB.BeginningBal

    If totalCap <> 0 Then
        gp.OwnershipPct = gp.BeginningBal / totalCap
        lpA.OwnershipPct = lpA.BeginningBal / totalCap
        lpB.OwnershipPct = lpB.BeginningBal / totalCap
    Else
        ' if no beginning balances, split evenly as default
        gp.OwnershipPct = 0.01    ' GP usually small %
        lpA.OwnershipPct = 0.495
        lpB.OwnershipPct = 0.495
    End If
End Sub

' ----------------------------------------------------------------------------
' CalcAllocations - allocate net income/loss to each partner class
' Simplified pro-rata based on capital percentage
' In practice this would follow the partnership agreement waterfall
' ----------------------------------------------------------------------------
Public Sub CalcAllocations(ByRef gp As TPartnerClass, ByRef lpA As TPartnerClass, ByRef lpB As TPartnerClass)
    Dim netIncome As Double

    netIncome = CalcNetIncome()

    ' pro-rata allocation
    ' a real implementation would handle preferred returns, carried interest, etc
    ' but that's a whole separate project
    gp.IncomeAlloc = netIncome * gp.OwnershipPct
    lpA.IncomeAlloc = netIncome * lpA.OwnershipPct
    lpB.IncomeAlloc = netIncome * lpB.OwnershipPct

    ' calc ending balances
    gp.EndingBal = gp.BeginningBal + gp.Contributions - gp.Distributions + gp.IncomeAlloc
    lpA.EndingBal = lpA.BeginningBal + lpA.Contributions - lpA.Distributions + lpA.IncomeAlloc
    lpB.EndingBal = lpB.BeginningBal + lpB.Contributions - lpB.Distributions + lpB.IncomeAlloc
End Sub

' ----------------------------------------------------------------------------
' WriteRollforward
' ----------------------------------------------------------------------------
Private Sub WriteRollforward(gp As TPartnerClass, lpA As TPartnerClass, lpB As TPartnerClass)

    ' beginning balance
    WriteSOCRow "Partners' capital, beginning of period", _
                gp.BeginningBal, lpA.BeginningBal, lpB.BeginningBal, True

    m_row = m_row + 1

    ' contributions
    WriteSOCRow "Capital contributions", _
                gp.Contributions, lpA.Contributions, lpB.Contributions

    ' net income allocation
    WriteSOCRow "Net income (loss) allocation", _
                gp.IncomeAlloc, lpA.IncomeAlloc, lpB.IncomeAlloc

    ' distributions
    WriteSOCRow "Distributions", _
                gp.Distributions * -1, lpA.Distributions * -1, lpB.Distributions * -1

    m_row = m_row + 1

    ' ending balance
    WriteSOCRow "Partners' capital, end of period", _
                gp.EndingBal, lpA.EndingBal, lpB.EndingBal, True, True
End Sub

' ----------------------------------------------------------------------------
' ReconcileCapital - verify ending balances match TB equity
' beginning + contributions + allocations - distributions = ending
' ----------------------------------------------------------------------------
Public Sub ReconcileCapital(gp As TPartnerClass, lpA As TPartnerClass, lpB As TPartnerClass)
    Dim totalEnding As Double
    Dim tbEquity As Double

    totalEnding = gp.EndingBal + lpA.EndingBal + lpB.EndingBal
    tbEquity = GetAccountBalance("3000-3999", True)

    If Abs(totalEnding - tbEquity) > 0.01 Then
        m_row = m_row + 2
        m_ws.Cells(m_row, COL_LABEL).Value = "*** CAPITAL RECONCILIATION DIFFERENCE: " & _
                                              Format(totalEnding - tbEquity, "#,##0.00") & " ***"
        m_ws.Cells(m_row, COL_LABEL).Font.Color = RGB(255, 0, 0)
        m_ws.Cells(m_row, COL_LABEL).Font.Bold = True
    End If
End Sub

' ----------------------------------------------------------------------------
' FormatSOC
' ----------------------------------------------------------------------------
Private Sub FormatSOC()
    Dim c As Long
    For c = COL_GP To COL_TOTAL
        Call ApplyFinancialFormat(m_ws, c, START_ROW, m_row)
    Next c

    Call SetPrintArea(m_ws, m_row, COL_TOTAL)

    m_ws.Columns(COL_LABEL).ColumnWidth = 40
    m_ws.Columns(COL_LABEL + 1).ColumnWidth = 3   ' spacer
    m_ws.Columns(COL_GP).ColumnWidth = 16
    m_ws.Columns(COL_LP_A).ColumnWidth = 16
    m_ws.Columns(COL_LP_B).ColumnWidth = 16
    m_ws.Columns(COL_LP_B + 1).ColumnWidth = 3    ' spacer
    m_ws.Columns(COL_TOTAL).ColumnWidth = 18
End Sub

' write helper for multi-column rows
Private Sub WriteSOCRow(label As String, gpAmt As Double, lpAAmt As Double, lpBAmt As Double, _
                          Optional isBold As Boolean = False, Optional dblUnderline As Boolean = False)

    m_ws.Cells(m_row, COL_LABEL).Value = label
    m_ws.Cells(m_row, COL_GP).Value = gpAmt
    m_ws.Cells(m_row, COL_LP_A).Value = lpAAmt
    m_ws.Cells(m_row, COL_LP_B).Value = lpBAmt
    m_ws.Cells(m_row, COL_TOTAL).Value = gpAmt + lpAAmt + lpBAmt

    If isBold Then
        m_ws.Range(m_ws.Cells(m_row, COL_LABEL), m_ws.Cells(m_row, COL_TOTAL)).Font.Bold = True
    End If

    If Not isBold Then
        m_ws.Cells(m_row, COL_LABEL).IndentLevel = 2
    End If

    If dblUnderline Then
        Dim c As Long
        For c = COL_GP To COL_TOTAL
            m_ws.Cells(m_row, c).Borders(xlEdgeBottom).LineStyle = xlDouble
            m_ws.Cells(m_row, c).Font.Bold = True
        Next c
    End If

    m_row = m_row + 1
End Sub
