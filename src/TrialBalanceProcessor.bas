Attribute VB_Name = "TrialBalanceProcessor"
Option Explicit

' ============================================================================
' TrialBalanceProcessor
' Reads trial balance data, validates it, maps accounts to FS line items
' ============================================================================

' TB column layout - adjust if your export is different
Private Const COL_ACCT_NUM As Long = 1     ' A
Private Const COL_ACCT_NAME As Long = 2    ' B
Private Const COL_DEBIT As Long = 3        ' C
Private Const COL_CREDIT As Long = 4       ' D
Private Const TB_START_ROW As Long = 2     ' first data row (row 1 = headers)

' Mapping sheet columns
Private Const MAP_COL_START As Long = 1    ' range start
Private Const MAP_COL_END As Long = 2      ' range end
Private Const MAP_COL_LINEITEM As Long = 3 ' FS line item
Private Const MAP_COL_CATEGORY As Long = 4 ' FS category (Current Assets, etc)

Public Type TAccountLine
    AcctNum As String
    AcctName As String
    Debit As Double
    Credit As Double
    FSLineItem As String
    FSCategory As String
    NetBalance As Double    ' debit - credit (positive = debit balance)
End Type

' module-level storage for the loaded TB
Public g_TB() As TAccountLine
Public g_TBCount As Long
Public g_TBLoaded As Boolean

' ----------------------------------------------------------------------------
' LoadTrialBalance - main entry point
' Reads the TrialBalance sheet, validates, and maps to FS line items
' ----------------------------------------------------------------------------
Public Sub LoadTrialBalance()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim totalDr As Double, totalCr As Double

    On Error GoTo ErrHandler

    Set ws = ThisWorkbook.Worksheets("TrialBalance")
    lastRow = ws.Cells(ws.Rows.Count, COL_ACCT_NUM).End(xlUp).Row

    If lastRow < TB_START_ROW Then
        MsgBox "No data found on TrialBalance sheet. Paste your TB starting in row 2.", vbExclamation
        Exit Sub
    End If

    g_TBCount = lastRow - TB_START_ROW + 1
    ReDim g_TB(1 To g_TBCount)

    ' read everything in
    For i = 1 To g_TBCount
        With g_TB(i)
            .AcctNum = Trim(CStr(ws.Cells(TB_START_ROW + i - 1, COL_ACCT_NUM).Value))
            .AcctName = Trim(CStr(ws.Cells(TB_START_ROW + i - 1, COL_ACCT_NAME).Value))
            .Debit = CDblSafe(ws.Cells(TB_START_ROW + i - 1, COL_DEBIT).Value)
            .Credit = CDblSafe(ws.Cells(TB_START_ROW + i - 1, COL_CREDIT).Value)

            ' net balance: debits positive, credits negative
            .NetBalance = .Debit - .Credit

            ' map to FS line item
            .FSLineItem = MapAccountToLineItem(.AcctNum)
            .FSCategory = MapAccountToCategory(.AcctNum)
        End With

        totalDr = totalDr + g_TB(i).Debit
        totalCr = totalCr + g_TB(i).Credit
    Next i

    ' validate TB is in balance
    Call ValidateTB(totalDr, totalCr)

    g_TBLoaded = True

    MsgBox "Trial balance loaded successfully." & vbCrLf & _
           g_TBCount & " accounts" & vbCrLf & _
           "Total Debits: " & Format(totalDr, "#,##0.00") & vbCrLf & _
           "Total Credits: " & Format(totalCr, "#,##0.00"), vbInformation

    Exit Sub

ErrHandler:
    MsgBox "Error loading trial balance: " & Err.Description, vbCritical
    g_TBLoaded = False
End Sub

' ----------------------------------------------------------------------------
' ValidateTB - checks that debits = credits within tolerance
' Also flags any suspense accounts (usually 9xxx range)
' ----------------------------------------------------------------------------
Public Sub ValidateTB(totalDebits As Double, totalCredits As Double)
    Dim diff As Double
    Dim suspenseCount As Long
    Dim i As Long
    Dim msg As String

    diff = Abs(totalDebits - totalCredits)

    ' allow for rounding - anything under a penny is fine
    If diff > 0.01 Then
        msg = "WARNING: Trial balance is out of balance!" & vbCrLf
        msg = msg & "Difference: " & Format(diff, "#,##0.00") & vbCrLf
        msg = msg & "Debits: " & Format(totalDebits, "#,##0.00") & vbCrLf
        msg = msg & "Credits: " & Format(totalCredits, "#,##0.00")
        MsgBox msg, vbExclamation, "TB Out of Balance"
    End If

    ' check for suspense accounts
    For i = 1 To g_TBCount
        If Left(g_TB(i).AcctNum, 1) = "9" Then
            If g_TB(i).NetBalance <> 0 Then
                suspenseCount = suspenseCount + 1
            End If
        End If
    Next i

    If suspenseCount > 0 Then
        MsgBox suspenseCount & " suspense account(s) have non-zero balances. " & _
               "Review before generating statements.", vbExclamation
    End If
End Sub

' ----------------------------------------------------------------------------
' MapAccountToLineItem - looks up the FS line item from the Mappings sheet
' Returns empty string if no mapping found
' ----------------------------------------------------------------------------
Public Function MapAccountToLineItem(acctNum As String) As String
    Dim wsMap As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim acctNumVal As Long
    Dim rangeStart As Long, rangeEnd As Long

    On Error GoTo NotMapped

    Set wsMap = ThisWorkbook.Worksheets("Mappings")
    lastRow = wsMap.Cells(wsMap.Rows.Count, MAP_COL_START).End(xlUp).Row

    acctNumVal = CLng(Left(acctNum, 4))  ' use first 4 digits for mapping

    For i = 2 To lastRow
        rangeStart = CLng(wsMap.Cells(i, MAP_COL_START).Value)
        rangeEnd = CLng(wsMap.Cells(i, MAP_COL_END).Value)

        If acctNumVal >= rangeStart And acctNumVal <= rangeEnd Then
            MapAccountToLineItem = CStr(wsMap.Cells(i, MAP_COL_LINEITEM).Value)
            Exit Function
        End If
    Next i

NotMapped:
    MapAccountToLineItem = ""
End Function

' same thing but returns the category column
' TODO: consolidate with MapAccountToLineItem - lot of duplicate code here
Public Function MapAccountToCategory(acctNum As String) As String
    Dim wsMap As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim acctNumVal As Long
    Dim rangeStart As Long, rangeEnd As Long

    On Error GoTo NotMapped

    Set wsMap = ThisWorkbook.Worksheets("Mappings")
    lastRow = wsMap.Cells(wsMap.Rows.Count, MAP_COL_START).End(xlUp).Row

    acctNumVal = CLng(Left(acctNum, 4))

    For i = 2 To lastRow
        rangeStart = CLng(wsMap.Cells(i, MAP_COL_START).Value)
        rangeEnd = CLng(wsMap.Cells(i, MAP_COL_END).Value)

        If acctNumVal >= rangeStart And acctNumVal <= rangeEnd Then
            MapAccountToCategory = CStr(wsMap.Cells(i, MAP_COL_CATEGORY).Value)
            Exit Function
        End If
    Next i

NotMapped:
    MapAccountToCategory = ""
End Function

' ----------------------------------------------------------------------------
' GetAccountBalance - returns net balance for a single account or range
' Pass a single account number, or a range like "1000-1099"
' Returns balance in presentation sign (assets positive, liabilities positive)
' ----------------------------------------------------------------------------
Public Function GetAccountBalance(acctRange As String, Optional presentationSign As Boolean = True) As Double
    Dim i As Long
    Dim total As Double
    Dim lowAcct As Long, highAcct As Long
    Dim acctVal As Long
    Dim parts() As String

    If Not g_TBLoaded Then
        GetAccountBalance = 0
        Exit Function
    End If

    ' parse the range
    If InStr(acctRange, "-") > 0 Then
        parts = Split(acctRange, "-")
        lowAcct = CLng(parts(0))
        highAcct = CLng(parts(1))
    Else
        lowAcct = CLng(acctRange)
        highAcct = lowAcct
    End If

    total = 0
    For i = 1 To g_TBCount
        acctVal = CLng(Left(g_TB(i).AcctNum, 4))
        If acctVal >= lowAcct And acctVal <= highAcct Then
            total = total + g_TB(i).NetBalance
        End If
    Next i

    ' adjust sign for presentation if needed
    ' liabilities and equity are credit-normal, so flip sign for display
    If presentationSign And lowAcct >= 2000 And lowAcct < 4000 Then
        total = total * -1
    End If
    ' revenue is credit-normal too
    If presentationSign And lowAcct >= 4000 And lowAcct < 5000 Then
        total = total * -1
    End If

    GetAccountBalance = total
End Function

' ----------------------------------------------------------------------------
' IsDebitNormal - determines normal balance side
' Standard chart: 1xxx assets (debit), 2xxx liab (credit), 3xxx equity (credit),
'                 4xxx revenue (credit), 5xxx-6xxx expenses (debit),
'                 7xxx gains/losses (varies), 8xxx other
' ----------------------------------------------------------------------------
Public Function IsDebitNormal(acctNum As String) As Boolean
    Dim firstDigit As String
    firstDigit = Left(acctNum, 1)

    Select Case firstDigit
        Case "1"        ' assets
            IsDebitNormal = True
        Case "2"        ' liabilities
            IsDebitNormal = False
        Case "3"        ' equity / partners capital
            IsDebitNormal = False
        Case "4"        ' revenue
            IsDebitNormal = False
        Case "5", "6"   ' expenses
            IsDebitNormal = True
        Case "7"        ' gains/losses - treat as credit normal (gains more common)
            IsDebitNormal = False
        Case "8"        ' other income/expense
            IsDebitNormal = True
        Case Else
            IsDebitNormal = True  ' default to debit
    End Select
End Function

' ----------------------------------------------------------------------------
' GetLineItemTotal - sums all accounts mapped to a specific FS line item
' This is what the statement generators call
' ----------------------------------------------------------------------------
Public Function GetLineItemTotal(lineItem As String, Optional absValue As Boolean = False) As Double
    Dim i As Long
    Dim total As Double

    If Not g_TBLoaded Then
        GetLineItemTotal = 0
        Exit Function
    End If

    For i = 1 To g_TBCount
        If g_TB(i).FSLineItem = lineItem Then
            If IsDebitNormal(g_TB(i).AcctNum) Then
                total = total + g_TB(i).NetBalance
            Else
                ' credit normal accounts: flip sign so positive = normal balance
                total = total + (g_TB(i).NetBalance * -1)
            End If
        End If
    Next i

    If absValue Then
        GetLineItemTotal = Abs(total)
    Else
        GetLineItemTotal = total
    End If
End Function

' ----------------------------------------------------------------------------
' GetCategoryTotal - sums all accounts in a FS category
' ----------------------------------------------------------------------------
Public Function GetCategoryTotal(category As String) As Double
    Dim i As Long
    Dim total As Double

    If Not g_TBLoaded Then
        GetCategoryTotal = 0
        Exit Function
    End If

    For i = 1 To g_TBCount
        If g_TB(i).FSCategory = category Then
            If IsDebitNormal(g_TB(i).AcctNum) Then
                total = total + g_TB(i).NetBalance
            Else
                total = total + (g_TB(i).NetBalance * -1)
            End If
        End If
    Next i

    GetCategoryTotal = total
End Function

' safe CDbl that handles empty/text cells
Private Function CDblSafe(v As Variant) As Double
    If IsNumeric(v) Then
        CDblSafe = CDbl(v)
    Else
        CDblSafe = 0
    End If
End Function
