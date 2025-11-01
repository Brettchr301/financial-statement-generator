# Financial Statement Generator

VBA tool that generates GAAP-formatted financial statements from a general ledger trial balance export. Built for fund accounting workflows where you need to go from TB to finished statements quickly.

## What it does

Takes a trial balance (account number, account name, debit, credit) and produces formatted financial statements:

- **Balance Sheet** - assets, liabilities, equity/partners capital with proper classifications
- **Income Statement** - investment company format (ASC 946) or standard operating company
- **Cash Flow Statement** - indirect method with proper reconciliation
- **Statement of Changes in Partners Capital** - multi-class LP support with allocation logic

Supports comparative periods (current vs prior) and handles the sign conventions correctly (expenses positive on the IS, contra accounts, etc.).

## Supported formats

- Investment company (ASC 946) - the default, since that's what I use most
- Operating company - standard commercial format
- Partnership - includes partners capital statement with GP/LP allocations

## Setup

1. Open the workbook and make sure macros are enabled
2. Import the `.bas` files from `src/` into your VBA project (File > Import File in the VBE)
3. You need these worksheets in your workbook:
   - **TrialBalance** - paste your TB here (columns A-D: Account Number, Account Name, Debit, Credit)
   - **Mappings** - account-to-line-item mappings (columns A-C: Account Range Start, Account Range End, FS Line Item)
   - **Config** - entity name, period end date, comparative period, entity type
4. Run `LoadTrialBalance` to validate and map your TB
5. Run whichever statement generator you need, or run all four

## Account mapping

The mapping table drives everything. Map your GL account ranges to financial statement line items:

| Range Start | Range End | FS Line Item | FS Category |
|-------------|-----------|--------------|-------------|
| 1000 | 1099 | Cash and Cash Equivalents | Current Assets |
| 1100 | 1199 | Investments, at Fair Value | Investments |
| 1200 | 1299 | Interest Receivable | Current Assets |
| 2000 | 2099 | Accounts Payable | Current Liabilities |
| ... | ... | ... | ... |

Standard chart of accounts assumptions: 1xxx assets, 2xxx liabilities, 3xxx equity, 4xxx revenue, 5xxx-6xxx expenses, 7xxx gains/losses, 8xxx other.

## Notes

- The cash flow statement uses indirect method only (nobody uses direct method anyway)
- Partners capital allocations are simplified - assumes pro-rata by capital balance unless you override
- Print areas are set automatically so you can go straight to PDF
- Formatting matches what you'd see in audited financials from the Big 4

## Requirements

- Excel 2016 or later (uses some features not available in older versions)
- Macros need to be enabled obviously
