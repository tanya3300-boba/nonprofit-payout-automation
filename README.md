# Nonprofit Payout Automation

[繁體中文](README.zh-TW.md)

A Google Apps Script workflow that takes a small nonprofit's monthly payouts from scattered requests to a **bank-ready batch file with one human review**. It runs inside Google Sheets, with no server and no paid services.

I run this process for a nonprofit in Taiwan. This repository is a sanitized version of the system we use: every name, email, account number and amount here is fictional.

## The problem

Payment requests arrived through a form, forwarded email receipts and chat. Each month someone had to chase them, retype them, check for duplicates, prepare labor slips, build the bank file and print the paperwork for the accountant.

## How it works

```mermaid
flowchart LR
  A[Google Form] --> I[(Request inbox<br/>Google Sheet)]
  B[Forwarded receipts<br/>Gmail] --> P[Receipt parser] --> I
  C[Quick entry tab] --> I
  D[Payroll tab] --> R
  I --> R[Payout run<br/>2 working days before pay day]
  R --> S[Payout sheet<br/>+ anomaly list]
  R --> F[Bank batch file .xlsx]
  R --> L[Labor slip PDFs]
  R --> Q[Printable receipt PDF]
  S --> H{{Human review<br/>and bank upload}}
```

The system never moves money. A person reviews the sheet, uploads the file and approves the transfer.

## What it does

| Area | Behavior |
|---|---|
| Receipt parsing | Reads amount, currency, date, payee and purpose from forwarded email chains |
| Checks | Flags possible duplicates, missing documents, missing bank details and foreign currency |
| Scheduling | Applies the monthly cutoff and moves pay days that fall on weekends or holidays |
| Payout run | Merges payments per account and lists anything that needs attention |
| Recovery | A run can be deleted and rebuilt from the latest data |
| Operations | Logs every run, emails on failure and can be switched off from the menu |

## Design decisions

- **Rules before AI.** An AI agent first handled receipt reading. Moving that step into deterministic code removed the subscription dependency and made it testable.
- **The spreadsheet is the only state.** Scripts read, process and write back, so the process survives a handover or a change of tools.
- **Settings live in a sheet, not in code.** Non-engineers can change dates, reminders and project keywords.
- **Leave it blank rather than guess.** An unreadable amount is flagged for a person and kept out of the payout.

## Validation

- Before publishing, I compared this version with 30 real forwarded receipts already recorded in the live system. Date and payee matched on all 30. Amount matched on 29; the other was read in its original USD, while the record held the converted TWD amount. That data is not in this repository.
- Seven automated tests run the real source files against in-memory stand-ins for Google's services.

```bash
npm test       # Node 20+, no dependencies
npm run demo   # parse fictional receipts and print the result
```

| payee | project | item | amount | currency | check |
|---|---|---|---|---|---|
| 林小安 | 專案A | Uber 2026/12/10 | 331 | TWD | OK |
| 陳大文 | 專案A | Bolt 2026/12/10 | 303 | TWD | OK |
| 陳大文 | 營運 | Vendor 2026/12/10 | 693 | TWD | OK |
| 林小安 | 營運 | Vendor 2026/12/10 | 21 | USD | Needs conversion |

## My role

I mapped the process, defined the payment rules and exceptions, decided what must stay manual, and tested the system in monthly use. The code was written in collaboration with Claude (Anthropic).

## Limitations

- Suspected duplicates and unapproved items are flagged but still included in the payout sheet, so the review step matters.
- Marking a payment as done does not yet update the request inbox.
- Foreign-currency receipts need manual conversion.
- The batch file follows one Taiwanese bank's template (Bank SinoPac), and the interface is in Traditional Chinese.

## Setup and code

See [docs/setup.md](docs/setup.md). Source files are in [`src/`](src), one per responsibility; start with [`07_payout.gs`](src/07_payout.gs) and [`09_receipt_parser.gs`](src/09_receipt_parser.gs).
