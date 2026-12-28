# Setup

1. Create an empty Google Sheet, then open **Extensions → Apps Script**.
2. Copy every file in `src/` into the project, keeping the file names. To use [clasp](https://github.com/google/clasp) instead, copy `.clasp.json.example` to `.clasp.json`, add your script ID and run `clasp push`.
3. Run `setup` once and approve the permissions. It creates any missing tabs.
4. Fill in the `設定` (Settings) tab:

| Setting | Purpose |
|---|---|
| 機構名稱, 出帳人, 覆核人 | Organization, preparer and reviewer |
| 付款帳號 | Paying account; no bank file is created without it |
| 請款截止日, 主出帳日, 急件出帳日 | Cutoff, main and urgent pay days |
| 收據轉寄名單, 轉寄人對照 | Allowed senders, and `email=payee` pairs |
| 收據排除關鍵字 | Vendors to skip |
| 專案關鍵字 | Rules such as `專案A=【專案A】\|workshop` |
| 來源表單回覆試算表ID | Optional form response sheet |
| 勞報單試算表ID | Optional labor slip workbook |

5. Add holidays as `YYYY/MM/DD` in column A of the same tab.
6. Add payees and bank details in `受款人名單`.
7. Run `setup` again so the triggers pick up the form.

The form sync expects the question titles listed in `ROUTES` in `src/00_constants.gs`. Edit them to match your form.

## Data safety

Keep the live spreadsheet private: it holds bank details. Do not commit exports, `.clasp.json` or real receipts; `.gitignore` covers the common cases.
