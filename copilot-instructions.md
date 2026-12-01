# Project Context

We are building a Credit Control automation tool that processes an anonymised aged debtors Excel file (`Test_ledger_anonymised.xlsx`) to generate overdue invoice chaser email drafts.

**Tech Stack:** Python (`pandas` for data processing, `openpyxl` for Excel reading), Azure AI Foundry SDK (`azure-ai-projects>=2.3.0`, `azure-identity`) to call an existing Foundry Prompt Agent named `blue-agent-j9nfwm814w`.

## Data Schema

### Sheet: `Ledger`

- `Account Number` (String)
- `Customer` (String)
- `Document Number` (String)
- `Due Date` (Datetime/String)
- `Current Amount` (Float)
- `Currency` (String)
- `Document Type` (String: `Invoice`, `Credit`, `Payment`)
- `Kimble.Primary Email` (String)
- `Kimble.Secondary Email(s)` (String)

### Sheet: `Client emails`

- `AccountNumber` (String)
- `AP_Email__c` (String)

## Data Processing Rules (CRITICAL)

1. **Merge Data:** Load the `Ledger` sheet. Left-join the `Client emails` sheet on `Ledger.Account Number == Client emails.AccountNumber`.
2. **Resolve Email Address:** Use `Kimble.Primary Email` if populated. If blank, fallback to `AP_Email__c`. If both are blank, flag the row as `No Email Found` and exclude from email generation (but retain for `summary.csv` with `Email Generated = N`).
3. **Filter Out Irrelevant Rows:** Exclude any row where: `Document Type != 'Invoice'`; `Current Amount <= 0` (exclude credit notes); `Due Date` is in the future (not yet due); or `Due Date` is invalid (e.g., `1900-01-01`).
4. **Calculate Days Overdue:** `(Today's Date - Due Date).days`.
5. **Calculate Stage:** `>= 45` → Stage 3; `>= 15` → Stage 2; `>= 1` → Stage 1.
6. **Grouping:** Group the filtered DataFrame by `Account Number` and `Customer`.
7. **Handle Disputes:** If a row is marked as disputed, exclude it from email generation and record it in `summary.csv` with `Email Generated = N`.
8. **LLM Integration:** For each grouped client (that has a resolved email and is not excluded), construct a JSON payload containing: `customer_name`, `account_number`, `primary_email`, `secondary_email`, `highest_stage`, `invoices` (list of dicts: `Document Number`, `Due Date`, `Currency`, `Amount`). Do not include an `exceptions` field.

## Acceptance Criteria to Validate

- **AC1 & AC2:** Exactly one draft per Account Number.
- **AC4:** LLM prompt must instruct the agent to double-check invoice numbers and amounts match the JSON payload.
- **AC5:** Output a `summary.csv` containing: `Account Number`, `Customer`, `Stage`, `Total Amount Due`, `Currency`, `Email Generated` (Y/N). Disputed and no-email rows must appear with `Email Generated = N`.
- **AC7:** System Prompt must support tailoring wording for non-UK entities (e.g., FDMCA, FDMHK).
