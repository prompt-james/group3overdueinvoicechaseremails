# Running the ledger email-draft script

1. Save the Python script as `draft_emails.py` in `/Users/am/Downloads/ledger`, next to `Test_ledger_anonymised.xlsx`.

2. In the script, add `import json` and `import os` with the other imports. Replace:
   - `pd.io.json.dumps(payload, ...)` with `json.dumps(payload, ...)`
   - `__import__("os").environ.get(...)` with `os.environ.get(...)`

3. Open Terminal and run:

   ```bash
   cd /Users/am/Downloads/ledger
   python3 -m venv .venv
   source .venv/bin/activate
   python -m pip install pandas openpyxl "azure-ai-projects>=2.3.0" azure-identity
   az login
   python draft_emails.py
