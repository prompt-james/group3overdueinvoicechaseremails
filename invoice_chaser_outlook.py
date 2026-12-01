"""FDM Promptathon. Python 3.9+ and openpyxl. Run with --help for options."""
import argparse
from collections import Counter, defaultdict
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
import re
import os
import tempfile
import sqlite3
import json

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


def clean(value):
    return "" if value is None else str(value).strip()


def records(sheet, required):
    rows = iter(sheet.values)
    headers = [clean(v) for v in next(rows, ())]
    missing = set(required) - set(headers)
    if missing:
        raise ValueError(f"{sheet.title} is missing columns: {', '.join(sorted(missing))}")
    for number, values in enumerate(rows, 2):
        if any(clean(v) for v in values):
            yield number, dict(zip(headers, values))


def read_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    return date.fromisoformat(clean(value))


def stage(days):
    if days <= 0:
        return 0
    if days <= 14:
        return 1
    return 2 if days <= 44 else 3


SUBJECT = {1: "Payment reminder", 2: "Second payment reminder", 3: "Final payment notice"}
REQUEST = {
    1: "We would be grateful if you could arrange payment at your earliest convenience, or let us know if there is any issue with the invoice(s).",
    2: "Please arrange payment of the outstanding balance and confirm the date we can expect to receive it.",
    3: "This is our final request for payment before the account is escalated. Please arrange payment and confirm when we can expect to receive it.",
}
BASE = ["Entity", "Account Number", "Customer", "Document Number", "Document Type",
        "Due Date", "Current Amount", "Currency", "Kimble.Primary Email", "Action_Promised"]


def sheet(book, title, headings):
    result = book.create_sheet(title)
    result.append(headings)
    result.freeze_panes = "A2"
    for cell in result[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="234761")
    return result


SENDERS = {"DANI": "Daniel.geo@fdmgroup.com", "IAN": "Ian.mcdonagh@fdmgroup.com"}


def save_to_outlook(jobs, controller, state_dir):
    """Reserve each account/contact/report date before writing to its Outlook store."""
    selected = [job for job in jobs if job[0] == controller]
    if not selected:
        print(f"No drafts assigned to {controller}.")
        return
    try:
        import win32com.client
        import pythoncom
    except ImportError:
        raise SystemExit("Outlook creation requires Windows, classic Outlook and pywin32.")
    sender = SENDERS[controller].lower()
    session = win32com.client.Dispatch("Outlook.Application").Session
    matches = [a for a in session.Accounts if clean(a.SmtpAddress).lower() == sender]
    if len(matches) != 1:
        raise SystemExit(f"Open classic Outlook with {sender} configured as an account, then rerun.")
    account = matches[0]
    folder = account.DeliveryStore.GetDefaultFolder(16)  # olFolderDrafts
    if folder is None:
        raise SystemExit(f"Cannot access Drafts for {sender}.")
    with sqlite3.connect(state_dir / "chaser_outlook_history.sqlite3") as db:
        db.execute("CREATE TABLE IF NOT EXISTS drafts (key TEXT PRIMARY KEY, status TEXT)")
        for _, key, recipient, subject, body in selected:
            with db:
                added = db.execute("INSERT OR IGNORE INTO drafts VALUES (?, 'pending')", (key,)).rowcount
            if not added:
                status = db.execute("SELECT status FROM drafts WHERE key=?", (key,)).fetchone()[0]
                print(f"Skipped existing {status} record for {subject}. Check Outlook before repeating.")
                continue
            try:
                mail = folder.Items.Add("IPM.Note")
                # Outlook's account setter needs COM PROPERTYPUTREF.
                prop = mail._oleobj_.GetIDsOfNames("SendUsingAccount")
                mail._oleobj_.Invoke(prop, 0, pythoncom.DISPATCH_PROPERTYPUTREF, 0, account)
                if clean(mail.SendUsingAccount.SmtpAddress).lower() != sender:
                    raise RuntimeError("Outlook did not select the assigned account.")
                mail.To, mail.Subject, mail.Body = recipient, subject, body
                mail.Save()
            except Exception as error:
                raise RuntimeError(f"Draft creation interrupted for {subject}. Check {sender}'s Drafts. "
                                   "The pending history record prevents an accidental duplicate.") from error
            with db:
                db.execute("UPDATE drafts SET status='saved' WHERE key=?", (key,))
            print(f"Saved in {sender}'s Outlook Drafts: {subject}")


def generate(source, target, as_of, demo=False):
    ledger = load_workbook(source, read_only=True, data_only=True)
    directory = defaultdict(set)
    if "Client emails" in ledger:
        for _, row in records(ledger["Client emails"], ["AccountNumber", "AP_Email__c"]):
            address = clean(row["AP_Email__c"]).lower()
            if address:
                directory[clean(row["AccountNumber"])].add(address)
    rows = []
    owners = {}
    jobs = []
    for n, row in records(ledger["Ledger"], BASE + ["Credit Controller"]):
        # The supplied workbook ends with a single unlabelled Current Amount total.
        if all(not clean(v) for k, v in row.items() if k != "Current Amount"):
            continue
        rows.append((n, row))
        owners[n] = clean(row["Credit Controller"]).upper()
    ledger.close()
    def identity(row):
        return tuple(clean(row[k]) for k in ("Entity", "Account Number", "Document Number"))
    counts = Counter(identity(r) for _, r in rows)
    groups = defaultdict(list)
    book = Workbook()
    book.remove(book.active)
    drafts = sheet(book, "Drafts", ["Draft ID", "Client", "To (review)", "Stage", "Subject", "Body", "Controller", "From", "Outlook routing"])
    exceptions = sheet(book, "Exceptions", ["Ledger row", "Entity", "Account", "Document", "Reason"])
    audit = sheet(book, "Included invoices", ["Ledger row", "Draft ID", "Document", "Due date", "Days overdue", "Currency", "Current amount", "Invoice stage"])
    summary = sheet(book, "Stage summary", ["Draft stage", "Draft count", "Currency totals at final draft stage"])
    groups_count = Counter()
    totals = defaultdict(lambda: defaultdict(Decimal))
    for n, row in rows:
        entity, account, doc = identity(row)
        reasons = []
        kind = clean(row["Document Type"]).lower()
        if kind != "invoice":
            exceptions.append([n, entity, account, doc, kind or "Missing document type"])
            continue
        customer = clean(row["Customer"])
        currency = clean(row["Currency"])
        if not all((entity, account, doc, customer, currency)):
            reasons.append("Missing invoice identification, customer or currency")
        if counts[identity(row)] > 1:
            reasons.append("Duplicate document identity")
        try:
            amount = Decimal(clean(row["Current Amount"]))
            if not amount.is_finite() or amount <= 0:
                reasons.append("Invalid or non-positive current balance")
        except InvalidOperation:
            reasons.append("Invalid current balance")
        try:
            due = read_date(row["Due Date"])
            days = (as_of - due).days
            if days <= 0:
                reasons.append("Due today" if days == 0 else "Not yet due")
        except ValueError:
            reasons.append("Missing or invalid due date")
        flag = clean(row.get("Dispute Status")).lower()
        action = clean(row["Action_Promised"]).upper()
        if flag in {"yes", "disputed", "y", "true"} or "DISPUT" in action:
            reasons.append("Disputed or dispute action flagged")
        elif flag not in {"no", "undisputed", "n", "false"} and not (demo and not flag):
            reasons.append("Confirm Dispute Status")
        if action in {"NEW REMIT", "PROMISED"}:
            reasons.append("Review remittance or payment promise")
        address = clean(row["Kimble.Primary Email"]).lower()
        if not address and len(directory[account]) == 1:
            address = next(iter(directory[account]))
        if not re.fullmatch(r"[^\s,;@<>]+@[^\s,;@<>]+\.[^\s,;@<>]+", address):
            reasons.append("Missing or ambiguous recipient")
        if reasons:
            exceptions.append([n, entity, account, doc, " | ".join(reasons)])
            continue
        groups[entity, account, address].append((n, doc, due, days, currency, amount, customer))
    for index, ((entity, account, address), items) in enumerate(groups.items(), 1):
        final = max(stage(item[3]) for item in items)
        customer = items[0][-1]
        draft_id = f"D{index:03}"
        groups_count[final] += 1
        lines = []
        for n, doc, due, days, currency, amount, _ in items:
            lines.append(f"{doc} - {currency} {amount:,.2f} - due {due:%d %b %Y}")
            totals[final][currency] += amount
            audit.append([n, draft_id, doc, due, days, currency, amount, stage(days)])
        body = "\n".join(["Dear Accounts Payable Team,", "", "Our records show the following invoices remain unpaid:", "",
                          *lines, "", REQUEST[final], "", "Kind regards,", "Credit Control Team, FDM Group"])
        subject = f"{SUBJECT[final]} - {customer}"
        controllers = {owners[item[0]] for item in items}
        controller = ", ".join(sorted(controllers))
        sender = SENDERS.get(controller)
        if sender:
            key = json.dumps([as_of.isoformat(), entity, account, address])
            jobs.append((controller, key, address, subject, body))
        drafts.append([draft_id, customer, address, final, subject, body, controller, sender,
                       "Assigned" if sender else "Hold: missing, unknown or conflicting controller"])
        drafts.cell(drafts.max_row, 6).alignment = Alignment(wrap_text=True, vertical="top")
        drafts.row_dimensions[drafts.max_row].height = min(400, 24 + 18 * len(body.splitlines()))
    for s in (1, 2, 3):
        values = [f"{c} {v:,.2f}" for c, v in sorted(totals[s].items())]
        summary.append([s, groups_count[s], " / ".join(values)])
    info = sheet(book, "Run details", ["Setting", "Value"])
    for item in [("Report date", as_of.isoformat()), ("Ledger documents", len(rows)),
                 ("Dispute handling", "Demo assumption for blank flags" if demo else "Explicit Dispute Status required"),
                 ("Payment actions held for review", "NEW REMIT, PROMISED"),
                 ("Recipient", "Ledger primary email, then unique AP email for account"),
                 ("Stage thresholds", "1-14, 15-44, 45+ days overdue")]:
        info.append(item)
    for ws in book:
        ws.auto_filter.ref = ws.dimensions
        for col in ws.columns:
            width = max(len(str(c.value or "")) for c in col)
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(85, width + 3)
            for cell in col:
                if cell.data_type == "f":
                    cell.data_type = "s"
    included = audit.max_row - 1
    held = exceptions.max_row - 1
    if included + held != len(rows):
        raise RuntimeError("Source rows do not reconcile.")
    with tempfile.NamedTemporaryFile(dir=target.parent, suffix=".xlsx", delete=False) as tmp:
        path = Path(tmp.name)
    try:
        book.save(path)
        os.replace(path, target)
    finally:
        path.unlink(missing_ok=True)
    print(f"{len(rows)} documents: {included} included, {held} exceptions, {len(groups)} drafts. Output: {target}")


    return jobs


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Prepare local draft emails and an invoice audit in Excel.")
    parser.add_argument("ledger", type=Path)
    parser.add_argument("--as-of", required=True, type=date.fromisoformat, help="Report date YYYY-MM-DD")
    parser.add_argument("--output", type=Path, default=Path("chaser_review.xlsx"))
    parser.add_argument("--demo-assume-undisputed", action="store_true", help="Treat blank dispute flags as undisputed for a demonstration.")
    parser.add_argument("--outlook", choices=sorted(SENDERS), help="Save this controller's drafts in classic Outlook for Windows")
    args = parser.parse_args()
    if args.output.resolve() == args.ledger.resolve() or args.output.exists():
        parser.error("Choose a new output filename to preserve the source and previous reviews.")
    jobs = generate(args.ledger, args.output, args.as_of, args.demo_assume_undisputed)

    if args.outlook:
        save_to_outlook(jobs, args.outlook, args.ledger.resolve().parent)
