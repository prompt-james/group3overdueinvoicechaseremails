"""Create reviewable overdue-invoice drafts using the existing Foundry prompt agent."""

import argparse
import json
import logging
import os
import re
import sys
from collections import defaultdict
from datetime import date
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

import pandas as pd
from azure.ai.projects import AIProjectClient
from azure.core.exceptions import ClientAuthenticationError, HttpResponseError
from azure.identity import DefaultAzureCredential
from openai import (
    APIConnectionError,
    APIStatusError,
    APITimeoutError,
    AuthenticationError,
)

AGENT_NAME = "blue-agent-j9nfwm814w"
AGENT_TIMEOUT_SECONDS = 120
AMOUNT_TOLERANCE = Decimal("0.005")
SUMMARY_COLUMNS = [
    "Account Number",
    "Customer",
    "Stage",
    "Total Amount Due",
    "Currency",
    "Email Generated (Y/N)",
]

NUMBER_PATTERN = re.compile(r"(?<![\w.])[-+]?\d+(?:\.\d+)?(?![\w.])")
DATE_PATTERNS = (
    re.compile(r"\b\d{4}-\d{1,2}-\d{1,2}\b"),
    re.compile(r"\b\d{1,2}[/-]\d{1,2}[/-]\d{2,4}\b"),
    re.compile(r"\b\d{1,2}\s+[A-Za-z]{3,9}\s+\d{4}\b"),
)

logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s")
logger = logging.getLogger("invoice_chaser")


def clean_text(value: Any) -> str:
    """Return trimmed cell text, treating blank and NaN values as empty."""
    if value is None or pd.isna(value):
        return ""
    return str(value).strip()


def account_key(value: Any) -> str:
    """Normalize numeric/text Excel account numbers to a joinable string."""
    if value is None or pd.isna(value):
        return ""
    if isinstance(value, (int, float)) and float(value).is_integer():
        return str(int(value))
    return str(value).strip()


def parse_amount(value: Any) -> Decimal | None:
    """Parse amounts as Decimal to avoid binary floating-point totals."""
    if value is None or pd.isna(value):
        return None
    try:
        return Decimal(str(value).strip().replace(",", ""))
    except InvalidOperation:
        return None


def parse_due_date(value: Any) -> date | None:
    """Parse Excel dates and reject invalid values, including the 1900 sentinel."""
    parsed = pd.to_datetime(value, errors="coerce")
    if pd.isna(parsed):
        return None

    due_date = parsed.date()
    if due_date <= date(1900, 1, 1):
        return None
    return due_date


def stage_for(days_overdue: int) -> int:
    """Map overdue days to the configured reminder stage."""
    if 1 <= days_overdue <= 14:
        return 1
    if 15 <= days_overdue <= 44:
        return 2
    if days_overdue >= 45:
        return 3
    raise ValueError(f"Cannot assign a stage for {days_overdue} overdue days")


def summary_row(
    account: str,
    customer: str,
    stage: int,
    amount: Decimal,
    currency: str,
    generated: str,
) -> dict[str, str]:
    return {
        "Account Number": account,
        "Customer": customer,
        "Stage": str(stage),
        "Total Amount Due": format(amount, "f"),
        "Currency": currency,
        "Email Generated (Y/N)": generated,
    }


def load_overdue_invoices(
    workbook_path: Path,
    as_of: date,
) -> list[dict[str, Any]]:
    """Read both sheets, left-join AP contacts, and identify overdue invoices."""
    ledger = pd.read_excel(workbook_path, sheet_name="Ledger", engine="openpyxl")
    contacts = pd.read_excel(workbook_path, sheet_name="Client emails", engine="openpyxl")

    ledger.columns = ledger.columns.astype(str).str.strip()
    contacts.columns = contacts.columns.astype(str).str.strip()

    required_ledger = {
        "Entity",
        "Account Number",
        "Customer",
        "Document Number",
        "Due Date",
        "Current Amount",
        "Currency",
        "Document Type",
        "Kimble.Primary Email",
        "Kimble.Secondary Email(s)",
    }
    required_contacts = {"AccountNumber", "AP_Email__c"}

    missing_ledger = required_ledger - set(ledger.columns)
    missing_contacts = required_contacts - set(contacts.columns)
    if missing_ledger or missing_contacts:
        raise ValueError(
            f"Missing required columns. Ledger: {sorted(missing_ledger)}; "
            f"Client emails: {sorted(missing_contacts)}"
        )

    # Collapse duplicate contacts before joining so a contact row cannot
    # multiply ledger invoices. Ambiguous AP addresses are not used as fallback.
    contacts["_account_key"] = contacts["AccountNumber"].map(account_key)
    ap_emails: dict[str, set[str]] = defaultdict(set)
    for _, contact in contacts.iterrows():
        key = contact["_account_key"]
        address = clean_text(contact["AP_Email__c"]).lower()
        if key and address:
            ap_emails[key].add(address)

    contact_rows = [
        {
            "_account_key": key,
            "_ap_email": next(iter(addresses)) if len(addresses) == 1 else "",
        }
        for key, addresses in ap_emails.items()
    ]
    contact_table = pd.DataFrame(
        contact_rows,
        columns=["_account_key", "_ap_email"],
    )

    ledger["_account_key"] = ledger["Account Number"].map(account_key)
    ledger = ledger.merge(
        contact_table,
        on="_account_key",
        how="left",
        validate="many_to_one",
    )

    overdue: list[dict[str, Any]] = []
    for _, row in ledger.iterrows():
        account = row["_account_key"]
        customer = clean_text(row["Customer"])
        document = clean_text(row["Document Number"])
        document_type = clean_text(row["Document Type"]).casefold()
        amount = parse_amount(row["Current Amount"])
        due_date = parse_due_date(row["Due Date"])
        currency = clean_text(row["Currency"])

        if (
            document_type != "invoice"
            or amount is None
            or amount <= 0
            or due_date is None
            or due_date >= as_of
            or not account
            or not customer
            or not document
            or not currency
        ):
            continue

        days_overdue = (as_of - due_date).days
        primary_email = clean_text(row["Kimble.Primary Email"]).lower()
        resolved_email = primary_email or clean_text(row.get("_ap_email")).lower()

        overdue.append(
            {
                "account": account,
                "customer": customer,
                "entity": clean_text(row["Entity"]),
                "document_number": document,
                "due_date": due_date,
                "amount": amount,
                "currency": currency,
                "stage": stage_for(days_overdue),
                "primary_email": resolved_email,
                "secondary_email": clean_text(row["Kimble.Secondary Email(s)"]),
            }
        )

    return overdue


def safe_filename_part(value: str) -> str:
    """Replace filesystem-unsafe characters in account/customer filename parts."""
    safe = re.sub(r"[^A-Za-z0-9._-]+", "_", value.strip()).strip("._")
    return safe or "unknown"


def build_payload(account_invoices: list[dict[str, Any]]) -> dict[str, Any]:
    """Build the agent input from one account's eligible invoices only."""
    customer = account_invoices[0]["customer"]
    account = account_invoices[0]["account"]
    entity = account_invoices[0]["entity"]
    primary_email = account_invoices[0]["primary_email"]
    secondary_emails = sorted(
        {
            item["secondary_email"]
            for item in account_invoices
            if item["secondary_email"]
        }
    )

    return {
        "customer_name": customer,
        "account_number": account,
        "entity": entity,
        "primary_email": primary_email,
        "secondary_email": "; ".join(secondary_emails),
        "highest_stage": max(item["stage"] for item in account_invoices),
        "invoices": [
            {
                "document_number": item["document_number"],
                "due_date": item["due_date"].isoformat(),
                "currency": item["currency"],
                # Decimal text preserves the exact source amount in JSON.
                "amount": format(item["amount"], "f"),
            }
            for item in sorted(
                account_invoices,
                key=lambda item: (item["due_date"], item["document_number"]),
            )
        ],
    }


def build_agent_prompt(payload: dict[str, Any]) -> str:
    """Ask the existing agent to draft only from the supplied JSON data."""
    return (
        "Draft one reviewable invoice-chaser email using the existing agent "
        "instructions and the JSON facts below. Use only the listed invoices. "
        "Do not add credits, payments, or not-yet-due documents. Double-check "
        "that every invoice number and amount in the draft matches this JSON "
        "payload. Put each invoice number and its amount on the same table row, "
        "show the total due, and do not send the email. Format amounts with "
        "two decimal places.\n\n"
        f"{json.dumps(payload, indent=2, ensure_ascii=False)}"
    )


def call_agent(openai_client: Any, payload: dict[str, Any]) -> str:
    """Call the existing prompt agent with a fresh conversation and timeout."""
    conversation = openai_client.conversations.create(
        items=[
            {
                "type": "message",
                "role": "user",
                "content": build_agent_prompt(payload),
            }
        ]
    )

    try:
        response = openai_client.responses.create(
            conversation=conversation.id,
            timeout=AGENT_TIMEOUT_SECONDS,
        )
        draft = (response.output_text or "").strip()
        if not draft:
            raise ValueError("The Foundry agent returned an empty draft")
        return draft
    finally:
        # Cleanup is best-effort; do not hide a successful draft if it fails.
        try:
            openai_client.conversations.delete(conversation_id=conversation.id)
        except (APIConnectionError, APIStatusError, APITimeoutError) as exc:
            logger.warning("Could not delete temporary conversation: %s", exc)


def numeric_values(text: str) -> list[Decimal]:
    """Extract decimals after removing currency symbols, commas, and dates."""
    without_dates = text
    for pattern in DATE_PATTERNS:
        without_dates = pattern.sub(" ", without_dates)
    normalized = re.sub(r"[£$€,\s]", "", without_dates)

    values: list[Decimal] = []
    for token in NUMBER_PATTERN.findall(normalized):
        try:
            values.append(Decimal(token))
        except InvalidOperation:
            continue
    return values


def amount_matches_on_invoice_line(
    line: str,
    document_number: str,
    expected: Decimal,
) -> bool:
    """Require the invoice number and a matching amount on the same output line."""
    position = line.casefold().find(document_number.casefold())
    if position < 0:
        return False

    # Remove the invoice number itself so digits in its identifier cannot match
    # the expected monetary value.
    line_without_document = (
        line[:position] + line[position + len(document_number) :]
    )
    return any(
        abs(value - expected) <= AMOUNT_TOLERANCE
        for value in numeric_values(line_without_document)
    )


def validate_draft(
    draft: str,
    invoices: list[dict[str, Any]],
    total: Decimal,
) -> list[str]:
    """Reject drafts with missing/mismatched invoice facts or total due."""
    problems: list[str] = []
    lines = draft.splitlines()

    for invoice in invoices:
        document = invoice["document_number"]
        matching_lines = [
            line for line in lines if document.casefold() in line.casefold()
        ]
        if not matching_lines:
            problems.append(f"Missing invoice number {document}")
        elif not any(
            amount_matches_on_invoice_line(line, document, invoice["amount"])
            for line in matching_lines
        ):
            problems.append(f"Amount mismatch for invoice {document}")

    total_lines = [
        line
        for line in lines
        if re.search(r"\b(total|amount due)\b", line, flags=re.IGNORECASE)
    ]
    if not any(
        abs(value - total) <= AMOUNT_TOLERANCE
        for line in total_lines
        for value in numeric_values(line)
    ):
        problems.append("Missing or incorrect total amount due")

    return problems


def write_summary(output_dir: Path, summaries: list[dict[str, str]]) -> None:
    """Write the requested summary CSV; no exceptions CSV is created."""
    output_dir.mkdir(parents=True, exist_ok=True)
    pd.DataFrame(summaries, columns=SUMMARY_COLUMNS).to_csv(
        output_dir / "summary.csv",
        index=False,
        encoding="utf-8-sig",
    )


def process_groups(
    invoices: list[dict[str, Any]],
    output_dir: Path,
    summaries: list[dict[str, str]],
    dry_run: bool,
) -> None:
    """Generate one draft or dry-run payload per account."""
    by_account: dict[str, list[dict[str, Any]]] = defaultdict(list)

    # No-email invoices remain visible in the summary and are excluded from payloads.
    for invoice in invoices:
        if not invoice["primary_email"]:
            summaries.append(
                summary_row(
                    invoice["account"],
                    invoice["customer"],
                    invoice["stage"],
                    invoice["amount"],
                    invoice["currency"],
                    "N",
                )
            )
            continue
        by_account[invoice["account"]].append(invoice)

    valid_groups: list[tuple[str, list[dict[str, Any]], dict[str, Any]]] = []
    for account, account_invoices in by_account.items():
        customers = {item["customer"] for item in account_invoices}
        entities = {item["entity"] for item in account_invoices}
        currencies = {item["currency"] for item in account_invoices}
        recipients = {
            item["primary_email"].casefold()
            for item in account_invoices
        }

        # Fail closed rather than silently combining account identities,
        # currencies, entities, or recipients into one message.
        if (
            len(customers) != 1
            or len(entities) != 1
            or not next(iter(entities))
            or len(currencies) != 1
            or len(recipients) != 1
        ):
            logger.error("Account %s has conflicting grouping data", account)
            for item in account_invoices:
                summaries.append(
                    summary_row(
                        account,
                        item["customer"],
                        item["stage"],
                        item["amount"],
                        item["currency"],
                        "N",
                    )
                )
            continue

        payload = build_payload(account_invoices)
        valid_groups.append((account, account_invoices, payload))

    if dry_run:
        logger.info("DRY RUN: skipping all Foundry calls and Azure authentication.")
        dry_run_dir = output_dir / "dry_run"
        dry_run_dir.mkdir(parents=True, exist_ok=True)
        for account, account_invoices, payload in valid_groups:
            payload_path = dry_run_dir / f"{safe_filename_part(account)}.json"
            payload_path.write_text(
                json.dumps(payload, indent=2, ensure_ascii=False),
                encoding="utf-8",
            )
            total = sum(
                (item["amount"] for item in account_invoices),
                start=Decimal("0"),
            )
            summaries.append(
                summary_row(
                    account,
                    account_invoices[0]["customer"],
                    payload["highest_stage"],
                    total,
                    account_invoices[0]["currency"],
                    "N",
                )
            )
        return

    endpoint = os.environ.get("FOUNDRY_PROJECT_ENDPOINT")
    if not endpoint:
        raise ValueError("FOUNDRY_PROJECT_ENDPOINT environment variable is not set")

    drafts_dir = output_dir / "drafts"
    drafts_dir.mkdir(parents=True, exist_ok=True)
    drafted_accounts: set[str] = set()

    with (
        DefaultAzureCredential() as credential,
        AIProjectClient(endpoint=endpoint, credential=credential) as project_client,
    ):
        project_client.agents.get(agent_name=AGENT_NAME)

        # Checked against azure-ai-projects 2.11.0: get_openai_client accepts
        # the keyword-only agent_name argument for binding to an existing agent.
        with project_client.get_openai_client(agent_name=AGENT_NAME) as openai_client:
            for account, account_invoices, payload in valid_groups:
                customer = account_invoices[0]["customer"]
                currency = account_invoices[0]["currency"]
                highest_stage = payload["highest_stage"]
                total = sum(
                    (item["amount"] for item in account_invoices),
                    start=Decimal("0"),
                )

                try:
                    draft = call_agent(openai_client, payload)
                except (ClientAuthenticationError, AuthenticationError):
                    logger.exception("Authentication failed while calling Foundry")
                    summaries.append(
                        summary_row(
                            account, customer, highest_stage, total, currency, "N"
                        )
                    )
                    raise
                except (
                    APITimeoutError,
                    TimeoutError,
                    APIConnectionError,
                    APIStatusError,
                    HttpResponseError,
                ) as exc:
                    logger.error("Foundry call failed for account %s: %s", account, exc)
                    summaries.append(
                        summary_row(
                            account, customer, highest_stage, total, currency, "N"
                        )
                    )
                    continue

                problems = validate_draft(
                    draft,
                    account_invoices,
                    total,
                )
                if problems:
                    logger.error(
                        "Rejected draft for account %s: %s",
                        account,
                        "; ".join(problems),
                    )
                    summaries.append(
                        summary_row(
                            account, customer, highest_stage, total, currency, "N"
                        )
                    )
                    continue

                if account in drafted_accounts:
                    raise RuntimeError(f"More than one draft was generated for {account}")

                filename = (
                    f"{safe_filename_part(account)}_"
                    f"{safe_filename_part(customer)}_{highest_stage}.txt"
                )
                (drafts_dir / filename).write_text(draft, encoding="utf-8")
                drafted_accounts.add(account)

                summaries.append(
                    summary_row(
                        account, customer, highest_stage, total, currency, "Y"
                    )
                )


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--input",
        type=Path,
        default=Path(__file__).resolve().with_name("Test_ledger_anonymised.xlsx"),
        help="Workbook path (default: next to this script)",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path("output"),
        help="Output directory (default: ./output)",
    )
    parser.add_argument(
        "--as-of",
        type=date.fromisoformat,
        default=date.today(),
        help="Report date in YYYY-MM-DD format (default: today)",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Write payload JSON files without authentication or Foundry calls",
    )
    args = parser.parse_args()

    summaries: list[dict[str, str]] = []
    if args.dry_run:
        logger.info("========== DRY RUN: NO AUTHENTICATION OR FOUNDRY CALLS ==========")

    try:
        invoices = load_overdue_invoices(args.input, args.as_of)
        process_groups(invoices, args.output, summaries, args.dry_run)
    except (
        FileNotFoundError,
        PermissionError,
        ValueError,
        ClientAuthenticationError,
        AuthenticationError,
        HttpResponseError,
        APIConnectionError,
        APITimeoutError,
        APIStatusError,
    ):
        logger.exception("Could not complete email-draft generation")
        return_code = 1
    else:
        return_code = 0
    finally:
        write_summary(args.output, summaries)

    logger.info(
        "Finished: %d summary rows. Drafts: %s",
        len(summaries),
        (args.output / "drafts").resolve(),
    )
    return return_code


if __name__ == "__main__":
    sys.exit(main())
