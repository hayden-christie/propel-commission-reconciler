#!/usr/bin/env python3
"""
Propel Medicare — Commission Reconciliation Tool

Reads carrier commission statements from ./input/ (Humana CSV, Aetna PDF, UHC PDF)
plus the internal enrollment ledger, matches every payment line to its expected
commission, flags discrepancies, reconciles statement totals against bank
deposits, and writes a finance-ready Excel workbook into ./output/.

Run:    python reconcile.py
"""

from __future__ import annotations

import re
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd
import pdfplumber


# ─────────────────────────────────────────────────────────────────────────────
# Paths & constants
# ─────────────────────────────────────────────────────────────────────────────

ROOT = Path(__file__).resolve().parent
INPUT_DIR = ROOT / "input"
OUTPUT_DIR = ROOT / "output"

LEDGER_SHEET = "Enrollment Ledger"
DEPOSITS_SHEET = "bank deposits"  # matched case-insensitively against actual sheet names

MATCH_TOLERANCE = 0.01  # dollar tolerance for an amount match
ESCALATION_THRESHOLD = 5.00  # variance above which we suggest contacting the carrier


# ─────────────────────────────────────────────────────────────────────────────
# Small helpers
# ─────────────────────────────────────────────────────────────────────────────

def parse_dollar(s: str) -> float:
    """Strip $ and commas. Preserve a leading '-'."""
    s = str(s).strip()
    sign = -1 if s.startswith("-") else 1
    cleaned = re.sub(r"[^\d.]", "", s)
    return sign * float(cleaned) if cleaned else 0.0


def normalize_comm_type(raw: str) -> str:
    """Map carrier-specific labels to one of: 'New Enrollment' | 'Renewal'."""
    raw = str(raw).strip().lower()
    # 'renewal' must be checked first — 'renewal' contains 'new'.
    if "renewal" in raw:
        return "Renewal"
    if "new" in raw or "initial" in raw:
        return "New Enrollment"
    return raw.title()


def title_name(raw: str) -> str:
    raw = str(raw).strip()
    if "," in raw:
        last, first = (p.strip() for p in raw.split(",", 1))
        return f"{first.title()} {last.title()}"
    return " ".join(p.capitalize() for p in raw.split())


def build_record(carrier, member_id, commission_type, commission_amount,
                 member_name="", plan_name="", plan_type="",
                 effective_date="", status="Paid", source_file="", note=""):
    return {
        "carrier": carrier,
        "member_id": str(member_id).strip(),
        "member_name": str(member_name).strip(),
        "plan_name": str(plan_name).strip(),
        "plan_type": str(plan_type).strip(),
        "effective_date": str(effective_date).strip(),
        "commission_type": normalize_comm_type(commission_type),
        "commission_amount": float(commission_amount),
        "status": str(status).strip(),
        "source_file": source_file,
        "note": note,
    }


# ─────────────────────────────────────────────────────────────────────────────
# Carrier parsers — one per known statement format
# ─────────────────────────────────────────────────────────────────────────────

def parse_humana_csv(path: Path) -> tuple[list[dict], list[dict]]:
    """Humana statements ship as a clean column-based CSV. The 'carrier' column
    is already populated; we just normalize names and dollar formats."""
    df = pd.read_csv(path)
    records = []
    for _, row in df.iterrows():
        records.append(build_record(
            carrier=str(row["carrier"]).strip(),
            member_id=row["member_id"],
            member_name=row["member_name"],
            plan_name=row["plan_name"],
            plan_type=row["plan_type"],
            effective_date=row["effective_date"],
            commission_type=row["commission_type"],
            commission_amount=parse_dollar(row["commission_amount"]),
            status=row.get("status", "Paid"),
            source_file=path.name,
        ))
    print(f"  Humana   (CSV): {len(records)} records parsed.")
    return records, []


def parse_aetna_pdf(path: Path) -> tuple[list[dict], list[dict]]:
    """Aetna statements use 3 sections.

    Section A — New Business: standard column order
        Member ID | Last | First | Plan ID | Plan Type | Eff Date | 'New Enroll' | $Amt | Status

    Section B — Renewals: column order REVERSED (per a footnote in the PDF)
        $Amt | Status | Member ID | Plan ID | First | Last | Eff Date | 'Renewal' | Plan Type

    Section C — Adjustments / Chargebacks. Treated as a separate stream because
    they reduce paid commission rather than represent a payable line. We
    distinguish two shapes:
      - PRORATED:     three dollar values present (original, adjustment, net)
      - UNRESOLVABLE: original amount missing — only adjustment + net visible
    """
    records: list[dict] = []
    chargebacks: list[dict] = []

    with pdfplumber.open(path) as pdf:
        text = "\n".join(p.extract_text() or "" for p in pdf.pages)

    section = None
    for raw_line in text.split("\n"):
        line = raw_line.strip()
        if not line:
            continue

        if line.startswith("SECTION A"):
            section = "A"
            continue
        if line.startswith("SECTION B"):
            section = "B"
            continue
        if line.startswith("SECTION C"):
            section = "C"
            continue

        if section == "A" and line.startswith("A0001-"):
            parts = line.split()
            plan_idx = next((i for i, p in enumerate(parts)
                             if re.match(r"^H\d{4}-\d", p)), None)
            if plan_idx is None or plan_idx + 5 >= len(parts):
                continue
            mid = parts[0]
            last = parts[1]
            first = " ".join(parts[2:plan_idx])
            plan_id = parts[plan_idx]
            plan_type = parts[plan_idx + 1]
            eff_date = parts[plan_idx + 2]
            # 'New Enroll' occupies parts[plan_idx+3:plan_idx+5]; amt is next, status follows.
            amt = parse_dollar(parts[plan_idx + 5])
            status = parts[plan_idx + 6] if len(parts) > plan_idx + 6 else "Paid"
            records.append(build_record(
                carrier="Aetna", member_id=mid,
                member_name=title_name(f"{first} {last}"),
                plan_name=f"Aetna {plan_id}",
                plan_type=plan_type, effective_date=eff_date,
                commission_type="New Enrollment",
                commission_amount=amt, status=status,
                source_file=path.name,
            ))

        elif section == "B" and line.startswith("$"):
            parts = line.split()
            mid_idx = next((i for i, p in enumerate(parts)
                            if re.match(r"^A0001-", p)), None)
            if mid_idx is None or mid_idx + 4 >= len(parts):
                continue
            amt = parse_dollar(parts[0])
            status = parts[1]
            mid = parts[mid_idx]
            plan_id = parts[mid_idx + 1]
            first = parts[mid_idx + 2]
            # Trailing fixed columns: ... EffDate 'Renewal' PlanType
            plan_type = parts[-1]
            eff_date = parts[-3]
            last = " ".join(parts[mid_idx + 3:-3])
            records.append(build_record(
                carrier="Aetna", member_id=mid,
                member_name=title_name(f"{first} {last}"),
                plan_name=f"Aetna {plan_id}",
                plan_type=plan_type, effective_date=eff_date,
                commission_type="Renewal",
                commission_amount=amt, status=status,
                source_file=path.name,
            ))

        elif section == "C" and line.startswith("A0001-"):
            parts = line.split()
            mid = parts[0]
            amts = re.findall(r"-?\$[\d,]+\.\d{2}", line)
            # `amts` may be empty (row with no dollar amounts). The ternary guards the
            # `find()` call; the if/elif/else below covers all len(amts) cases including 0.
            first_dollar = line.find(amts[0]) if amts else len(line)
            reason = line[len(mid):first_dollar].strip() or "Adjustment"

            if len(amts) >= 3:
                original = parse_dollar(amts[0])
                adjustment = parse_dollar(amts[1])
                net = parse_dollar(amts[2])
                chargebacks.append({
                    "carrier": "Aetna", "member_id": mid, "reason": reason,
                    "original_amt": original, "adjustment": adjustment, "net": net,
                    "flag": "CHARGEBACK_PRORATED",
                    "note": (f"Adjustment of {adjustment:+.2f}; net commission "
                             f"${net:.2f}. Update revenue_booked in ledger."),
                    "source_file": path.name,
                })
            elif len(amts) == 2:
                adjustment = parse_dollar(amts[0])
                net = parse_dollar(amts[1])
                chargebacks.append({
                    "carrier": "Aetna", "member_id": mid,
                    "reason": reason or "Incomplete entry flagged by carrier",
                    "original_amt": None, "adjustment": adjustment, "net": net,
                    "flag": "CHARGEBACK_UNRESOLVABLE",
                    "note": ("Original amount missing from carrier statement. "
                             "Do not post — contact Aetna rep to resolve."),
                    "source_file": path.name,
                })
            else:
                chargebacks.append({
                    "carrier": "Aetna", "member_id": mid, "reason": reason,
                    "original_amt": None, "adjustment": None, "net": None,
                    "flag": "CHARGEBACK_REVIEW",
                    "note": "Could not parse adjustment amounts. Review manually.",
                    "source_file": path.name,
                })

    print(f"  Aetna    (PDF): {len(records)} records, {len(chargebacks)} chargeback(s).")
    return records, chargebacks


def parse_uhc_pdf(path: Path) -> tuple[list[dict], list[dict]]:
    """UnitedHealthcare statements use two formats inside one file.

    New Enrollments — 2-line block (with optional NOTE on a 3rd line):
        Mbr ID: U0001-221 | THORNTON, JAMES A. | Plan: ... (PPO) H0624-001
          Eff Date: 01/01/2024  Commission Type: Initial Year  Amount: $472.00 [PROCESSED]
          NOTE: <free-text>     ← optional

    Renewals — single tabular line:
        U0001-267  KOWALSKI, LINDA  H0624-001  PPO  Renewal Yr2  $27.00  PAID
    """
    records: list[dict] = []

    with pdfplumber.open(path) as pdf:
        text = "\n".join(p.extract_text() or "" for p in pdf.pages)
    lines = text.split("\n")

    section = None
    i = 0
    while i < len(lines):
        line = lines[i].strip()

        if "Commission Detail — New Enrollments" in line:
            section = "new"
            i += 1
            continue
        if "Commission Detail — Renewals" in line:
            section = "renewals"
            i += 1
            continue

        if section == "new" and line.startswith("Mbr ID:"):
            mid_m = re.search(r"Mbr ID:\s*(U\d{4}-\d{3})", line)
            name_m = re.search(r"\|\s*([A-Z][A-Z,\.\s]+?)\s*\|", line)
            plan_m = re.search(r"Plan:\s*(.+?)\s+\((HMO|PPO|PFFS)\)\s+(H\d{4}-\d{3})", line)

            detail_line = lines[i + 1].strip() if i + 1 < len(lines) else ""
            eff_m = re.search(r"Eff Date:\s*(\d{2}/\d{2}/\d{4})", detail_line)
            type_m = re.search(r"Commission Type:\s*([A-Za-z ]+?)\s+Amount:", detail_line)
            amt_m = re.search(r"Amount:\s*\$([\d,]+\.\d{2})", detail_line)
            status_m = re.search(r"\[(\w+)\]", detail_line)

            note_line = ""
            note_idx = i + 2
            if note_idx < len(lines) and lines[note_idx].strip().startswith("NOTE:"):
                note_line = lines[note_idx].strip()[len("NOTE:"):].strip()

            if mid_m and amt_m:
                plan_name = (f"{plan_m.group(1).strip()} {plan_m.group(3)}"
                             if plan_m else "")
                plan_type = plan_m.group(2) if plan_m else ""
                records.append(build_record(
                    carrier="UnitedHealthcare",
                    member_id=mid_m.group(1),
                    member_name=title_name(name_m.group(1)) if name_m else "",
                    plan_name=plan_name,
                    plan_type=plan_type,
                    effective_date=eff_m.group(1) if eff_m else "",
                    commission_type=type_m.group(1) if type_m else "New Enrollment",
                    commission_amount=parse_dollar(amt_m.group(1)),
                    status=status_m.group(1).title() if status_m else "Processed",
                    source_file=path.name,
                    note=note_line,
                ))
            # note_idx is always i+2 regardless of whether a NOTE line exists.
            # With note: advance to i+3 (Mbr ID + detail + NOTE consumed).
            # Without note: advance to i+2 (Mbr ID + detail consumed).
            # The `continue` below prevents the outer `i += 1` from double-incrementing.
            i = note_idx + 1 if note_line else i + 2
            continue

        if section == "renewals" and re.match(r"^U\d{4}-\d{3}\b", line):
            m = re.match(
                r"^(U\d{4}-\d{3})\s+([A-Z][A-Z\.,\s]+?)\s+(H\d{4}-\d{3})\s+"
                r"(HMO|PPO|PFFS)\s+(.+?)\s+\$([\d,]+\.\d{2})\s+(PAID|PROCESSED)",
                line,
            )
            if m:
                records.append(build_record(
                    carrier="UnitedHealthcare",
                    member_id=m.group(1),
                    member_name=title_name(m.group(2)),
                    plan_name=f"AARP MedicareComplete {m.group(3)}",
                    plan_type=m.group(4),
                    effective_date="",
                    commission_type="Renewal",
                    commission_amount=parse_dollar(m.group(6)),
                    status=m.group(7).title(),
                    source_file=path.name,
                    note=f"Renewal cohort: {m.group(5).strip()}",
                ))
        i += 1

    print(f"  UHC      (PDF): {len(records)} records parsed.")
    return records, []


# ─────────────────────────────────────────────────────────────────────────────
# File discovery / routing
# ─────────────────────────────────────────────────────────────────────────────

CSV_PARSERS = {
    "humana": parse_humana_csv,
}
PDF_PARSERS = {
    "aetna": parse_aetna_pdf,
    "uhc": parse_uhc_pdf,
    "unitedhealthcare": parse_uhc_pdf,
}


def route_statement(path: Path) -> tuple[list[dict], list[dict]] | None:
    """Pick a parser based on the filename. We currently support 3 carriers."""
    name = path.name.lower()
    suffix = path.suffix.lower()

    if suffix == ".csv":
        for key, fn in CSV_PARSERS.items():
            if key in name:
                return fn(path)
        print(f"  ! Skipping {path.name} — no CSV parser registered.")
        return None

    if suffix == ".pdf":
        for key, fn in PDF_PARSERS.items():
            if key in name:
                return fn(path)
        print(f"  ! Skipping {path.name} — no PDF parser registered.")
        return None

    return None


# ─────────────────────────────────────────────────────────────────────────────
# Reconciliation engine
# ─────────────────────────────────────────────────────────────────────────────

FLAG_ACTIONS = {
    "MATCH":                   "No action.",
    "AMOUNT_MISMATCH":         f"Review variance. Contact carrier if |variance| > ${ESCALATION_THRESHOLD:.0f}.",
    "MISSING_PAYMENT":         "Confirm enrollment processed by carrier; follow up within 30 days.",
    "NOT_IN_LEDGER":           "Verify enrollment exists internally — likely a ledger data-entry gap.",
    "CHARGEBACK_PRORATED":     "Update revenue_booked in ledger to reflect net amount.",
    "CHARGEBACK_UNRESOLVABLE": "Do NOT post. Contact carrier rep to obtain full chargeback details.",
    "CHARGEBACK_REVIEW":       "Could not auto-classify chargeback. Review manually.",
}


def reconcile(records: list[dict], chargebacks: list[dict],
              ledger: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Match every statement record to the ledger; produce full + discrepancy frames."""
    ledger_by_mid = ledger.set_index("member_id").to_dict("index")
    matched_mids: set[str] = set()
    rows: list[dict] = []

    for rec in records:
        mid = rec["member_id"]
        entry = ledger_by_mid.get(mid)
        expected = None
        variance = None
        flag = "MATCH"
        note = rec.get("note", "")

        if entry is None:
            flag = "NOT_IN_LEDGER"
            note = "Carrier paid commission for a member not in our enrollment ledger."
        else:
            matched_mids.add(mid)
            col = ("expected_initial_commission"
                   if rec["commission_type"] == "New Enrollment"
                   else "expected_renewal_commission")
            expected = float(entry.get(col) or 0)
            variance = round(rec["commission_amount"] - expected, 2)
            # >= (not >) is intentional: even a 1-cent gap is flagged.
            # Penny-level systematic errors are common in carrier systems and
            # should surface, not be silently absorbed.
            if abs(variance) >= MATCH_TOLERANCE:
                flag = "AMOUNT_MISMATCH"
                note = (f"Expected ${expected:.2f}, received "
                        f"${rec['commission_amount']:.2f}, variance ${variance:+.2f}.")

        rows.append({
            "carrier":          rec["carrier"],
            "member_id":        mid,
            "member_name":      rec["member_name"],
            "plan_name":        rec["plan_name"],
            "plan_type":        rec["plan_type"],
            "commission_type":  rec["commission_type"],
            "effective_date":   rec["effective_date"],
            "expected_amount":  expected,
            "received_amount":  rec["commission_amount"],
            "variance":         variance,
            "status":           flag,
            "source_file":      rec["source_file"],
            "note":             note,
            "action_required":  FLAG_ACTIONS[flag],
        })

    # Ledger members for whom no statement record arrived
    all_ledger_mids = set(ledger["member_id"].astype(str))
    for mid in sorted(all_ledger_mids - matched_mids):
        e = ledger_by_mid[mid]
        ct = e.get("enrollment_type", "")
        col = ("expected_initial_commission" if ct == "New Enrollment"
               else "expected_renewal_commission")
        expected = float(e.get(col) or 0)
        if expected == 0:
            continue
        rows.append({
            "carrier":          e.get("carrier", ""),
            "member_id":        mid,
            "member_name":      f"{e.get('member_first','')} {e.get('member_last','')}".strip(),
            "plan_name":        e.get("plan_name", ""),
            "plan_type":        e.get("plan_type", ""),
            "commission_type":  ct,
            "effective_date":   str(e.get("effective_date", "")),
            "expected_amount":  expected,
            "received_amount":  0.0,
            "variance":         -expected,
            "status":           "MISSING_PAYMENT",
            "source_file":      "",
            "note":             "Member in ledger but no commission received this period.",
            "action_required":  FLAG_ACTIONS["MISSING_PAYMENT"],
        })

    # Chargebacks appended as their own rows
    for cb in chargebacks:
        rows.append({
            "carrier":          cb["carrier"],
            "member_id":        cb["member_id"],
            "member_name":      "(see chargeback)",
            "plan_name":        "",
            "plan_type":        "",
            "commission_type":  "Chargeback",
            "effective_date":   "",
            "expected_amount":  cb.get("original_amt"),
            "received_amount":  cb.get("net"),
            "variance":         cb.get("adjustment"),
            "status":           cb["flag"],
            "source_file":      cb.get("source_file", ""),
            "note":             cb["note"],
            "action_required":  FLAG_ACTIONS.get(cb["flag"], "Review manually."),
        })

    full = pd.DataFrame(rows)
    discrepancies = full[full["status"] != "MATCH"].copy()
    return full, discrepancies


def infer_payment_period(deposits: pd.DataFrame) -> str:
    """Derive the statement period from bank deposit dates.

    Deposits typically arrive the month after the statement closes (e.g. deposits
    dated February → January statement). We take the earliest deposit date and
    step back one month to label the report.
    """
    if deposits.empty:
        return ""
    try:
        dates = pd.to_datetime(deposits["deposit_date"], errors="coerce").dropna()
        if dates.empty:
            return ""
        earliest = dates.min()
        period = earliest - pd.DateOffset(months=1)
        return period.strftime("%B %Y")
    except Exception:
        return ""


def reconcile_deposits(records: list[dict], chargebacks: list[dict],
                       deposits: pd.DataFrame) -> pd.DataFrame:
    """Compare each carrier's statement total (net of chargebacks) to the bank deposit."""
    rec_df = pd.DataFrame(records)
    if rec_df.empty:
        totals = pd.DataFrame(columns=["carrier", "statement_total"])
    else:
        totals = (rec_df.groupby("carrier")["commission_amount"]
                  .sum().reset_index()
                  .rename(columns={"commission_amount": "statement_total"}))

    # Only carriers with chargebacks (currently Aetna) affect the total here.
    # UHC returns no chargebacks by design; update if that changes.
    for cb in chargebacks:
        adj = cb.get("adjustment")
        if adj is None:
            continue
        mask = totals["carrier"] == cb["carrier"]
        if mask.any():
            totals.loc[mask, "statement_total"] += adj
        else:
            totals = pd.concat([totals, pd.DataFrame([{
                "carrier": cb["carrier"], "statement_total": adj}])], ignore_index=True)

    summary = totals.merge(
        deposits[["carrier", "deposit_amount", "deposit_date", "bank_reference"]],
        on="carrier", how="outer",
    )
    summary["statement_total"] = summary["statement_total"].fillna(0).round(2)
    summary["deposit_amount"] = summary["deposit_amount"].fillna(0).round(2)
    summary["variance"] = (summary["deposit_amount"] - summary["statement_total"]).round(2)
    summary["match_status"] = summary["variance"].apply(
        lambda v: "MATCH" if abs(v) < MATCH_TOLERANCE else "MISMATCH")
    return summary[["carrier", "statement_total", "deposit_amount",
                    "variance", "match_status", "deposit_date", "bank_reference"]]


# ─────────────────────────────────────────────────────────────────────────────
# Excel report writer  (4 tabs, one file)
# ─────────────────────────────────────────────────────────────────────────────

# openpyxl is already required for reading the ledger xlsx.
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

FILL_HEADER = PatternFill("solid", fgColor="1F4E78")
FILL_GREEN  = PatternFill("solid", fgColor="C6EFCE")
FILL_YELLOW = PatternFill("solid", fgColor="FFEB9C")
FILL_RED    = PatternFill("solid", fgColor="F4CCCC")
FILL_BLUE   = PatternFill("solid", fgColor="D9E1F2")

FLAG_FILLS = {
    "MATCH":                   FILL_GREEN,
    "AMOUNT_MISMATCH":         FILL_YELLOW,
    "MISSING_PAYMENT":         FILL_RED,
    "NOT_IN_LEDGER":           FILL_YELLOW,
    "CHARGEBACK_PRORATED":     FILL_BLUE,
    "CHARGEBACK_UNRESOLVABLE": FILL_RED,
    "CHARGEBACK_REVIEW":       FILL_YELLOW,
    "MISMATCH":                FILL_RED,
}


def _style_sheet(ws, df: pd.DataFrame, status_col: str | None = None) -> None:
    """Apply header styling, column widths, and status-column coloring."""
    for col_idx in range(1, ws.max_column + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = FILL_HEADER
        cell.alignment = Alignment(horizontal="left")

    # Auto-width based on content (capped at 60)
    for col_idx, col_name in enumerate(df.columns, start=1):
        max_len = max(
            len(str(col_name)),
            df[col_name].astype(str).str.len().max() if len(df) else 0,
        )
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 2, 60)

    ws.freeze_panes = "A2"

    if status_col and status_col in df.columns:
        col_idx = list(df.columns).index(status_col) + 1
        for row_idx, val in enumerate(df[status_col], start=2):
            fill = FLAG_FILLS.get(str(val))
            if fill:
                ws.cell(row=row_idx, column=col_idx).fill = fill


def write_report(full_df: pd.DataFrame, disc_df: pd.DataFrame,
                 deposit_df: pd.DataFrame, payment_period: str) -> Path:
    """Write a single Excel workbook with four tabs into output/."""
    OUTPUT_DIR.mkdir(exist_ok=True)
    fname = f"reconciliation_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    out_path = OUTPUT_DIR / fname

    summary_rows = _build_summary_rows(full_df, disc_df, deposit_df, payment_period)
    summary_df = pd.DataFrame(summary_rows, columns=["Metric", "Value"])

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="Summary", index=False)
        full_df.to_excel(writer, sheet_name="Full Reconciliation", index=False)
        disc_df.to_excel(writer, sheet_name="Discrepancy Log", index=False)
        deposit_df.to_excel(writer, sheet_name="Carrier Deposit Summary", index=False)

        wb = writer.book
        _style_sheet(wb["Summary"], summary_df)
        _style_sheet(wb["Full Reconciliation"], full_df, status_col="status")
        _style_sheet(wb["Discrepancy Log"], disc_df, status_col="status")
        _style_sheet(wb["Carrier Deposit Summary"], deposit_df, status_col="match_status")

    return out_path


def _build_summary_rows(full_df, disc_df, deposit_df, payment_period):
    flag_counts = full_df["status"].value_counts().to_dict()
    total_records = len(full_df)
    matched = flag_counts.get("MATCH", 0)
    total_variance = float(full_df["variance"].fillna(0).sum().round(2))
    deposits_match = (deposit_df["match_status"] == "MATCH").sum()
    deposits_mismatch = (deposit_df["match_status"] == "MISMATCH").sum()

    rows = [
        ("Payment period",                   payment_period or "(unspecified)"),
        ("Generated",                        datetime.now().strftime("%Y-%m-%d %H:%M")),
        ("──────────────────",               ""),
        ("Records processed",                total_records),
        ("Matched (no issue)",               matched),
        ("Discrepancies",                    len(disc_df)),
        ("Net variance ($)",                 f"${total_variance:+,.2f}"),
        ("──────────────────",               ""),
        ("Carrier deposits — match",         int(deposits_match)),
        ("Carrier deposits — mismatch",      int(deposits_mismatch)),
        ("──────────────────",               ""),
    ]
    for flag in ["AMOUNT_MISMATCH", "MISSING_PAYMENT", "NOT_IN_LEDGER",
                 "CHARGEBACK_PRORATED", "CHARGEBACK_UNRESOLVABLE", "CHARGEBACK_REVIEW"]:
        rows.append((f"  {flag}", flag_counts.get(flag, 0)))
    return rows


# ─────────────────────────────────────────────────────────────────────────────
# Main
# ─────────────────────────────────────────────────────────────────────────────

def find_ledger() -> Path | None:
    candidates = [p for p in INPUT_DIR.glob("*.xlsx")
                  if "ledger" in p.name.lower()]
    return candidates[0] if candidates else None


def find_statements() -> list[Path]:
    return [p for p in sorted(INPUT_DIR.iterdir())
            if p.suffix.lower() in {".csv", ".pdf"}]


def main() -> int:
    print("=" * 64)
    print("Propel Medicare — Commission Reconciliation Tool")
    print("=" * 64)

    if not INPUT_DIR.exists():
        print(f"\nERROR: input folder not found at {INPUT_DIR}")
        return 1

    ledger_path = find_ledger()
    if ledger_path is None:
        print(f"\nERROR: no enrollment ledger (.xlsx with 'ledger' in name) "
              f"found in {INPUT_DIR}")
        return 1

    statements = find_statements()
    if not statements:
        print(f"\nNothing to reconcile — drop carrier statements into {INPUT_DIR}.")
        return 0

    print(f"\nLedger:     {ledger_path.name}")
    print(f"Statements: {len(statements)} file(s)\n")

    print("Parsing carrier statements...")
    all_records: list[dict] = []
    all_chargebacks: list[dict] = []
    for path in statements:
        result = route_statement(path)
        if result is None:
            continue
        recs, cbs = result
        all_records.extend(recs)
        all_chargebacks.extend(cbs)

    if not all_records and not all_chargebacks:
        print("\nNo statement records parsed. Check files in input/ and try again.")
        return 1

    print(f"\nTotal: {len(all_records)} payment records + "
          f"{len(all_chargebacks)} chargeback(s).")

    print("\nLoading enrollment ledger...")
    xl = pd.ExcelFile(ledger_path)
    deposits_sheet = next(
        (s for s in xl.sheet_names if DEPOSITS_SHEET in s.lower()),
        None,
    )
    if deposits_sheet is None:
        raise ValueError(
            f"No sheet matching '{DEPOSITS_SHEET}' found in {ledger_path.name}. "
            f"Available sheets: {xl.sheet_names}"
        )
    ledger = xl.parse(LEDGER_SHEET)
    deposits = xl.parse(deposits_sheet)
    print(f"  Using deposits sheet: '{deposits_sheet}'")
    ledger["member_id"] = ledger["member_id"].astype(str).str.strip()
    print(f"  {len(ledger)} enrollments, {len(deposits)} bank deposits.")

    print("\nReconciling...")
    full_df, disc_df = reconcile(all_records, all_chargebacks, ledger)
    deposit_df = reconcile_deposits(all_records, all_chargebacks, deposits)

    payment_period = infer_payment_period(deposits)

    out_path = write_report(full_df, disc_df, deposit_df, payment_period)

    # ─── Console summary ─────────────────────────────────────────────────────
    print("\n" + "─" * 64)
    print("RECONCILIATION SUMMARY")
    print("─" * 64)
    flag_counts = full_df["status"].value_counts().to_dict()
    print(f"  Records processed:    {len(full_df)}")
    print(f"  Matched cleanly:      {flag_counts.get('MATCH', 0)}")
    print(f"  Discrepancies:        {len(disc_df)}")
    for flag in ["AMOUNT_MISMATCH", "MISSING_PAYMENT", "NOT_IN_LEDGER",
                 "CHARGEBACK_PRORATED", "CHARGEBACK_UNRESOLVABLE", "CHARGEBACK_REVIEW"]:
        n = flag_counts.get(flag, 0)
        if n:
            print(f"    └─ {flag:<26} {n}")

    print("\n" + "─" * 64)
    print("CARRIER DEPOSIT MATCHING")
    print("─" * 64)
    for _, row in deposit_df.iterrows():
        marker = "✓" if row["match_status"] == "MATCH" else "✗"
        print(f"  {marker} {row['carrier']:<20}  "
              f"statement ${row['statement_total']:>10,.2f}  "
              f"deposit ${row['deposit_amount']:>10,.2f}  "
              f"variance ${row['variance']:>+8,.2f}")

    print("\n" + "─" * 64)
    print(f"Report written to: {out_path.relative_to(ROOT)}")
    print("  Tabs: Summary | Full Reconciliation | Discrepancy Log | Carrier Deposit Summary")
    print("─" * 64)
    return 0


if __name__ == "__main__":
    sys.exit(main())
