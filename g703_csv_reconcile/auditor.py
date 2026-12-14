"""Pure-Python CSV and OCR table reconciliation logic (zero external deps)."""

import csv
import io
from dataclasses import dataclass, field
from typing import List, Optional


@dataclass
class AuditIssue:
    line_number: int
    reason: str


@dataclass
class ReconcileSummary:
    total_rows: int = 0
    drifted_rows: int = 0
    variance_rows: int = 0
    sum_scheduled: float = 0.0
    sum_completed: float = 0.0
    issues: List[AuditIssue] = field(default_factory=list)


def parse_currency(raw: str) -> Optional[float]:
    if raw is None:
        return None
    s = raw.replace("\u00a0", "").replace("$", "").replace(",", "").strip()
    if not s or s == "-":
        return 0.0
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg = True
        s = s[1:-1].strip()
    try:
        val = float(s)
        return -val if neg else val
    except ValueError:
        return None


def reconcile_g703_csv(csv_text: str, tolerance: float = 0.01) -> ReconcileSummary:
    """Validate AIA G703 columns: C=Scheduled(2), D=Prev(3), E=Curr(4), F=Stored(5), G=Total(6)."""
    summary = ReconcileSummary()
    reader = csv.reader(io.StringIO(csv_text.strip()))
    header = next(reader, None)
    if not header:
        return summary
    expected_cols = len(header)
    for idx, row in enumerate(reader, start=2):
        if not any(cell.strip() for cell in row):
            continue
        summary.total_rows += 1
        if len(row) != expected_cols:
            summary.drifted_rows += 1
            summary.issues.append(AuditIssue(idx, "COLUMN_DRIFT"))
            continue
        if len(row) < 7:
            continue
        c_val = parse_currency(row[2])
        d_val = parse_currency(row[3])
        e_val = parse_currency(row[4])
        f_val = parse_currency(row[5])
        g_val = parse_currency(row[6])
        if None in (c_val, d_val, e_val, f_val, g_val):
            summary.variance_rows += 1
            summary.issues.append(AuditIssue(idx, "NON_NUMERIC_CELL"))
            continue
        summary.sum_scheduled += c_val
        summary.sum_completed += g_val
        if abs(round(d_val + e_val + f_val, 2) - round(g_val, 2)) > tolerance:
            summary.variance_rows += 1
            summary.issues.append(AuditIssue(idx, "HORIZONTAL_SUM_MISMATCH"))
    return summary
