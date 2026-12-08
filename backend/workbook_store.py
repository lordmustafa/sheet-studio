"""Multi-sheet Excel workbook store with full per-sheet CRUD, analytics, pivot, cleaning,
formula columns, undo/redo, and styled multi-format export.
"""

from __future__ import annotations

import ast
import copy
import csv
import io
import json
import math
import operator
import re
import statistics
import threading
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Any, Optional

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

try:
    import xlrd
except ImportError:  # pragma: no cover
    xlrd = None  # type: ignore

MAX_HISTORY = 30
ARABIC_RE = re.compile(r"[\u0600-\u06FF]")
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
ISO_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}([ T]\d{2}:\d{2}(:\d{2})?)?$")


def _has_arabic(text: str) -> bool:
    return bool(ARABIC_RE.search(text or ""))


MAX_SHEET_NAME_LEN = 31
ILLEGAL_SHEET_CHARS_RE = re.compile(r"[\[\]:\*\?/\\]")
NUMERIC_TYPES = frozenset({"number", "integer", "currency", "percentage"})
RATE_COL_RE = re.compile(r"(%|٪|نسبة|معدل|\brate\b|\bratio\b|discount|خصم|percent|pct|margin|هامش)", re.IGNORECASE)

# Arabic-Indic & Persian digits, Arabic decimal (٫) and thousands (٬) separators
_DIGIT_TRANS = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹٫٬", "01234567890123456789.,")
_CURRENCY_TOKEN = r"(?:US\$|\$|€|£|¥|USD|SAR|IQD|AED|EUR|GBP|د\.ع|ر\.س|د\.إ)"
_CURRENCY_CODE_HYPHEN_RE = re.compile(r"^(?:USD|SAR|IQD|AED|EUR|GBP)\s*-", re.IGNORECASE)
_NUMBER_BODY_RE = re.compile(
    rf"^(?P<s1>[-+]?)\s*(?:{_CURRENCY_TOKEN})?\s*(?P<s2>[-+]?)(?P<num>\d[\d.,]*|\.\d+)\s*(?:{_CURRENCY_TOKEN})?$",
    re.IGNORECASE,
)
_SCI_RE = re.compile(r"^[-+]?\d+(\.\d+)?[eE][-+]?\d+$")


def _is_numeric_type(ctype: Optional[str]) -> bool:
    return ctype in NUMERIC_TYPES


def is_rate_column(col_name: str, fmt: Optional[dict[str, Any]] = None) -> bool:
    """True for percentage / rate / discount columns where SUM is meaningless (use AVG)."""
    if fmt and fmt.get("type") == "percentage":
        return True
    return bool(RATE_COL_RE.search(str(col_name or "")))


def _to_number(val: Any) -> Optional[float]:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        if math.isnan(val) or math.isinf(val):
            return None
        return float(val)
    s = str(val).strip()
    if not s:
        return None
    # Convert Arabic-Indic / Persian digits FIRST so "٠٧٧٠..." phone numbers are also protected
    s = s.translate(_DIGIT_TRANS)
    # Preserve leading-zero identifiers / phone numbers (e.g. "07701012017") as text
    if re.fullmatch(r"0\d+", s):
        return None
    # Accounting negatives: (1,200) -> -1200
    negative_parens = False
    if len(s) > 2 and s.startswith("(") and s.endswith(")"):
        s = s[1:-1].strip()
        negative_parens = True
    # A single trailing percent sign is allowed; the number is returned as displayed (15% -> 15)
    if s.endswith("%") or s.endswith("٪"):
        s = s[:-1].strip()
    if "%" in s or "٪" in s or not s:
        return None
    # "USD-20" / "SAR-7" style identifiers are codes, not negative amounts
    if _CURRENCY_CODE_HYPHEN_RE.match(s):
        return None
    if _SCI_RE.match(s):
        try:
            num = float(s)
        except ValueError:
            return None
        if math.isnan(num) or math.isinf(num):
            return None
        return -num if negative_parens else num
    m = _NUMBER_BODY_RE.match(s)
    if not m:
        return None
    if m.group("s1") and m.group("s2"):
        return None
    body = m.group("num")
    if "," in body:
        # Only strip commas when they are proper thousands groups (1,234 / 12,345,678.90)
        if not re.fullmatch(r"\d{1,3}(,\d{3})+(\.\d+)?", body):
            return None
        body = body.replace(",", "")
    try:
        num = float(body)
    except ValueError:
        return None
    if math.isnan(num) or math.isinf(num):
        return None
    if (m.group("s1") or m.group("s2")) == "-":
        num = -num
    return -num if negative_parens else num


def _normalize_cell_value(val: Any) -> Any:
    if val is None:
        return ""
    if isinstance(val, datetime):
        if val.hour == 0 and val.minute == 0 and val.second == 0:
            return val.strftime("%Y-%m-%d")
        return val.strftime("%Y-%m-%d %H:%M")
    if isinstance(val, date):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, bool):
        return val
    if isinstance(val, float):
        if math.isnan(val) or math.isinf(val):
            return ""
        if val.is_integer():
            return int(val)
        return round(val, 6)
    if isinstance(val, int):
        return val
    return str(val).strip()


def _coerce_input_value(val: Any) -> Any:
    if val is None:
        return ""
    if isinstance(val, (int, float, bool)):
        return val
    s = str(val).strip()
    if s == "":
        return ""
    low = s.lower()
    if low == "true":
        return True
    if low == "false":
        return False
    # Try strict integer/float conversion only for plain numeric strings (preserve leading zeros like phone/IDs)
    if re.fullmatch(r"-?(0|[1-9]\d*)", s):
        try:
            return int(s)
        except ValueError:
            pass
    if re.fullmatch(r"-?(0|[1-9]\d*)\.\d+", s):
        try:
            return float(s)
        except ValueError:
            pass
    return s


# Safe math expression evaluator for computed columns (no eval/exec)
_ALLOWED_BINOPS = {
    ast.Add: operator.add,
    ast.Sub: operator.sub,
    ast.Mult: operator.mul,
    ast.Div: lambda a, b: a / b if b != 0 else 0.0,
    ast.FloorDiv: lambda a, b: a // b if b != 0 else 0.0,
    ast.Mod: lambda a, b: a % b if b != 0 else 0.0,
    ast.Pow: lambda a, b: a ** b if abs(b) <= 12 else 0.0,
}
_ALLOWED_UNARYOPS = {
    ast.UAdd: operator.pos,
    ast.USub: operator.neg,
}
_ALLOWED_FUNCS = {
    "abs": abs,
    "round": lambda val, ndigits=0: round(val, int(ndigits)),
    "min": min,
    "max": max,
}


def _safe_eval_ast(node: ast.AST, env: dict[str, float]) -> float:
    if isinstance(node, ast.Expression):
        return _safe_eval_ast(node.body, env)
    if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)):
        return float(node.value)
    if isinstance(node, ast.Name):
        if node.id in env:
            return env[node.id]
        raise ValueError(f"Unknown variable: {node.id}")
    if isinstance(node, ast.BinOp) and type(node.op) in _ALLOWED_BINOPS:
        left = _safe_eval_ast(node.left, env)
        right = _safe_eval_ast(node.right, env)
        return float(_ALLOWED_BINOPS[type(node.op)](left, right))
    if isinstance(node, ast.UnaryOp) and type(node.op) in _ALLOWED_UNARYOPS:
        return float(_ALLOWED_UNARYOPS[type(node.op)](_safe_eval_ast(node.operand, env)))
    if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id in _ALLOWED_FUNCS:
        args = [_safe_eval_ast(arg, env) for arg in node.args]
        return float(_ALLOWED_FUNCS[node.func.id](*args))
    raise ValueError("Unsupported formula syntax. Use +, -, *, /, (), round(), abs(), min(), max(), and [Column Name].")


def evaluate_row_formula(formula: str, row_values: dict[str, Any], columns: list[str]) -> Any:
    """Evaluate a formula referencing columns via `[Column Name]` syntax."""
    expr = formula.strip()
    if expr.startswith("="):
        expr = expr[1:].strip()
    env: dict[str, float] = {}
    col_map = {c: f"__col_{idx}" for idx, c in enumerate(columns)}

    def repl(match: re.Match[str]) -> str:
        col_name = match.group(1).strip()
        if col_name not in col_map:
            raise ValueError(f"Column not found in formula: [{col_name}]")
        var = col_map[col_name]
        num = _to_number(row_values.get(col_name))
        env[var] = num if num is not None else 0.0
        return var

    substituted = re.sub(r"\[([^\]]+)\]", repl, expr)
    try:
        tree = ast.parse(substituted, mode="eval")
        val = _safe_eval_ast(tree, env)
    except ValueError:
        raise
    except Exception as exc:
        raise ValueError(f"Invalid formula expression: {exc}") from exc
    if math.isnan(val) or math.isinf(val):
        return ""
    if abs(val - round(val)) < 1e-9:
        return int(round(val))
    return round(val, 4)


@dataclass
class SheetData:
    name: str
    columns: list[str]
    rows: list[dict[str, Any]]  # Each row has {"_id": int, "values": {col: val}}
    next_id: int = 1
    undo_stack: list[dict[str, Any]] = field(default_factory=list)
    redo_stack: list[dict[str, Any]] = field(default_factory=list)
    # Per-column ColumnFormatSpec (see backend/column_formats.py)
    column_formats: dict[str, dict[str, Any]] = field(default_factory=dict)
    is_dashboard: bool = False
    dashboard_payload: Optional[dict[str, Any]] = None

    # --- Undo / Redo snapshots (columns + rows + formats + dashboard flags) ---

    def snapshot(self) -> dict[str, Any]:
        return {
            "columns": copy.deepcopy(self.columns),
            "rows": copy.deepcopy(self.rows),
            "column_formats": copy.deepcopy(self.column_formats),
            "is_dashboard": self.is_dashboard,
            "dashboard_payload": copy.deepcopy(self.dashboard_payload),
            "next_id": self.next_id,
        }

    def _restore(self, snap: dict[str, Any]) -> None:
        self.columns = snap["columns"]
        self.rows = snap["rows"]
        self.column_formats = snap.get("column_formats", {})
        self.is_dashboard = bool(snap.get("is_dashboard", False))
        self.dashboard_payload = snap.get("dashboard_payload")
        self.next_id = max(int(snap.get("next_id", 1)), self.next_id)

    def push_undo(self, snap: Optional[dict[str, Any]] = None) -> None:
        """Record an undo step. Pass a snapshot taken *before* mutating to only record real changes."""
        self.undo_stack.append(snap if snap is not None else self.snapshot())
        if len(self.undo_stack) > MAX_HISTORY:
            self.undo_stack.pop(0)
        self.redo_stack.clear()

    def undo(self) -> bool:
        if not self.undo_stack:
            return False
        self.redo_stack.append(self.snapshot())
        self._restore(self.undo_stack.pop())
        return True

    def redo(self) -> bool:
        if not self.redo_stack:
            return False
        self.undo_stack.append(self.snapshot())
        self._restore(self.redo_stack.pop())
        return True

    def numeric_columns(self) -> list[str]:
        types = self.infer_column_types()
        return [c for c in self.columns if _is_numeric_type(types.get(c))]

    def infer_column_types(self, apply_formats: bool = True) -> dict[str, str]:
        """Infer column types; explicit `column_formats` types override inference."""
        raw = self._infer_raw_column_types()
        if apply_formats and self.column_formats:
            for col, fmt in self.column_formats.items():
                if col in raw and isinstance(fmt, dict) and fmt.get("type"):
                    raw[col] = str(fmt["type"])
        return raw

    def _infer_raw_column_types(self) -> dict[str, str]:
        types: dict[str, str] = {}
        sample_rows = self.rows[:400]
        for col in self.columns:
            non_empty = [r["values"].get(col) for r in sample_rows if r["values"].get(col) not in ("", None)]
            if not non_empty:
                types[col] = "text"
                continue
            total = len(non_empty)
            bool_cnt = sum(1 for v in non_empty if isinstance(v, bool))
            num_cnt = sum(1 for v in non_empty if _to_number(v) is not None)
            date_cnt = sum(1 for v in non_empty if isinstance(v, str) and ISO_DATE_RE.match(v.strip()))
            email_cnt = sum(1 for v in non_empty if isinstance(v, str) and EMAIL_RE.match(v.strip()))

            if bool_cnt / total >= 0.8:
                types[col] = "boolean"
            elif num_cnt / total >= 0.8:
                types[col] = "number"
            elif date_cnt / total >= 0.8:
                types[col] = "date"
            elif email_cnt / total >= 0.8:
                types[col] = "email"
            else:
                types[col] = "text"
        return types

    def summary_meta(self) -> dict[str, Any]:
        col_types = self.infer_column_types()
        numeric_cols = [c for c in self.columns if _is_numeric_type(col_types.get(c))]
        # Pick an insightful low-cardinality categorical column for default Pivot / Chart X-axis
        recommended_group = self.columns[0] if self.columns else None
        text_cols = [
            c for c in self.columns
            if not _is_numeric_type(col_types.get(c)) and col_types.get(c) != "email"
        ]
        if text_cols:
            recommended_group = text_cols[0]
            total = max(len(self.rows), 1)
            for col in text_cols:
                uniq = len({str(r["values"].get(col, "")).strip() for r in self.rows if r["values"].get(col) not in ("", None)})
                if 2 <= uniq <= min(15, max(2, total - 1)):
                    recommended_group = col
                    break
        recommended_value = numeric_cols[-1] if numeric_cols else None
        sample_values: dict[str, list[str]] = {}
        unique_counts: dict[str, int] = {}
        for col in self.columns:
            seen: list[str] = []
            seen_set: set[str] = set()
            for r in self.rows:
                raw = r["values"].get(col)
                if raw in ("", None):
                    continue
                sval = str(raw).strip()
                if not sval:
                    continue
                if sval not in seen_set:
                    seen_set.add(sval)
                    if len(seen) < 12:
                        seen.append(sval)
            sample_values[col] = seen
            unique_counts[col] = len(seen_set)
        sample_row = copy.deepcopy(self.rows[0]["values"]) if self.rows else {}
        return {
            "name": self.name,
            "row_count": len(self.rows),
            "col_count": len(self.columns),
            "columns": self.columns,
            "column_types": col_types,
            "numeric_columns": numeric_cols,
            "recommended_group_col": recommended_group,
            "recommended_value_col": recommended_value,
            "sample_values": sample_values,
            "unique_counts": unique_counts,
            "sample_row": sample_row,
            "can_undo": len(self.undo_stack) > 0,
            "can_redo": len(self.redo_stack) > 0,
            "column_formats": copy.deepcopy({c: f for c, f in self.column_formats.items() if c in self.columns}),
            "is_dashboard": self.is_dashboard,
        }


def _detect_header_index(raw_rows: list[list[Any]]) -> int:
    """Heuristically pick the header row, skipping blank rows or single-cell title banners."""
    max_scan = min(len(raw_rows), 12)
    best_idx = 0
    best_score = -1.0

    for idx in range(max_scan):
        row = raw_rows[idx]
        non_empty = [c for c in row if c not in (None, "")]
        if not non_empty:
            continue
        str_cnt = sum(1 for c in non_empty if isinstance(c, str) and _to_number(c) is None)
        # Prefer rows with multiple non-empty string headers
        score = len(non_empty) * 2.0 + str_cnt * 1.5 - idx * 0.25
        # A row repeating one identical value across many cells is a (merged) banner, not a header
        distinct = {str(c).strip().lower() for c in non_empty}
        if len(non_empty) > 1 and len(distinct) == 1:
            score -= len(non_empty) * 3.0
        # Penalize single-cell title banners if a richer row follows soon after
        if len(non_empty) == 1 and idx + 1 < max_scan:
            next_non_empty = sum(1 for c in raw_rows[idx + 1] if c not in (None, ""))
            if next_non_empty > 1:
                score -= 5.0
        if score > best_score:
            best_score = score
            best_idx = idx
    return best_idx


def _make_unique_headers(raw_header: list[Any], width: int) -> list[str]:
    seen: dict[str, int] = {}
    headers: list[str] = []
    for i in range(width):
        val = raw_header[i] if i < len(raw_header) else None
        base = str(_normalize_cell_value(val)).strip() if val not in (None, "") else f"Column {i + 1}"
        if not base:
            base = f"Column {i + 1}"
        if base in seen:
            seen[base] += 1
            headers.append(f"{base} ({seen[base]})")
        else:
            seen[base] = 1
            headers.append(base)
    return headers


def _build_sheet_from_grid(
    name: str,
    raw_rows: list[list[Any]],
    detect_rows: Optional[list[list[Any]]] = None,
    format_grid: Optional[list[list[Optional[str]]]] = None,
) -> SheetData:
    """Build a SheetData from a raw cell grid.

    `detect_rows` is the grid *before* merged-cell propagation; header detection is scored on
    it so a merged title banner (copied across every cell of its range) is not mistaken for a
    header row. `format_grid` holds Excel number formats used to seed `column_formats`.
    """
    # Trim trailing completely empty rows
    while raw_rows and all(c in (None, "") for c in raw_rows[-1]):
        raw_rows.pop()

    if not raw_rows:
        return SheetData(name=name, columns=["Column 1"], rows=[], next_id=1)

    header_idx = _detect_header_index(detect_rows[: len(raw_rows)] if detect_rows else raw_rows)
    header_row = raw_rows[header_idx]
    data_rows = raw_rows[header_idx + 1 :]

    # Determine effective column width (ignoring trailing all-empty columns)
    max_width = max((len(r) for r in raw_rows[header_idx:]), default=1)
    effective_width = 0
    for col_i in range(max_width):
        has_any = any(
            col_i < len(r) and r[col_i] not in (None, "")
            for r in [header_row] + data_rows
        )
        if has_any:
            effective_width = col_i + 1
    effective_width = max(effective_width, 1)

    columns = _make_unique_headers(header_row, effective_width)
    rows: list[dict[str, Any]] = []
    next_id = 1
    for raw in data_rows:
        if all(c in (None, "") for c in raw[:effective_width]):
            continue
        values = {
            columns[i]: _normalize_cell_value(raw[i] if i < len(raw) else None)
            for i in range(effective_width)
        }
        rows.append({"_id": next_id, "values": values})
        next_id += 1

    column_formats: dict[str, dict[str, Any]] = {}
    if format_grid:
        from backend.column_formats import spec_from_excel_number_format

        fmt_rows = format_grid[header_idx + 1 : header_idx + 1 + 200]
        val_rows = data_rows[:200]
        for i, col in enumerate(columns):
            tally: dict[str, int] = {}
            sample_val: Any = None
            for raw, frow in zip(val_rows, fmt_rows):
                v = raw[i] if i < len(raw) else None
                f = frow[i] if i < len(frow) else None
                if v in (None, "") or not f or f == "General" or isinstance(v, str):
                    continue
                tally[f] = tally.get(f, 0) + 1
                if sample_val is None:
                    sample_val = v
            if tally:
                best_fmt = max(tally.items(), key=lambda kv: kv[1])[0]
                spec = spec_from_excel_number_format(best_fmt, sample_val)
                if spec:
                    column_formats[col] = spec

    return SheetData(name=name, columns=columns, rows=rows, next_id=next_id, column_formats=column_formats)


def sanitize_sheet_name(name: str) -> str:
    """Make a string a legal Excel worksheet title (no []:*?/\\, no edge apostrophes, <= 31 chars)."""
    clean = ILLEGAL_SHEET_CHARS_RE.sub("_", str(name or "")).strip()
    clean = re.sub(r"[\x00-\x1f]", "", clean).strip("'").strip()
    return clean[:MAX_SHEET_NAME_LEN].strip()


def validate_sheet_name(name: str) -> str:
    """Validate a user-supplied sheet name and return the trimmed value, or raise ValueError."""
    clean = (name or "").strip()
    if not clean:
        raise ValueError("Sheet name cannot be empty.")
    if ILLEGAL_SHEET_CHARS_RE.search(clean):
        raise ValueError("Sheet name cannot contain any of these characters: [ ] : * ? / \\")
    if clean.startswith("'") or clean.endswith("'"):
        raise ValueError("Sheet name cannot start or end with an apostrophe (').")
    if re.search(r"[\x00-\x1f]", clean):
        raise ValueError("Sheet name cannot contain control characters.")
    if len(clean) > MAX_SHEET_NAME_LEN:
        raise ValueError(f"Sheet name cannot exceed {MAX_SHEET_NAME_LEN} characters (Excel limit).")
    if clean.lower() == "history":
        raise ValueError("'History' is a reserved sheet name in Excel.")
    return clean


def _xlrd_cell_value(cell: Any, datemode: int) -> Any:
    ctype = cell.ctype
    if ctype == xlrd.XL_CELL_DATE:
        try:
            return xlrd.xldate_as_datetime(cell.value, datemode)
        except Exception:  # pragma: no cover - corrupt serial
            return cell.value
    if ctype == xlrd.XL_CELL_BOOLEAN:
        return bool(cell.value)
    if ctype == xlrd.XL_CELL_ERROR:
        return xlrd.error_text_from_code.get(cell.value, "#ERROR!")
    if ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
        return None
    return cell.value


def _sniff_csv_delimiter(text: str) -> str:
    sample = text[:16384]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
        delim = dialect.delimiter
    except csv.Error:
        return ","
    if delim == ",":
        return ","
    # Sanity check: the sniffed delimiter must actually appear on the first line
    first_line = sample.splitlines()[0] if sample.splitlines() else ""
    return delim if delim in first_line else ","


def parse_excel_bytes(data: bytes, file_format: str, filename: str = "workbook.xlsx") -> dict[str, SheetData]:
    """Parse .xlsx / .xlsm / .xls / .csv bytes into ordered dict of SheetData."""
    fmt = file_format.lower().lstrip(".")
    sheets: dict[str, SheetData] = {}

    if fmt in ("xlsx", "xlsm", "xltx"):
        wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True, read_only=False)
        try:
            for sheet_name in wb.sheetnames:
                ws = wb[sheet_name]
                # Unmerge cells by filling merged region top-left value if needed
                merged_values: dict[tuple[int, int], Any] = {}
                for merged in ws.merged_cells.ranges:
                    top_left = ws.cell(merged.min_row, merged.min_col).value
                    for r in range(merged.min_row, merged.max_row + 1):
                        for c in range(merged.min_col, merged.max_col + 1):
                            merged_values[(r, c)] = top_left

                unfilled_rows: list[list[Any]] = []
                raw_rows: list[list[Any]] = []
                format_grid: list[list[Optional[str]]] = []
                for r_idx, row in enumerate(ws.iter_rows(), start=1):
                    row_list = [c.value for c in row]
                    format_grid.append([getattr(c, "number_format", None) for c in row])
                    unfilled_rows.append(list(row_list))
                    if merged_values:
                        for c_idx in range(1, len(row_list) + 1):
                            if row_list[c_idx - 1] is None and (r_idx, c_idx) in merged_values:
                                row_list[c_idx - 1] = merged_values[(r_idx, c_idx)]
                    raw_rows.append(row_list)

                sheets[sheet_name] = _build_sheet_from_grid(
                    sheet_name, raw_rows, detect_rows=unfilled_rows, format_grid=format_grid
                )
        finally:
            wb.close()

    elif fmt == "xls":
        if xlrd is None:
            raise ValueError("xlrd is required to read legacy .xls files. Run: pip install xlrd")
        book = xlrd.open_workbook(file_contents=data)
        for sheet_name in book.sheet_names():
            sh = book.sheet_by_name(sheet_name)
            raw_rows = []
            for r_idx in range(sh.nrows):
                row_vals = []
                for c_idx in range(sh.ncols):
                    row_vals.append(_xlrd_cell_value(sh.cell(r_idx, c_idx), book.datemode))
                raw_rows.append(row_vals)
            sheets[sheet_name] = _build_sheet_from_grid(sheet_name, raw_rows)

    elif fmt == "csv":
        text = None
        for enc in ("utf-8-sig", "utf-8", "cp1256", "latin-1"):
            try:
                text = data.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            raise ValueError("Unable to decode CSV file encoding.")
        reader = csv.reader(io.StringIO(text), delimiter=_sniff_csv_delimiter(text))
        raw_rows = [list(r) for r in reader]
        stem = sanitize_sheet_name(Path(filename).stem or "Sheet1") or "Sheet1"
        sheets[stem] = _build_sheet_from_grid(stem, raw_rows)

    else:
        raise ValueError(f"Unsupported file format: {fmt}")

    if not sheets:
        sheets["Sheet1"] = SheetData(name="Sheet1", columns=["Column 1"], rows=[], next_id=1)

    return sheets


class WorkbookStore:
    """Thread-safe active workbook manager with full per-sheet operations and link history."""

    def __init__(self, data_dir: Path) -> None:
        self.data_dir = data_dir
        self.data_dir.mkdir(parents=True, exist_ok=True)
        self.history_file = self.data_dir / "recent_links.json"
        self._lock = threading.RLock()

        self.filename: Optional[str] = None
        self.source_url: Optional[str] = None
        self.provider: Optional[str] = None
        self.loaded_at: Optional[str] = None
        self.dirty: bool = False
        self.graph_drive_id: Optional[str] = None
        self.graph_item_id: Optional[str] = None
        self.sheets: dict[str, SheetData] = {}

    def _get_sheet(self, sheet_name: str) -> SheetData:
        if sheet_name not in self.sheets:
            raise KeyError(f"Sheet '{sheet_name}' not found.")
        return self.sheets[sheet_name]

    def load_workbook(
        self,
        data: bytes,
        file_format: str,
        filename: str,
        source_url: Optional[str] = None,
        provider: str = "upload",
        graph_drive_id: Optional[str] = None,
        graph_item_id: Optional[str] = None,
    ) -> dict[str, Any]:
        parsed = parse_excel_bytes(data, file_format, filename)
        with self._lock:
            self.sheets = parsed
            self.filename = filename
            self.source_url = source_url
            self.provider = provider
            self.loaded_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            self.dirty = False
            self.graph_drive_id = graph_drive_id
            self.graph_item_id = graph_item_id

            if source_url:
                self._record_history(
                    url=source_url,
                    filename=filename,
                    provider=provider,
                    sheet_count=len(parsed),
                )
            return self.get_workbook_overview()

    def _record_history(self, url: str, filename: str, provider: str, sheet_count: int) -> None:
        items = self.get_recent_links()
        items = [x for x in items if x.get("url") != url]
        items.insert(
            0,
            {
                "url": url,
                "filename": filename,
                "provider": provider,
                "sheet_count": sheet_count,
                "used_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
            },
        )
        items = items[:12]
        try:
            self.history_file.write_text(json.dumps(items, ensure_ascii=False, indent=2), encoding="utf-8")
        except OSError:
            pass

    def get_recent_links(self) -> list[dict[str, Any]]:
        if not self.history_file.exists():
            return []
        try:
            data = json.loads(self.history_file.read_text(encoding="utf-8"))
            return data if isinstance(data, list) else []
        except (OSError, json.JSONDecodeError):
            return []

    def delete_recent_link(self, url: str) -> list[dict[str, Any]]:
        items = [x for x in self.get_recent_links() if x.get("url") != url]
        try:
            self.history_file.write_text(json.dumps(items, ensure_ascii=False, indent=2), encoding="utf-8")
        except OSError:
            pass
        return items

    def get_workbook_overview(self) -> dict[str, Any]:
        with self._lock:
            sheet_summaries = [s.summary_meta() for s in self.sheets.values()]
            total_rows = sum(s["row_count"] for s in sheet_summaries)
            total_cells = sum(s["row_count"] * s["col_count"] for s in sheet_summaries)
            return {
                "loaded": bool(self.sheets),
                "filename": self.filename,
                "source_url": self.source_url,
                "provider": self.provider,
                "loaded_at": self.loaded_at,
                "dirty": self.dirty,
                "can_push_graph": bool(self.graph_drive_id and self.graph_item_id),
                "sheet_count": len(sheet_summaries),
                "total_rows": total_rows,
                "total_cells": total_cells,
                "sheets": sheet_summaries,
            }

    # --- Querying, Filtering, Sorting & Pagination ---

    def _matches_filter(self, val: Any, op: str, target: Any, target2: Any = None) -> bool:
        s_val = "" if val is None else str(val)
        s_target = "" if target is None else str(target)

        if op == "empty":
            return s_val.strip() == ""
        if op == "not_empty":
            return s_val.strip() != ""
        if op == "contains":
            return s_target.lower() in s_val.lower()
        if op == "not_contains":
            return s_target.lower() not in s_val.lower()
        if op == "in_list":
            items = [x.strip().lower() for x in re.split(r"[,،|]", s_target) if x.strip()]
            if not items:
                return True
            return s_val.strip().lower() in items
        if op == "between":
            s_t2 = "" if target2 is None else str(target2)
            n_v, n1, n2 = _to_number(val), _to_number(target), _to_number(target2)
            if n_v is not None and n1 is not None and n2 is not None:
                lo, hi = min(n1, n2), max(n1, n2)
                return lo <= n_v <= hi
            return s_target <= s_val <= s_t2
        if op == "equals":
            n1, n2 = _to_number(val), _to_number(target)
            if n1 is not None and n2 is not None:
                return abs(n1 - n2) < 1e-9
            return s_val.strip().lower() == s_target.strip().lower()
        if op == "not_equals":
            return not self._matches_filter(val, "equals", target)
        if op in ("gt", "gte", "lt", "lte"):
            n1, n2 = _to_number(val), _to_number(target)
            if n1 is not None and n2 is not None:
                if op == "gt":
                    return n1 > n2
                if op == "gte":
                    return n1 >= n2
                if op == "lt":
                    return n1 < n2
                if op == "lte":
                    return n1 <= n2
            # String/date lexical fallback
            if op == "gt":
                return s_val > s_target
            if op == "gte":
                return s_val >= s_target
            if op == "lt":
                return s_val < s_target
            if op == "lte":
                return s_val <= s_target
        return True

    def _apply_filters_and_sort(
        self,
        sheet: SheetData,
        search: str = "",
        filters: Optional[list[dict[str, Any]]] = None,
        filter_logic: str = "and",
        sort_by: Optional[str] = None,
        sort_dir: str = "asc",
    ) -> list[dict[str, Any]]:
        rows = list(sheet.rows)
        q = (search or "").strip().lower()
        if q:
            rows = [
                r
                for r in rows
                if any(q in str(v).lower() for v in r["values"].values() if v not in ("", None))
            ]

        valid_filters = [f for f in (filters or []) if f.get("column") in sheet.columns]
        if valid_filters:
            use_or = (filter_logic or "and").lower() == "or"
            filtered: list[dict[str, Any]] = []
            for r in rows:
                checks = [
                    self._matches_filter(
                        r["values"].get(f["column"]),
                        f.get("op", "contains"),
                        f.get("value", ""),
                        f.get("value2", ""),
                    )
                    for f in valid_filters
                ]
                if (any(checks) if use_or else all(checks)):
                    filtered.append(r)
            rows = filtered

        if sort_by and sort_by in sheet.columns:
            reverse = (sort_dir or "asc").lower() == "desc"

            def is_blank(r: dict[str, Any]) -> bool:
                v = r["values"].get(sort_by)
                return v is None or (isinstance(v, str) and v.strip() == "")

            def sort_key(r: dict[str, Any]) -> tuple[int, Any]:
                v = r["values"].get(sort_by)
                num = _to_number(v)
                if num is not None:
                    return (0, num)
                return (1, str(v).lower())

            # Blank / empty cells always stay LAST regardless of direction
            filled = [r for r in rows if not is_blank(r)]
            blanks = [r for r in rows if is_blank(r)]
            filled.sort(key=sort_key, reverse=reverse)
            rows = filled + blanks
        return rows

    def query_sheet(
        self,
        sheet_name: str,
        search: str = "",
        filters: Optional[list[dict[str, Any]]] = None,
        filter_logic: str = "and",
        sort_by: Optional[str] = None,
        sort_dir: str = "asc",
        page: int = 1,
        page_size: int = 50,
    ) -> dict[str, Any]:
        with self._lock:
            sheet = self._get_sheet(sheet_name)
            rows = self._apply_filters_and_sort(sheet, search, filters, filter_logic, sort_by, sort_dir)

            # Live filtered totals for numeric columns
            col_types = sheet.infer_column_types()
            filtered_totals: dict[str, dict[str, Any]] = {}
            for col in sheet.columns:
                if _is_numeric_type(col_types.get(col)):
                    nums = [_to_number(r["values"].get(col)) for r in rows]
                    valid = [n for n in nums if n is not None]
                    if valid:
                        filtered_totals[col] = {
                            "sum": round(sum(valid), 4),
                            "avg": round(sum(valid) / len(valid), 4),
                            "min": round(min(valid), 4),
                            "max": round(max(valid), 4),
                            "count": len(valid),
                        }

            total_filtered = len(rows)
            page = max(1, page)
            page_size = max(1, min(page_size, 500))
            total_pages = max(1, math.ceil(total_filtered / page_size))
            if page > total_pages:
                page = total_pages
            start = (page - 1) * page_size
            page_rows = rows[start : start + page_size]

            return {
                "sheet": sheet.summary_meta(),
                "total_rows": len(sheet.rows),
                "filtered_rows": total_filtered,
                "page": page,
                "page_size": page_size,
                "total_pages": total_pages,
                "rows": page_rows,
                "filtered_totals": filtered_totals,
            }

    # --- Row CRUD ---

    def add_row(self, sheet_name: str, values: dict[str, Any]) -> dict[str, Any]:
        with self._lock:
            sheet = self._get_sheet(sheet_name)
            sheet.push_undo()
            row_vals = {col: _coerce_input_value(values.get(col, "")) for col in sheet.columns}
            new_row = {"_id": sheet.next_id, "values": row_vals}
            sheet.next_id += 1
            sheet.rows.append(new_row)
            self.dirty = True
            return new_row

    def bulk_paste_rows(
        self,
        sheet_name: str,
        rows: list[dict[str, Any]],
        new_columns: Optional[list[str]] = None,
        replace_existing: bool = False,
    ) -> dict[str, Any]:
        with self._lock:
            sheet = self._get_sheet(sheet_name)
            added_cols: list[str] = []
            existing_set = set(sheet.columns)
            for raw_col in new_columns or []:
                clean_col = str(raw_col or "").strip()
                if not clean_col or clean_col in existing_set:
                    continue
                added_cols.append(clean_col)
                existing_set.add(clean_col)

            if not rows and not added_cols and not replace_existing:
                return {
                    "added_rows": 0,
                    "added_columns": [],
                    "sheet": sheet.summary_meta(),
                    "workbook": self.get_workbook_overview(),
                }

            sheet.push_undo()
            if added_cols:
                for col_name in added_cols:
                    sheet.columns.append(col_name)
                if not replace_existing:
                    for existing_row in sheet.rows:
                        for col_name in added_cols:
                            existing_row["values"][col_name] = ""

            if replace_existing:
                sheet.rows = []

            for raw_vals in rows:
                vals_dict = raw_vals if isinstance(raw_vals, dict) else {}
                coerced_vals = {col: _coerce_input_value(vals_dict.get(col, "")) for col in sheet.columns}
                sheet.rows.append({"_id": sheet.next_id, "values": coerced_vals})
                sheet.next_id += 1

            self.dirty = True
            return {
                "added_rows": len(rows),
                "added_columns": added_cols,
                "sheet": sheet.summary_meta(),
                "workbook": self.get_workbook_overview(),
            }

    def update_row(self, sheet_name: str, row_id: int, values: dict[str, Any]) -> dict[str, Any]:
        with self._lock:
            sheet = self._get_sheet(sheet_name)
            target = next((r for r in sheet.rows if r["_id"] == row_id), None)
            if target is None:
                raise KeyError(f"Row {row_id} not found.")
            new_vals = {col: _coerce_input_value(values[col]) for col in sheet.columns if col in values}
            if all(target["values"].get(c) == v and type(target["values"].get(c)) is type(v) for c, v in new_vals.items()):
                return target  # no-op: keep redo history intact
            sheet.push_undo()
            target["values"].update(new_vals)
            self.dirty = True
            return target

    def patch_cell(self, sheet_name: str, row_id: int, column: str, value: Any) -> dict[str, Any]:
        with self._lock:
            sheet = self._get_sheet(sheet_name)
            if column not in sheet.columns:
                raise KeyError(f"Column '{column}' not found.")
            target = next((r for r in sheet.rows if r["_id"] == row_id), None)
            if target is None:
                raise KeyError(f"Row {row_id} not found.")
            new_val = _coerce_input_value(value)
            old_val = target["values"].get(column)
            if old_val == new_val and type(old_val) is type(new_val):
                return target  # no-op: keep redo history intact
            sheet.push_undo()
            target["values"][column] = new_val
            self.dirty = True
            return target

    def duplicate_row(self, sheet_name: str, row_id: int) -> dict[str, Any]:
        with self._lock:
            sheet = self._get_sheet(sheet_name)
            idx = next((i for i, r in enumerate(sheet.rows) if r["_id"] == row_id), None)
            if idx is None:
                raise KeyError(f"Row {row_id} not found.")
            sheet.push_undo()
            cloned = {"_id": sheet.next_id, "values": copy.deepcopy(sheet.rows[idx]["values"])}
            sheet.next_id += 1
            sheet.rows.insert(idx + 1, cloned)
            self.dirty = True
            return cloned

    def delete_rows(self, sheet_name: str, row_ids: list[int]) -> int:
        with self._lock:
            sheet = self._get_sheet(sheet_name)
            id_set = set(row_ids)
            if not id_set or not any(r["_id"] in id_set for r in sheet.rows):
                return 0
            before = len(sheet.rows)
            sheet.push_undo()
            sheet.rows = [r for r in sheet.rows if r["_id"] not in id_set]
            deleted = before - len(sheet.rows)
            self.dirty = True
            return deleted

    # --- Column Operations ---

    def add_column(
        self,
        sheet_name: str,
        name: str,
        default_value: Any = "",
        formula: Optional[str] = None,
    ) -> dict[str, Any]:
        with self._lock:
            sheet = self._get_sheet(sheet_name)
            col_name = name.strip()
            if not col_name:
                raise ValueError("Column name cannot be empty.")
            if col_name in sheet.columns:
                raise ValueError(f"Column '{col_name}' already exists.")

            # Validate formula before mutating sheet
            computed_vals: list[Any] = []
            if formula and formula.strip():
                for row in sheet.rows:
                    computed_vals.append(evaluate_row_formula(formula, row["values"], sheet.columns))

            sheet.push_undo()
            sheet.columns.append(col_name)
            if formula and formula.strip():
                for row, val in zip(sheet.rows, computed_vals):
                    row["values"][col_name] = val
            else:
                coerced = _coerce_input_value(default_value)
                for row in sheet.rows:
                    row["values"][col_name] = coerced
            self.dirty = True
            return sheet.summary_meta()

    def rename_column(self, sheet_name: str, old_name: str, new_name: str) -> dict[str, Any]:
        with self._lock:
            sheet = self._get_sheet(sheet_name)
            new_clean = new_name.strip()
            if old_name not in sheet.columns:
                raise KeyError(f"Column '{old_name}' not found.")
            if not new_clean:
                raise ValueError("New column name cannot be empty.")
            if new_clean != old_name and new_clean in sheet.columns:
                raise ValueError(f"Column '{new_clean}' already exists.")
            if new_clean == old_name:
                return sheet.summary_meta()

            sheet.push_undo()
            idx = sheet.columns.index(old_name)
            sheet.columns[idx] = new_clean
            for row in sheet.rows:
                row["values"][new_clean] = row["values"].pop(old_name, "")
            if old_name in sheet.column_formats:
                sheet.column_formats[new_clean] = sheet.column_formats.pop(old_name)
            self.dirty = True
            return sheet.summary_meta()

    def delete_column(self, sheet_name: str, col_name: str) -> dict[str, Any]:
        with self._lock:
            sheet = self._get_sheet(sheet_name)
            if col_name not in sheet.columns:
                raise KeyError(f"Column '{col_name}' not found.")
            if len(sheet.columns) <= 1:
                raise ValueError("Cannot delete the last remaining column in a sheet.")
            sheet.push_undo()
            sheet.columns.remove(col_name)
            for row in sheet.rows:
                row["values"].pop(col_name, None)
            sheet.column_formats.pop(col_name, None)
            self.dirty = True
            return sheet.summary_meta()

    # --- Sheet Management Operations ---

    def _sheet_name_taken(self, name: str, ignore: Optional[str] = None) -> bool:
        """Excel sheet names are case-insensitive: 'Sales' and 'SALES' collide."""
        low = name.lower()
        return any(k.lower() == low for k in self.sheets if k != ignore)

    def create_sheet(self, name: str, columns: list[str]) -> dict[str, Any]:
        with self._lock:
            clean = validate_sheet_name(name)
            if self._sheet_name_taken(clean):
                raise ValueError(f"Sheet '{clean}' already exists.")
            cols = [c.strip() for c in columns if c and c.strip()] or ["Column 1", "Column 2"]
            # Deduplicate columns
            unique_cols = _make_unique_headers(cols, len(cols))
            self.sheets[clean] = SheetData(name=clean, columns=unique_cols, rows=[], next_id=1)
            self.dirty = True
            return self.get_workbook_overview()

    def rename_sheet(self, old_name: str, new_name: str) -> dict[str, Any]:
        with self._lock:
            if old_name not in self.sheets:
                raise KeyError(f"Sheet '{old_name}' not found.")
            clean = validate_sheet_name(new_name)
            if clean == old_name:
                return self.get_workbook_overview()
            if self._sheet_name_taken(clean, ignore=old_name):
                raise ValueError(f"Sheet '{clean}' already exists.")

            new_dict: dict[str, SheetData] = {}
            for k, v in self.sheets.items():
                if k == old_name:
                    v.name = clean
                    new_dict[clean] = v
                else:
                    new_dict[k] = v
            self.sheets = new_dict
            self.dirty = True
            return self.get_workbook_overview()

    def duplicate_sheet(self, source_name: str, new_name: Optional[str] = None) -> dict[str, Any]:
        with self._lock:
            src = self._get_sheet(source_name)
            if new_name and new_name.strip():
                candidate = validate_sheet_name(new_name)
                if self._sheet_name_taken(candidate):
                    raise ValueError(f"Sheet '{candidate}' already exists.")
            else:
                default_suffix = "(نسخة)" if _has_arabic(source_name) else "(Copy)"
                candidate = self._unique_sheet_name(f"{source_name} {default_suffix}")
            cloned = SheetData(
                name=candidate,
                columns=copy.deepcopy(src.columns),
                rows=copy.deepcopy(src.rows),
                next_id=src.next_id,
                column_formats=copy.deepcopy(src.column_formats),
                is_dashboard=src.is_dashboard,
                dashboard_payload=copy.deepcopy(src.dashboard_payload),
            )
            self.sheets[candidate] = cloned
            self.dirty = True
            return self.get_workbook_overview()

    def delete_sheet(self, sheet_name: str) -> dict[str, Any]:
        with self._lock:
            if sheet_name not in self.sheets:
                raise KeyError(f"Sheet '{sheet_name}' not found.")
            if len(self.sheets) <= 1:
                raise ValueError("Cannot delete the last remaining sheet.")
            del self.sheets[sheet_name]
            self.dirty = True
            return self.get_workbook_overview()

    # --- Data Cleaning & Bulk Operations ---

    def find_replace(
        self,
        sheet_name: str,
        find_text: str,
        replace_text: str,
        column: Optional[str] = None,
        match_case: bool = False,
    ) -> dict[str, Any]:
        with self._lock:
            sheet = self._get_sheet(sheet_name)
            if not find_text:
                raise ValueError("Find text cannot be empty.")
            target_cols = [column] if (column and column in sheet.columns) else sheet.columns
            flags = 0 if match_case else re.IGNORECASE
            pattern = re.compile(re.escape(find_text), flags)

            replacement = "" if replace_text is None else str(replace_text)
            replaced_cells = 0
            snap = sheet.snapshot()
            for row in sheet.rows:
                for col in target_cols:
                    val = row["values"].get(col)
                    if val in ("", None):
                        continue
                    s = str(val)
                    # Literal replacement: a function avoids re's template processing of "\1", "\g<0>", "\\"
                    new_s, count = pattern.subn(lambda _m: replacement, s)
                    if count > 0:
                        row["values"][col] = _coerce_input_value(new_s)
                        replaced_cells += 1
            if replaced_cells > 0:
                sheet.push_undo(snap)
                self.dirty = True
            return {"replaced_cells": replaced_cells}

    def remove_duplicates(self, sheet_name: str, subset_columns: Optional[list[str]] = None) -> dict[str, Any]:
        with self._lock:
            sheet = self._get_sheet(sheet_name)
            cols = [c for c in (subset_columns or sheet.columns) if c in sheet.columns]
            if not cols:
                cols = sheet.columns
            seen: set[tuple[str, ...]] = set()
            unique_rows: list[dict[str, Any]] = []
            for row in sheet.rows:
                key = tuple(str(row["values"].get(c, "")).strip().lower() for c in cols)
                if key not in seen:
                    seen.add(key)
                    unique_rows.append(row)
            removed = len(sheet.rows) - len(unique_rows)
            if removed > 0:
                sheet.push_undo()
                sheet.rows = unique_rows
                self.dirty = True
            return {"removed_rows": removed, "remaining_rows": len(sheet.rows)}

    def trim_whitespace(self, sheet_name: str) -> dict[str, Any]:
        with self._lock:
            sheet = self._get_sheet(sheet_name)
            changed = 0
            snap = sheet.snapshot()
            for row in sheet.rows:
                for col in sheet.columns:
                    val = row["values"].get(col)
                    if isinstance(val, str):
                        cleaned = re.sub(r"\s+", " ", val).strip()
                        if cleaned != val:
                            row["values"][col] = cleaned
                            changed += 1
            if changed > 0:
                sheet.push_undo(snap)
                self.dirty = True
            return {"cleaned_cells": changed}

    def fill_empty(self, sheet_name: str, column: str, fill_value: Any) -> dict[str, Any]:
        with self._lock:
            sheet = self._get_sheet(sheet_name)
            if column not in sheet.columns:
                raise KeyError(f"Column '{column}' not found.")
            coerced = _coerce_input_value(fill_value)
            if coerced in ("", None) or not any(row["values"].get(column) in ("", None) for row in sheet.rows):
                return {"filled_cells": 0}
            filled = 0
            sheet.push_undo()
            for row in sheet.rows:
                if row["values"].get(column) in ("", None):
                    row["values"][column] = coerced
                    filled += 1
            self.dirty = True
            return {"filled_cells": filled}

    # --- Undo / Redo ---

    def undo(self, sheet_name: str) -> dict[str, Any]:
        with self._lock:
            sheet = self._get_sheet(sheet_name)
            ok = sheet.undo()
            if ok:
                self.dirty = True
            return {"undone": ok, "sheet": sheet.summary_meta()}

    def redo(self, sheet_name: str) -> dict[str, Any]:
        with self._lock:
            sheet = self._get_sheet(sheet_name)
            ok = sheet.redo()
            if ok:
                self.dirty = True
            return {"redone": ok, "sheet": sheet.summary_meta()}

    # --- Analytics & Column Profiling ---

    def get_sheet_analytics(self, sheet_name: str) -> dict[str, Any]:
        with self._lock:
            sheet = self._get_sheet(sheet_name)
            col_types = sheet.infer_column_types()
            total_rows = len(sheet.rows)
            profiles: list[dict[str, Any]] = []
            kpis: list[dict[str, Any]] = []

            total_cells = total_rows * len(sheet.columns)
            filled_cells = 0

            for col in sheet.columns:
                vals = [r["values"].get(col) for r in sheet.rows]
                non_empty = [v for v in vals if v not in ("", None)]
                filled_cells += len(non_empty)
                empty_cnt = total_rows - len(non_empty)
                completeness = round((len(non_empty) / total_rows) * 100, 1) if total_rows else 0.0

                freq: dict[str, int] = {}
                for v in non_empty:
                    k = str(v)
                    freq[k] = freq.get(k, 0) + 1
                top_values = [
                    {"value": k, "count": c}
                    for k, c in sorted(freq.items(), key=lambda x: (-x[1], x[0]))[:5]
                ]

                ctype = col_types.get(col, "text")
                profile: dict[str, Any] = {
                    "column": col,
                    "type": ctype,
                    "non_empty": len(non_empty),
                    "empty": empty_cnt,
                    "completeness_pct": completeness,
                    "unique_count": len(freq),
                    "top_values": top_values,
                    "sum": None,
                    "avg": None,
                    "min": None,
                    "max": None,
                    "median": None,
                }

                if _is_numeric_type(ctype):
                    nums = [n for n in (_to_number(v) for v in non_empty) if n is not None]
                    if nums:
                        s_val = round(sum(nums), 4)
                        avg_val = round(sum(nums) / len(nums), 4)
                        min_val = round(min(nums), 4)
                        max_val = round(max(nums), 4)
                        med_val = round(statistics.median(nums), 4)
                        profile.update(
                            {
                                "sum": s_val,
                                "avg": avg_val,
                                "min": min_val,
                                "max": max_val,
                                "median": med_val,
                            }
                        )
                        # Summing percentages / rates / discounts is meaningless -> headline AVG
                        rate = is_rate_column(col, sheet.column_formats.get(col))
                        kpis.append(
                            {
                                "column": col,
                                "sum": s_val,
                                "avg": avg_val,
                                "min": min_val,
                                "max": max_val,
                                "count": len(nums),
                                "is_rate": rate,
                                "agg": "avg" if rate else "sum",
                                "value": avg_val if rate else s_val,
                                "format": copy.deepcopy(sheet.column_formats.get(col)),
                            }
                        )

                profiles.append(profile)

            # Additive metrics first, averaged rate columns after them
            kpis.sort(key=lambda k: 1 if k["is_rate"] else 0)
            completeness_overall = round((filled_cells / total_cells) * 100, 1) if total_cells else 100.0
            return {
                "sheet_name": sheet.name,
                "row_count": total_rows,
                "col_count": len(sheet.columns),
                "completeness_pct": completeness_overall,
                "kpis": kpis,
                "profiles": profiles,
            }

    # --- Pivot / Group-By & Chart Data ---

    def compute_pivot(
        self,
        sheet_name: str,
        group_by: str,
        value_col: Optional[str] = None,
        agg: str = "count",
        limit: int = 25,
    ) -> dict[str, Any]:
        with self._lock:
            sheet = self._get_sheet(sheet_name)
            if group_by not in sheet.columns:
                raise KeyError(f"Group-by column '{group_by}' not found.")
            agg_op = agg.lower()
            if agg_op not in ("count", "sum", "avg", "min", "max"):
                raise ValueError(f"Unsupported aggregation: {agg}")
            if agg_op != "count" and (not value_col or value_col not in sheet.columns):
                raise ValueError("Please select a numeric value column for this aggregation.")

            buckets: dict[str, list[float]] = {}
            counts: dict[str, int] = {}

            for row in sheet.rows:
                raw_key = row["values"].get(group_by)
                key = str(raw_key).strip() if raw_key not in ("", None) else "(فارغ / Empty)"
                counts[key] = counts.get(key, 0) + 1
                if agg_op != "count" and value_col:
                    num = _to_number(row["values"].get(value_col))
                    if num is not None:
                        buckets.setdefault(key, []).append(num)
                    else:
                        buckets.setdefault(key, [])

            items: list[dict[str, Any]] = []
            for key, cnt in counts.items():
                if agg_op == "count":
                    val = float(cnt)
                else:
                    nums = buckets.get(key, [])
                    if not nums:
                        val = 0.0
                    elif agg_op == "sum":
                        val = sum(nums)
                    elif agg_op == "avg":
                        val = sum(nums) / len(nums)
                    elif agg_op == "min":
                        val = min(nums)
                    elif agg_op == "max":
                        val = max(nums)
                    else:
                        val = 0.0
                items.append(
                    {
                        "label": key,
                        "value": round(val, 4),
                        "row_count": cnt,
                    }
                )

            items.sort(key=lambda x: (-x["value"], x["label"]))

            # Grand total and shares are computed across ALL groups BEFORE truncating to `limit`
            grand_total = sum(x["value"] for x in items) if agg_op in ("count", "sum") else None
            for it in items:
                if grand_total and grand_total != 0:
                    it["share_pct"] = round((it["value"] / grand_total) * 100, 1)
                else:
                    it["share_pct"] = None
            if limit and limit > 0:
                items = items[:limit]

            return {
                "sheet_name": sheet.name,
                "group_by": group_by,
                "value_col": value_col,
                "agg": agg_op,
                "total_groups": len(counts),
                "grand_total": round(grand_total, 4) if grand_total is not None else None,
                "items": items,
            }

    # --- Smart Cross-Sheet Operations (Lookup, Filter-to-Sheet, Compare, Rollup, Split/Combine) ---

    def _unique_sheet_name(self, base_name: str) -> str:
        """Excel-safe (<= 31 chars, no []:*?/\\) name, unique case-insensitively in the workbook."""
        clean = sanitize_sheet_name(base_name or "Sheet") or "Sheet"
        if clean.lower() == "history":
            clean = f"{clean}_1"
        candidate = clean
        idx = 2
        while self._sheet_name_taken(candidate):
            suffix = f"_{idx}"
            candidate = f"{clean[: MAX_SHEET_NAME_LEN - len(suffix)].rstrip()}{suffix}"
            idx += 1
        return candidate

    @staticmethod
    def _norm_key(val: Any) -> str:
        if val is None or val == "":
            return ""
        num = _to_number(val)
        if num is not None and float(num).is_integer():
            return str(int(num))
        return str(val).strip().lower()

    def smart_lookup(
        self,
        source_sheet: str,
        source_key: str,
        target_sheet: str,
        target_key: str,
        pull_columns: list[str],
        not_found_value: Any = "",
        mode: str = "new_sheet",
        new_sheet_name: Optional[str] = None,
        match_strategy: str = "first",
    ) -> dict[str, Any]:
        with self._lock:
            src = self._get_sheet(source_sheet)
            tgt = self._get_sheet(target_sheet)
            if source_key not in src.columns:
                raise KeyError(f"Key '{source_key}' not found in '{source_sheet}'.")
            if target_key not in tgt.columns:
                raise KeyError(f"Key '{target_key}' not found in '{target_sheet}'.")
            cols_to_pull = [c for c in pull_columns if c in tgt.columns]
            if not cols_to_pull:
                raise ValueError("Select at least one column to pull from the lookup sheet.")

            # Build normalized lookup index (first or last match, like XLOOKUP search mode)
            use_last = (match_strategy or "first").lower() == "last"
            lookup_map: dict[str, dict[str, Any]] = {}
            for r in tgt.rows:
                k = self._norm_key(r["values"].get(target_key))
                if k and (use_last or k not in lookup_map):
                    lookup_map[k] = r["values"]

            fallback = _coerce_input_value(not_found_value)

            # Disambiguate pulled column names against source columns
            out_col_mapping: list[tuple[str, str]] = []
            existing_names = set(src.columns)
            for col in cols_to_pull:
                out_name = col if col not in existing_names else f"{col} ({tgt.name})"
                suffix = 2
                while out_name in existing_names:
                    out_name = f"{col} ({tgt.name} {suffix})"
                    suffix += 1
                existing_names.add(out_name)
                out_col_mapping.append((col, out_name))

            matched = 0
            unmatched = 0

            if mode == "in_place":
                src.push_undo()
                for _, out_name in out_col_mapping:
                    src.columns.append(out_name)
                for row in src.rows:
                    k = self._norm_key(row["values"].get(source_key))
                    hit = lookup_map.get(k) if k else None
                    if hit is not None:
                        matched += 1
                        for orig_col, out_name in out_col_mapping:
                            row["values"][out_name] = hit.get(orig_col, fallback)
                    else:
                        unmatched += 1
                        for _, out_name in out_col_mapping:
                            row["values"][out_name] = fallback
                self.dirty = True
                result_name = src.name
            else:
                created_name = self._unique_sheet_name(new_sheet_name or f"{src.name} + {tgt.name}")
                merged_cols = list(src.columns) + [out_n for _, out_n in out_col_mapping]
                merged_rows: list[dict[str, Any]] = []
                next_id = 1
                for row in src.rows:
                    vals = copy.deepcopy(row["values"])
                    k = self._norm_key(vals.get(source_key))
                    hit = lookup_map.get(k) if k else None
                    if hit is not None:
                        matched += 1
                        for orig_col, out_name in out_col_mapping:
                            vals[out_name] = hit.get(orig_col, fallback)
                    else:
                        unmatched += 1
                        for _, out_name in out_col_mapping:
                            vals[out_name] = fallback
                    merged_rows.append({"_id": next_id, "values": vals})
                    next_id += 1
                self.sheets[created_name] = SheetData(
                    name=created_name,
                    columns=merged_cols,
                    rows=merged_rows,
                    next_id=next_id,
                )
                self.dirty = True
                result_name = created_name

            return {
                "target_sheet_name": result_name,
                "matched_rows": matched,
                "unmatched_rows": unmatched,
                "total_rows": matched + unmatched,
                "added_columns": [out_n for _, out_n in out_col_mapping],
                "workbook": self.get_workbook_overview(),
            }

    def extract_filtered_sheet(
        self,
        source_sheet: str,
        search: str = "",
        filters: Optional[list[dict[str, Any]]] = None,
        filter_logic: str = "and",
        columns: Optional[list[str]] = None,
        sort_by: Optional[str] = None,
        sort_dir: str = "asc",
        new_sheet_name: Optional[str] = None,
    ) -> dict[str, Any]:
        with self._lock:
            src = self._get_sheet(source_sheet)
            matched_rows = self._apply_filters_and_sort(src, search, filters, filter_logic, sort_by, sort_dir)
            selected_cols = [c for c in (columns or src.columns) if c in src.columns] or list(src.columns)
            created_name = self._unique_sheet_name(new_sheet_name or f"تصفية_{src.name}")

            out_rows: list[dict[str, Any]] = []
            for idx, r in enumerate(matched_rows, start=1):
                out_rows.append({"_id": idx, "values": {c: copy.deepcopy(r["values"].get(c, "")) for c in selected_cols}})

            self.sheets[created_name] = SheetData(
                name=created_name,
                columns=selected_cols,
                rows=out_rows,
                next_id=len(out_rows) + 1,
                column_formats={c: copy.deepcopy(f) for c, f in src.column_formats.items() if c in selected_cols},
            )
            self.dirty = True
            return {
                "new_sheet_name": created_name,
                "extracted_rows": len(out_rows),
                "total_source_rows": len(src.rows),
                "workbook": self.get_workbook_overview(),
            }

    def compare_sheets(
        self,
        sheet_a: str,
        key_a: str,
        sheet_b: str,
        key_b: str,
        val_a: Optional[str] = None,
        val_b: Optional[str] = None,
        only_differences: bool = False,
        new_sheet_name: Optional[str] = None,
        tolerance: float = 0.0,
    ) -> dict[str, Any]:
        with self._lock:
            sa = self._get_sheet(sheet_a)
            sb = self._get_sheet(sheet_b)
            if key_a not in sa.columns:
                raise KeyError(f"Column '{key_a}' not found in '{sheet_a}'.")
            if key_b not in sb.columns:
                raise KeyError(f"Column '{key_b}' not found in '{sheet_b}'.")

            use_ar = _has_arabic(sheet_a) or _has_arabic(sheet_b) or _has_arabic(key_a)

            map_a: dict[str, dict[str, Any]] = {}
            order_keys: list[str] = []
            raw_display_key: dict[str, Any] = {}

            for r in sa.rows:
                raw_k = r["values"].get(key_a)
                nk = self._norm_key(raw_k)
                if nk and nk not in map_a:
                    map_a[nk] = r["values"]
                    raw_display_key[nk] = raw_k
                    order_keys.append(nk)

            map_b: dict[str, dict[str, Any]] = {}
            for r in sb.rows:
                raw_k = r["values"].get(key_b)
                nk = self._norm_key(raw_k)
                if nk and nk not in map_b:
                    map_b[nk] = r["values"]
                    if nk not in raw_display_key:
                        raw_display_key[nk] = raw_k
                        order_keys.append(nk)

            has_vals = bool(val_a and val_a in sa.columns and val_b and val_b in sb.columns)
            col_key = key_a if key_a == key_b else f"{key_a} / {key_b}"
            col_status = "نتيجة المطابقة" if use_ar else "Match Status"
            col_va = f"{val_a} ({sa.name})" if has_vals else None
            col_vb = f"{val_b} ({sb.name})" if has_vals else None
            col_diff = "الفرق (Δ)" if use_ar else "Difference (Δ)"

            out_cols = [col_key, col_status]
            if has_vals and col_va and col_vb:
                if col_va == col_vb:
                    col_vb = f"{col_vb} [2]"
                out_cols.extend([col_va, col_vb, col_diff])

            exact_cnt = 0
            mismatch_cnt = 0
            only_a_cnt = 0
            only_b_cnt = 0
            out_rows: list[dict[str, Any]] = []
            next_id = 1

            for nk in order_keys:
                in_a = nk in map_a
                in_b = nk in map_b
                va = map_a[nk].get(val_a, "") if (in_a and has_vals and val_a) else ""
                vb = map_b[nk].get(val_b, "") if (in_b and has_vals and val_b) else ""
                diff_val: Any = ""

                if in_a and in_b:
                    if has_vals:
                        na, nb = _to_number(va), _to_number(vb)
                        eps = max(float(tolerance or 0.0), 1e-9)
                        if na is not None and nb is not None:
                            d = round(na - nb, 4)
                            is_same = abs(d) <= eps
                            diff_val = 0 if abs(d) < 1e-9 else d
                        else:
                            is_same = str(va).strip().lower() == str(vb).strip().lower()
                            diff_val = "" if is_same else f"{va} ≠ {vb}"
                    else:
                        is_same = True

                    if is_same:
                        exact_cnt += 1
                        if only_differences:
                            continue
                        status_txt = "متطابق" if use_ar else "Matched"
                    else:
                        mismatch_cnt += 1
                        status_txt = "اختلاف في القيمة" if use_ar else "Value Mismatch"
                elif in_a:
                    only_a_cnt += 1
                    status_txt = f"موجود في ({sa.name}) فقط" if use_ar else f"Only in {sa.name}"
                else:
                    only_b_cnt += 1
                    status_txt = f"موجود في ({sb.name}) فقط" if use_ar else f"Only in {sb.name}"

                row_dict: dict[str, Any] = {
                    col_key: raw_display_key[nk],
                    col_status: status_txt,
                }
                if has_vals and col_va and col_vb:
                    row_dict[col_va] = va
                    row_dict[col_vb] = vb
                    row_dict[col_diff] = diff_val

                out_rows.append({"_id": next_id, "values": row_dict})
                next_id += 1

            default_title = f"مطابقة_{sa.name}_{sb.name}" if use_ar else f"Compare_{sa.name}_{sb.name}"
            created_name = self._unique_sheet_name(new_sheet_name or default_title)
            self.sheets[created_name] = SheetData(
                name=created_name,
                columns=out_cols,
                rows=out_rows,
                next_id=next_id,
            )
            self.dirty = True
            return {
                "new_sheet_name": created_name,
                "exact_matches": exact_cnt,
                "mismatches": mismatch_cnt,
                "only_in_a": only_a_cnt,
                "only_in_b": only_b_cnt,
                "total_compared": exact_cnt + mismatch_cnt + only_a_cnt + only_b_cnt,
                "workbook": self.get_workbook_overview(),
            }

    def conditional_rollup(
        self,
        source_sheet: str,
        source_key: str,
        detail_sheet: str,
        detail_key: str,
        agg: str = "sum",
        value_col: Optional[str] = None,
        condition_col: Optional[str] = None,
        condition_op: str = "equals",
        condition_val: Any = "",
        result_col_name: Optional[str] = None,
        mode: str = "in_place",
        new_sheet_name: Optional[str] = None,
    ) -> dict[str, Any]:
        with self._lock:
            src = self._get_sheet(source_sheet)
            det = self._get_sheet(detail_sheet)
            if source_key not in src.columns:
                raise KeyError(f"Column '{source_key}' not found in '{source_sheet}'.")
            if detail_key not in det.columns:
                raise KeyError(f"Column '{detail_key}' not found in '{detail_sheet}'.")
            agg_op = agg.lower()
            if agg_op not in ("sum", "count", "avg", "min", "max"):
                raise ValueError(f"Unsupported aggregation: {agg}")
            if agg_op != "count" and (not value_col or value_col not in det.columns):
                raise ValueError("Select a numeric value column for this rollup.")

            buckets: dict[str, list[float]] = {}
            counts: dict[str, int] = {}

            cond_op = (condition_op or "equals").lower()
            has_condition = bool(
                condition_col
                and condition_col in det.columns
                and (
                    cond_op in ("empty", "not_empty")
                    or (condition_val is not None and str(condition_val).strip() != "")
                )
            )
            for r in det.rows:
                if has_condition:
                    if not self._matches_filter(r["values"].get(condition_col), cond_op, condition_val):
                        continue
                nk = self._norm_key(r["values"].get(detail_key))
                if not nk:
                    continue
                counts[nk] = counts.get(nk, 0) + 1
                if agg_op != "count" and value_col:
                    num = _to_number(r["values"].get(value_col))
                    if num is not None:
                        buckets.setdefault(nk, []).append(num)

            base_col = (result_col_name or f"{agg_op.upper()}({value_col or detail_sheet})").strip()
            existing = set(src.columns)
            out_col = base_col
            i = 2
            while out_col in existing:
                out_col = f"{base_col} ({i})"
                i += 1

            def calc_for_key(nk: str) -> Any:
                if not nk or nk not in counts:
                    return 0
                if agg_op == "count":
                    return counts[nk]
                nums = buckets.get(nk, [])
                if not nums:
                    return 0
                if agg_op == "sum":
                    val = sum(nums)
                elif agg_op == "avg":
                    val = sum(nums) / len(nums)
                elif agg_op == "min":
                    val = min(nums)
                else:
                    val = max(nums)
                return int(val) if float(val).is_integer() else round(val, 2)

            if mode == "new_sheet":
                created_name = self._unique_sheet_name(new_sheet_name or f"ملخص_{src.name}")
                new_cols = list(src.columns) + [out_col]
                new_rows: list[dict[str, Any]] = []
                for idx, row in enumerate(src.rows, start=1):
                    vals = copy.deepcopy(row["values"])
                    vals[out_col] = calc_for_key(self._norm_key(vals.get(source_key)))
                    new_rows.append({"_id": idx, "values": vals})
                self.sheets[created_name] = SheetData(
                    name=created_name,
                    columns=new_cols,
                    rows=new_rows,
                    next_id=len(new_rows) + 1,
                )
                self.dirty = True
                target_name = created_name
            else:
                src.push_undo()
                src.columns.append(out_col)
                for row in src.rows:
                    row["values"][out_col] = calc_for_key(self._norm_key(row["values"].get(source_key)))
                self.dirty = True
                target_name = src.name

            return {
                "target_sheet_name": target_name,
                "result_column": out_col,
                "workbook": self.get_workbook_overview(),
            }

    def transform_columns(
        self,
        sheet_name: str,
        action: str,
        column: Optional[str] = None,
        delimiter: str = " ",
        columns: Optional[list[str]] = None,
        separator: str = " - ",
        new_column_name: Optional[str] = None,
    ) -> dict[str, Any]:
        with self._lock:
            sheet = self._get_sheet(sheet_name)
            act = action.lower()
            if act == "split":
                if not column or column not in sheet.columns:
                    raise KeyError("Select a valid column to split.")
                delim = delimiter if delimiter != "" else " "
                split_parts = [str(r["values"].get(column, "")).split(delim) for r in sheet.rows]
                max_parts = min(max((len(p) for p in split_parts), default=2), 6)
                max_parts = max(max_parts, 2)

                sheet.push_undo()
                new_cols: list[str] = []
                for idx in range(1, max_parts + 1):
                    cand = f"{column} ({idx})"
                    s_i = 2
                    while cand in sheet.columns:
                        cand = f"{column} ({idx}_{s_i})"
                        s_i += 1
                    sheet.columns.append(cand)
                    new_cols.append(cand)

                for row, parts in zip(sheet.rows, split_parts):
                    for idx, c_name in enumerate(new_cols):
                        row["values"][c_name] = _coerce_input_value(parts[idx].strip() if idx < len(parts) else "")
                self.dirty = True
                return {"added_columns": new_cols, "workbook": self.get_workbook_overview()}

            if act == "combine":
                cols = [c for c in (columns or []) if c in sheet.columns]
                if len(cols) < 2:
                    raise ValueError("Select at least 2 columns to combine.")
                base_name = (new_column_name or " + ".join(cols)).strip() or " + ".join(cols)
                out_name = base_name
                dup_idx = 2
                while out_name in sheet.columns:
                    out_name = f"{base_name} ({dup_idx})"
                    dup_idx += 1
                sheet.push_undo()
                sheet.columns.append(out_name)
                for row in sheet.rows:
                    vals = [str(row["values"].get(c, "")).strip() for c in cols if str(row["values"].get(c, "")).strip()]
                    row["values"][out_name] = separator.join(vals)
                self.dirty = True
                return {"added_columns": [out_name], "workbook": self.get_workbook_overview()}

            raise ValueError(f"Unsupported column transform action: {action}")

    def append_sheets(
        self,
        sheet_names: list[str],
        include_source_col: bool = True,
        source_col_name: Optional[str] = None,
        align_mode: str = "union",
        new_sheet_name: Optional[str] = None,
    ) -> dict[str, Any]:
        """Vertically stack multiple sheets into one unified master sheet (Power Query Append)."""
        with self._lock:
            selected = [self._get_sheet(name) for name in sheet_names if name in self.sheets]
            if len(selected) < 2:
                raise ValueError("Select at least 2 sheets to append/stack.")

            use_ar = any(_has_arabic(s.name) for s in selected)
            src_col = (source_col_name or ("مصدر الشيت" if use_ar else "Source Sheet")).strip()

            if (align_mode or "union").lower() == "intersection":
                shared = set(selected[0].columns)
                for s in selected[1:]:
                    shared &= set(s.columns)
                merged_cols = [c for c in selected[0].columns if c in shared]
                if not merged_cols:
                    raise ValueError("Selected sheets have no common columns in intersection mode.")
            else:
                merged_cols = []
                seen_cols: set[str] = set()
                for s in selected:
                    for c in s.columns:
                        if c not in seen_cols:
                            seen_cols.add(c)
                            merged_cols.append(c)

            final_cols = list(merged_cols)
            if include_source_col:
                cand_src = src_col
                idx = 2
                while cand_src in final_cols:
                    cand_src = f"{src_col} ({idx})"
                    idx += 1
                src_col = cand_src
                final_cols = [src_col] + final_cols

            out_rows: list[dict[str, Any]] = []
            next_id = 1
            for s in selected:
                for row in s.rows:
                    vals = {c: copy.deepcopy(row["values"].get(c, "")) for c in merged_cols}
                    if include_source_col:
                        vals[src_col] = s.name
                    out_rows.append({"_id": next_id, "values": vals})
                    next_id += 1

            default_name = "دمج_الشيتات" if use_ar else "Appended_Sheets"
            created_name = self._unique_sheet_name(new_sheet_name or default_name)
            self.sheets[created_name] = SheetData(
                name=created_name,
                columns=final_cols,
                rows=out_rows,
                next_id=next_id,
            )
            self.dirty = True
            return {
                "new_sheet_name": created_name,
                "total_rows": len(out_rows),
                "merged_sheets_count": len(selected),
                "columns_count": len(final_cols),
                "workbook": self.get_workbook_overview(),
            }

    def split_sheet_by_column(
        self,
        sheet_name: str,
        group_col: str,
        max_sheets: int = 20,
        prefix: Optional[str] = None,
        include_empty: bool = False,
    ) -> dict[str, Any]:
        """Split a master sheet into separate sheets — one per unique value in group_col."""
        with self._lock:
            src = self._get_sheet(sheet_name)
            if group_col not in src.columns:
                raise KeyError(f"Column '{group_col}' not found in '{sheet_name}'.")

            use_ar = _has_arabic(src.name) or _has_arabic(group_col)
            limit = max(1, min(int(max_sheets or 20), 40))

            groups: dict[str, list[dict[str, Any]]] = {}
            group_order: list[str] = []
            empty_label = "فارغ" if use_ar else "Empty"

            for row in src.rows:
                raw = row["values"].get(group_col)
                key_str = str(raw).strip() if raw not in ("", None) else ""
                if not key_str:
                    if not include_empty:
                        continue
                    key_str = empty_label
                if key_str not in groups:
                    groups[key_str] = []
                    group_order.append(key_str)
                groups[key_str].append(row)

            if not group_order:
                raise ValueError("No non-empty groups found in the selected column.")

            clean_prefix = (prefix or "").strip()
            created_names: list[str] = []
            for key_str in group_order[:limit]:
                base = f"{clean_prefix}_{key_str}" if clean_prefix else key_str
                s_name = self._unique_sheet_name(base)
                rows_copy = [
                    {"_id": idx, "values": copy.deepcopy(r["values"])}
                    for idx, r in enumerate(groups[key_str], start=1)
                ]
                self.sheets[s_name] = SheetData(
                    name=s_name,
                    columns=list(src.columns),
                    rows=rows_copy,
                    next_id=len(rows_copy) + 1,
                    column_formats=copy.deepcopy(src.column_formats),
                )
                created_names.append(s_name)

            self.dirty = True
            return {
                "created_sheets": created_names,
                "total_created": len(created_names),
                "skipped_groups": max(0, len(group_order) - limit),
                "workbook": self.get_workbook_overview(),
            }

    def conditional_rules_column(
        self,
        sheet_name: str,
        result_col_name: str,
        rules: list[dict[str, Any]],
        default_value: Any = "",
        mode: str = "in_place",
        new_sheet_name: Optional[str] = None,
    ) -> dict[str, Any]:
        """Visual IF / IFS rule engine: assign labels/values based on ordered conditions."""
        with self._lock:
            src = self._get_sheet(sheet_name)
            valid_rules = [
                r for r in (rules or [])
                if r.get("column") in src.columns and str(r.get("label", "")).strip() != ""
            ]
            if not valid_rules:
                raise ValueError("Define at least one valid rule with a column and output label.")

            use_ar = _has_arabic(src.name)
            base_col = (result_col_name or ("التصنيف الذكي" if use_ar else "Smart Category")).strip()
            out_col = base_col
            idx = 2
            while out_col in src.columns:
                out_col = f"{base_col} ({idx})"
                idx += 1

            fallback = _coerce_input_value(default_value)
            matched_cnt = 0
            fallback_cnt = 0

            def eval_row(row_vals: dict[str, Any]) -> Any:
                nonlocal matched_cnt, fallback_cnt
                for rule in valid_rules:
                    col = rule["column"]
                    op = rule.get("op", "equals")
                    val = rule.get("value", "")
                    val2 = rule.get("value2", "")
                    if self._matches_filter(row_vals.get(col), op, val, val2):
                        matched_cnt += 1
                        return _coerce_input_value(rule.get("label", ""))
                fallback_cnt += 1
                return fallback

            if mode == "new_sheet":
                default_sheet = f"تصنيف_{src.name}" if use_ar else f"Tagged_{src.name}"
                target_name = self._unique_sheet_name(new_sheet_name or default_sheet)
                new_cols = list(src.columns) + [out_col]
                new_rows: list[dict[str, Any]] = []
                for r_idx, row in enumerate(src.rows, start=1):
                    vals = copy.deepcopy(row["values"])
                    vals[out_col] = eval_row(vals)
                    new_rows.append({"_id": r_idx, "values": vals})
                self.sheets[target_name] = SheetData(
                    name=target_name,
                    columns=new_cols,
                    rows=new_rows,
                    next_id=len(new_rows) + 1,
                )
            else:
                src.push_undo()
                src.columns.append(out_col)
                for row in src.rows:
                    row["values"][out_col] = eval_row(row["values"])
                target_name = src.name

            self.dirty = True
            return {
                "target_sheet_name": target_name,
                "result_column": out_col,
                "matched_rows": matched_cnt,
                "fallback_rows": fallback_cnt,
                "workbook": self.get_workbook_overview(),
            }

    # --- Column Data Type & Display Format ---

    def get_sheet(self, sheet_name: str) -> SheetData:
        with self._lock:
            return self._get_sheet(sheet_name)

    def preview_column_format(
        self,
        sheet_name: str,
        column: str,
        format_spec: dict[str, Any],
        convert_values: bool = True,
        on_error: str = "keep",
        default_value: Any = "",
        lang: str = "en",
    ) -> dict[str, Any]:
        from backend.column_formats import preview_column_format

        with self._lock:
            sheet = self._get_sheet(sheet_name)
            return preview_column_format(sheet, column, format_spec, convert_values, on_error, default_value, lang)

    def apply_column_formats(self, sheet_name: str, items: list[dict[str, Any]]) -> dict[str, Any]:
        """Apply one or many {column, format, convert_values, on_error, default_value} as ONE undo step."""
        from backend.column_formats import apply_column_format, normalize_format_spec

        with self._lock:
            sheet = self._get_sheet(sheet_name)
            if not items:
                raise ValueError("Provide a column and a format to apply.")
            for it in items:  # validate everything before mutating
                if it.get("column") not in sheet.columns:
                    raise KeyError(f"Column '{it.get('column')}' not found.")
                normalize_format_spec(it.get("format"))
            snap = sheet.snapshot()
            results = [
                apply_column_format(
                    sheet,
                    it["column"],
                    it["format"],
                    bool(it.get("convert_values", True)),
                    str(it.get("on_error") or "keep"),
                    it.get("default_value", ""),
                )
                for it in items
            ]
            changed = snap["rows"] != sheet.rows or snap["column_formats"] != sheet.column_formats
            if changed:
                sheet.push_undo(snap)
                self.dirty = True
            first = results[0]
            return {
                "column": first["column"],
                "format": first["format"],
                "converted_count": sum(r["converted_count"] for r in results),
                "failed_count": sum(r["failed_count"] for r in results),
                "results": results,
                "sheet": sheet.summary_meta(),
                "workbook": self.get_workbook_overview(),
            }

    # --- Export Helpers ---

    @staticmethod
    def _safe_unique_title(wb: openpyxl.Workbook, name: str, used: set[str]) -> str:
        base = sanitize_sheet_name(name) or "Sheet"
        candidate = base
        idx = 2
        while candidate.lower() in used:
            suffix = f"_{idx}"
            candidate = f"{base[: MAX_SHEET_NAME_LEN - len(suffix)]}{suffix}"
            idx += 1
        used.add(candidate.lower())
        return candidate

    def _write_styled_sheet(
        self,
        wb: openpyxl.Workbook,
        sheet: SheetData,
        is_first: bool,
        used_titles: Optional[set[str]] = None,
    ) -> None:
        ws = wb.active if is_first else wb.create_sheet()
        # Excel sheet title max 31 chars, no []:*?/\ and unique (case-insensitive) within the file
        ws.title = self._safe_unique_title(wb, sheet.name, used_titles if used_titles is not None else set())

        if sheet.is_dashboard and sheet.dashboard_payload:
            from backend.dashboard_export import write_dashboard_worksheet

            write_dashboard_worksheet(ws, sheet)
            return

        from backend.column_formats import excel_cell_value, get_excel_num_fmt

        # Detect RTL if Arabic is prominent in headers
        if any(_has_arabic(c) for c in sheet.columns):
            ws.views.sheetView[0].rightToLeft = True

        header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
        header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
        thin_side = Side(style="thin", color="E2E8F0")
        cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

        # Write headers
        for c_idx, col_name in enumerate(sheet.columns, start=1):
            cell = ws.cell(row=1, column=c_idx)
            set_literal_cell_value(cell, col_name)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = cell_border
        ws.row_dimensions[1].height = 26

        col_specs = [sheet.column_formats.get(c) for c in sheet.columns]
        col_numfmts = [get_excel_num_fmt(spec) if spec else None for spec in col_specs]

        # Write rows (native typed values + real Excel number formats; untrusted strings stay literal)
        for r_idx, row in enumerate(sheet.rows, start=2):
            for c_idx, col_name in enumerate(sheet.columns, start=1):
                val = row["values"].get(col_name, "")
                spec = col_specs[c_idx - 1]
                cell = ws.cell(row=r_idx, column=c_idx)
                out_val = excel_cell_value(val, spec) if spec else val
                set_literal_cell_value(cell, out_val)
                num_fmt = col_numfmts[c_idx - 1]
                if num_fmt and num_fmt != "General" and out_val not in ("", None) and not isinstance(out_val, str):
                    cell.number_format = num_fmt
                elif spec and spec.get("type") == "text":
                    cell.number_format = "@"
                cell.border = cell_border
                if r_idx % 2 == 1:
                    cell.fill = zebra_fill

        # Auto-fit column widths
        for c_idx, col_name in enumerate(sheet.columns, start=1):
            max_len = len(str(col_name))
            for row in sheet.rows[:200]:
                v = row["values"].get(col_name, "")
                max_len = max(max_len, len(str(v)))
            if col_specs[c_idx - 1]:
                max_len += 3  # room for currency symbols / separators
            ws.column_dimensions[get_column_letter(c_idx)].width = min(max(max_len + 4, 12), 45)

        ws.freeze_panes = "A2"
        if sheet.columns:
            last_col = get_column_letter(len(sheet.columns))
            last_row = max(len(sheet.rows) + 1, 1)
            ws.auto_filter.ref = f"A1:{last_col}{last_row}"

    def export_sheet_xlsx(self, sheet_name: str) -> bytes:
        with self._lock:
            sheet = self._get_sheet(sheet_name)
            wb = openpyxl.Workbook()
            self._write_styled_sheet(wb, sheet, is_first=True, used_titles=set())
            buf = io.BytesIO()
            wb.save(buf)
            return buf.getvalue()

    def export_workbook_xlsx(self) -> bytes:
        with self._lock:
            if not self.sheets:
                raise ValueError("No workbook loaded.")
            wb = openpyxl.Workbook()
            used: set[str] = set()
            for idx, sheet in enumerate(self.sheets.values()):
                self._write_styled_sheet(wb, sheet, is_first=(idx == 0), used_titles=used)
            buf = io.BytesIO()
            wb.save(buf)
            return buf.getvalue()

    def export_sheet_csv(self, sheet_name: str) -> bytes:
        with self._lock:
            sheet = self._get_sheet(sheet_name)
            out = io.StringIO()
            writer = csv.writer(out)
            writer.writerow([csv_safe_value(c) for c in sheet.columns])
            for row in sheet.rows:
                writer.writerow([csv_safe_value(row["values"].get(c, "")) for c in sheet.columns])
            # UTF-8 with BOM ensures Microsoft Excel on Windows & macOS displays Arabic cleanly
            return out.getvalue().encode("utf-8-sig")

    def export_sheet_json(self, sheet_name: str) -> bytes:
        with self._lock:
            sheet = self._get_sheet(sheet_name)
            payload = [row["values"] for row in sheet.rows]
            return json.dumps(payload, ensure_ascii=False, indent=2).encode("utf-8")


# --- Formula-injection guards (CSV / XLSX) ---

_FORMULA_TRIGGERS = ("=", "+", "-", "@", "\t", "\r")


def csv_safe_value(val: Any) -> Any:
    """Neutralise spreadsheet formula injection in CSV output (OWASP CSV-injection guidance).

    Strings starting with = + - @ TAB CR get a leading apostrophe, except genuine numbers
    such as "-12.5" or "+964" which are left untouched.
    """
    if not isinstance(val, str) or not val:
        return val
    if val[0] in _FORMULA_TRIGGERS:
        if val[0] in ("-", "+") and _to_number(val) is not None:
            return val
        return "'" + val
    return val


def set_literal_cell_value(cell: Any, val: Any) -> None:
    """Assign a value to an openpyxl cell; strings are ALWAYS stored as literal text.

    openpyxl turns any string beginning with "=" into a live formula. Workbook data is
    untrusted, so such strings are forced back to the string data type.
    """
    if isinstance(val, str):
        val = ILLEGAL_XML_CHARS_RE.sub("", val)
    cell.value = val
    if isinstance(val, str) and cell.data_type == "f":
        cell.data_type = "s"


ILLEGAL_XML_CHARS_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
