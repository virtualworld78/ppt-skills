"""Excel (.xlsx/.xlsm/.csv) analysis: data blocks -> ready-to-use chart/table specs + stats, and
existing Excel charts -> equivalent native PowerPoint chart specs (editable, same data)."""

from __future__ import annotations

import csv
import datetime as dt
import io
import re
from pathlib import Path
from typing import Any

MAX_TABLE_ROWS = 15
MAX_TABLE_COLS = 8
MAX_CATEGORIES = 12
MAX_LINE_POINTS = 60
PERIOD_RE = re.compile(
    r"^(fy|cy|q[1-4]|h[12]|20\d\d|19\d\d|jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec|week|wk|month|"
    r"p\d{1,2}\b)",
    re.I,
)
TOTAL_RE = re.compile(r"\b(total|sum|grand total|subtotal|overall)\b", re.I)
SHARE_RE = re.compile(r"(share|mix|split|%|percent|portion|breakdown)", re.I)
SIMPLE_FMT_RE = re.compile(r'^[\$€£¥"A-Za-z ]*[#0][#0,]*(\.0+)?,*[%"A-Za-z ]*$')
BASE_RE = re.compile(r"\b(budget|plan|prior|previous|start|opening|baseline|last year|py|ly|fy\d{2,4})\b", re.I)


# --------------------------------------------------------------------------- loading


def _load_rows_csv(path: Path) -> dict[str, list[list[Any]]]:
    text = path.read_text(encoding="utf-8-sig", errors="replace")
    try:
        dialect = csv.Sniffer().sniff(text[:5000], delimiters=",;\t|")
        delim = dialect.delimiter
    except csv.Error:
        delim = "\t" if path.suffix.lower() in (".tsv", ".tab") else ","
    rows = [[_coerce(c) for c in r] for r in csv.reader(io.StringIO(text), delimiter=delim)]
    return {path.stem: rows}


def _coerce(v: str) -> Any:
    s = v.strip()
    if not s:
        return None
    t = s.replace(",", "").replace("$", "").replace("€", "").replace("£", "")
    pct = t.endswith("%")
    t = t.rstrip("%")
    try:
        num = float(t)
        return num / 100 if pct else num
    except ValueError:
        return s


def _col_letter(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


# --------------------------------------------------------------------------- helpers


def _is_num(v: Any) -> bool:
    return isinstance(v, int | float) and not isinstance(v, bool)


def _label(v: Any) -> str:
    if isinstance(v, dt.datetime):
        return v.strftime("%b %Y") if v.day == 1 else v.strftime("%Y-%m-%d")
    if isinstance(v, dt.date):
        return v.isoformat()
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return "" if v is None else str(v).strip()


def _excel_fmt_to_chart(fmt: str | None) -> str | None:
    """Keep simple Excel number formats (they work unchanged in PowerPoint charts)."""
    if not fmt or fmt == "General":
        return None
    fmt = re.sub(r"\[[^\]]*\]", "", fmt).split(";")[0].strip()
    return fmt if fmt and SIMPLE_FMT_RE.match(fmt) else None


def _fmt_number(v: float, fmt: str | None) -> str:
    if fmt and "%" in fmt:
        dec = len(fmt.split(".")[1].rstrip("%")) if "." in fmt else 0
        return f"{v * 100:.{dec}f}%"
    a = abs(v)
    if a >= 1e9:
        s = f"{v / 1e9:.1f}B"
    elif a >= 1e6:
        s = f"{v / 1e6:.1f}M"
    elif a >= 1e4:
        s = f"{v / 1e3:.0f}K"
    elif a >= 100 or float(v).is_integer():
        s = f"{v:,.0f}"
    else:
        s = f"{v:,.2f}"
    prefix = next((c for c in "$€£¥" if fmt and c in fmt), "")
    return f"-{prefix}{s[1:]}" if prefix and s.startswith("-") else f"{prefix}{s}"


def _is_period(labels: list[str], raw: list[Any]) -> bool:
    if raw and all(isinstance(v, dt.date | dt.datetime) for v in raw if v is not None):
        return True
    hits = sum(1 for s in labels if PERIOD_RE.match(s.strip()))
    return bool(labels) and hits >= max(2, 0.7 * len(labels))


# --------------------------------------------------------------------------- blocks


def find_blocks(rows: list[list[Any]], fmts: list[list[str | None]] | None = None) -> list[dict[str, Any]]:
    """Split a sheet into rectangular data blocks separated by empty rows; detect header + numeric columns."""
    blocks: list[dict[str, Any]] = []
    cur: list[int] = []
    for i, r in enumerate([*rows, []]):
        if r and any(v not in (None, "") for v in r):
            cur.append(i)
        elif cur:
            block = _analyze_block(rows, cur, fmts)
            if block:
                blocks.append(block)
            cur = []
    return blocks


def _analyze_block(
    rows: list[list[Any]], idxs: list[int], fmts: list[list[str | None]] | None
) -> dict[str, Any] | None:
    sub = [rows[i] for i in idxs]
    width = max(len(r) for r in sub)
    sub = [list(r) + [None] * (width - len(r)) for r in sub]
    # drop fully empty columns
    keep = [c for c in range(width) if any(r[c] not in (None, "") for r in sub)]
    sub = [[r[c] for c in keep] for r in sub]
    if len(sub) < 2 or len(keep) < 2:
        return None
    # header: first row whose cells are mostly non-numeric text, followed by a row with numbers
    h = 0
    for k in range(min(3, len(sub) - 1)):
        texts = sum(1 for v in sub[k] if isinstance(v, str) and v.strip())
        if texts >= max(2, len(keep) // 2) and any(_is_num(v) for v in sub[k + 1]):
            h = k
            break
    header = [_label(v) or f"Column {i + 1}" for i, v in enumerate(sub[h])]
    body = [r for r in sub[h + 1 :] if any(v not in (None, "") for v in r)]
    if not body:
        return None
    ncols = len(header)
    numeric = [c for c in range(ncols) if sum(_is_num(r[c]) for r in body) >= max(1, 0.8 * sum(r[c] is not None for r in body))
               and any(_is_num(r[c]) for r in body)]  # fmt: skip
    cat_col = next((c for c in range(ncols) if c not in numeric), None)
    col_fmt: dict[int, str | None] = {}
    if fmts:
        fsub = [fmts[i] for i in idxs][h + 1 :]
        for c in numeric:
            orig = keep[c]
            col_fmt[c] = next((_excel_fmt_to_chart(fr[orig]) for fr in fsub if orig < len(fr) and fr[orig]), None)
    first_row = idxs[0] + h + 1
    block: dict[str, Any] = {
        "range": f"{_col_letter(keep[0] + 1)}{first_row}:{_col_letter(keep[-1] + 1)}{idxs[-1] + 1}",
        "columns": header,
        "n_rows": len(body),
        "category_column": header[cat_col] if cat_col is not None else None,
        "numeric_columns": [header[c] for c in numeric],
    }
    if numeric and cat_col is not None:
        block.update(_suggest(header, body, cat_col, numeric, col_fmt))
    block["table"] = _table_spec(header, body, numeric, col_fmt)
    return block


def _table_spec(
    header: list[str], body: list[list[Any]], numeric: list[int], col_fmt: dict[int, str | None]
) -> dict[str, Any]:
    cols = list(range(min(len(header), MAX_TABLE_COLS)))
    rows = []
    for r in body[:MAX_TABLE_ROWS]:
        row = []
        for c in cols:
            v = r[c]
            row.append(_fmt_number(float(v), col_fmt.get(c)) if (c in numeric and _is_num(v)) else _label(v))
        rows.append(row)
    spec: dict[str, Any] = {"columns": [header[c] for c in cols], "rows": rows}
    if body and TOTAL_RE.search(_label(body[min(len(body), MAX_TABLE_ROWS) - 1][0])):
        spec["total_row"] = True
    notes = []
    if len(body) > MAX_TABLE_ROWS:
        notes.append(f"{len(body) - MAX_TABLE_ROWS} more rows not shown; split across slides or aggregate")
    if len(header) > MAX_TABLE_COLS:
        notes.append(f"{len(header) - MAX_TABLE_COLS} more columns dropped")
    if notes:
        spec["_note"] = "; ".join(notes)
    return spec


def _suggest(
    header: list[str], body: list[list[Any]], cat_col: int, numeric: list[int], col_fmt: dict[int, str | None]
) -> dict[str, Any]:
    data_rows = [r for r in body if not TOTAL_RE.search(_label(r[cat_col]))]
    total_rows = [r for r in body if TOTAL_RE.search(_label(r[cat_col]))]
    raw_cats = [r[cat_col] for r in data_rows]
    cats = [_label(v) for v in raw_cats]
    compatible, others = _compatible_columns(data_rows, numeric, col_fmt)
    series = {header[c]: [float(r[c]) if _is_num(r[c]) else 0.0 for r in data_rows] for c in compatible[:6]}
    fmt = _display_format(col_fmt.get(numeric[0]), max((abs(x) for v in series.values() for x in v), default=0))
    period = _is_period(cats, raw_cats)
    all_series = {header[c]: [float(r[c]) if _is_num(r[c]) else 0.0 for r in data_rows] for c in numeric[:6]}
    stats = _stats(cats, all_series, {header[c]: col_fmt.get(c) for c in numeric}, period)
    first_vals = next(iter(series.values()))
    avg_label = sum(len(c) for c in cats) / max(1, len(cats))
    n = len(cats)
    alternatives: list[str] = []
    spec: dict[str, Any]
    if period:
        ctype = "line" if n > 8 or len(series) > 2 else "column"
        alternatives = ["area", "stacked"] if ctype == "line" else ["line", "stacked"]
        spec = {
            "type": ctype,
            "categories": cats[-MAX_LINE_POINTS:],
            "series": {k: v[-MAX_LINE_POINTS:] for k, v in series.items()},
        }
        if ctype == "column" and n > MAX_CATEGORIES:
            spec = {
                "type": "line",
                "categories": cats[-MAX_LINE_POINTS:],
                "series": {k: v[-MAX_LINE_POINTS:] for k, v in series.items()},
            }
        mags = [max(abs(x) for x in v) or 1 for v in series.values()]
        if len(series) == 2 and max(mags) / min(mags) > 15 and n <= MAX_CATEGORIES:
            names = list(series)
            big, small = (names[0], names[1]) if mags[0] >= mags[1] else (names[1], names[0])
            alternatives.insert(0, f"combo (bars: {big}, line: {small}) - image chart, different scales")
    else:
        pairs = (
            sorted(zip(cats, *series.values(), strict=True), key=lambda t: -t[1])
            if len(series) == 1
            else list(zip(cats, *series.values(), strict=True))
        )
        s_cats = [p[0] for p in pairs][:MAX_CATEGORIES]
        s_series = {k: [p[i + 1] for p in pairs][:MAX_CATEGORIES] for i, k in enumerate(series)}
        share_like = (
            len(series) == 1
            and n <= 6
            and all(v >= 0 for v in first_vals)
            and (SHARE_RE.search(header[numeric[0]]) or (fmt and "%" in fmt and abs(sum(first_vals) - 1) < 0.02))
        )
        has_neg = any(v < 0 for v in first_vals)
        if has_neg and len(series) == 1 and n <= MAX_CATEGORIES:
            ctype = "waterfall"
            spec = {"type": "waterfall", "categories": cats[:MAX_CATEGORIES], "values": first_vals[:MAX_CATEGORIES]}
            totals = [0] if cats and BASE_RE.search(cats[0]) else []
            if total_rows:
                spec["categories"].append(_label(total_rows[0][cat_col]))
                spec["values"].append(float(total_rows[0][numeric[0]]))
                totals.append(len(spec["categories"]) - 1)
            if totals:
                spec["totals"] = totals
            alternatives = ["bar"]
        elif share_like:
            ctype = "doughnut"
            spec = {"type": "doughnut", "categories": s_cats, "series": s_series}
            alternatives = ["pie", "bar"]
        else:
            ctype = "bar" if (avg_label > 12 or n > 7) else "column"
            if len(series) > 1 and all(all(x >= 0 for x in v) for v in series.values()):
                alternatives.append("stacked")
                alternatives.append("stacked100")
            alternatives.append("column" if ctype == "bar" else "bar")
            spec = {"type": ctype, "categories": s_cats, "series": s_series}
        if n > MAX_CATEGORIES and ctype != "waterfall":
            alternatives.insert(0, f"{n} categories: top {MAX_CATEGORIES} shown (sorted); group the rest as 'Other'")
    if fmt:
        spec["number_format"] = fmt
    if len(spec.get("series", {})) == 1 and spec["type"] not in ("pie", "doughnut"):
        spec["data_labels"] = len(spec.get("categories", [])) <= 12
        spec["legend"] = False
    if spec["type"] in ("pie", "doughnut"):
        spec["data_labels"] = True
    out: dict[str, Any] = {"suggested_chart": spec, "alternatives": alternatives, "stats": stats}
    if others:
        out["other_series"] = (
            f"{', '.join(header[c] for c in others)} use a different unit/scale: chart them separately "
            "(second chart, KPI cards, or a combo chart)"
        )
    return out


def _compatible_columns(
    rows: list[list[Any]], numeric: list[int], col_fmt: dict[int, str | None]
) -> tuple[list[int], list[int]]:
    """Columns that can share one axis with the first numeric column (same unit family, similar magnitude)."""

    def pct(c: int) -> bool:
        return "%" in (col_fmt.get(c) or "")

    def mag(c: int) -> float:
        return max((abs(float(r[c])) for r in rows if _is_num(r[c])), default=0.0) or 1.0

    first = numeric[0]
    keep, others = [first], []
    for c in numeric[1:]:
        ratio = max(mag(c), mag(first)) / min(mag(c), mag(first))
        (keep if pct(c) == pct(first) and ratio <= 15 else others).append(c)
    return keep, others


def _display_format(fmt: str | None, max_abs: float) -> str | None:
    """Scale big numbers in labels with Excel format codes (data stays exact): $#,##0.0,,"M"."""
    if fmt and "%" in fmt:
        return fmt
    prefix = next((c for c in "$€£¥" if fmt and c in fmt), "")
    if max_abs >= 1e9:
        return f'{prefix}#,##0.0,,,"B"'
    if max_abs >= 1e6:
        return f'{prefix}#,##0.0,,"M"'
    if max_abs >= 1e4:
        return f'{prefix}#,##0,"K"'
    return fmt


def _stats(
    cats: list[str], series: dict[str, list[float]], fmts: dict[str, str | None], period: bool
) -> dict[str, Any]:
    out: dict[str, Any] = {}
    for name, vals in list(series.items())[:4]:
        if not vals:
            continue
        fmt = fmts.get(name)
        s: dict[str, Any] = {
            "total": _fmt_number(sum(vals), fmt) if not (fmt and "%" in fmt) else None,
            "max": f"{cats[vals.index(max(vals))]} ({_fmt_number(max(vals), fmt)})",
            "min": f"{cats[vals.index(min(vals))]} ({_fmt_number(min(vals), fmt)})",
        }
        if period and len(vals) >= 2 and vals[0]:
            change = (vals[-1] - vals[0]) / abs(vals[0])
            s["change_first_to_last"] = f"{cats[0]} -> {cats[-1]}: {change:+.1%}"
            if len(vals) >= 2 and vals[-2]:
                s["last_period_change"] = f"{cats[-2]} -> {cats[-1]}: {(vals[-1] - vals[-2]) / abs(vals[-2]):+.1%}"
        elif not period and sum(vals) > 0 and all(v >= 0 for v in vals):
            top = max(vals)
            s["top_share"] = f"{cats[vals.index(top)]} = {top / sum(vals):.0%} of total"
        out[name] = {k: v for k, v in s.items() if v is not None}
    return out


# --------------------------------------------------------------------------- existing Excel charts


def _ref_values(wb: Any, ref: str | None) -> list[Any]:
    if not ref:
        return []
    m = re.match(r"^'?(.+?)'?!\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$", ref.strip())
    if not m or m.group(1) not in wb.sheetnames:
        return []
    ws = wb[m.group(1)]
    c1, r1 = m.group(2), int(m.group(3))
    c2, r2 = m.group(4) or c1, int(m.group(5) or r1)
    vals = []
    for row in ws[f"{c1}{r1}:{c2}{r2}"]:
        for cell in row:
            vals.append(cell.value)
    return vals


def _cache(ref_obj: Any) -> list[Any]:
    cache = getattr(ref_obj, "numCache", None) or getattr(ref_obj, "strCache", None)
    if cache is None or not getattr(cache, "pt", None):
        return []
    return [p.v for p in cache.pt]


def _data(wb: Any, src: Any) -> list[Any]:
    if src is None:
        return []
    for attr in ("numRef", "strRef"):
        ref = getattr(src, attr, None)
        if ref is not None:
            vals = _ref_values(wb, ref.f)
            if not vals or all(v is None for v in vals):
                vals = _cache(ref)
            return vals
    lit = getattr(src, "numLit", None) or getattr(src, "strLit", None)
    return [p.v for p in lit.pt] if lit is not None and lit.pt else []


def _series_name(wb: Any, s: Any, i: int) -> str:
    tx = getattr(s, "tx", None)
    if tx is not None:
        if getattr(tx, "strRef", None) is not None:
            vals = _ref_values(wb, tx.strRef.f) or _cache(tx.strRef)
            if vals and vals[0] is not None:
                return _label(vals[0])
        if getattr(tx, "v", None):
            return str(tx.v)
    return f"Series {i + 1}"


def _title_text(chart: Any) -> str | None:
    t = getattr(chart, "title", None)
    if t is None:
        return None
    if isinstance(t, str):
        return t
    try:
        return "".join(r.t for p in t.tx.rich.p for r in (p.r or []) if r.t).strip() or None
    except AttributeError:
        return None


def _num(v: Any) -> float:
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def convert_excel_chart(wb: Any, chart: Any) -> dict[str, Any] | None:
    """Map an openpyxl chart to a plan chart spec (native where possible)."""
    tag = getattr(chart, "tagname", "")
    series = list(getattr(chart, "series", []) or getattr(chart, "ser", []))
    if not series:
        return None
    title = _title_text(chart)
    extra = [c for c in (getattr(chart, "_charts", []) or []) if c is not chart]
    if tag in ("scatterChart", "bubbleChart"):
        out: dict[str, Any] = {"type": "scatter" if tag == "scatterChart" else "bubble", "series": {}}
        for i, s in enumerate(series[:6]):
            xs, ys = _data(wb, s.xVal), _data(wb, s.yVal)
            if tag == "bubbleChart":
                sizes = _data(wb, s.bubbleSize)
                pts = [[_num(x), _num(y), _num(z)] for x, y, z in zip(xs, ys, sizes, strict=False)]
            else:
                pts = [[_num(x), _num(y)] for x, y in zip(xs, ys, strict=False)]
            out["series"][_series_name(wb, s, i)] = pts
    else:
        cats = [_label(v) for v in _data(wb, series[0].cat)] or [
            str(i + 1) for i in range(len(_data(wb, series[0].val)))
        ]
        ser = {
            _series_name(wb, s, i): [_num(v) for v in _data(wb, s.val)][: len(cats)] for i, s in enumerate(series[:6])
        }
        if tag in ("barChart", "bar3DChart"):
            grouping = getattr(chart, "grouping", "clustered")
            if grouping == "stacked":
                ctype = "stacked"
            elif grouping == "percentStacked":
                ctype = "stacked100"
            else:
                ctype = "bar" if getattr(chart, "barDir", "col") == "bar" else "column"
        elif tag in ("lineChart", "line3DChart"):
            ctype = "line"
        elif tag in ("areaChart", "area3DChart"):
            ctype = "area"
        elif tag in ("pieChart", "pie3DChart", "ofPieChart"):
            ctype = "pie"
        elif tag == "doughnutChart":
            ctype = "doughnut"
        else:
            ctype = "column"
        if extra and ctype in ("column", "bar", "stacked"):
            lines = {}
            for sub in extra:
                for i, s in enumerate(getattr(sub, "series", []) or []):
                    lines[_series_name(wb, s, len(ser) + i)] = [_num(v) for v in _data(wb, s.val)][: len(cats)]
            out = {"type": "combo", "categories": cats, "bars": ser, "lines": lines}
        else:
            out = {"type": ctype, "categories": cats, "series": ser}
    if title:
        out["title"] = title
    return out


def excel_charts(wb: Any) -> list[dict[str, Any]]:
    out = []
    for ws in wb.worksheets:
        for ch in getattr(ws, "_charts", []):
            try:
                spec = convert_excel_chart(wb, ch)
            except Exception as exc:  # never fail the whole analysis on one odd chart
                out.append({"sheet": ws.title, "error": f"cannot convert chart: {type(exc).__name__}"})
                continue
            if spec:
                out.append({"sheet": ws.title, "title": spec.get("title"), "spec": spec})
    return out


# --------------------------------------------------------------------------- entry point


def analyze(path: Path, max_sheets: int = 12) -> dict[str, Any]:
    """Analyze a workbook or CSV and return blocks with chart/table suggestions plus converted Excel charts."""
    ext = path.suffix.lower()
    result: dict[str, Any] = {"file": str(path), "sheets": [], "excel_charts": []}
    if ext in (".csv", ".tsv", ".tab", ".txt"):
        for name, rows in _load_rows_csv(path).items():
            result["sheets"].append({"name": name, "blocks": find_blocks(rows)})
        return result
    try:
        from openpyxl import load_workbook
    except ImportError as exc:
        raise RuntimeError("openpyxl is required for Excel files: pip install openpyxl") from exc
    wb = load_workbook(str(path), data_only=True)
    for ws in wb.worksheets[:max_sheets]:
        if ws.sheet_state != "visible":
            continue
        rows, fmts = [], []
        for row in ws.iter_rows(max_row=min(ws.max_row, 2000), max_col=min(ws.max_column, 40)):
            rows.append([c.value for c in row])
            fmts.append([c.number_format if _is_num(c.value) else None for c in row])
        entry: dict[str, Any] = {"name": ws.title, "blocks": find_blocks(rows, fmts)}
        if getattr(ws, "tables", None):
            entry["excel_tables"] = {name: ref for name, ref in ws.tables.items()}
        result["sheets"].append(entry)
    result["excel_charts"] = excel_charts(wb)
    return result
