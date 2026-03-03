from __future__ import annotations

import csv
import html
import math
import statistics
from collections import Counter
from pathlib import Path
from typing import Dict, List, Tuple

MISSING_TOKENS = {"", "NA", "N/A", "na", "n/a", "NaN", "nan", "NULL", "null", "None"}


def is_missing(value: str | None, missing_tokens: set[str]) -> bool:
    if value is None:
        return True
    return str(value).strip() in missing_tokens


def try_float(value: str) -> float | None:
    try:
        v = float(value)
        if math.isfinite(v):
            return v
        return None
    except Exception:
        return None


def infer_type(non_missing_vals: List[str]) -> str:
    if not non_missing_vals:
        return "categorical"

    parsed = [try_float(v) for v in non_missing_vals]
    if all(v is not None for v in parsed):
        uniq = sorted(set(parsed))
        if len(uniq) == 2 and set(uniq).issubset({0.0, 1.0}):
            return "binary"
        return "numeric"

    if len(set(non_missing_vals)) == 2:
        return "binary"
    return "categorical"


def read_csv_rows(input_csv: Path) -> Tuple[List[Dict[str, str]], List[str]]:
    with input_csv.open("r", encoding="utf-8", newline="") as f:
        reader = csv.DictReader(f)
        rows = list(reader)
        columns = reader.fieldnames or []
    return rows, columns


def build_spec(rows: List[Dict[str, str]], columns: List[str], missing_tokens: set[str]) -> Tuple[List[Dict[str, object]], List[Dict[str, object]], Dict[str, List[Tuple[str, int, float]]]]:
    total_rows = len(rows)
    spec_rows: List[Dict[str, object]] = []
    detail_rows: List[Dict[str, object]] = []
    full_preview_map: Dict[str, List[Tuple[str, int, float]]] = {}

    for col in columns:
        vals_raw = [r.get(col, "") for r in rows]
        missing_count = sum(1 for v in vals_raw if is_missing(v, missing_tokens))
        non_missing = [v for v in vals_raw if not is_missing(v, missing_tokens)]
        non_missing_count = len(non_missing)

        dtype = infer_type(non_missing)
        counter = Counter(non_missing)
        distinct_count = len(counter)

        # full distribution list for preview + detail output
        dist_list: List[Tuple[str, int, float]] = []
        for value, count in counter.most_common():
            pct = (count / non_missing_count * 100) if non_missing_count else 0.0
            dist_list.append((value, count, pct))
            detail_rows.append(
                {
                    "variable_name": col,
                    "value": value,
                    "count": count,
                    "pct_of_non_missing": round(pct, 4),
                    "non_missing_count": non_missing_count,
                    "total_rows": total_rows,
                    "missing_count": missing_count,
                }
            )
        full_preview_map[col] = dist_list

        mode_val = mode_count = mode_pct = ""
        if dist_list:
            mode_val, mode_count, mode_pct_v = dist_list[0]
            mode_pct = round(mode_pct_v, 4)

        mean_v = median_v = std_v = min_v = max_v = ""
        if dtype == "numeric" and non_missing:
            numeric_vals = [try_float(v) for v in non_missing]
            numeric = [v for v in numeric_vals if v is not None]
            if numeric:
                mean_v = round(statistics.mean(numeric), 6)
                median_v = round(statistics.median(numeric), 6)
                std_v = round(statistics.pstdev(numeric), 6) if len(numeric) > 1 else 0.0
                min_v = round(min(numeric), 6)
                max_v = round(max(numeric), 6)

        spec_rows.append(
            {
                "variable_name": col,
                "inferred_datatype": dtype,
                "total_rows": total_rows,
                "missing_count": missing_count,
                "missing_pct": round((missing_count / total_rows * 100), 4) if total_rows else 0.0,
                "distinct_non_missing_count": distinct_count,
                "most_frequent_value": mode_val,
                "most_frequent_count": mode_count,
                "most_frequent_pct_of_non_missing": mode_pct,
                "mean": mean_v,
                "median": median_v,
                "std_pop": std_v,
                "min": min_v,
                "max": max_v,
                "na_tokens_used": ", ".join(sorted(missing_tokens)),
            }
        )

    return spec_rows, detail_rows, full_preview_map


def write_csv(path: Path, rows: List[Dict[str, object]], fieldnames: List[str]) -> None:
    with path.open("w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=fieldnames)
        w.writeheader()
        w.writerows(rows)


def write_xlsx(path: Path, spec_rows: List[Dict[str, object]], detail_rows: List[Dict[str, object]]) -> bool:
    try:
        from openpyxl import Workbook
    except Exception:
        return False

    wb = Workbook()
    ws1 = wb.active
    ws1.title = "variable_spec"

    spec_fields = list(spec_rows[0].keys()) if spec_rows else []
    detail_fields = list(detail_rows[0].keys()) if detail_rows else []

    if spec_fields:
        ws1.append(spec_fields)
        for row in spec_rows:
            ws1.append([row.get(k, "") for k in spec_fields])

    ws2 = wb.create_sheet("distinct_detail")
    if detail_fields:
        ws2.append(detail_fields)
        for row in detail_rows:
            ws2.append([row.get(k, "") for k in detail_fields])

    ws1.freeze_panes = "A2"
    ws2.freeze_panes = "A2"

    wb.save(path)
    return True


def build_range_text(row: Dict[str, object]) -> str:
    if row.get("inferred_datatype") != "numeric":
        return ""
    mn = row.get("min", "")
    med = row.get("median", "")
    mx = row.get("max", "")
    if mn == "" and med == "" and mx == "":
        return ""
    # Compact numeric triplet format for readability.
    return f"{mn} | {med} | {mx}"


def build_preview_html(dtype: str, dist_list: List[Tuple[str, int, float]]) -> str:
    if dtype == "numeric":
        return ""
    parts = [f"{v} ({c}, {p:.2f}%)" for v, c, p in dist_list]
    return "<br>".join(html.escape(x) for x in parts)


def write_readable_html(path: Path, spec_rows: List[Dict[str, object]], full_preview_map: Dict[str, List[Tuple[str, int, float]]]) -> None:
    if not spec_rows:
        path.write_text("<html><body><p>No data.</p></body></html>", encoding="utf-8")
        return

    total_rows = spec_rows[0]["total_rows"]
    num_cnt = sum(1 for r in spec_rows if r["inferred_datatype"] == "numeric")
    bin_cnt = sum(1 for r in spec_rows if r["inferred_datatype"] == "binary")
    cat_cnt = sum(1 for r in spec_rows if r["inferred_datatype"] == "categorical")

    top_missing = sorted(spec_rows, key=lambda r: float(r.get("missing_pct", 0) or 0), reverse=True)[:10]

    row_html = []
    for r in spec_rows:
        name = str(r["variable_name"])
        dtype = str(r["inferred_datatype"])
        preview_html = build_preview_html(dtype, full_preview_map.get(name, []))
        row_html.append(
            """
<tr class='row dtype-{dtype}' data-name='{name_l}' data-dtype='{dtype}' data-total='{total}' data-missing='{missing_pct}' data-mean='{mean}' data-range='{range_v}' data-preview='{preview_l}'>
  <td><code>{name}</code></td>
  <td>{dtype}</td>
  <td>{total}</td>
  <td>{missing_count}</td>
  <td>{missing_pct}%</td>
  <td>{mean}</td>
  <td>{range_v}</td>
  <td class='preview'>{preview}</td>
</tr>
""".format(
                dtype=html.escape(dtype),
                name_l=html.escape(name.lower()),
                total=html.escape(str(r.get("total_rows", ""))),
                missing_pct=html.escape(str(r.get("missing_pct", ""))),
                mean=html.escape(str(r.get("mean", ""))),
                range_v=html.escape(build_range_text(r)),
                preview_l=html.escape(" | ".join(f"{v} ({c}, {p:.2f}%)" for v, c, p in full_preview_map.get(name, [])).lower()),
                name=html.escape(name),
                missing_count=html.escape(str(r.get("missing_count", ""))),
                preview=preview_html,
            )
        )

    max_missing = max((int(r.get("missing_count", 0)) for r in top_missing), default=1)
    missing_bar_rows = []
    for r in top_missing:
        name = html.escape(str(r["variable_name"]))
        cnt = int(r.get("missing_count", 0))
        pct = html.escape(str(r.get("missing_pct", 0)))
        width = (cnt / max_missing * 100) if max_missing else 0
        missing_bar_rows.append(
            f"""
            <div class='miss-row'>
              <div class='miss-name'><code>{name}</code></div>
              <div class='miss-track'>
                <div class='miss-bar' style='width:{width:.2f}%'>
                  <span class='miss-value'>{cnt}</span>
                </div>
              </div>
              <div class='miss-pct'>{pct}%</div>
            </div>
            """
        )
    missing_bars_html = "".join(missing_bar_rows)

    html_doc = f"""<!doctype html>
<html lang='en'>
<head>
<meta charset='utf-8' />
<meta name='viewport' content='width=device-width, initial-scale=1' />
<title>Dataset Spec Readable</title>
<style>
:root {{ --bg:#f8fafc; --card:#fff; --text:#0f172a; --muted:#475569; --line:#e2e8f0; --n:#dbeafe; --b:#dcfce7; --c:#fef3c7; }}
* {{ box-sizing:border-box; }}
body {{ margin:0; font-family:"Avenir Next","Noto Sans TC","PingFang TC","Segoe UI",sans-serif; color:var(--text); background:var(--bg); }}
.wrap {{ max-width:1520px; margin:0 auto; padding:18px 14px 34px; }}
.hero, .card {{ background:var(--card); border:1px solid var(--line); border-radius:12px; padding:12px; margin-top:12px; }}
h1 {{ margin:0 0 6px; font-size:28px; }}
.sub {{ margin:0; color:var(--muted); }}
.cards {{ display:grid; grid-template-columns:repeat(5,minmax(150px,1fr)); gap:10px; margin-top:12px; }}
.k {{ border:1px solid var(--line); border-radius:10px; background:#fff; padding:10px; }}
.k h3 {{ margin:0; font-size:14px; color:var(--muted); font-weight:600; }}
.k p {{ margin:3px 0 0; font-size:21px; font-weight:800; }}
.top10 ul {{ margin:8px 0 0; padding-left:18px; columns:2; column-gap:24px; }}
.missing-chart {{ margin-top: 8px; max-width: 1000px; }}
.miss-row {{ display:grid; grid-template-columns: 230px 1fr 72px; gap:8px; align-items:center; margin:4px 0; }}
.miss-name {{ white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }}
.miss-track {{ position: relative; height: 20px; border:1px solid #d1d5db; background:#f8fafc; border-radius: 6px; overflow: visible; }}
.miss-bar {{ position:absolute; left:0; top:0; bottom:0; background:#d97c93; border-radius:6px; }}
.miss-value {{ position:absolute; right:0; top:50%; transform:translate(50%,-50%); font-weight:700; color:#334155; background:#fff; border:1px solid #cbd5e1; border-radius:999px; padding:0 6px; font-size:11px; line-height:16px; }}
.miss-pct {{ text-align:right; color:#475569; font-size:12px; }}
table {{ width:100%; border-collapse:collapse; margin-top:10px; font-size:13px; }}
th, td {{ border:1px solid #e2e8f0; padding:7px 8px; vertical-align:top; text-align:left; }}
th {{ position:sticky; top:0; background:#f1f5f9; z-index:2; user-select:none; }}
.filter-row th {{ position:sticky; top:36px; background:#f8fafc; z-index:2; }}
.table-wrap {{ max-height:72vh; overflow:auto; border:1px solid #e2e8f0; border-radius:10px; }}
.preview {{ min-width:620px; max-width:900px; white-space:normal; line-height:1.55; }}
.preview .meta {{ color:#94a3b8; }}
.table-wrap th:nth-child(7), .table-wrap td:nth-child(7) {{ min-width: 230px; }}
.sortable {{ cursor:pointer; }}
.sort-ind {{ color:#64748b; font-size:11px; margin-left:4px; }}
.dtype-numeric td:nth-child(2) {{ background:var(--n); }}
.dtype-binary td:nth-child(2) {{ background:var(--b); }}
.dtype-categorical td:nth-child(2) {{ background:var(--c); }}
code {{ background:#eff6ff; border:1px solid #dbeafe; border-radius:5px; padding:1px 4px; }}
input, select {{ width:100%; border:1px solid #cbd5e1; border-radius:6px; padding:5px 6px; font-size:12px; background:#fff; }}
@media (max-width:1100px) {{
  .cards{{grid-template-columns:repeat(2,minmax(130px,1fr));}}
  .preview{{min-width:320px;max-width:520px;}}
  .miss-row{{grid-template-columns: 1fr; gap:6px;}}
  .miss-pct{{text-align:left;}}
}}
</style>
</head>
<body>
<div class='wrap'>
  <section class='hero'>
    <h1>Dataset Specification</h1>
    <div class='cards'>
      <div class='k'><h3>Row Count</h3><p>{html.escape(str(total_rows))}</p></div>
      <div class='k'><h3>Column Count</h3><p>{len(spec_rows)}</p></div>
      <div class='k'><h3>Numeric</h3><p>{num_cnt}</p></div>
      <div class='k'><h3>Binary</h3><p>{bin_cnt}</p></div>
      <div class='k'><h3>Categorical</h3><p>{cat_cnt}</p></div>
    </div>
  </section>

  <section class='card top10'>
    <h3>Top 10 Columns by Missingness</h3>
    <div class='missing-chart'>
      {missing_bars_html}
    </div>
  </section>

  <section class='card'>
    <h3>Column Specification Table</h3>
    <div class='table-wrap'>
      <table>
        <thead>
          <tr>
            <th class='sortable' data-key='name'>variable_name <span class='sort-ind'></span></th>
            <th class='sortable' data-key='dtype'>datatype <span class='sort-ind'></span></th>
            <th class='sortable' data-key='total'>total <span class='sort-ind'></span></th>
            <th class='sortable' data-key='missing'>missing <span class='sort-ind'></span></th>
            <th class='sortable' data-key='missing'>missing% <span class='sort-ind'></span></th>
            <th class='sortable' data-key='mean'>mean <span class='sort-ind'></span></th>
            <th class='sortable' data-key='range'>Range (min-median-max) <span class='sort-ind'></span></th>
            <th class='sortable' data-key='preview'>distinct preview <span class='sort-ind'></span></th>
          </tr>
          <tr class='filter-row'>
            <th><input id='q' type='text' placeholder='Search column name...' /></th>
            <th>
              <select id='dtype'>
                <option value='all'>all</option>
                <option value='numeric'>numeric</option>
                <option value='binary'>binary</option>
                <option value='categorical'>categorical</option>
              </select>
            </th>
            <th colspan='6'></th>
          </tr>
        </thead>
        <tbody id='tb'>
          {''.join(row_html)}
        </tbody>
      </table>
    </div>
  </section>
</div>
<script>
const q = document.getElementById('q');
const dtype = document.getElementById('dtype');
const tbody = document.getElementById('tb');
const headers = Array.from(document.querySelectorAll('th.sortable'));
let sortKey = 'name';
let sortDir = 'asc';
function getRows() {{ return Array.from(tbody.querySelectorAll('tr')); }}
function parseNum(v) {{ const x = parseFloat(v); return Number.isFinite(x) ? x : Number.NEGATIVE_INFINITY; }}
function compareByKey(a, b, key) {{
  const map = {{
    name: [a.dataset.name || '', b.dataset.name || '', 'str'],
    dtype: [a.dataset.dtype || '', b.dataset.dtype || '', 'str'],
    total: [a.dataset.total || '0', b.dataset.total || '0', 'num'],
    missing: [a.dataset.missing || '0', b.dataset.missing || '0', 'num'],
    mean: [a.dataset.mean || '-inf', b.dataset.mean || '-inf', 'num'],
    range: [a.dataset.range || '', b.dataset.range || '', 'str'],
    preview: [a.dataset.preview || '', b.dataset.preview || '', 'str'],
  }};
  const [va, vb, typ] = map[key] || map.name;
  if (typ === 'num') return parseNum(va) - parseNum(vb);
  return String(va).localeCompare(String(vb));
}}
function updateHeaderIndicators() {{
  headers.forEach(h => {{
    const ind = h.querySelector('.sort-ind');
    if (!ind) return;
    if (h.dataset.key === sortKey) ind.textContent = sortDir === 'asc' ? '▲' : '▼';
    else ind.textContent = '';
  }});
}}
function sortRows() {{
  const rows = getRows();
  rows.sort((a,b) => {{
    const cmp = compareByKey(a,b,sortKey);
    return sortDir === 'asc' ? cmp : -cmp;
  }});
  rows.forEach(r => tbody.appendChild(r));
  updateHeaderIndicators();
}}
function applyFilter() {{
  const text = q.value.trim().toLowerCase();
  const typ = dtype.value;
  getRows().forEach(r => {{
    const okText = !text || (r.dataset.name || '').includes(text);
    const okType = typ === 'all' || r.dataset.dtype === typ;
    r.style.display = (okText && okType) ? '' : 'none';
  }});
}}
headers.forEach(h => {{
  h.addEventListener('click', () => {{
    const k = h.dataset.key;
    if (sortKey === k) sortDir = sortDir === 'asc' ? 'desc' : 'asc';
    else {{ sortKey = k; sortDir = 'asc'; }}
    sortRows();
    applyFilter();
  }});
}});
document.querySelectorAll('td.preview').forEach(td => {{
  td.innerHTML = td.innerHTML.replace(/\([^)]*\)/g, m => `<span class='meta'>${{m}}</span>`);
}});
q.addEventListener('input', applyFilter);
dtype.addEventListener('change', applyFilter);
sortRows();
applyFilter();
</script>
</body>
</html>"""

    path.write_text(html_doc, encoding="utf-8")


def generate_all(input_csv: Path, out_dir: Path, output_prefix: str = "dataset_spec") -> Dict[str, Path]:
    out_dir.mkdir(parents=True, exist_ok=True)

    rows, columns = read_csv_rows(input_csv)
    spec_rows, detail_rows, full_preview_map = build_spec(rows, columns, set(MISSING_TOKENS))

    spec_csv = out_dir / f"{output_prefix}.csv"
    detail_csv = out_dir / f"{output_prefix}_distinct_detail.csv"
    html_file = out_dir / f"{output_prefix}_readable.html"
    xlsx_file = out_dir / f"{output_prefix}.xlsx"

    spec_fields = [
        "variable_name",
        "inferred_datatype",
        "total_rows",
        "missing_count",
        "missing_pct",
        "distinct_non_missing_count",
        "most_frequent_value",
        "most_frequent_count",
        "most_frequent_pct_of_non_missing",
        "mean",
        "median",
        "std_pop",
        "min",
        "max",
        "na_tokens_used",
    ]
    detail_fields = [
        "variable_name",
        "value",
        "count",
        "pct_of_non_missing",
        "non_missing_count",
        "total_rows",
        "missing_count",
    ]

    write_csv(spec_csv, spec_rows, spec_fields)
    write_csv(detail_csv, detail_rows, detail_fields)
    write_readable_html(html_file, spec_rows, full_preview_map)
    xlsx_ok = write_xlsx(xlsx_file, spec_rows, detail_rows)

    result = {
        "spec_csv": spec_csv,
        "detail_csv": detail_csv,
        "readable_html": html_file,
    }
    if xlsx_ok:
        result["xlsx"] = xlsx_file
    return result
