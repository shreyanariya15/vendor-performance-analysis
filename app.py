"""Standalone Python Vendor Performance Analyzer (No Server, No DB, No API Keys).

Usage:
    python app.py
Opens a file picker to select a CSV, validates columns, computes vendor metrics,
saves vendor_performance.csv (for Power BI) and dashboard.html, then opens the
dashboard in your default browser.
"""
from __future__ import annotations

import json
import sys
import tkinter as tk
import webbrowser
from pathlib import Path
from tkinter import filedialog, messagebox

import pandas as pd

REQUIRED_COLUMNS = [
    "vendor_name",
    "promised_date",
    "receipt_date",
    "ordered_qty",
    "received_qty",
    "po_unit_price",
    "invoice_unit_price",
    "invoice_amount",
]
OPTIONAL_COLUMNS = [
    "defect_qty",
    "quality_issue_count",
    "issue_date",
    "resolved_date",
]

BASE_DIR = Path(__file__).resolve().parent


def pick_csv_file() -> Path | None:
    if len(sys.argv) > 1:
        return Path(sys.argv[1])
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    selected = filedialog.askopenfilename(
        title="Select Vendor Transactions CSV",
        filetypes=[("CSV files", "*.csv"), ("All files", "*.*")],
    )
    root.destroy()
    return Path(selected) if selected else None


def show_error(title: str, message: str) -> None:
    print(f"[ERROR] {title}: {message}", file=sys.stderr)
    if len(sys.argv) <= 1:
        try:
            root = tk.Tk()
            root.withdraw()
            messagebox.showerror(title, message)
            root.destroy()
        except Exception:
            pass


def compute_metrics(df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, dict]:
    work = df.copy()
    work["vendor_name"] = work["vendor_name"].astype(str).str.strip()
    work["promised_dt"] = pd.to_datetime(work["promised_date"], errors="coerce")
    work["receipt_dt"] = pd.to_datetime(work["receipt_date"], errors="coerce")

    for col in ["ordered_qty", "received_qty", "po_unit_price", "invoice_unit_price", "invoice_amount", "defect_qty"]:
        if col in work.columns:
            work[col] = pd.to_numeric(work[col], errors="coerce")

    work["on_time"] = (work["receipt_dt"] <= work["promised_dt"]).astype(float)
    work["delay_days"] = (work["receipt_dt"] - work["promised_dt"]).dt.days
    work["price_diff_val"] = (work["invoice_unit_price"] - work["po_unit_price"]) * work["received_qty"]
    work["po_val"] = work["po_unit_price"] * work["received_qty"]
    work["overcharge"] = work["price_diff_val"].clip(lower=0.0)
    work["unreceived_billing"] = (work["invoice_amount"] - (work["received_qty"] * work["invoice_unit_price"])).clip(lower=0.0)

    has_defect = "defect_qty" in work.columns and work["defect_qty"].notna().any()
    has_res = (
        "issue_date" in work.columns
        and "resolved_date" in work.columns
        and work["issue_date"].notna().any()
        and work["resolved_date"].notna().any()
    )
    if has_res:
        work["res_days"] = (
            pd.to_datetime(work["resolved_date"], errors="coerce")
            - pd.to_datetime(work["issue_date"], errors="coerce")
        ).dt.days

    agg_spec: dict[str, tuple[str, object]] = {
        "line_count": ("vendor_name", "count"),
        "invoice_amount": ("invoice_amount", "sum"),
        "ordered_qty": ("ordered_qty", "sum"),
        "received_qty": ("received_qty", "sum"),
        "otd_pct": ("on_time", lambda s: round(float(s.mean()) * 100.0, 2) if len(s) else 0.0),
        "avg_delay_days": ("delay_days", lambda s: round(float(s.dropna().mean()), 2) if s.dropna().size else 0.0),
        "price_diff_val": ("price_diff_val", "sum"),
        "po_val": ("po_val", "sum"),
        "overcharge": ("overcharge", "sum"),
        "unreceived_billing": ("unreceived_billing", "sum"),
    }
    if has_defect:
        agg_spec["defect_qty"] = ("defect_qty", "sum")
    if has_res:
        agg_spec["avg_resolution_days"] = ("res_days", lambda s: round(float(s.dropna().mean()), 2) if s.dropna().size else None)

    summary = work.groupby("vendor_name", as_index=False).agg(**agg_spec)
    summary["fill_rate_pct"] = summary.apply(
        lambda r: round(100.0 * r["received_qty"] / r["ordered_qty"], 2) if r["ordered_qty"] else 0.0, axis=1
    )
    summary["price_variance_pct"] = summary.apply(
        lambda r: round(100.0 * r["price_diff_val"] / r["po_val"], 2) if r["po_val"] else 0.0, axis=1
    )
    summary["total_leakage"] = (summary["overcharge"] + summary["unreceived_billing"]).round(2)
    if has_defect:
        summary["defect_rate_pct"] = summary.apply(
            lambda r: round(100.0 * (r["defect_qty"] or 0.0) / r["received_qty"], 2) if r["received_qty"] else 0.0, axis=1
        )
    drop_cols = ["price_diff_val", "po_val"] + (["defect_qty"] if has_defect else [])
    summary = summary.drop(columns=drop_cols).sort_values("invoice_amount", ascending=False).reset_index(drop=True)

    # Monthly OTD trend
    tdf = pd.DataFrame({
        "month": work["receipt_dt"].dt.to_period("M").astype(str),
        "on_time": work["on_time"],
    }).dropna(subset=["month"])
    monthly = tdf.groupby("month", as_index=False)["on_time"].mean().sort_values("month")
    monthly["otd_pct"] = (monthly["on_time"] * 100.0).round(2)

    tot_ord = float(work["ordered_qty"].sum())
    tot_rec = float(work["received_qty"].sum())
    tot_pdiff = float(work["price_diff_val"].sum())
    tot_pbase = float(work["po_val"].sum())
    kpis = {
        "total_rows": int(len(work)),
        "total_vendors": int(len(summary)),
        "total_spend": round(float(work["invoice_amount"].sum()), 2),
        "otd_pct": round(float(work["on_time"].mean() * 100.0), 2) if len(work) else 0.0,
        "fill_rate_pct": round(100.0 * tot_rec / tot_ord, 2) if tot_ord else 0.0,
        "price_variance_pct": round(100.0 * tot_pdiff / tot_pbase, 2) if tot_pbase else 0.0,
        "total_leakage": round(float(summary["total_leakage"].sum()), 2),
    }
    return summary, monthly[["month", "otd_pct"]], kpis


def build_html(summary: pd.DataFrame, monthly: pd.DataFrame, kpis: dict, source_name: str) -> str:
    from datetime import date
    report_date = date.today().strftime("%d %b %Y")
    summary_records = json.dumps(summary.where(pd.notna(summary), None).to_dict(orient="records"))
    monthly_labels = json.dumps(monthly["month"].tolist())
    monthly_otd = json.dumps(monthly["otd_pct"].tolist())
    cols = json.dumps(list(summary.columns))

    return f"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width,initial-scale=1">
  <title>Vendor Performance Dashboard</title>
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap">
  <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
  <style>
    :root{{
      --bg:#f6f8fc;--card:#ffffff;--text:#0f172a;--muted:#64748b;--border:#e2e8f0;
      --navy:#0f172a;--indigo:#4f46e5;--teal:#0d9488;--amber:#d97706;--coral:#e11d48;
      --shadow:0 4px 16px rgba(15,23,42,.06);--shadow-hover:0 8px 24px rgba(15,23,42,.10);
      --th-bg:#f8fafc;
    }}
    body.dark{{
      --bg:#0b1120;--card:#111a2e;--text:#e5e7eb;--muted:#94a3b8;--border:#1f2a44;
      --navy:#060b16;--th-bg:#16223b;--shadow:0 4px 18px rgba(0,0,0,.35);--shadow-hover:0 8px 26px rgba(0,0,0,.5);
    }}
    *{{box-sizing:border-box}}
    body{{margin:0;font-family:'Inter',system-ui,-apple-system,Segoe UI,Roboto,sans-serif;background:var(--bg);color:var(--text);line-height:1.5}}
    .hero{{background:linear-gradient(135deg,#0f172a 0%,#1e293b 100%);color:#fff;padding:24px 24px 28px}}
    .hero-inner{{max-width:1260px;margin:0 auto;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:14px}}
    .hero h1{{margin:0;font-size:24px;font-weight:700;letter-spacing:-.02em}}
    .hero-meta{{color:#cbd5e1;font-size:13px;margin-top:4px}}
    .hero-actions{{display:flex;gap:10px;align-items:center;flex-wrap:wrap}}
    .hero select,.theme-btn{{background:rgba(255,255,255,.12);color:#fff;border:1px solid rgba(255,255,255,.22);border-radius:10px;padding:8px 12px;font-size:13px;font-family:inherit;cursor:pointer}}
    .hero select option{{color:#0f172a}}
    .wrap{{max-width:1260px;margin:-12px auto 32px;padding:0 20px}}
    .card{{background:var(--card);border:1px solid var(--border);border-radius:14px;padding:18px;margin-bottom:16px;box-shadow:var(--shadow);transition:transform .18s ease,box-shadow .18s ease}}
    .card:hover{{box-shadow:var(--shadow-hover)}}
    .kpis{{display:grid;grid-template-columns:repeat(auto-fit,minmax(185px,1fr));gap:14px;margin-bottom:18px}}
    .kpi-card{{display:flex;flex-direction:column;gap:8px;margin-bottom:0}}
    .kpi-top{{display:flex;justify-content:space-between;align-items:center;color:var(--muted);font-size:12px;font-weight:600;text-transform:uppercase;letter-spacing:.04em}}
    .kpi-icon{{width:30px;height:30px;border-radius:9px;background:rgba(79,70,229,.12);color:var(--indigo);display:grid;place-items:center;font-size:15px}}
    .kpi-val{{font-size:26px;font-weight:700;letter-spacing:-.02em}}
    .grid2{{display:grid;grid-template-columns:repeat(auto-fit,minmax(360px,1fr));gap:16px;margin-bottom:18px}}
    h3{{margin:0 0 12px;font-size:15px;font-weight:600}}
    .list-row{{display:flex;justify-content:space-between;align-items:center;padding:10px 0;border-bottom:1px solid var(--border);gap:10px}}
    .list-row:last-child{{border-bottom:0}}
    .badge{{display:inline-flex;align-items:center;gap:5px;padding:3px 9px;border-radius:999px;font-size:12px;font-weight:600;white-space:nowrap}}
    .b-good{{background:rgba(13,148,136,.14);color:#0f766e}}
    .b-warn{{background:rgba(217,119,6,.14);color:#b45309}}
    .b-poor{{background:rgba(225,29,72,.14);color:#be123c}}
    body.dark .b-good{{color:#5eead4}} body.dark .b-warn{{color:#fcd34d}} body.dark .b-poor{{color:#fda4af}}
    .table-bar{{display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px;margin-bottom:12px}}
    .search-box{{padding:8px 12px;border:1px solid var(--border);border-radius:9px;background:var(--bg);color:var(--text);font-family:inherit;min-width:220px}}
    .scroll{{overflow:auto;max-height:460px;border:1px solid var(--border);border-radius:10px}}
    table{{width:100%;border-collapse:collapse;font-size:13px}}
    th{{position:sticky;top:0;background:var(--th-bg);z-index:2;padding:10px 12px;text-align:left;border-bottom:1px solid var(--border);cursor:pointer;white-space:nowrap;user-select:none}}
    td{{padding:9px 12px;border-bottom:1px solid var(--border);white-space:nowrap}}
    tr:hover td{{background:rgba(79,70,229,.04)}}
    @keyframes fadeUp{{from{{opacity:0;transform:translateY(8px)}}to{{opacity:1;transform:translateY(0)}}}}
    .anim{{animation:fadeUp .35s ease both}}
    @media (prefers-reduced-motion:reduce){{.anim{{animation:none}} .card{{transition:none}}}}
  </style>
</head>
<body>
<header class="hero">
  <div class="hero-inner">
    <div>
      <h1>northstar · Vendor Performance Dashboard</h1>
      <div class="hero-meta">Source: <strong>{source_name}</strong> ({kpis['total_rows']:,} rows) · Report Date: {report_date} · Power BI export: <code>vendor_performance.csv</code></div>
    </div>
    <div class="hero-actions">
      <select id="vendorFilter" aria-label="Filter vendor" onchange="render()"><option value="">All vendors</option></select>
      <button class="theme-btn" onclick="toggleTheme()">Light / Dark</button>
    </div>
  </div>
</header>
<main class="wrap">
  <section class="kpis anim">
    <div class="card kpi-card"><div class="kpi-top"><span>Total Vendors</span><span class="kpi-icon">🏢</span></div><div class="kpi-val">{kpis['total_vendors']}</div></div>
    <div class="card kpi-card"><div class="kpi-top"><span>Invoice Amount</span><span class="kpi-icon">💵</span></div><div class="kpi-val">${kpis['total_spend']:,.2f}</div></div>
    <div class="card kpi-card"><div class="kpi-top"><span>On-Time Rate</span><span class="kpi-icon">🚚</span></div><div class="kpi-val">{kpis['otd_pct']:.1f}%</div></div>
    <div class="card kpi-card"><div class="kpi-top"><span>Fill Rate</span><span class="kpi-icon">📦</span></div><div class="kpi-val">{kpis['fill_rate_pct']:.1f}%</div></div>
    <div class="card kpi-card"><div class="kpi-top"><span>Price Variance</span><span class="kpi-icon">📊</span></div><div class="kpi-val">{kpis['price_variance_pct']:.2f}%</div></div>
    <div class="card kpi-card"><div class="kpi-top"><span>Money Leakage</span><span class="kpi-icon">⚠️</span></div><div class="kpi-val">${kpis['total_leakage']:,.2f}</div></div>
  </section>

  <section class="grid2 anim">
    <div class="card"><h3>Top 3 Performers</h3><div id="top3"></div></div>
    <div class="card"><h3>Needs Attention</h3><div id="needsAttn"></div></div>
  </section>

  <section class="grid2 anim">
    <div class="card"><h3>Top 10 Vendors by Invoice Amount</h3><canvas id="c1"></canvas></div>
    <div class="card"><h3>Monthly On-Time Delivery Trend</h3><canvas id="c2"></canvas></div>
    <div class="card"><h3>Ordered vs Received Quantity</h3><canvas id="c3"></canvas></div>
    <div class="card"><h3>Price Variance % by Vendor</h3><canvas id="c4"></canvas></div>
  </section>

  <section class="card anim">
    <div class="table-bar">
      <h3 style="margin:0">Vendor Scorecard Table</h3>
      <input class="search-box" id="searchBox" type="search" placeholder="Search vendor name…" oninput="render()">
    </div>
    <div class="scroll"><table id="tbl"><thead></thead><tbody></tbody></table></div>
  </section>
</main>
<script>
  const ROWS = {summary_records};
  const COLS = {cols};
  const M_LABELS = {monthly_labels};
  const M_OTD = {monthly_otd};
  let sortCol = 'invoice_amount', sortAsc = false, charts = [];

  if (localStorage.getItem('theme') === 'dark') document.body.classList.add('dark');
  function toggleTheme(){{
    document.body.classList.toggle('dark');
    localStorage.setItem('theme', document.body.classList.contains('dark') ? 'dark' : 'light');
  }}

  const sel = document.getElementById('vendorFilter');
  ROWS.forEach(r => {{ const o = document.createElement('option'); o.value = r.vendor_name; o.textContent = r.vendor_name; sel.appendChild(o); }});

  function badgeForOtd(v) {{
    if (v >= 95) return `<span class="badge b-good">Good · ${{v}}%</span>`;
    if (v >= 85) return `<span class="badge b-warn">Watch · ${{v}}%</span>`;
    return `<span class="badge b-poor">Poor · ${{v}}%</span>`;
  }}

  function render() {{
    const fv = sel.value;
    const q = document.getElementById('searchBox').value.trim().toLowerCase();
    let data = ROWS.filter(r => (!fv || r.vendor_name === fv) && (!q || r.vendor_name.toLowerCase().includes(q)));
    data.sort((a,b) => {{
      const x = a[sortCol], y = b[sortCol];
      if (x == null) return 1; if (y == null) return -1;
      return typeof x === 'string' ? (sortAsc ? x.localeCompare(y) : y.localeCompare(x)) : (sortAsc ? x - y : y - x);
    }});

    const byOtdDesc = [...ROWS].sort((a,b) => b.otd_pct - a.otd_pct);
    document.getElementById('top3').innerHTML = byOtdDesc.slice(0,3).map(r =>
      `<div class="list-row"><strong>${{r.vendor_name}}</strong>${{badgeForOtd(r.otd_pct)}}</div>`).join('');
    const byOtdAsc = [...ROWS].sort((a,b) => a.otd_pct - b.otd_pct).slice(0,3);
    document.getElementById('needsAttn').innerHTML = byOtdAsc.map(r =>
      `<div class="list-row"><strong>${{r.vendor_name}}</strong>${{badgeForOtd(r.otd_pct)}}</div>`).join('');

    const thead = document.querySelector('#tbl thead');
    thead.innerHTML = '<tr>' + COLS.map(c => `<th onclick="setSort('${{c}}')">${{c}}${{sortCol===c?(sortAsc?' ↑':' ↓'):''}}</th>`).join('') + '</tr>';
    document.querySelector('#tbl tbody').innerHTML = data.map(r =>
      '<tr>' + COLS.map(c => c === 'otd_pct' ? `<td>${{badgeForOtd(r[c] ?? 0)}}</td>` : `<td>${{r[c] ?? ''}}</td>`).join('') + '</tr>').join('');

    charts.forEach(ch => ch.destroy());
    const top = data.slice(0, 10);
    charts = [
      new Chart(document.getElementById('c1'), {{type:'bar',data:{{labels:top.map(r=>r.vendor_name),datasets:[{{label:'Invoice ($)',data:top.map(r=>r.invoice_amount),backgroundColor:'#4f46e5',borderRadius:6}}]}}}}),
      new Chart(document.getElementById('c2'), {{type:'line',data:{{labels:M_LABELS,datasets:[{{label:'OTD %',data:M_OTD,borderColor:'#0d9488',backgroundColor:'rgba(13,148,136,.12)',fill:true,tension:0.35}}]}}}}),
      new Chart(document.getElementById('c3'), {{type:'bar',data:{{labels:top.map(r=>r.vendor_name),datasets:[{{label:'Ordered',data:top.map(r=>r.ordered_qty),backgroundColor:'#94a3b8',borderRadius:4}},{{label:'Received',data:top.map(r=>r.received_qty),backgroundColor:'#0d9488',borderRadius:4}}]}}}}),
      new Chart(document.getElementById('c4'), {{type:'bar',data:{{labels:top.map(r=>r.vendor_name),datasets:[{{label:'Price Var %',data:top.map(r=>r.price_variance_pct),backgroundColor:top.map(r=>r.price_variance_pct>2?'#e11d48':(r.price_variance_pct>0?'#d97706':'#0d9488')),borderRadius:6}}]}}}}),
    ];
  }}
  function setSort(col) {{ if (sortCol === col) sortAsc = !sortAsc; else {{ sortCol = col; sortAsc = false; }} render(); }}
  render();
</script>
</body>
</html>
"""


def main() -> int:
    csv_path = pick_csv_file()
    if csv_path is None:
        print("No CSV file selected. Exiting.")
        return 0
    if not csv_path.is_file():
        show_error("File not found", f"Could not find file:\n{csv_path}")
        return 1

    try:
        df = pd.read_csv(csv_path, encoding="utf-8-sig")
    except Exception as exc:
        show_error("Invalid CSV", f"Could not read CSV file:\n{exc}")
        return 1

    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        show_error(
            "Missing required columns",
            "The selected CSV is missing these required columns:\n\n" + "\n".join(f"- {c}" for c in missing),
        )
        return 1

    if df.empty:
        show_error("Empty CSV", "The selected CSV file has no data rows.")
        return 1

    summary, monthly, kpis = compute_metrics(df)

    csv_out = BASE_DIR / "vendor_performance.csv"
    html_out = BASE_DIR / "dashboard.html"
    summary.to_csv(csv_out, index=False)
    html_out.write_text(build_html(summary, monthly, kpis, csv_path.name), encoding="utf-8")

    print(f"Loaded {kpis['total_rows']:,} rows across {kpis['total_vendors']} vendors.")
    print(f"Total Spend: ${kpis['total_spend']:,.2f} | OTD: {kpis['otd_pct']}% | Fill: {kpis['fill_rate_pct']}% | Price Var: {kpis['price_variance_pct']}%")
    print(f"Saved: {csv_out}")
    print(f"Saved: {html_out}")

    if len(sys.argv) <= 1:
        webbrowser.open(html_out.as_uri())
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
