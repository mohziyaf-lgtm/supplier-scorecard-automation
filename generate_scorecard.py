"""
Supplier Scorecard Automation
==============================
Replicates the supplier performance KPI framework built at EFL Global.
Generates dummy freight supplier data, calculates weighted KPI scores,
produces a formatted Excel scorecard and an HTML dashboard.

Metrics tracked:
  - On-Time Delivery (OTD)       — weight 35%
  - Freight Accuracy              — weight 25%
  - Service Level Compliance      — weight 20%
  - Average Lead Time (days)      — weight 10% (lower = better)
  - Documentation Accuracy        — weight 10%

Scoring:
  >= 90%  -> Green  (Preferred)
  75-89%  -> Amber  (Monitor)
  < 75%   -> Red    (Escalate)
"""

import pandas as pd
import numpy as np
import openpyxl
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side
)
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference
import json
from datetime import datetime, date
import os

np.random.seed(42)

# ── Dummy Data ──────────────────────────────────────────────────────────────

SUPPLIERS = [
    "Pacific Freight Co.",
    "TransAsia Logistics",
    "BlueStar Shipping",
    "Meridian Cargo",
    "SilkRoute Forwarders",
    "Apex Global Freight",
    "Horizon Carriers",
    "ClearPath Logistics",
    "SkyBridge Transport",
    "Delta Marine Services",
]

MONTHS = ["Jan 2025", "Feb 2025", "Mar 2025", "Apr 2025", "May 2025", "Jun 2025"]

# Per-supplier base performance profiles (realistic variation)
PROFILES = {
    "Pacific Freight Co.":    {"otd": 94, "acc": 97, "svc": 95, "lead": 4.2, "doc": 96},
    "TransAsia Logistics":    {"otd": 88, "acc": 91, "svc": 87, "lead": 5.1, "doc": 90},
    "BlueStar Shipping":      {"otd": 72, "acc": 78, "svc": 74, "lead": 6.8, "doc": 75},
    "Meridian Cargo":         {"otd": 91, "acc": 94, "svc": 92, "lead": 4.5, "doc": 93},
    "SilkRoute Forwarders":   {"otd": 79, "acc": 83, "svc": 80, "lead": 5.9, "doc": 82},
    "Apex Global Freight":    {"otd": 96, "acc": 98, "svc": 97, "lead": 3.8, "doc": 97},
    "Horizon Carriers":       {"otd": 85, "acc": 88, "svc": 86, "lead": 5.5, "doc": 87},
    "ClearPath Logistics":    {"otd": 68, "acc": 72, "svc": 70, "lead": 7.5, "doc": 71},
    "SkyBridge Transport":    {"otd": 93, "acc": 95, "svc": 94, "lead": 4.0, "doc": 95},
    "Delta Marine Services":  {"otd": 82, "acc": 85, "svc": 83, "lead": 5.7, "doc": 84},
}

WEIGHTS = {
    "On-Time Delivery (%)":        0.35,
    "Freight Accuracy (%)":        0.25,
    "Service Level Compliance (%)": 0.20,
    "Avg Lead Time (Days)":        0.10,
    "Documentation Accuracy (%)":  0.10,
}

def lead_score(lead_days):
    """Convert lead time to 0-100 score (lower days = higher score)."""
    if lead_days <= 4.0:
        return 100
    elif lead_days <= 5.0:
        return 90
    elif lead_days <= 6.0:
        return 80
    elif lead_days <= 7.0:
        return 70
    else:
        return 60

def status(score):
    if score >= 90:
        return "Preferred"
    elif score >= 75:
        return "Monitor"
    else:
        return "Escalate"

def status_color(s):
    return {"Preferred": "00B050", "Monitor": "FFC000", "Escalate": "FF0000"}[s]

def build_records():
    records = []
    for supplier in SUPPLIERS:
        p = PROFILES[supplier]
        for month in MONTHS:
            noise = lambda base, sd=2: round(min(100, max(50, np.random.normal(base, sd))), 1)
            otd  = noise(p["otd"])
            acc  = noise(p["acc"])
            svc  = noise(p["svc"])
            lead = round(max(2.5, np.random.normal(p["lead"], 0.3)), 1)
            doc  = noise(p["doc"])

            ls = lead_score(lead)
            weighted = round(
                otd  * WEIGHTS["On-Time Delivery (%)"] +
                acc  * WEIGHTS["Freight Accuracy (%)"] +
                svc  * WEIGHTS["Service Level Compliance (%)"] +
                ls   * WEIGHTS["Avg Lead Time (Days)"] +
                doc  * WEIGHTS["Documentation Accuracy (%)"],
                1
            )
            records.append({
                "Supplier":                      supplier,
                "Month":                         month,
                "On-Time Delivery (%)":          otd,
                "Freight Accuracy (%)":          acc,
                "Service Level Compliance (%)":  svc,
                "Avg Lead Time (Days)":          lead,
                "Documentation Accuracy (%)":    doc,
                "Weighted Score":                weighted,
                "Status":                        status(weighted),
            })
    return pd.DataFrame(records)

# ── Excel Output ─────────────────────────────────────────────────────────────

NAVY   = "1B3A6B"
WHITE  = "FFFFFF"
LGREY  = "F2F2F2"
MGREY  = "D9D9D9"

def thin_border():
    s = Side(style="thin", color="CCCCCC")
    return Border(left=s, right=s, top=s, bottom=s)

def write_excel(df, path):
    wb = openpyxl.Workbook()

    # ── Sheet 1: Summary Scorecard ──────────────────────────────────────────
    ws = wb.active
    ws.title = "Supplier Scorecard"

    # Title block
    ws.merge_cells("A1:I1")
    ws["A1"] = "Supplier Performance Scorecard — H1 2025"
    ws["A1"].font = Font(name="Calibri", bold=True, size=14, color=WHITE)
    ws["A1"].fill = PatternFill("solid", fgColor=NAVY)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:I2")
    ws["A2"] = "Freight Supplier KPI Framework  |  Metrics: On-Time Delivery, Freight Accuracy, Service Level, Lead Time, Documentation"
    ws["A2"].font = Font(name="Calibri", size=9, color="555555")
    ws["A2"].alignment = Alignment(horizontal="center")
    ws.row_dimensions[2].height = 16

    # Summary: average per supplier across all months
    summary = df.groupby("Supplier").agg({
        "On-Time Delivery (%)":          "mean",
        "Freight Accuracy (%)":          "mean",
        "Service Level Compliance (%)":  "mean",
        "Avg Lead Time (Days)":          "mean",
        "Documentation Accuracy (%)":    "mean",
        "Weighted Score":                "mean",
    }).round(1).reset_index()
    summary["Status"] = summary["Weighted Score"].apply(status)
    summary["Rank"] = summary["Weighted Score"].rank(ascending=False).astype(int)
    summary = summary.sort_values("Rank")

    headers = [
        "Rank", "Supplier", "On-Time Delivery (%)", "Freight Accuracy (%)",
        "Service Level (%)", "Avg Lead Time (Days)", "Documentation (%)",
        "Weighted Score", "Status"
    ]

    # Header row
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=4, column=col, value=h)
        cell.font = Font(name="Calibri", bold=True, size=10, color=WHITE)
        cell.fill = PatternFill("solid", fgColor="2E5B9A")
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
        cell.border = thin_border()
    ws.row_dimensions[4].height = 30

    col_map = [
        "Rank", "Supplier",
        "On-Time Delivery (%)", "Freight Accuracy (%)",
        "Service Level Compliance (%)", "Avg Lead Time (Days)",
        "Documentation Accuracy (%)", "Weighted Score", "Status"
    ]

    for r, row in enumerate(summary.itertuples(index=False), 5):
        fill_color = LGREY if r % 2 == 0 else WHITE
        row_dict = {k: v for k, v in zip(summary.columns, row)}
        for c, col in enumerate(col_map, 1):
            val = row_dict[col]
            cell = ws.cell(row=r, column=c, value=val)
            cell.font = Font(name="Calibri", size=10)
            cell.alignment = Alignment(horizontal="center")
            cell.border = thin_border()
            if col == "Status":
                sc = status_color(val)
                cell.fill = PatternFill("solid", fgColor=sc)
                cell.font = Font(name="Calibri", size=10, bold=True, color=WHITE)
            elif col == "Supplier":
                cell.alignment = Alignment(horizontal="left")
                cell.fill = PatternFill("solid", fgColor=fill_color)
            elif col == "Weighted Score":
                cell.font = Font(name="Calibri", size=10, bold=True)
                cell.fill = PatternFill("solid", fgColor=fill_color)
            else:
                cell.fill = PatternFill("solid", fgColor=fill_color)

    # Column widths
    col_widths = [6, 24, 16, 16, 16, 16, 14, 14, 12]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # Legend
    leg_row = 5 + len(summary) + 2
    ws.merge_cells(f"A{leg_row}:C{leg_row}")
    ws[f"A{leg_row}"] = "Status Legend:"
    ws[f"A{leg_row}"].font = Font(name="Calibri", bold=True, size=9)

    for i, (label, color) in enumerate([("Preferred (≥90)", "00B050"), ("Monitor (75–89)", "FFC000"), ("Escalate (<75)", "FF0000")], 1):
        cell = ws.cell(row=leg_row + 1, column=i * 2 - 1, value=label)
        cell.fill = PatternFill("solid", fgColor=color)
        cell.font = Font(name="Calibri", size=9, bold=True, color=WHITE)
        cell.alignment = Alignment(horizontal="center")

    # ── Sheet 2: Monthly Detail ─────────────────────────────────────────────
    ws2 = wb.create_sheet("Monthly Detail")
    ws2.merge_cells("A1:I1")
    ws2["A1"] = "Monthly Supplier Performance Detail — H1 2025"
    ws2["A1"].font = Font(name="Calibri", bold=True, size=13, color=WHITE)
    ws2["A1"].fill = PatternFill("solid", fgColor=NAVY)
    ws2["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws2.row_dimensions[1].height = 26

    detail_cols = [
        "Supplier", "Month", "On-Time Delivery (%)", "Freight Accuracy (%)",
        "Service Level Compliance (%)", "Avg Lead Time (Days)",
        "Documentation Accuracy (%)", "Weighted Score", "Status"
    ]
    for c, h in enumerate(detail_cols, 1):
        cell = ws2.cell(row=3, column=c, value=h)
        cell.font = Font(name="Calibri", bold=True, size=10, color=WHITE)
        cell.fill = PatternFill("solid", fgColor="2E5B9A")
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
        cell.border = thin_border()
    ws2.row_dimensions[3].height = 28

    detail_df = df[detail_cols].sort_values(["Supplier", "Month"])
    for r, row in enumerate(detail_df.itertuples(index=False), 4):
        fill_color = LGREY if r % 2 == 0 else WHITE
        row_dict = dict(zip(detail_cols, row))
        for c, col in enumerate(detail_cols, 1):
            val = row_dict[col]
            cell = ws2.cell(row=r, column=c, value=val)
            cell.font = Font(name="Calibri", size=9)
            cell.alignment = Alignment(horizontal="center")
            cell.border = thin_border()
            if col == "Status":
                sc = status_color(val)
                cell.fill = PatternFill("solid", fgColor=sc)
                cell.font = Font(name="Calibri", size=9, bold=True, color=WHITE)
            else:
                cell.fill = PatternFill("solid", fgColor=fill_color)
                if col == "Supplier":
                    cell.alignment = Alignment(horizontal="left")

    detail_widths = [24, 12, 16, 16, 16, 16, 14, 14, 12]
    for i, w in enumerate(detail_widths, 1):
        ws2.column_dimensions[get_column_letter(i)].width = w

    # ── Sheet 3: Escalation Report ──────────────────────────────────────────
    ws3 = wb.create_sheet("Escalation Report")
    ws3.merge_cells("A1:F1")
    ws3["A1"] = "Escalation Report — Suppliers Requiring Immediate Action"
    ws3["A1"].font = Font(name="Calibri", bold=True, size=13, color=WHITE)
    ws3["A1"].fill = PatternFill("solid", fgColor="C00000")
    ws3["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws3.row_dimensions[1].height = 26

    esc = summary[summary["Status"] == "Escalate"][["Rank", "Supplier", "Weighted Score", "On-Time Delivery (%)", "Freight Accuracy (%)", "Status"]].copy()

    ws3["A3"] = f"Generated: {date.today().strftime('%d %B %Y')}  |  Suppliers below 75% weighted score require management review and corrective action plan."
    ws3["A3"].font = Font(name="Calibri", size=9, color="555555")

    esc_headers = ["Rank", "Supplier", "Weighted Score", "On-Time Delivery (%)", "Freight Accuracy (%)", "Status"]
    for c, h in enumerate(esc_headers, 1):
        cell = ws3.cell(row=5, column=c, value=h)
        cell.font = Font(name="Calibri", bold=True, size=10, color=WHITE)
        cell.fill = PatternFill("solid", fgColor="C00000")
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin_border()

    for r, row in enumerate(esc.itertuples(index=False), 6):
        for c, val in enumerate(row, 1):
            cell = ws3.cell(row=r, column=c, value=val)
            cell.font = Font(name="Calibri", size=10)
            cell.alignment = Alignment(horizontal="center")
            cell.border = thin_border()
            cell.fill = PatternFill("solid", fgColor="FFF2CC")

    esc_widths = [8, 26, 16, 20, 20, 12]
    for i, w in enumerate(esc_widths, 1):
        ws3.column_dimensions[get_column_letter(i)].width = w

    wb.save(path)
    print(f"Excel saved: {path}")
    return summary

# ── HTML Dashboard ───────────────────────────────────────────────────────────

def write_html(df, summary, path):
    # Build chart data
    suppliers = summary["Supplier"].tolist()
    scores = summary["Weighted Score"].tolist()
    statuses = summary["Status"].tolist()
    bar_colors = [{"Preferred": "#00B050", "Monitor": "#FFC000", "Escalate": "#E24B4A"}[s] for s in statuses]

    # Monthly trend for top 3 suppliers
    top3 = summary.head(3)["Supplier"].tolist()
    trend_data = {}
    months = MONTHS
    for sup in top3:
        trend_data[sup] = df[df["Supplier"] == sup].sort_values("Month")["Weighted Score"].tolist()

    summary_json = json.dumps({
        "suppliers": suppliers,
        "scores": scores,
        "colors": bar_colors,
        "statuses": statuses,
        "top3": top3,
        "months": months,
        "trends": trend_data,
    })

    # Status counts
    preferred = (summary["Status"] == "Preferred").sum()
    monitor   = (summary["Status"] == "Monitor").sum()
    escalate  = (summary["Status"] == "Escalate").sum()

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Supplier Scorecard Dashboard — H1 2025</title>
<script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.js"></script>
<style>
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{ font-family: 'Segoe UI', Calibri, sans-serif; background: #F4F6F9; color: #1a1a1a; }}
  header {{ background: #1B3A6B; color: #fff; padding: 20px 32px; }}
  header h1 {{ font-size: 20px; font-weight: 600; }}
  header p {{ font-size: 13px; opacity: 0.75; margin-top: 4px; }}
  .container {{ max-width: 1100px; margin: 0 auto; padding: 24px 20px; }}
  .metric-row {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 14px; margin-bottom: 24px; }}
  .metric {{ background: #fff; border-radius: 8px; padding: 16px 20px; border: 0.5px solid #e0e0e0; }}
  .metric-label {{ font-size: 11px; color: #666; text-transform: uppercase; letter-spacing: 0.04em; margin-bottom: 6px; }}
  .metric-value {{ font-size: 28px; font-weight: 600; line-height: 1; }}
  .metric-sub {{ font-size: 12px; color: #888; margin-top: 4px; }}
  .green {{ color: #00B050; }} .amber {{ color: #E6A800; }} .red {{ color: #E24B4A; }} .navy {{ color: #1B3A6B; }}
  .charts-row {{ display: grid; grid-template-columns: 2fr 1fr; gap: 16px; margin-bottom: 24px; }}
  .card {{ background: #fff; border-radius: 8px; padding: 20px; border: 0.5px solid #e0e0e0; }}
  .card h2 {{ font-size: 13px; font-weight: 600; color: #1B3A6B; margin-bottom: 16px; text-transform: uppercase; letter-spacing: 0.03em; }}
  .trend-row {{ display: grid; grid-template-columns: 1fr 1fr; gap: 16px; margin-bottom: 24px; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 13px; }}
  th {{ background: #1B3A6B; color: #fff; padding: 9px 12px; text-align: left; font-weight: 500; font-size: 12px; }}
  td {{ padding: 8px 12px; border-bottom: 0.5px solid #eee; }}
  tr:nth-child(even) td {{ background: #F8F9FB; }}
  .badge {{ display: inline-block; font-size: 11px; font-weight: 600; padding: 3px 10px; border-radius: 20px; color: #fff; }}
  .badge-pref {{ background: #00B050; }}
  .badge-mon  {{ background: #E6A800; }}
  .badge-esc  {{ background: #E24B4A; }}
  footer {{ text-align: center; font-size: 12px; color: #aaa; padding: 24px; border-top: 0.5px solid #e0e0e0; margin-top: 8px; }}
</style>
</head>
<body>
<header>
  <h1>Supplier Performance Scorecard — H1 2025</h1>
  <p>Freight Supplier KPI Framework &nbsp;|&nbsp; Metrics: On-Time Delivery, Freight Accuracy, Service Level Compliance, Lead Time, Documentation &nbsp;|&nbsp; Generated {date.today().strftime('%d %B %Y')}</p>
</header>
<div class="container">
  <div class="metric-row">
    <div class="metric">
      <div class="metric-label">Total Suppliers</div>
      <div class="metric-value navy">10</div>
      <div class="metric-sub">Active H1 2025</div>
    </div>
    <div class="metric">
      <div class="metric-label">Preferred</div>
      <div class="metric-value green">{preferred}</div>
      <div class="metric-sub">Score ≥ 90%</div>
    </div>
    <div class="metric">
      <div class="metric-label">Monitor</div>
      <div class="metric-value amber">{monitor}</div>
      <div class="metric-sub">Score 75–89%</div>
    </div>
    <div class="metric">
      <div class="metric-label">Escalate</div>
      <div class="metric-value red">{escalate}</div>
      <div class="metric-sub">Score &lt; 75% — action required</div>
    </div>
  </div>

  <div class="charts-row">
    <div class="card">
      <h2>Weighted Score by Supplier</h2>
      <div style="position:relative;height:280px;">
        <canvas id="barChart" role="img" aria-label="Bar chart of weighted supplier scores"></canvas>
      </div>
    </div>
    <div class="card">
      <h2>Status Distribution</h2>
      <div style="position:relative;height:280px;">
        <canvas id="doughnut" role="img" aria-label="Doughnut chart of supplier status distribution"></canvas>
      </div>
    </div>
  </div>

  <div class="trend-row">
    <div class="card">
      <h2>Monthly Score Trend — Top 3 Suppliers</h2>
      <div style="position:relative;height:220px;">
        <canvas id="trendChart" role="img" aria-label="Line chart of monthly scores for top 3 suppliers"></canvas>
      </div>
    </div>
    <div class="card">
      <h2>Escalation Summary</h2>
      <table>
        <tr><th>Supplier</th><th>Score</th><th>Status</th></tr>
        {"".join(
            f'<tr><td>{row["Supplier"]}</td><td><strong>{row["Weighted Score"]}</strong></td><td><span class="badge badge-esc">Escalate</span></td></tr>'
            for _, row in summary[summary["Status"] == "Escalate"].iterrows()
        )}
        {"".join(
            f'<tr><td>{row["Supplier"]}</td><td><strong>{row["Weighted Score"]}</strong></td><td><span class="badge badge-mon">Monitor</span></td></tr>'
            for _, row in summary[summary["Status"] == "Monitor"].iterrows()
        )}
      </table>
    </div>
  </div>

  <div class="card">
    <h2>Full Supplier Ranking</h2>
    <table>
      <tr>
        <th>#</th><th>Supplier</th>
        <th>On-Time Delivery (%)</th><th>Freight Accuracy (%)</th>
        <th>Service Level (%)</th><th>Lead Time (Days)</th>
        <th>Documentation (%)</th><th>Weighted Score</th><th>Status</th>
      </tr>
      {"".join(
          f'''<tr>
            <td>{row["Rank"]}</td>
            <td><strong>{row["Supplier"]}</strong></td>
            <td>{row["On-Time Delivery (%)"]}</td>
            <td>{row["Freight Accuracy (%)"]}</td>
            <td>{row["Service Level Compliance (%)"]}</td>
            <td>{row["Avg Lead Time (Days)"]}</td>
            <td>{row["Documentation Accuracy (%)"]}</td>
            <td><strong>{row["Weighted Score"]}</strong></td>
            <td><span class="badge badge-{'pref' if row['Status']=='Preferred' else 'mon' if row['Status']=='Monitor' else 'esc'}">{row["Status"]}</span></td>
          </tr>'''
          for _, row in summary.iterrows()
      )}
    </table>
  </div>
</div>
<footer>Supplier Scorecard Automation &nbsp;|&nbsp; Portfolio Project — N M Ziyaf &nbsp;|&nbsp; Replicates KPI framework delivered at EFL Global (anonymised data)</footer>

<script>
const d = {summary_json};

new Chart(document.getElementById('barChart'), {{
  type: 'bar',
  data: {{
    labels: d.suppliers,
    datasets: [{{
      label: 'Weighted Score',
      data: d.scores,
      backgroundColor: d.colors,
      borderRadius: 4,
    }}]
  }},
  options: {{
    responsive: true, maintainAspectRatio: false,
    plugins: {{ legend: {{ display: false }} }},
    scales: {{
      x: {{ ticks: {{ font: {{ size: 10 }}, maxRotation: 35 }} }},
      y: {{ min: 50, max: 100, ticks: {{ font: {{ size: 10 }} }}, grid: {{ color: '#f0f0f0' }} }}
    }}
  }}
}});

new Chart(document.getElementById('doughnut'), {{
  type: 'doughnut',
  data: {{
    labels: ['Preferred', 'Monitor', 'Escalate'],
    datasets: [{{
      data: [{preferred}, {monitor}, {escalate}],
      backgroundColor: ['#00B050', '#FFC000', '#E24B4A'],
      borderWidth: 2, borderColor: '#fff'
    }}]
  }},
  options: {{
    responsive: true, maintainAspectRatio: false,
    plugins: {{
      legend: {{ position: 'bottom', labels: {{ font: {{ size: 11 }}, padding: 16 }} }}
    }}
  }}
}});

const trendColors = ['#1B3A6B', '#00B050', '#E6A800'];
new Chart(document.getElementById('trendChart'), {{
  type: 'line',
  data: {{
    labels: d.months,
    datasets: d.top3.map((sup, i) => ({{
      label: sup,
      data: d.trends[sup],
      borderColor: trendColors[i],
      backgroundColor: trendColors[i] + '22',
      tension: 0.3,
      pointRadius: 4,
      borderWidth: 2,
    }}))
  }},
  options: {{
    responsive: true, maintainAspectRatio: false,
    plugins: {{ legend: {{ position: 'bottom', labels: {{ font: {{ size: 11 }}, padding: 12 }} }} }},
    scales: {{
      y: {{ min: 85, max: 100, ticks: {{ font: {{ size: 10 }} }}, grid: {{ color: '#f0f0f0' }} }},
      x: {{ ticks: {{ font: {{ size: 10 }} }} }}
    }}
  }}
}});
</script>
</body>
</html>"""

    with open(path, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"HTML saved: {path}")


# ── Main ─────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    output_dir = os.path.dirname(os.path.abspath(__file__))
    df = build_records()

    excel_path = os.path.join(output_dir, "supplier_scorecard_H1_2025.xlsx")
    html_path  = os.path.join(output_dir, "supplier_scorecard_dashboard.html")

    summary = write_excel(df, excel_path)
    write_html(df, summary, html_path)

    print("\nDone. Files generated:")
    print(f"  {excel_path}")
    print(f"  {html_path}")
    print(f"\nSupplier summary:")
    print(summary[["Rank", "Supplier", "Weighted Score", "Status"]].to_string(index=False))
