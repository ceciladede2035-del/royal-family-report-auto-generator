# utils/web_exporter.py

from __future__ import annotations
from pathlib import Path
from datetime import datetime
from typing import Any, Dict, List

from jinja2 import Environment, BaseLoader, select_autoescape


# -----------------------------
# Formatting helpers (Jinja filters)
# -----------------------------
def fmt_kes_int(x: Any) -> str:
    """KES with thousands separators, 0 decimals (e.g., 12,345). Treats None as 0."""
    try:
        return f"{float(x):,.0f}"
    except Exception:
        return "0"


def fmt_kes_2dp(x: Any) -> str:
    """KES with thousands separators, 2 decimals (e.g., 12,345.67). Treats None as 0."""
    try:
        return f"{float(x):,.2f}"
    except Exception:
        return "0.00"


def fmt_pct(x: Any) -> str:
    try:
        return f"{float(x):.1f}%"
    except Exception:
        return "0.0%"


# -----------------------------
# Template (kept inline for easy copy/paste)
# -----------------------------
HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <title>Royal Family Financial Report</title>
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <style>
    :root { --ink:#1f2937; --muted:#6b7280; --light:#f9fafb; --line:#e5e7eb; --brand:#0ea5e9; }
    *{box-sizing:border-box}
    body{font-family:"Segoe UI", Roboto, Arial, sans-serif;color:var(--ink);margin:0;padding:24px;background:#fff}
    header{margin-bottom:16px}
    h1{margin:0 0 4px 0;font-size:22px;letter-spacing:.2px}
    .subtle{color:var(--muted);font-size:13px}
    .badge{display:inline-block;padding:2px 8px;background:var(--light);border:1px solid var(--line);border-radius:999px;font-size:12px;color:var(--muted)}
    .toolbar{display:flex;gap:8px;align-items:center;margin:8px 0 20px}
    button#print{padding:8px 12px;border:1px solid var(--brand);background:#fff;color:var(--brand);border-radius:8px;cursor:pointer;font-weight:600}
    section{margin:20px 0 28px}
    h2{font-size:18px;margin:0 0 12px 0;border-left:4px solid var(--brand);padding-left:8px}
    p{margin:6px 0;line-height:1.38}
    .card{border:1px solid var(--line);border-radius:8px;padding:12px;background:#fff}
    table{width:100%;border-collapse:collapse}
    th,td{border:1px solid var(--line);padding:6px 8px;font-size:13px;vertical-align:top}
    th{background:var(--light);text-align:left}
    tfoot td{font-weight:700;background:#fafafa}
    .right{text-align:right}
    .center{text-align:center}
    .muted{color:var(--muted)}
    .small{font-size:12px}
    .nowrap{white-space:nowrap}
    @media print{
      .toolbar{display:none}
      body{padding:0}
      header{margin-bottom:8px}
      section{break-inside:avoid;page-break-inside:avoid}
    }
  </style>
</head>
<body>
  <header>
    <h1>ROYAL FAMILY FINANCIAL REPORT</h1>
    <div class="subtle">
      <div>{{ reporting_window_line }}</div>
      <div>Generated on: {{ generated_on }}</div>
    </div>
    <div class="toolbar">
      <span class="badge">Local export (.html → Print to PDF)</span>
      <button id="print" onclick="window.print()">Download / Print as PDF</button>
    </div>
  </header>

  <section id="intro">
    <h2>1. Introduction</h2>
    <p>The Royal Family Society continues to uphold its founding principles of collective investment, transparency,
       and disciplined financial management.</p>
    <p>
      Between January and {{ intro_month }} {{ intro_year }},
      the Society recorded steady financial growth, reflecting prudent fund utilization, sound governance, and
      strong member participation.
    </p>
  </section>

  <section id="cash-summary">
    <h2>2. Cash &amp; Summary</h2>

    {% if cash_paragraph %}
    <p>
      During <strong>{{ cash_paragraph.month }}</strong>, the Society received total member contributions amounting to
      <strong>{{ cash_paragraph.total_contrib | kes0 }}</strong>.
      From this sum, cash transfers to Madison Money Market totaled
      <strong>{{ cash_paragraph.sent_to_mmf | kes0 }}</strong>
      {% if cash_paragraph.mmf_share_pct is not none %} (<strong>{{ cash_paragraph.mmf_share_pct | pct }}</strong> of total contributions){% endif %}.
      The Society earned <strong>{{ cash_paragraph.interest_earned | kes2 }}</strong> in interest over the reporting period.
      Bank charges for the period were <strong>{{ cash_paragraph.bank_charges | kes0 }}</strong>.
      Following these transactions, the Society closed the period with a cash balance of
      <strong>{{ cash_paragraph.cash_at_bank | kes0 }}</strong>, as summarized below.
    </p>
    {% endif %}

    <div class="card">
      <table>
        <thead><tr><th>Metric</th><th class="right">Amount (KES)</th></tr></thead>
        <tbody>
          <tr><td>Total Contributions</td><td class="right">{{ summary.total_contributions | kes0 }}</td></tr>
          <tr><td>Sent to MMF</td><td class="right">{{ summary.sent_to_mmf | kes0 }}</td></tr>
          <tr><td>Interest Earned</td><td class="right">{{ summary.interest_earned | kes2 }}</td></tr>
          <tr><td>Bank Charges</td><td class="right">{{ summary.bank_charges | kes0 }}</td></tr>
          <tr><td><strong>Cash at Bank</strong></td><td class="right"><strong>{{ summary.cash_at_bank | kes0 }}</strong></td></tr>
        </tbody>
      </table>
    </div>

    <div class="card" style="margin-top:10px;">
      <div class="small muted" style="margin-bottom:6px;">Recent Activity</div>
      {% if recent_activity %}
      <table>
        <thead><tr><th>Month</th><th>Type</th><th>Details</th></tr></thead>
        <tbody>
          {% for r in recent_activity %}
          <tr>
            <td class="nowrap">{{ r.Month }}</td>
            <td class="nowrap">{{ r.Type }}</td>
            <td>{{ r.Details }}</td>
          </tr>
          {% endfor %}
        </tbody>
      </table>
      {% else %}
      <div class="small muted">(No recent activity captured.)</div>
      {% endif %}
    </div>
  </section>

  <section id="member-performance">
    <h2>3. Member Contributions vs Target</h2>
    <div class="card">
      <table>
        <thead>
          <tr>
            <th>Member</th>
            <th class="right">Contributed (KES)</th>
            <th class="right">Target (KES)</th>
            <th class="right">Performance %</th>
          </tr>
        </thead>
        <tbody>
          {% for row in perf_rows %}
          <tr>
            <td>{{ row.Member }}</td>
            <td class="right">{{ row.TotalContributed | kes0 }}</td>
            <td class="right">{{ row.Target | kes0 }}</td>
            <td class="right">{{ row.PerformancePct | pct }}</td>
          </tr>
          {% endfor %}
        </tbody>
        <tfoot>
          <tr>
            <td><strong>TOTAL</strong></td>
            <td class="right"><strong>{{ perf_totals.total_contrib | kes0 }}</strong></td>
            <td class="right"><strong>{{ perf_totals.total_target | kes0 }}</strong></td>
            <td></td>
          </tr>
        </tfoot>
      </table>
    </div>
  </section>

  <section id="member-contribs">
    <h2>3b. Member Balances &amp; Contributions by Month</h2>
    <div class="card">
      {% if contrib.block_rows and contrib.months %}
      <table>
        <thead>
          <tr>
            <th>Member</th>
            <th class="right">Opening Bal (KES)</th>
            {% for m in contrib.months %}<th class="right">{{ m }}</th>{% endfor %}
            <th class="right">Closing Bal (KES)</th>
            <th class="right">% of Group Total</th>
          </tr>
        </thead>
        <tbody>
          {% for r in contrib.block_rows %}
          <tr>
            <td>{{ r.Member }}</td>
            <td class="right">{{ r.OpeningBal | kes0 }}</td>
            {% for m in contrib.months %}
              <td class="right">{{ (r.by_month.get(m, 0.0)) | kes0 }}</td>
            {% endfor %}
            <td class="right">{{ r.ClosingBal | kes0 }}</td>
            <td class="right">{{ r.GroupPct | pct }}</td>
          </tr>
          {% endfor %}
        </tbody>
        <tfoot>
          <tr>
            <td>TOTAL</td>
            <td class="right">{{ contrib.totals.opening | kes0 }}</td>
            {% for m in contrib.months %}
              <td class="right">{{ contrib.totals.by_month[m] | kes0 }}</td>
            {% endfor %}
            <td class="right">{{ contrib.totals.closing | kes0 }}</td>
            <td class="right">100.0%</td>
          </tr>
        </tfoot>
      </table>
      {% else %}
      <div class="small muted">(No breakdown available.)</div>
      {% endif %}
    </div>
  </section>

  <section id="member-value">
    <h2>4. Member Value Summary (Money + Attendance)</h2>
    <div class="card">
      {% if value.rows %}
      <table>
        <thead>
          <tr>
            <th>Member</th>
            <th class="right">Contributed (KES)</th>
            <th class="right">InterestToDate (KES)</th>
            <th class="right">TotalPosition (KES)</th>
            <th class="center">Meetings</th>
            <th class="right">Attendance %</th>
          </tr>
        </thead>
        <tbody>
          {% for r in value.rows %}
          <tr>
            <td>{{ r.Member }}</td>
            <td class="right">{{ r.Contributed | kes0 }}</td>
            <td class="right">{{ r.InterestToDate | kes2 }}</td>
            <td class="right">{{ r.TotalPosition | kes0 }}</td>
            <td class="center">{{ r.MeetingsAttended }}/{{ r.TotalMeetings }}</td>
            <td class="right">{{ r.AttendancePct | pct }}</td>
          </tr>
          {% endfor %}
        </tbody>
        <tfoot>
          <tr>
            <td>TOTAL</td>
            <td class="right">{{ value.totals.contributed | kes0 }}</td>
            <td class="right">{{ value.totals.interest | kes2 }}</td>
            <td class="right">{{ value.totals.position | kes0 }}</td>
            <td></td><td></td>
          </tr>
        </tfoot>
      </table>
      {% else %}
      <div class="small muted">(No member value data.)</div>
      {% endif %}
    </div>
  </section>

  <section id="attendance-matrix">
    <h2>4b. Meeting Attendance by Month (1=Present, 0=Absent)</h2>
    <div class="card">
      {% if att.months and att.rows %}
      <table>
        <thead>
          <tr>
            <th>Member</th>
            {% for m in att.months %}<th class="center">{{ m }}</th>{% endfor %}
            <th class="center">Total</th>
          </tr>
        </thead>
        <tbody>
          {% for r in att.rows %}
          <tr>
            <td>{{ r.Member }}</td>
            {% set row_total = 0 %}
            {% for m in att.months %}
              {% set val = r.by_month.get(m, 0) %}
              {% set row_total = row_total + val %}
              <td class="center">{{ val }}</td>
            {% endfor %}
            <td class="center">{{ row_total }}</td>
          </tr>
          {% endfor %}
        </tbody>
        <tfoot>
          <tr>
            <td>Total Present</td>
            {% for m in att.months %}<td class="center">{{ att.month_totals[m] }}</td>{% endfor %}
            <td class="center">{{ att.grand_total }}</td>
          </tr>
          <tr>
            <td>Group %</td>
            {% for m in att.months %}<td class="center">{{ att.month_pct[m] | pct }}</td>{% endfor %}
            <td class="center">-</td>
          </tr>
        </tfoot>
      </table>
      {% else %}
      <div class="small muted">(No attendance detail available in this period.)</div>
      {% endif %}
    </div>
  </section>

  <section id="interest-allocation">
    <h2>5. Interest Allocation by Month (KES per member)</h2>
    <div class="card">
      {% if interest.members %}
      <table>
        <thead>
          <tr>
            <th>Member</th>
            {% for m in interest.months %}<th class="right">{{ m }}</th>{% endfor %}
            <th class="right">Total (KES)</th>
          </tr>
        </thead>
        <tbody>
          {% for mem in interest.members %}
          <tr>
            <td>{{ mem }}</td>
            {% for m in interest.months %}
              <td class="right">{{ interest.matrix[mem][m] | kes2 }}</td>
            {% endfor %}
            <td class="right">{{ interest.row_totals[mem] | kes2 }}</td>
          </tr>
          {% endfor %}
        </tbody>
        <tfoot>
          <tr>
            <td>TOTAL</td>
            {% for m in interest.months %}<td class="right">{{ interest.col_totals[m] | kes2 }}</td>{% endfor %}
            <td class="right">{{ interest.grand_total | kes2 }}</td>
          </tr>
        </tfoot>
      </table>
      {% else %}
      <div class="small muted">(No interest allocation data.)</div>
      {% endif %}
    </div>
  </section>

  <footer class="small muted" style="margin-top:28px;">
    Generated automatically on {{ generated_on }} · Royal Family Society
  </footer>
</body>
</html>
"""


# -----------------------------
# Export function
# -----------------------------
def export_html(summary: Dict[str, Any], out_path: str | None = None) -> str:
    """
    Render the HTML report with correct totals + number formatting.
    Returns the path to the written HTML file.
    """
    # Jinja environment with filters
    env = Environment(
        loader=BaseLoader(),
        autoescape=select_autoescape(["html"]),
        trim_blocks=True,
        lstrip_blocks=True,
    )
    env.filters["kes0"] = fmt_kes_int
    env.filters["kes2"] = fmt_kes_2dp
    env.filters["pct"] = fmt_pct

    tmpl = env.from_string(HTML_TEMPLATE)

    # --- Reporting window line ---
    reporting_window_line = summary.get(
        "reporting_window_line", "Reporting Window: All data")
    generated_on = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    # --- Intro line parts ---
    intro_month = summary.get("through_month") or "the report month"
    intro_year = summary.get("year_filter") or ""

    # --- Recent activity (already in desired Month|Type|Details structure) ---
    recent_activity = summary.get("recent_activity_rows", [])

    # --- Cash paragraph (use month & aggregates) ---
    cash_paragraph = None
    if summary.get("through_month"):
        # percentage of total contribution that went to MMF (abs value for ratio)
        total_contrib = float(summary.get("total_contributions", 0.0))
        sent_to_mmf = float(summary.get("sent_to_mmf", 0.0))
        mmf_share_pct = abs(sent_to_mmf) / total_contrib * \
            100 if total_contrib else None

        cash_paragraph = {
            "month": summary["through_month"],
            "total_contrib": total_contrib,
            "sent_to_mmf": sent_to_mmf,
            "mmf_share_pct": mmf_share_pct,
            "interest_earned": float(summary.get("interest_earned", 0.0)),
            "bank_charges": float(summary.get("bank_charges", 0.0)),
            "cash_at_bank": float(summary.get("cash_at_bank", 0.0)),
        }

    # --- 3. Member Contributions vs Target (rows + totals) ---
    perf_rows: List[Dict[str, Any]] = summary.get("member_performance", [])
    perf_total_contrib = sum(
        float(r.get("TotalContributed", 0.0)) for r in perf_rows)
    perf_total_target = sum(float(r.get("Target", 0.0)) for r in perf_rows)
    perf_totals = {"total_contrib": perf_total_contrib,
                   "total_target": perf_total_target}

    # --- 3b. Member Balances & Contributions by Month ---
    block = summary.get("contribution_matrix_balanced", {}) or {}
    months: List[str] = block.get("months", [])
    rows: List[Dict[str, Any]] = block.get("rows", [])

    # compute group_total (sum of closing)
    group_total = sum(float(r.get("ClosingBal", 0.0)) for r in rows) or 0.0

    # precompute row % and column totals
    by_month_totals = {m: 0.0 for m in months}
    opening_total = 0.0
    closing_total = 0.0
    block_rows = []
    for r in rows:
        opening_total += float(r.get("OpeningBal", 0.0))
        closing_total += float(r.get("ClosingBal", 0.0))
        # accumulate per-month totals
        bm = r.get("by_month") or {}
        for m in months:
            by_month_totals[m] += float(bm.get(m, 0.0))
        # attach group pct
        pct = (float(r.get("ClosingBal", 0.0)) /
               group_total * 100) if group_total else 0.0
        rr = dict(r)
        rr["GroupPct"] = pct
        block_rows.append(rr)

    contrib = {
        "months": months,
        "block_rows": block_rows,
        "totals": {
            "opening": opening_total,
            "by_month": by_month_totals,
            "closing": closing_total,
        },
    }

    # --- 4. Member Value Summary (Money + Attendance) ---
    value_rows = summary.get("member_value_report", []) or []
    v_contrib = sum(float(r.get("Contributed", 0.0)) for r in value_rows)
    v_interest = sum(float(r.get("InterestToDate", 0.0)) for r in value_rows)
    v_position = sum(float(r.get("TotalPosition", 0.0)) for r in value_rows)
    value = {
        "rows": value_rows,
        "totals": {"contributed": v_contrib, "interest": v_interest, "position": v_position},
    }

    # --- 4b. Attendance matrix (add month totals & grand total) ---
    att = summary.get("attendance_matrix", {}) or {}
    att_months: List[str] = att.get("months", []) or []
    att_rows: List[Dict[str, Any]] = att.get("rows", []) or []
    # month totals
    month_totals = {m: 0 for m in att_months}
    for r in att_rows:
        bm = r.get("by_month", {}) or {}
        for m in att_months:
            month_totals[m] += int(bm.get(m, 0) or 0)
    grand_total_present = sum(month_totals.values())
    # month pct (already in summary or recompute if given counts + num members)
    month_pct = att.get("month_attendance_pct", {}) or {}
    if not month_pct and att_months:
        # derive % if we know member count
        member_count = len(att_rows) if att_rows else 0
        if member_count:
            month_pct = {
                m: (month_totals[m] / (member_count * 1.0) * 100.0) for m in att_months}
        else:
            month_pct = {m: 0.0 for m in att_months}

    att_ctx = {
        "months": att_months,
        "rows": att_rows,
        "month_totals": month_totals,
        "grand_total": grand_total_present,
        "month_pct": month_pct,
    }

    # --- 5. Interest allocation table (matrix + totals) ---
    # Build unified months & members from summary.interest_allocations
    blocks = summary.get("interest_allocations", []) or []
    all_months = sorted({b.get("month") for b in blocks if b.get("month")})
    members = []
    for b in blocks:
        for a in (b.get("allocations") or []):
            mem = a.get("Member")
            if mem and mem not in members:
                members.append(mem)

    # matrix[mem][month] = amount (float)
    matrix = {mem: {m: 0.0 for m in all_months} for mem in members}
    for b in blocks:
        m = b.get("month")
        for a in (b.get("allocations") or []):
            mem = a.get("Member")
            amt = float(a.get("InterestShare", 0.0))
            if mem in matrix and m in matrix[mem]:
                matrix[mem][m] += amt

    row_totals = {mem: sum(matrix[mem][m]
                           for m in all_months) for mem in members}
    col_totals = {m: sum(matrix[mem][m]
                         for mem in members) for m in all_months}
    grand_total = sum(row_totals.values())

    interest_ctx = {
        "months": all_months,
        "members": members,
        "matrix": matrix,
        "row_totals": row_totals,
        "col_totals": col_totals,
        "grand_total": grand_total,
    }

    # Render
    html = tmpl.render(
        summary=summary,
        reporting_window_line=reporting_window_line,
        generated_on=generated_on,
        intro_month=intro_month,
        intro_year=intro_year,
        recent_activity=recent_activity,
        cash_paragraph=cash_paragraph,
        perf_rows=perf_rows,
        perf_totals=perf_totals,
        contrib=contrib,
        value=value,
        att=att_ctx,
        interest=interest_ctx,
    )

    # Write file
    out_dir = Path("backups")
    out_dir.mkdir(parents=True, exist_ok=True)
    if not out_path:
        out_path = out_dir / \
            f"Royal_Family_Report_web_{datetime.now().strftime('%Y-%m-%d_%H-%M-%S')}.html"
    else:
        out_path = Path(out_path)
        out_path.parent.mkdir(parents=True, exist_ok=True)

    out_path.write_text(html, encoding="utf-8")
    return str(out_path)
