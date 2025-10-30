from pathlib import Path
from datetime import datetime
from collections import defaultdict
from docx import Document
from docx.shared import Pt

# ---------- formatting helpers ----------


def _fmt_money(x, dp=2):
    try:
        return f"{float(x):,.{dp}f}"
    except Exception:
        return str(x)


def _fmt_pct(x, dp=1):
    try:
        return f"{float(x):.{dp}f}%"
    except Exception:
        return "0.0%"


def _fmt_int(x):
    try:
        return f"{int(x)}"
    except Exception:
        return str(x)


def _reporting_window_text(summary):
    yf = summary.get("year_filter")
    thru = summary.get("through_month")
    if yf and thru:
        return f"Reporting window: Year = {yf}, Through = {thru}"
    elif yf:
        return f"Reporting window: Year = {yf}"
    else:
        # derive from any month arrays if not explicitly provided
        months = _derive_all_months(summary)
        if months:
            span = f"{months[0]} – {months[-1]}"
            return f"Reporting window: {span}"
        return "Reporting window: All data"


def _derive_all_months(summary):
    """Collect unique months from any section that has month labels."""
    months = []
    m1 = (summary.get("contribution_matrix_balanced") or {}).get("months") or []
    m2 = (summary.get("attendance_matrix") or {}).get("months") or []
    m3 = [blk.get("month") for blk in summary.get(
        "interest_allocations", []) if blk.get("month")]
    # optional: MMF deposits by month
    mmf = summary.get("mmf") or {}
    m4 = list((mmf.get("deposits_by_month") or {}).keys())
    for pool in (m1, m2, m3, m4):
        for m in pool:
            if m and m not in months:
                months.append(m)
    # maintain the order they appear but ensure a deterministic sort if needed:
    try:
        # If months are like "Jan 2025" or "2025-09", try a smart sort
        def _key(m):
            # Try ISO first
            if "-" in m:
                try:
                    dt = datetime.strptime(m, "%Y-%m")
                    return dt
                except Exception:
                    pass
            # Try "Mon YYYY"
            try:
                dt = datetime.strptime(m, "%b %Y")
                return dt
            except Exception:
                pass
            # Try "Month YYYY"
            try:
                dt = datetime.strptime(m, "%B %Y")
                return dt
            except Exception:
                pass
            return datetime.max
        months = sorted(months, key=_key)
    except Exception:
        pass
    return months

# ---------- Word helpers ----------


def _heading(doc, text, size=14, bold=True):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = bold
    run.font.size = Pt(size)


def _normal(doc, text, size=10, bold=False):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.font.size = Pt(size)
    run.bold = bold


def _add_table_header_row(table, headers):
    row = table.add_row().cells
    for i, h in enumerate(headers):
        row[i].text = h
        for run in row[i].paragraphs[0].runs:
            run.bold = True

# ---------- Narrative helpers (new) ----------


def _add_intro_section(doc, summary):
    months = _derive_all_months(summary)
    span_text = f"{months[0]} – {months[-1]}" if months else "the reporting period"
    _heading(doc, "\n1. Introduction", size=14, bold=True)
    _normal(doc,
            "The Royal Family Society continues to uphold its founding principles of collective "
            "investment, transparency, and disciplined financial management.", size=10)
    _normal(doc,
            f"Between {span_text}, the Society recorded steady financial activity, reflecting prudent "
            "fund utilization, sound governance, and member participation.", size=10)


def _add_cash_narrative(doc, summary):
    cash_at_bank = summary.get("cash_at_bank", 0.0)
    sent_to_mmf = summary.get("sent_to_mmf", 0.0)
    interest_earned = summary.get("interest_earned", 0.0)
    bank_charges = summary.get("bank_charges", 0.0)
    thru = summary.get("through_month")

    _normal(doc,
            "The Society maintained a balanced financial position, ensuring adequate liquidity for "
            "operations while maximizing returns through investments in the Madison Money Market Fund (MMF).",
            size=10)
    if thru:
        _normal(doc,
                f"The closing bank balance as of {thru} was KES {_fmt_money(cash_at_bank)}. "
                f"Cumulative transfers to MMF total KES {_fmt_money(sent_to_mmf)}, "
                f"with gross interest accrued of KES {_fmt_money(interest_earned)} and bank charges of "
                f"KES {_fmt_money(bank_charges)}.", size=10)


def _add_overall_position(doc, summary):
    _heading(doc, "\n8. Overall Financial Position", size=14, bold=True)
    _normal(doc,
            "The Society continues to demonstrate strong liquidity management, high member participation, "
            "sound investment allocation, and transparent reporting.", size=10)
    # Light data-aware nudge if targets lag
    perf_rows = summary.get("member_performance") or []
    try:
        total_target = sum(r.get("Target", 0) for r in perf_rows)
        total_contrib = sum(r.get("TotalContributed", 0) for r in perf_rows)
        pct = (total_contrib / total_target * 100.0) if total_target else 0.0
        if pct < 100:
            _normal(doc,
                    f"Annual contribution performance currently stands at {_fmt_pct(pct, 1)} "
                    "of target; a final-quarter push would eliminate the shortfall.", size=10)
    except Exception:
        pass


def _add_conclusion(doc, summary):
    _heading(doc, "\n9. Conclusion", size=14, bold=True)
    _normal(doc,
            "The review confirms that the Royal Family Society stands on solid financial and operational ground. "
            "Through unity, discipline, and transparency, the Society sustains its growth trajectory toward "
            "collective financial empowerment. The Board is encouraged to reinforce contribution consistency "
            "and continue exploring low-risk investment opportunities.", size=10)


def _add_signatures(doc, summary):
    _heading(doc, "\nSIGNATURES", size=12, bold=True)
    table = doc.add_table(rows=4, cols=3)
    table.style = "Table Grid"
    headers = ["Name / Title", "Signature", "Date"]
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = h
        for run in cell.paragraphs[0].runs:
            run.bold = True
    # preset roles
    roles = ["Treasurer", "Secretary", "Chairman"]
    for i, role in enumerate(roles, start=1):
        r = table.rows[i].cells
        r[0].text = role
        r[1].text = ""
        r[2].text = ""

# ---------- Section 1: Cash & Summary ----------


def _add_cash_summary_table(doc, summary):
    total_contrib = summary.get("total_contributions", 0.0)
    sent_to_mmf = summary.get("sent_to_mmf", 0.0)
    interest_earned = summary.get("interest_earned", 0.0)
    bank_charges = summary.get("bank_charges", 0.0)
    cash_at_bank = summary.get("cash_at_bank", 0.0)

    table = doc.add_table(rows=1, cols=2)
    table.style = "Table Grid"

    hdr = table.rows[0].cells
    hdr[0].text = "Metric"
    hdr[1].text = "Amount (KES)"
    for r in hdr[0].paragraphs[0].runs + hdr[1].paragraphs[0].runs:
        r.bold = True

    rows = [
        ("Total Contributions", _fmt_money(total_contrib)),
        ("Sent to MMF", _fmt_money(sent_to_mmf)),
        ("Interest Earned", _fmt_money(interest_earned)),
        ("Bank Charges", _fmt_money(bank_charges)),
        ("Cash at Bank", _fmt_money(cash_at_bank)),
    ]

    for label, val in rows:
        r = table.add_row().cells
        r[0].text = label
        r[1].text = val


def _add_recent_activity_table(doc, summary):
    rows = summary.get("recent_activity_rows", [])
    _normal(doc, "Recent Activity", size=11, bold=True)

    if not rows:
        _normal(doc, "(No recent activity captured.)", size=10)
        return

    table = doc.add_table(rows=1, cols=3)
    table.style = "Table Grid"
    hdr = table.rows[0].cells
    hdr[0].text = "Month"
    hdr[1].text = "Type"
    hdr[2].text = "Details"
    for r in hdr[0].paragraphs[0].runs + hdr[1].paragraphs[0].runs + hdr[2].paragraphs[0].runs:
        r.bold = True

    for r in rows:
        row_cells = table.add_row().cells
        row_cells[0].text = str(r.get("Month", ""))
        row_cells[1].text = str(r.get("Type", ""))
        row_cells[2].text = str(r.get("Details", ""))

# ---------- Section 2: Member Contributions vs Target ----------


def _add_member_performance_table(doc, summary):
    data = summary.get("member_performance", [])
    if not data:
        _normal(doc, "(No contribution data.)")
        return

    table = doc.add_table(rows=1, cols=4)
    table.style = "Table Grid"

    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = "Member"
    hdr_cells[1].text = "Contributed (KES)"
    hdr_cells[2].text = "Target (KES)"
    hdr_cells[3].text = "Performance %"
    for c in hdr_cells:
        for run in c.paragraphs[0].runs:
            run.bold = True

    total_contrib_sum = 0.0
    total_target_sum = 0.0

    for row in data:
        member = row["Member"]
        contrib = row["TotalContributed"]
        target = row["Target"]
        perf_pct = row["PerformancePct"]

        total_contrib_sum += contrib
        total_target_sum += target

        r = table.add_row().cells
        r[0].text = member
        r[1].text = _fmt_money(contrib, 2)
        r[2].text = _fmt_money(target, 0)
        r[3].text = _fmt_pct(perf_pct, 1)

    # totals row
    r = table.add_row().cells
    r[0].text = "TOTAL"
    r[1].text = _fmt_money(total_contrib_sum, 2)
    r[2].text = _fmt_money(total_target_sum, 0)
    r[3].text = ""  # not summing %

    # narrative: top & lagging contributors
    try:
        sorted_by_contrib = sorted(data, key=lambda x: x.get(
            "TotalContributed", 0), reverse=True)
        top = [
            f"{x['Member']} (KES {_fmt_money(x['TotalContributed'], 2)}, {_fmt_pct(x['PerformancePct'], 1)})" for x in sorted_by_contrib[:3]]
        pct = (total_contrib_sum / total_target_sum *
               100.0) if total_target_sum else 0.0
        _normal(doc,
                f"The Society has achieved {_fmt_pct(pct, 1)} of the annual contribution target to date. "
                f"Top contributors — {', '.join(top)} — helped elevate group performance.",
                size=10)
    except Exception:
        pass

# ---------- Section 2b: Member Balances & Contributions by Month ----------


def _add_member_contribution_matrix_table(doc, summary):
    matrix = summary.get("contribution_matrix_balanced", {})
    rows = matrix.get("rows", [])
    months_sorted = matrix.get("months", [])

    if not rows or not months_sorted:
        _normal(doc, "(No contribution breakdown for this period.)")
        return

    # Columns:
    # Member | Opening Bal (KES) | [month cols] | Closing Bal (KES) | % of Group Total
    ncols = 2 + len(months_sorted) + 2
    table = doc.add_table(rows=1, cols=ncols)
    table.style = "Table Grid"

    hdr = table.rows[0].cells
    col_i = 0
    hdr[col_i].text = "Member"
    col_i += 1
    hdr[col_i].text = "Opening Bal (KES)"
    col_i += 1
    for m in months_sorted:
        hdr[col_i].text = m
        col_i += 1
    hdr[col_i].text = "Closing Bal (KES)"
    col_i += 1
    hdr[col_i].text = "% of Group Total"

    for c in hdr:
        for run in c.paragraphs[0].runs:
            run.bold = True

    # group total for % calc
    group_total = sum(r.get("ClosingBal", 0) for r in rows)

    # totals accumulators
    total_opening = 0.0
    totals_by_month = {m: 0.0 for m in months_sorted}
    total_closing = 0.0

    for row in rows:
        name = row["Member"]
        opening_bal = row["OpeningBal"]
        closing_bal = row["ClosingBal"]
        pct_of_group = (closing_bal / group_total *
                        100.0) if group_total else 0.0

        total_opening += opening_bal
        total_closing += closing_bal

        r = table.add_row().cells
        col_i = 0
        r[col_i].text = name
        col_i += 1
        r[col_i].text = _fmt_money(opening_bal, 2)
        col_i += 1

        for m in months_sorted:
            amt = row["by_month"].get(m, 0.0)
            totals_by_month[m] += amt
            r[col_i].text = _fmt_money(amt, 2)
            col_i += 1

        r[col_i].text = _fmt_money(closing_bal, 2)
        col_i += 1
        r[col_i].text = _fmt_pct(pct_of_group, 1)

    # totals row
    r = table.add_row().cells
    col_i = 0
    r[col_i].text = "TOTAL"
    col_i += 1
    r[col_i].text = _fmt_money(total_opening, 2)
    col_i += 1
    for m in months_sorted:
        r[col_i].text = _fmt_money(totals_by_month[m], 2)
        col_i += 1
    r[col_i].text = _fmt_money(total_closing, 2)
    col_i += 1
    r[col_i].text = "100.0%"

    # narrative: concentration by month
    try:
        month_sorted = sorted(totals_by_month.items(),
                              key=lambda kv: kv[1], reverse=True)
        if month_sorted:
            top_m, top_amt = month_sorted[0]
            _normal(doc,
                    f"Contribution activity peaked in {top_m} (KES {_fmt_money(top_amt, 2)}), "
                    "with notable concentration among top contributors.", size=10)
    except Exception:
        pass

# ---------- Section 3: Member Value Summary (Money + Attendance) ----------


def _add_member_value_summary_table(doc, summary):
    rows = summary.get("member_value_report", [])
    if not rows:
        _normal(doc, "(No member value data.)")
        return

    table = doc.add_table(rows=1, cols=6)
    table.style = "Table Grid"

    hdr = table.rows[0].cells
    hdr[0].text = "Member"
    hdr[1].text = "Contributed (KES)"
    hdr[2].text = "InterestToDate (KES)"
    hdr[3].text = "TotalPosition (KES)"
    hdr[4].text = "Meetings"
    hdr[5].text = "Attendance %"
    for c in hdr:
        for run in c.paragraphs[0].runs:
            run.bold = True

    total_contrib_sum = 0.0
    total_interest_sum = 0.0
    total_position_sum = 0.0

    for row in rows:
        name = row["Member"]
        contributed = row["Contributed"]
        interest_to_date = row["InterestToDate"]
        total_pos = row["TotalPosition"]
        meet_att = row["MeetingsAttended"]
        meet_total = row["TotalMeetings"]
        pct_att = row["AttendancePct"]

        total_contrib_sum += contributed
        total_interest_sum += interest_to_date
        total_position_sum += total_pos

        r = table.add_row().cells
        r[0].text = name
        r[1].text = _fmt_money(contributed, 2)
        r[2].text = _fmt_money(interest_to_date, 2)
        r[3].text = _fmt_money(total_pos, 2)
        r[4].text = f"{_fmt_int(meet_att)}/{_fmt_int(meet_total)}"
        r[5].text = _fmt_pct(pct_att, 1)

    # totals row
    r = table.add_row().cells
    r[0].text = "TOTAL"
    r[1].text = _fmt_money(total_contrib_sum, 2)
    r[2].text = _fmt_money(total_interest_sum, 2)
    r[3].text = _fmt_money(total_position_sum, 2)
    r[4].text = ""
    r[5].text = ""

    # narrative: attendance insights
    try:
        perfect = [r["Member"] for r in rows if abs(
            float(r["AttendancePct"]) - 100.0) < 1e-6]
        if perfect:
            _normal(
                doc, f"Perfect attendance achieved by: {', '.join(perfect)}.", size=10)
    except Exception:
        pass

# ---------- Section 3b: Meeting Attendance by Month ----------


def _add_attendance_matrix_table(doc, summary):
    att_matrix = summary.get("attendance_matrix", {})
    months = att_matrix.get("months", [])
    rows = att_matrix.get("rows", [])
    month_pct = att_matrix.get("month_attendance_pct", {})

    if not months or not rows:
        _normal(doc, "(No attendance detail available in this period.)")
        return

    table = doc.add_table(rows=1, cols=2 + len(months))
    table.style = "Table Grid"

    hdr = table.rows[0].cells
    hdr[0].text = "Member"
    for i, m in enumerate(months, start=1):
        hdr[i].text = m
    hdr[len(months) + 1 - 0].text = "Total"
    for c in hdr:
        for run in c.paragraphs[0].runs:
            run.bold = True

    for row in rows:
        r = table.add_row().cells
        r[0].text = row["Member"]
        total_att = 0
        for i, m in enumerate(months, start=1):
            val = row["by_month"].get(m, 0)
            r[i].text = str(val)
            total_att += val
        r[len(months) + 1 - 0].text = str(total_att)

    # Group % row
    r = table.add_row().cells
    r[0].text = "Group %"
    for i, m in enumerate(months, start=1):
        r[i].text = _fmt_pct(month_pct.get(m, 0.0), 1)
    r[len(months) + 1 - 0].text = "-"

# ---------- Section 4: Interest Allocation by Month ----------


def _add_interest_allocation_table(doc, summary):
    alloc_blocks = summary.get("interest_allocations", [])
    if not alloc_blocks:
        _normal(doc, "(No interest allocation data.)")
        return

    # months across all allocation blocks
    months_list = [blk["month"] for blk in alloc_blocks if blk.get("month")]
    months_unique = sorted(set(months_list))

    # collect member names
    member_names = []
    for blk in alloc_blocks:
        for a in blk.get("allocations", []):
            mem = a["Member"]
            if mem not in member_names:
                member_names.append(mem)

    # pivot into dicts
    member_month_interest = {
        mem: {m: 0.0 for m in months_unique} for mem in member_names
    }
    member_total_interest = {mem: 0.0 for mem in member_names}

    for blk in alloc_blocks:
        ym = blk["month"]
        for a in blk.get("allocations", []):
            mem = a["Member"]
            amt = float(a["InterestShare"])
            member_month_interest[mem][ym] += amt
            member_total_interest[mem] += amt

    ncols = 2 + len(months_unique)
    table = doc.add_table(rows=1, cols=ncols)
    table.style = "Table Grid"

    hdr = table.rows[0].cells
    hdr[0].text = "Member"
    col_i = 1
    for m in months_unique:
        hdr[col_i].text = m
        col_i += 1
    hdr[col_i].text = "Total (KES)"
    for c in hdr:
        for run in c.paragraphs[0].runs:
            run.bold = True

    totals_per_month = {m: 0.0 for m in months_unique}
    grand_total = 0.0

    for mem in member_names:
        r = table.add_row().cells
        r[0].text = mem
        col_i = 1
        for m in months_unique:
            amt = member_month_interest[mem][m]
            totals_per_month[m] += amt
            r[col_i].text = _fmt_money(amt, 2)
            col_i += 1
        total_mem = member_total_interest[mem]
        grand_total += total_mem
        r[col_i].text = _fmt_money(total_mem, 2)

    # totals row
    r = table.add_row().cells
    r[0].text = "TOTAL"
    col_i = 1
    for m in months_unique:
        r[col_i].text = _fmt_money(totals_per_month[m], 2)
        col_i += 1
    r[col_i].text = _fmt_money(grand_total, 2)

# ---------- Section 7: MMF Analysis (new & optional) ----------


def _add_mmf_analysis(doc, summary):
    _heading(doc, "\n7. Money Market Fund (MMF) Analysis", size=14, bold=True)
    mmf = summary.get("mmf") or {}

    deposits_by_month = mmf.get("deposits_by_month") or {
    }   # {"Jun 2025": 24100, ...}
    withdrawals_by_month = mmf.get("withdrawals_by_month") or {}
    gross_interest = mmf.get("gross_interest")  # optional
    withholding_tax = mmf.get("withholding_tax")
    net_interest = mmf.get("net_interest", summary.get("interest_earned"))
    opening_balance = mmf.get("opening_balance")
    closing_balance = mmf.get("closing_balance")

    # Deposits table
    if deposits_by_month:
        table = doc.add_table(rows=1, cols=2)
        table.style = "Table Grid"
        hdr = table.rows[0].cells
        hdr[0].text = "Month"
        hdr[1].text = "Deposits (KES)"
        for c in hdr:
            for run in c.paragraphs[0].runs:
                run.bold = True
        dep_total = 0.0
        for m, val in sorted(deposits_by_month.items()):
            r = table.add_row().cells
            r[0].text = m
            r[1].text = _fmt_money(val, 2)
            dep_total += float(val or 0)
        r = table.add_row().cells
        r[0].text = "TOTAL"
        r[1].text = _fmt_money(dep_total, 2)
        _normal(
            doc, f"Total deposits to MMF: KES {_fmt_money(dep_total, 2)}.", size=10)

    # Withdrawals table (if any)
    if withdrawals_by_month:
        table = doc.add_table(rows=1, cols=2)
        table.style = "Table Grid"
        hdr = table.rows[0].cells
        hdr[0].text = "Month"
        hdr[1].text = "Withdrawals (KES)"
        for c in hdr:
            for run in c.paragraphs[0].runs:
                run.bold = True
        w_total = 0.0
        for m, val in sorted(withdrawals_by_month.items()):
            r = table.add_row().cells
            r[0].text = m
            r[1].text = _fmt_money(val, 2)
            w_total += float(val or 0)
        r = table.add_row().cells
        r[0].text = "TOTAL"
        r[1].text = _fmt_money(w_total, 2)
        _normal(
            doc, f"Total withdrawals from MMF: KES {_fmt_money(w_total, 2)}.", size=10)
    else:
        _normal(doc, "No withdrawals recorded during the period.", size=10)

    # Interest & yield
    if gross_interest is not None or net_interest is not None:
        lines = []
        if gross_interest is not None:
            lines.append(
                f"Gross interest earned: KES {_fmt_money(gross_interest, 2)}.")
        if withholding_tax is not None:
            lines.append(
                f"Withholding tax: KES {_fmt_money(withholding_tax, 2)}.")
        if net_interest is not None:
            lines.append(f"Net return: KES {_fmt_money(net_interest, 2)}.")
        if opening_balance is not None and closing_balance is not None:
            lines.append(
                f"Fund balance increased from KES {_fmt_money(opening_balance, 2)} "
                f"to KES {_fmt_money(closing_balance, 2)}."
            )
        if lines:
            _normal(doc, " ".join(lines), size=10)

    _normal(doc,
            "The MMF remains a core low-risk investment ensuring liquidity, steady income, "
            "and capital preservation for the Society.", size=10)

# ---------- DOCX builder ----------


def _build_docx(summary, out_path_docx):
    doc = Document()

    # Header block
    main = doc.add_paragraph().add_run("ROYAL FAMILY FINANCIAL REPORT")
    main.bold = True
    main.font.size = Pt(16)

    window_line = _reporting_window_text(summary)
    info = doc.add_paragraph().add_run(window_line)
    info.font.size = Pt(10)

    gen = doc.add_paragraph().add_run(
        f"Generated on {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
    )
    gen.font.size = Pt(8)

    # 1. Introduction (narrative)
    _add_intro_section(doc, summary)

    # 2. Cash & Summary
    _heading(doc, "\n2. Cash & Summary", size=14, bold=True)
    _add_cash_summary_table(doc, summary)
    _add_recent_activity_table(doc, summary)
    _add_cash_narrative(doc, summary)

    # 3. Member Contributions vs Target
    _heading(doc, "\n3. Member Contributions vs Target", size=14, bold=True)
    _add_member_performance_table(doc, summary)

    # 4. Member Balances & Contributions by Month
    _heading(doc, "\n4. Member Balances & Contributions by Month",
             size=14, bold=True)
    _add_member_contribution_matrix_table(doc, summary)

    # 5. Member Value Summary
    _heading(doc, "\n5. Member Value Summary (Money + Attendance)",
             size=14, bold=True)
    _add_member_value_summary_table(doc, summary)

    # 6. Meeting Attendance
    _heading(doc, "\n6. Meeting Attendance by Month (1=Present,0=Absent)",
             size=14, bold=True)
    _add_attendance_matrix_table(doc, summary)

    # 7. Interest Allocation
    _heading(doc, "\n7. Interest Allocation by Month (KES per member)",
             size=14, bold=True)
    _add_interest_allocation_table(doc, summary)

    # 7b. MMF Analysis (optional, if data provided)
    _add_mmf_analysis(doc, summary)

    # 8. Overall Financial Position (narrative)
    _add_overall_position(doc, summary)

    # 9. Conclusion (narrative)
    _add_conclusion(doc, summary)

    # Signatures
    _add_signatures(doc, summary)

    # Footer / end note
    _normal(
        doc,
        "\n(End of report)\nThis document is system-generated. "
        "You may edit wording in Word before exporting to PDF.",
        size=8,
        bold=False,
    )

    doc.save(out_path_docx)

# ---------- TXT preview for console / backups ----------


def _preview_txt(summary):
    lines = []

    window_line = _reporting_window_text(summary)
    lines.append("ROYAL FAMILY FINANCIAL REPORT")
    lines.append(window_line)
    lines.append("")
    # Intro
    months = _derive_all_months(summary)
    span_text = f"{months[0]} – {months[-1]}" if months else "the reporting period"
    lines.append("=== INTRODUCTION ===")
    lines.append(
        "The Royal Family Society upholds collective investment and transparency.")
    lines.append(
        f"Between {span_text}, the Society recorded steady financial activity.")
    lines.append("")

    # summary block
    lines.append("=== REPORT SUMMARY ===")
    lines.append(
        f"Total Contributions: {_fmt_money(summary.get('total_contributions', 0))} KES")
    lines.append(
        f"Sent to MMF:         {_fmt_money(summary.get('sent_to_mmf', 0))} KES")
    lines.append(
        f"Interest Earned:     {_fmt_money(summary.get('interest_earned', 0))} KES")
    lines.append(
        f"Bank Charges:        {_fmt_money(summary.get('bank_charges', 0))} KES")
    lines.append(
        f"Cash at Bank:        {_fmt_money(summary.get('cash_at_bank', 0))} KES")
    lines.append("")

    # console preview of Recent Activity
    rows = summary.get("recent_activity_rows", [])
    if rows:
        lines.append("Recent Activity (Month | Type | Details):")
        for r in rows:
            lines.append(
                f"- {r.get('Month', '')} | {r.get('Type', '')} | {r.get('Details', '')}")
        lines.append("")

    # Sec 3: performance vs target
    lines.append("=== MEMBER PERFORMANCE VS TARGET ===")
    for r in summary.get("member_performance", []):
        lines.append(
            f"- {r['Member']}: {_fmt_money(r['TotalContributed'], 2)} KES "
            f"({_fmt_pct(r['PerformancePct'], 1)} of {r['Target']} KES target)"
        )
    lines.append("")

    # Sec 4: Balances & Contributions by Month
    matrix = summary.get("contribution_matrix_balanced", {}) or {}
    months_sorted = matrix.get("months", [])
    rows2 = matrix.get("rows", [])
    lines.append("=== MEMBER BALANCES & CONTRIBUTIONS BY MONTH ===")
    if rows2 and months_sorted:
        header_line = (
            "Member | Opening Bal (KES) | "
            + " | ".join(months_sorted)
            + " | Closing Bal (KES)"
        )
        lines.append(header_line)
        lines.append("-" * len(header_line))
        for rr in rows2:
            row_bits = [rr["Member"], _fmt_money(rr["OpeningBal"], 2)]
            for m in months_sorted:
                row_bits.append(_fmt_money(rr["by_month"].get(m, 0.0), 2))
            row_bits.append(_fmt_money(rr["ClosingBal"], 2))
            lines.append(" | ".join(row_bits))
        lines.append("")

    # Sec 5: Member Value Summary
    lines.append("=== MEMBER VALUE SUMMARY (Money + Attendance) ===")
    mvr = summary.get("member_value_report", [])
    if mvr:
        header = (
            "Member                 | Contributed  | InterestToDate  "
            "| TotalPosition  | Meetings   | Attendance%"
        )
        lines.append(header)
        lines.append("-" * len(header))
        for r in mvr:
            lines.append(
                f"{r['Member']:<22} | "
                f"{_fmt_money(r['Contributed'], 2):>12} | "
                f"{_fmt_money(r['InterestToDate'], 2):>15} | "
                f"{_fmt_money(r['TotalPosition'], 2):>13} | "
                f"{_fmt_int(r['MeetingsAttended'])}/{_fmt_int(r['TotalMeetings'])}      | "
                f"{_fmt_pct(r['AttendancePct'], 1):>9}"
            )
        lines.append("")

    # Sec 6: Meeting attendance by month
    lines.append("=== MEETING ATTENDANCE BY MONTH (1=Present,0=Absent) ===")
    att_matrix = summary.get("attendance_matrix", {}) or {}
    months = att_matrix.get("months", [])
    rowsA = att_matrix.get("rows", [])
    month_pct = att_matrix.get("month_attendance_pct", {})
    if not months or not rowsA:
        lines.append("(No attendance detail available in this period.)")
    else:
        header = "Member | " + " | ".join(months) + " | Total"
        lines.append(header)
        lines.append("-" * len(header))
        for r in rowsA:
            vals = [r["Member"]]
            total_ = 0
            for m in months:
                pres = r["by_month"].get(m, 0)
                vals.append(str(pres))
                total_ += pres
            vals.append(str(total_))
            lines.append(" | ".join(vals))
        group_line = ["Group %"]
        for m in months:
            group_line.append(_fmt_pct(month_pct.get(m, 0.0), 1))
        group_line.append("-")
        lines.append(" | ".join(group_line))
    lines.append("")

    # Sec 7: Interest allocation by month
    lines.append("=== INTEREST ALLOCATION BY MONTH (KES per member) ===")
    alloc_blocks = summary.get("interest_allocations", [])
    if alloc_blocks:
        months_list = [blk["month"]
                       for blk in alloc_blocks if blk.get("month")]
        months_unique = sorted(set(months_list))
        member_names = []
        for blk in alloc_blocks:
            for a in blk.get("allocations", []):
                mem = a["Member"]
                if mem not in member_names:
                    member_names.append(mem)
        member_month_interest = {
            mem: {m: 0.0 for m in months_unique} for mem in member_names
        }
        member_total_interest = {mem: 0.0 for mem in member_names}
        for blk in alloc_blocks:
            ym = blk["month"]
            for a in blk.get("allocations", []):
                mem = a["Member"]
                amt = float(a["InterestShare"])
                member_month_interest[mem][ym] += amt
                member_total_interest[mem] += amt

        header = "Member | " + " | ".join(months_unique) + " | Total (KES)"
        lines.append(header)
        lines.append("-" * len(header))
        for mem in member_names:
            row_bits = [mem]
            for m in months_unique:
                row_bits.append(_fmt_money(member_month_interest[mem][m], 2))
            row_bits.append(_fmt_money(member_total_interest[mem], 2))
            lines.append(" | ".join(row_bits))
    else:
        lines.append("(No interest allocation data.)")

    # Sec 7b: MMF analysis (console)
    mmf = summary.get("mmf") or {}
    if mmf:
        lines.append("")
        lines.append("=== MONEY MARKET FUND (MMF) ANALYSIS ===")
        deps = mmf.get("deposits_by_month") or {}
        if deps:
            total_dep = sum(float(v or 0) for v in deps.values())
            lines.append(f"Total deposits: KES {_fmt_money(total_dep, 2)}")
        wds = mmf.get("withdrawals_by_month") or {}
        if wds:
            total_wd = sum(float(v or 0) for v in wds.values())
            lines.append(f"Total withdrawals: KES {_fmt_money(total_wd, 2)}")
        if mmf.get("gross_interest") is not None:
            lines.append(
                f"Gross interest: KES {_fmt_money(mmf.get('gross_interest'), 2)}")
        if mmf.get("withholding_tax") is not None:
            lines.append(
                f"Withholding tax: KES {_fmt_money(mmf.get('withholding_tax'), 2)}")
        if mmf.get("net_interest") is not None:
            lines.append(
                f"Net return: KES {_fmt_money(mmf.get('net_interest'), 2)}")
        if mmf.get("opening_balance") is not None and mmf.get("closing_balance") is not None:
            lines.append(
                f"Balance: KES {_fmt_money(mmf.get('opening_balance'), 2)} → "
                f"KES {_fmt_money(mmf.get('closing_balance'), 2)}"
            )

    lines.append("")
    lines.append("(End of report)")
    lines.append("")

    return "\n".join(lines)

# ---------- public entry ----------


def create_pdf(summary):
    """
    Still called create_pdf() for backwards compatibility.
    We now:
      1. Save a text preview (Report_Draft.txt)
      2. Generate the .docx report with tables and narrative sections
    """

    backups_dir = Path("backups")
    backups_dir.mkdir(parents=True, exist_ok=True)

    # 1. write preview txt (console-style)
    preview_text = _preview_txt(summary)
    txt_path = backups_dir / "Report_Draft.txt"
    with open(txt_path, "w", encoding="utf-8") as f:
        f.write(preview_text)

    print("\n" + preview_text)
    print(f"Draft saved to {txt_path}\n")

    # 2. write Word doc
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    docx_path = backups_dir / f"Royal_Family_Report_{timestamp}.docx"

    _build_docx(summary, docx_path)

    print(
        f"Word report saved to {docx_path}\n"
        "(You can open it in Word, tweak, then export to PDF for WhatsApp.)"
    )
