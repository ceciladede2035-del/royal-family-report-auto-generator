from pathlib import Path
import pandas as pd
from pandas.tseries.offsets import MonthBegin, MonthEnd

ANNUAL_TARGET_PER_MEMBER = 12600  # KES per member per year


# =========================
# Basic loaders / utilities
# =========================

def _safe_read_excel(file_path):
    """
    Read Excel and merge all sheets into one DataFrame.
    Returns empty DataFrame on failure.
    """
    file_path = Path(file_path)
    if not file_path.exists():
        print(f"[WARN] Could not find {file_path}. Returning empty frame.")
        return pd.DataFrame()

    try:
        wb = pd.read_excel(file_path, sheet_name=None)
    except Exception as e:
        print(f"[ERROR] Failed to read {file_path}: {e}")
        return pd.DataFrame()

    if isinstance(wb, dict):
        frames = []
        for sheet_name, df in wb.items():
            if df is None or df.empty:
                continue
            tmp = df.copy()
            tmp["__sheetname__"] = sheet_name
            frames.append(tmp)
        if frames:
            out = pd.concat(frames, ignore_index=True)
        else:
            out = pd.DataFrame()
    else:
        out = wb

    return out


def _normalize_report_month(year_filter, through_month):
    """
    through_month can be:
      - int (9 => September)
      - "2025-09"
    Returns (year_int, month_int) or (None, None).
    """
    if through_month is None:
        return None, None

    # int (e.g. 9)
    if isinstance(through_month, int):
        return int(year_filter), int(through_month)

    # "YYYY-MM"
    if isinstance(through_month, str):
        parts = through_month.split("-")
        if len(parts) == 2:
            y = int(parts[0])
            m = int(parts[1])
            return y, m

    return int(year_filter), int(through_month)


def _load_members():
    df = _safe_read_excel("data/members.xlsx")
    if df.empty:
        print("[WARN] members.xlsx empty or missing.")
        return []

    if "Member" not in df.columns:
        print("[WARN] 'Member' column not found in members.xlsx.")
        return []

    members = (
        df["Member"]
        .astype(str)
        .str.strip()
        .replace("", pd.NA)
        .dropna()
        .unique()
        .tolist()
    )
    print(f"[INFO] Loaded {len(members)} members from data/members.xlsx")
    print(f"[INFO] Columns found in members file: {list(df.columns)}")
    return members


# =================================
# Transactions loading / filtering
# =================================

def _load_transactions_filtered(year_filter=None, through_month=None):
    """
    Load ONLY the transactions in-scope for the report window.

    Returns df with standardized columns:
    Date, Member, Amount, Type, YearMonth, Year, MonthNum
    """
    df = _safe_read_excel("data/transactions.xlsx")
    if df.empty:
        return pd.DataFrame(columns=["Date", "Member", "Amount", "Type", "YearMonth"])

    for col in ["Date", "Member", "Amount", "Type"]:
        if col not in df.columns:
            df[col] = None

    # parse Date
    df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
    df = df.dropna(subset=["Date"]).copy()

    df["Year"] = df["Date"].dt.year
    df["MonthNum"] = df["Date"].dt.month
    df["YearMonth"] = df["Date"].dt.strftime("%Y-%m")

    # Apply year filter (e.g. --year 2025)
    if year_filter is not None:
        df = df[df["Year"] == int(year_filter)]

    # Apply through cutoff (e.g. --through 2025-09)
    if through_month is not None:
        cutoff_year, cutoff_month = _normalize_report_month(
            year_filter, through_month)
        cutoff_end = pd.Timestamp(cutoff_year, cutoff_month, 1) + MonthEnd(0)
        df = df[df["Date"] <= cutoff_end]

    return df.reset_index(drop=True)


def _load_transactions_all():
    """
    Load ALL transactions (no report filter).
    Used by Recent Activity to include 'next month' after cutoff.
    """
    df = _safe_read_excel("data/transactions.xlsx")
    if df.empty:
        return pd.DataFrame(columns=["Date", "Member", "Amount", "Type"])

    for col in ["Date", "Member", "Amount", "Type"]:
        if col not in df.columns:
            df[col] = None

    df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
    df = df.dropna(subset=["Date"]).copy()
    return df.reset_index(drop=True)


# =====================
# Attendance processing
# =====================

def _attendance_melt_style(att_raw):
    """
    attendance.xlsx is WIDE:
      Member | 2025-01 | 2025-02 | ... | 2025-10
    Values are 1/0.

    Convert to long form:
      Member, YearMonth, Present(int)
    """
    df = att_raw.copy()

    if "Member" not in df.columns:
        print("[WARN] attendance.xlsx missing 'Member' column.")
        return pd.DataFrame()

    df["Member"] = df["Member"].astype(str).str.strip()

    # detect columns like "2025-01"
    month_cols = [
        c for c in df.columns
        if c != "Member"
        and isinstance(c, str)
        and len(c) == 7
        and c[4] == "-"
        and c[:4].isdigit()
        and c[5:7].isdigit()
    ]
    if not month_cols:
        return pd.DataFrame()

    long_frames = []
    for ym in month_cols:
        tmp = df[["Member", ym]].copy()
        tmp["YearMonth"] = ym
        tmp = tmp.rename(columns={ym: "Present"})
        long_frames.append(tmp)

    out = pd.concat(long_frames, ignore_index=True)
    out["Present"] = (
        pd.to_numeric(out["Present"], errors="coerce")
        .fillna(0)
        .astype(int)
    )
    return out[["Member", "YearMonth", "Present"]]


def _filter_attendance_long(att_long, year_filter=None, through_month=None):
    """
    Apply --year and --through filters to the melted attendance data.
    """
    if att_long.empty:
        return att_long

    att_long = att_long.copy()
    att_long["Year"] = att_long["YearMonth"].str.slice(0, 4).astype(int)
    att_long["MonthNum"] = att_long["YearMonth"].str.slice(5, 7).astype(int)

    if year_filter is not None:
        att_long = att_long[att_long["Year"] == int(year_filter)]

    if through_month is not None:
        cutoff_year, cutoff_month = _normalize_report_month(
            year_filter, through_month)
        att_long = att_long[
            (att_long["Year"] < cutoff_year)
            | (
                (att_long["Year"] == cutoff_year)
                & (att_long["MonthNum"] <= cutoff_month)
            )
        ]

    return att_long.reset_index(drop=True)


def _load_attendance(year_filter=None, through_month=None):
    """
    Load attendance.xlsx, melt to long, filter by year / through.
    Returns:
      attendance_long_filtered,
      attendance_long_unfiltered
    """
    path = Path("data/attendance.xlsx")
    if not path.exists():
        print("[WARN] attendance.xlsx not found. Attendance will be 0.")
        return pd.DataFrame(), pd.DataFrame()

    att_raw = pd.read_excel(path)
    att_long_all = _attendance_melt_style(att_raw)
    if att_long_all.empty:
        print("[WARN] attendance.xlsx had no usable month columns.")
        return pd.DataFrame(), pd.DataFrame()

    att_long_filtered = _filter_attendance_long(
        att_long_all,
        year_filter=year_filter,
        through_month=through_month,
    )

    if not att_long_filtered.empty:
        print("[DEBUG] attendance (long) preview:")
        print(att_long_filtered.head())
        unique_months = sorted(
            att_long_filtered["YearMonth"].unique().tolist())
        print(
            f"[DEBUG] unique YearMonth in attendance after filter: {unique_months}")
        print(f"[DEBUG] Attendance months counted: {len(unique_months)}")
        # debug each member
        for mem in att_long_filtered["Member"].unique():
            sub = att_long_filtered[att_long_filtered["Member"] == mem]
            print(
                f"[DEBUG] {mem}: attended {sub['Present'].sum()}/{len(unique_months)}"
            )

    return att_long_filtered, att_long_all


# =========================
# MMF Interest / allocation
# =========================

def _load_mmf_interest(year_filter=None, through_month=None):
    """
    mmf_interest.xlsx columns:
      Month | Deposits | Gross Interest | WIthholding Tax | Net Interest | Balances
    We'll standardize to:
      Month (datetime), YearMonth (YYYY-MM),
      NetInterest (float), BalancesSafe (float)
    """
    path = Path("data/mmf_interest.xlsx")
    if not path.exists():
        print("[WARN] mmf_interest.xlsx not found. Interest data will be empty.")
        return pd.DataFrame(columns=["Month", "YearMonth", "NetInterest", "BalancesSafe"])

    df = pd.read_excel(path)

    if "Month" not in df.columns:
        print("[WARN] mmf_interest.xlsx missing 'Month' col.")
        return pd.DataFrame(columns=["Month", "YearMonth", "NetInterest", "BalancesSafe"])

    df["Month"] = pd.to_datetime(df["Month"], errors="coerce")
    if df["Month"].isna().any():
        mask_bad = df["Month"].isna()
        reparsed = pd.to_datetime(
            df.loc[mask_bad, "Month"].astype(str),
            format="%B %Y",
            errors="coerce",
        )
        df.loc[mask_bad, "Month"] = reparsed

    df = df.dropna(subset=["Month"]).copy()
    df["Year"] = df["Month"].dt.year
    df["MonthNum"] = df["Month"].dt.month
    df["YearMonth"] = df["Month"].dt.strftime("%Y-%m")

    if year_filter is not None:
        df = df[df["Year"] == int(year_filter)]

    if through_month is not None:
        cutoff_year, cutoff_month = _normalize_report_month(
            year_filter, through_month)
        cutoff_end = pd.Timestamp(cutoff_year, cutoff_month, 1) + MonthEnd(0)
        df = df[df["Month"] <= cutoff_end]

    df = df.sort_values("Month").reset_index(drop=True)

    # Net Interest
    net_col = None
    for c in df.columns:
        if str(c).strip().lower() == "net interest":
            net_col = c
            break
    if net_col is None:
        df["NetInterest"] = 0.0
    else:
        df["NetInterest"] = pd.to_numeric(
            df[net_col], errors="coerce").fillna(0.0)

    # Balances
    bal_col = None
    for c in df.columns:
        if str(c).strip().lower() == "balances":
            bal_col = c
            break
    if bal_col is None:
        df["BalancesSafe"] = 0.0
    else:
        df["BalancesSafe"] = pd.to_numeric(
            df[bal_col], errors="coerce").fillna(0.0)

    return df[["Month", "YearMonth", "NetInterest", "BalancesSafe"]].copy()


# ======================
# Money feature helpers
# ======================

def _is_contribution(ttype: str) -> bool:
    """True if this row is money coming IN from a member."""
    t = str(ttype).lower()
    return "contribution" in t or "deposit" in t


def _is_charge(ttype: str) -> bool:
    """True if this row is a bank fee."""
    return "charge" in str(ttype).lower()


def _is_mmf_transfer(ttype: str) -> bool:
    """True if this row is money sent to MMF."""
    return "mmf" in str(ttype).lower()


def _member_totals_from_contrib(transactions_df, members):
    """
    Sum contributions per member (filtered period).
    """
    if transactions_df.empty:
        return {m: 0.0 for m in members}

    mask_dep = transactions_df["Type"].apply(_is_contribution)
    dep_df = transactions_df[mask_dep].copy()

    out = {m: 0.0 for m in members}
    if dep_df.empty:
        return out

    grouped = dep_df.groupby("Member")["Amount"].sum()
    for m, val in grouped.items():
        out[m] = float(val)
    return out


def _bank_charges_total(transactions_df):
    if transactions_df.empty:
        return 0.0
    mask = transactions_df["Type"].apply(_is_charge)
    return float(transactions_df.loc[mask, "Amount"].sum())


def _mmf_transfers_total(transactions_df):
    if transactions_df.empty:
        return 0.0
    mask = transactions_df["Type"].apply(_is_mmf_transfer)
    return float(transactions_df.loc[mask, "Amount"].sum())


def _total_contributions_total(transactions_df):
    if transactions_df.empty:
        return 0.0
    mask = transactions_df["Type"].apply(_is_contribution)
    return float(transactions_df.loc[mask, "Amount"].sum())


def _build_contribution_matrix_with_opening_closing(transactions_df, members):
    """
    Build table for "Member Balances & Contributions by Month".

    For each member:
      OpeningBal = 0 (the group began Jan 2025)
      For each YearMonth in range, list how much they contributed.
      ClosingBal = sum of contributions in the filtered window.
    """
    if transactions_df.empty:
        return {"months": [], "rows": []}

    mask_dep = transactions_df["Type"].apply(_is_contribution)
    dep_df = transactions_df[mask_dep].copy()
    if dep_df.empty:
        return {"months": [], "rows": []}

    dep_df["YearMonth"] = dep_df["Date"].dt.strftime("%Y-%m")
    months_sorted = sorted(dep_df["YearMonth"].unique().tolist())

    rows_out = []
    for member in members:
        sub = dep_df[dep_df["Member"] == member]

        month_amounts = sub.groupby("YearMonth")["Amount"].sum().to_dict()

        opening_bal = 0.0  # group started Jan 2025
        closing_bal = float(sub["Amount"].sum()) if not sub.empty else 0.0

        rows_out.append(
            {
                "Member": member,
                "OpeningBal": opening_bal,
                "by_month": {m: float(month_amounts.get(m, 0.0)) for m in months_sorted},
                "ClosingBal": closing_bal,
            }
        )

    return {
        "months": months_sorted,
        "rows": rows_out,
    }


def _build_member_performance_rows(members, contrib_totals):
    """
    For each member: how much they've contributed vs target.
    """
    rows = []
    for m in members:
        contrib = contrib_totals.get(m, 0.0)
        pct = (contrib / ANNUAL_TARGET_PER_MEMBER *
               100.0) if ANNUAL_TARGET_PER_MEMBER else 0.0
        rows.append(
            {
                "Member": m,
                "TotalContributed": contrib,
                "Target": ANNUAL_TARGET_PER_MEMBER,
                "PerformancePct": round(pct, 1),
            }
        )
    return rows


def _compute_interest_allocation(members, transactions_df, mmf_df):
    """
    Compute how MMF interest is split per month using rolling pool logic.
    """
    if transactions_df.empty:
        return [], {m: 0.0 for m in members}

    # contributions
    mask_dep = transactions_df["Type"].apply(_is_contribution)
    dep_df = transactions_df[mask_dep].copy()
    dep_df["YearMonth"] = dep_df["Date"].dt.strftime("%Y-%m")

    if dep_df.empty:
        deposits_by_month_member = {}
    else:
        deposits_by_month_member = (
            dep_df.groupby(["YearMonth", "Member"])["Amount"].sum().to_dict()
        )

    months = mmf_df["YearMonth"].tolist()
    member_pool = {m: 0.0 for m in members}
    output_blocks = []
    member_interest_running = {m: 0.0 for m in members}

    for ym in months:
        prev_snapshot = member_pool.copy()
        prev_total_pool = sum(prev_snapshot.values())

        this_int = float(
            mmf_df.loc[mmf_df["YearMonth"] == ym, "NetInterest"].iloc[0]
        )

        allocations = []
        if prev_total_pool > 0 and this_int != 0:
            for mem in members:
                share = prev_snapshot[mem] / prev_total_pool
                amt = share * this_int
                allocations.append(
                    {"Member": mem, "InterestShare": round(amt, 2)})

                member_interest_running[mem] += amt
                member_pool[mem] += amt
        else:
            for mem in members:
                allocations.append({"Member": mem, "InterestShare": 0.0})
                member_interest_running[mem] += 0.0

        # add this month's contributions for next pool
        for mem in members:
            add_amt = float(deposits_by_month_member.get((ym, mem), 0.0))
            if add_amt:
                member_pool[mem] += add_amt

        output_blocks.append(
            {
                "month": ym,
                "prev_pool_total": round(prev_total_pool, 2),
                "net_interest": round(this_int, 2),
                "allocations": allocations,
            }
        )

    return output_blocks, member_interest_running


# ======================
# Attendance breakdowns
# ======================

def _build_attendance_stats(attendance_long, members):
    """
    Build two structures:

    attendance_matrix {
        "months": [... YearMonth ...],
        "rows": [
            {"Member": m, "by_month": {ym:0/1...}, "Total": int}, ...
        ],
        "month_attendance_pct": {ym: pct}
    }

    attendance_summary {
      m: {
        "MeetingsAttended": x,
        "TotalMeetings": y,
        "Pct": pct_float
      }
    }
    """
    if attendance_long.empty:
        dummy_summary = {
            m: {"MeetingsAttended": 0, "TotalMeetings": 0, "Pct": 0.0}
            for m in members
        }
        return {
            "months": [],
            "rows": [],
            "month_attendance_pct": {},
        }, dummy_summary

    in_scope_months = sorted(attendance_long["YearMonth"].unique().tolist())

    # group % per month
    month_attendance_pct = {}
    for ym in in_scope_months:
        slice_month = attendance_long[attendance_long["YearMonth"] == ym]
        present_sum = 0
        for mem in members:
            sub = slice_month[slice_month["Member"] == mem]
            if not sub.empty:
                present_sum += int(sub["Present"].iloc[0] or 0)
        denom = len(members) if members else 1
        pct = 100.0 * present_sum / denom
        month_attendance_pct[ym] = pct

    rows_out = []
    attendance_summary_per_member = {}

    for mem in members:
        by_month_map = {}
        attended_count = 0
        total_count = 0

        for ym in in_scope_months:
            sub = attendance_long[
                (attendance_long["Member"] == mem)
                & (attendance_long["YearMonth"] == ym)
            ]
            if not sub.empty:
                pres = int(sub["Present"].iloc[0] or 0)
            else:
                pres = 0
            by_month_map[ym] = pres
            attended_count += pres
            total_count += 1

        rows_out.append(
            {
                "Member": mem,
                "by_month": by_month_map,
                "Total": attended_count,
            }
        )

        pct = 100.0 * attended_count / total_count if total_count > 0 else 0.0
        attendance_summary_per_member[mem] = {
            "MeetingsAttended": attended_count,
            "TotalMeetings": total_count,
            "Pct": pct,
        }

    print(f"[DEBUG] Attendance months counted: {len(in_scope_months)}")
    for mem in members:
        info = attendance_summary_per_member[mem]
        print(
            f"[DEBUG] {mem}: attended {info['MeetingsAttended']}/{info['TotalMeetings']}")

    return {
        "months": in_scope_months,
        "rows": rows_out,
        "month_attendance_pct": month_attendance_pct,
    }, attendance_summary_per_member


# ==========================
# Recent Activity extraction
# ==========================

def _format_money(x):
    # x is numeric (may be negative). We 100% keep sign in details.
    try:
        return f"{float(x):,.0f}"
    except Exception:
        return str(x)


def _build_tx_activity_block(tx_df, label):
    """
    Create a dict describing what happened in that month:
      contributions (member deposits),
      mmf transfers,
      bank charges.

    We also create flat human-readable strings so we can
    put them directly into a Month|Type|Details table.
    """
    if tx_df is None or tx_df.empty:
        return {
            "label": label,
            "contrib_str": "None",
            "mmf_str": "None",
            "charges_str": "None",
        }

    contrib_parts = []
    mmf_parts = []
    charge_parts = []

    for _, row in tx_df.iterrows():
        raw_type = str(row.get("Type", ""))
        amount = float(row.get("Amount", 0) or 0)

        d = row.get("Date")
        if pd.notna(d):
            try:
                date_str = pd.to_datetime(d).strftime("%d %b")
            except Exception:
                date_str = str(d)
        else:
            date_str = ""

        member_name = str(row.get("Member", ""))

        if _is_contribution(raw_type):
            # e.g. "James Ochieng Adede 1,000 (26 Sep)"
            contrib_parts.append(
                f"{member_name} {_format_money(amount)} ({date_str})"
            )
        elif _is_mmf_transfer(raw_type):
            # e.g. "-16,315 (03 Oct)"
            mmf_parts.append(f"{_format_money(amount)} ({date_str})")
        elif _is_charge(raw_type):
            # e.g. "Bank charge -345 (03 Oct)"
            charge_parts.append(
                f"Bank charge {_format_money(amount)} ({date_str})")

    contrib_str = ", ".join(contrib_parts) if contrib_parts else "None"
    mmf_str = ", ".join(mmf_parts) if mmf_parts else "None"
    charges_str = ", ".join(char_parts) if (
        char_parts := charge_parts) else "None"

    return {
        "label": label,              # e.g. "September 2025"
        "contrib_str": contrib_str,  # e.g. "James ... , Cecil ..."
        "mmf_str": mmf_str,          # e.g. "-16,315 (03 Oct), -9,655 (03 Oct)"
        "charges_str": charges_str,  # e.g. "Bank charge -345 (03 Oct), ..."
    }


def _compute_tx_activity(transactions_full_df, year_filter, through_month):
    """
    We'll gather this month's activity and the next month's activity.
    Returns dict with 'current' and 'next' each shaped like
    {label, contrib_str, mmf_str, charges_str}
    """
    if (year_filter is None) or (through_month is None):
        return {}

    rep_year, rep_mon = _normalize_report_month(year_filter, through_month)
    if rep_year is None or rep_mon is None:
        return {}

    tx = transactions_full_df.copy()
    if "Date" not in tx.columns:
        return {}
    tx["Date"] = pd.to_datetime(tx["Date"], errors="coerce")
    tx = tx.dropna(subset=["Date"])

    report_start = pd.Timestamp(rep_year, rep_mon, 1)
    report_end = report_start + MonthEnd(0)

    next_month_start = report_start + MonthBegin(1)
    next_month_end = next_month_start + MonthEnd(0)

    this_month_df = tx[(tx["Date"] >= report_start) &
                       (tx["Date"] <= report_end)].copy()
    next_month_df = tx[(tx["Date"] >= next_month_start) &
                       (tx["Date"] <= next_month_end)].copy()

    block_current = _build_tx_activity_block(
        this_month_df,
        label=report_start.strftime("%B %Y"),   # "September 2025"
    )
    block_next = _build_tx_activity_block(
        next_month_df,
        label=next_month_start.strftime("%B %Y"),  # "October 2025"
    )

    return {
        "current": block_current,
        "next": block_next,
    }


def _recent_activity_rows(tx_activity):
    """
    Turn tx_activity dict into rows for the Word table:

    [
      {"Month": "Sep 2025", "Type": "Contribution", "Details": "..."},
      {"Month": "Sep 2025", "Type": "Sent to MMF", "Details": "..."},
      {"Month": "Sep 2025", "Type": "Bank charges", "Details": "..."},
      {"Month": "Oct 2025", "Type": "Contribution", "Details": "..."},
      ...
    ]

    We'll shorten month label to "Sep 2025" style in final output.
    """
    rows = []
    if not tx_activity:
        return rows

    def short_label(long_label):
        # long_label like "September 2025" -> "Sep 2025"
        try:
            dt = pd.to_datetime(long_label)
            return dt.strftime("%b %Y")
        except Exception:
            return long_label

    for block in [tx_activity.get("current"), tx_activity.get("next")]:
        if block is None:
            continue
        month_short = short_label(block["label"])
        rows.append({
            "Month": month_short,
            "Type": "Contribution",
            "Details": block["contrib_str"],
        })
        rows.append({
            "Month": month_short,
            "Type": "Sent to MMF",
            "Details": block["mmf_str"],
        })
        rows.append({
            "Month": month_short,
            "Type": "Bank charges",
            "Details": block["charges_str"],
        })

    return rows


# =====================
# Final summary builder
# =====================

def build_summary(year_filter=None, through_month=None):
    """
    Main orchestrator.
    Returns `summary` dict consumed by pdf_generator.
    """

    # 1. Members
    members = _load_members()

    # 2. Transactions
    # unfiltered (for "next month" preview)
    all_tx_df_raw = _load_transactions_all()
    tx_df = _load_transactions_filtered(
        year_filter=year_filter,
        through_month=through_month,
    )

    # 3. Attendance
    attendance_long_filtered, attendance_long_all = _load_attendance(
        year_filter=year_filter,
        through_month=through_month,
    )

    # 4. MMF interest
    mmf_df = _load_mmf_interest(
        year_filter=year_filter,
        through_month=through_month,
    )

    # ---- MONEY SUMMARY ----
    total_contrib = _total_contributions_total(tx_df)
    sent_to_mmf = _mmf_transfers_total(tx_df)
    bank_charges_total = _bank_charges_total(tx_df)
    interest_earned_total = float(
        mmf_df["NetInterest"].sum()) if not mmf_df.empty else 0.0

    # Cash at Bank: contributions + sent_to_mmf + bank_charges
    # sent_to_mmf and bank_charges are already negative in the sheet
    cash_at_bank = total_contrib + sent_to_mmf + bank_charges_total

    # ---- PERFORMANCE VS TARGET ----
    contrib_totals_per_member = _member_totals_from_contrib(tx_df, members)
    perf_rows = _build_member_performance_rows(
        members, contrib_totals_per_member)

    # ---- 2b BALANCES & CONTRIBUTIONS ----
    contrib_matrix = _build_contribution_matrix_with_opening_closing(
        tx_df, members)

    # ---- INTEREST ALLOCATION ----
    interest_blocks, member_interest_running = _compute_interest_allocation(
        members,
        tx_df,
        mmf_df,
    )

    # ---- ATTENDANCE STATS ----
    attendance_matrix, attendance_summary = _build_attendance_stats(
        attendance_long_filtered,
        members,
    )

    # ---- MEMBER VALUE SUMMARY ----
    member_value_rows = []
    for m in members:
        contributed_amt = contrib_totals_per_member.get(m, 0.0)
        interest_to_date = member_interest_running.get(m, 0.0)
        total_position_val = contributed_amt + interest_to_date

        att_info = attendance_summary.get(
            m,
            {"MeetingsAttended": 0, "TotalMeetings": 0, "Pct": 0.0},
        )

        member_value_rows.append(
            {
                "Member": m,
                "Contributed": contributed_amt,
                "InterestToDate": interest_to_date,
                "TotalPosition": total_position_val,
                "MeetingsAttended": att_info["MeetingsAttended"],
                "TotalMeetings": att_info["TotalMeetings"],
                "AttendancePct": att_info["Pct"],
            }
        )

    # ---- RECENT ACTIVITY TABLE ----
    y_norm, m_norm = _normalize_report_month(year_filter, through_month) if (
        year_filter and through_month) else (None, None)
    tx_activity = _compute_tx_activity(
        transactions_full_df=all_tx_df_raw,
        year_filter=y_norm,
        through_month=m_norm,
    )
    recent_activity_rows = _recent_activity_rows(tx_activity)

    # Final summary dict for pdf_generator
    summary = {
        # filters / window
        "year_filter": year_filter,
        "through_month": (
            f"{y_norm}-{m_norm:02d}" if (y_norm and m_norm) else None
        ),

        # Section 1 (Cash & Summary)
        "total_contributions": total_contrib,
        "sent_to_mmf": sent_to_mmf,
        "interest_earned": interest_earned_total,
        "bank_charges": bank_charges_total,
        "cash_at_bank": cash_at_bank,

        # recent activity rows for Word table
        "recent_activity_rows": recent_activity_rows,

        # Section 2 Performance vs Target
        "member_performance": perf_rows,

        # Section 2b Balances / contributions per month
        "contribution_matrix_balanced": contrib_matrix,

        # Section 3 Member Value Summary
        "member_value_report": member_value_rows,

        # Section 3b Attendance matrix
        "attendance_matrix": attendance_matrix,

        # Section 4 Interest Allocation
        "interest_allocations": interest_blocks,
    }

    return summary
