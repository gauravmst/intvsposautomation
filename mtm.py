"""
INT / POS Algo Calculator  (Flask web app)
==========================================

A small web app that:
  1. Takes a data CSV (same columns as data.csv).
  2. Takes a "date from" and "date to" range (optional -> defaults to full range).
  3. Classifies every account (alias, per algo) as INT or POS based on DTE behaviour:
        - only 0DTE across the whole range           -> INT (intraday)
        - any non-zero DTE (1DTE, 4DTE, 1DTE_3DTE ...) -> POS (positional)
     Algos 19, 27 and 29 are always POS.
  4. Shows a Summary + per-algo/type tables on the page, and offers an Excel
     download with one sheet per "Algo<n> INT" / "Algo<n> POS" plus a Summary sheet.
  5. Filtering system with search boxes for User ID, Broker, Algo, and Server.
     Also includes "Only show portfolios containing 'QS'" checkbox.
"""

import html as html_lib
import io
import re
import uuid
from contextlib import suppress
from itertools import groupby, product

import pandas as pd
from flask import Flask, request, render_template_string, send_file, abort
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Core logic
# ---------------------------------------------------------------------------

DTE_NUM_RE = re.compile(r"(\d+)\s*dte", re.IGNORECASE)


def dte_numbers(value) -> list[int]:
    """Extract all numeric DTE values from a dte cell."""
    if pd.isna(value):
        return []
    return [int(n) for n in DTE_NUM_RE.findall(str(value))]


def dte_stage(value):
    """A row's cycle stage: its smallest DTE ("1DTE_3DTE" -> 1), None when no DTE."""
    return min(dte_numbers(value), default=None)


# How far after a leg's date the next expiry day may be when snapping (see _snap_to_expiry).
EXPIRY_SNAP_DAYS = 7


def zero_dte_days(df: pd.DataFrame) -> set:
    """The market's real expiry days: every date that has a 0DTE row in ``df``."""
    if df.empty or "dte" not in df.columns:
        return set()
    stage = df["dte"].map(dte_stage)
    return set(df.loc[stage == 0, "date"].dropna().dt.normalize())


def _snap_to_expiry(day: pd.Series, stage: pd.Series, exp: pd.Series,
                    expiry_days: set) -> pd.Series:
    """Move legs whose ``date + DTE`` is not a real expiry day onto the next expiry day.

    Holiday case: Tue 24-Nov was a holiday, so the expiry moved to Mon 23-Nov and
    Fri 20-Nov was tagged 1DTE.  ``date + DTE`` gives Sat 21-Nov, which is not an
    expiry day, so the Friday leg would end up in a cycle of its own.  Such a leg
    belongs to the first expiry day after its date (Mon 23-Nov), as long as that
    day is within EXPIRY_SNAP_DAYS.  Legs that already land on an expiry day, i.e.
    every normal week, are not touched.
    """
    if not expiry_days:
        return exp
    cal = pd.DatetimeIndex(sorted(expiry_days))
    need = (stage > 0) & day.notna() & ~exp.isin(cal)
    if not need.any():
        return exp
    d = day[need]
    i = cal.searchsorted(d, side="right")              # first expiry day after the leg
    found = pd.Series(i < len(cal), index=d.index)
    nxt = pd.Series(cal[i.clip(max=len(cal) - 1)], index=d.index)
    use = found & (nxt > d) & (nxt - d <= pd.Timedelta(days=EXPIRY_SNAP_DAYS))
    exp = exp.copy()
    exp.loc[use[use].index] = nxt[use]
    return exp

# Special accounts whose user_id starts with 0 (the leading zero can get lost).
_CANONICAL_USER_IDS = {
    "06954037": "06954037", "6954037": "06954037",
    "04101961": "04101961", "4101961": "04101961",
}


def normalize_target_user_id(value):
    """Collapse known leading-zero variants of a user_id onto one canonical form."""
    normalized = str(value).strip()
    return _CANONICAL_USER_IDS.get(normalized, normalized)


# These algos are always positional, whatever the positional file or DTE says.
ALWAYS_POS_ALGOS = {"19", "27", "29"}


def is_pos_algo(algo) -> bool:
    """True for an algo in ALWAYS_POS_ALGOS (19, 19.0 and "19" all match)."""
    return str(algo).strip().removesuffix(".0") in ALWAYS_POS_ALGOS


def classify_type(dte_series: pd.Series) -> str:
    """INT if every row is 0DTE only; POS if any non-zero DTE appears."""
    for v in dte_series:
        nums = dte_numbers(v)
        if nums and any(n != 0 for n in nums):
            return "POS"
    return "INT"


def uid_key(value) -> str:
    """Canonical string form of a user id so CSV and Excel ids compare equal."""
    s = str(value).strip().removesuffix(".0")
    return normalize_target_user_id(s)


# These user_ids are always intraday, whatever the algo, positional file or DTE says.
# This beats ALWAYS_POS_ALGOS, and their cycles are never re-priced at 0DTE.
ALWAYS_INT_USERS = {"AM022"}


def is_int_user(uid) -> bool:
    """True for a user_id in ALWAYS_INT_USERS (case-insensitive)."""
    return uid_key(uid).upper() in ALWAYS_INT_USERS


def load_positional_file(file_bytes: bytes) -> dict[str, set]:
    """Read the 'Positional Algos Data' workbook -> {user_id: {dates it ran positional}}.

    Every sheet is a month; the first column is the settlement date (its header
    differs between months) and a 'UserID' column lists the accounts that ran
    positional that day.
    """
    sheets = pd.read_excel(io.BytesIO(file_bytes), sheet_name=None)
    pos: dict[str, set] = {}
    for df in sheets.values():
        df.columns = [str(c).strip() for c in df.columns]
        uid_col = next((c for c in df.columns if c.lower() == "userid"), None)
        if uid_col is None or df.empty:
            continue
        dates = pd.to_datetime(df.iloc[:, 0], errors="coerce")
        for d, u in zip(dates, df[uid_col]):
            if pd.notna(d) and pd.notna(u):
                pos.setdefault(uid_key(u), set()).add(d.date())
    if not pos:
        raise ValueError("no UserID / date rows found in the positional file")
    return pos


def apply_final_allocation(df: pd.DataFrame, pos_map: dict | None,
                           expiry_days: set | None = None) -> tuple[pd.DataFrame, dict]:
    """Group rows into positional cycles, re-denominate them at the 0DTE allocation.

    A cycle is one user + algo + expiry: NF runs 4DTE -> 1DTE -> 0DTE, SX runs
    1DTE -> 0DTE.  A leg's expiry is ``date + DTE`` (Fri 4DTE and Mon 1DTE both land
    on Tuesday; Wed 1DTE lands on Thursday), so NF and SX cycles never mix, even for
    a user stopped out before 0DTE.  When a holiday moves the expiry (e.g. Tue
    24-Nov -> Mon 23-Nov, Fri 20-Nov tagged 1DTE), ``date + DTE`` misses the real
    expiry day and the leg is snapped onto it (_snap_to_expiry).  ``expiry_days``
    is the set of real expiry days (zero_dte_days of the full, unfiltered data);
    when omitted it is taken from ``df``.  A cycle is positional when its algo is in
    ALWAYS_POS_ALGOS or the positional file lists the user on any of its dates;
    everyone else keeps their allocation.

    Adds two columns:
      * ``cycle``     -- "ddmmyy-ddmmyy" (first leg date - expiry), e.g. 300926-011026
      * ``pos_cycle`` -- True on every row of a positional cycle, including a 0DTE
                         row that falls in the next month, so it stays POS.

    The cycle's final allocation is the one on its 0DTE row.  When the user never
    reached 0DTE (e.g. the 1DTE leg hit its stop-loss) the last leg's allocation is
    used, so the user is still counted.  Returns (new df, stats).
    """
    stats = {"cycles": 0, "no_zero_dte": 0, "rows_changed": 0}
    if not pos_map or df.empty:
        return df, stats

    day = df["date"].dt.normalize()
    stage = df["dte"].map(dte_stage)
    exp = day + pd.to_timedelta(stage.fillna(-1e6), unit="D")
    if expiry_days is None:
        expiry_days = zero_dte_days(df)
    exp = _snap_to_expiry(day, stage, exp, expiry_days)
    work = pd.DataFrame({
        "algo": df["algo"],
        "uid": df["user_id"].map(uid_key),
        "exp": exp,
        "date": day,
        "is0": stage == 0,
        "alloc": df["allocation"],
    }, index=df.index)
    work["pos"] = [not is_int_user(u)
                   and (is_pos_algo(a) or (pd.notna(d) and d.date() in pos_map.get(u, ())))
                   for a, d, u in zip(work["algo"], work["date"], work["uid"])]
    work = work[stage.notna() & day.notna()]

    keys = ["algo", "uid", "exp"]
    grp = work.groupby(keys)
    work["pos_cycle"] = grp["pos"].transform("any").fillna(False).astype(bool)
    start = grp["date"].transform("min")

    out = df.copy()
    out["cycle"] = None
    out["pos_cycle"] = False
    out.loc[work.index, "cycle"] = (start.dt.strftime("%d%m%y") + "-"
                                    + work["exp"].dt.strftime("%d%m%y"))
    out.loc[work.index, "pos_cycle"] = work["pos_cycle"]

    work = work[work["pos_cycle"]]
    if work.empty:
        return out, stats

    # Sorted so the last positive allocation of a cycle is its 0DTE one, else its latest leg.
    cand = work[work["alloc"] > 0].sort_values(["is0", "date"], kind="stable")
    final = cand.groupby(keys)["alloc"].last()
    new = final.reindex(pd.MultiIndex.from_frame(work[keys])).to_numpy()
    ok = pd.notna(new)

    out["allocation"] = out["allocation"].astype(float)
    changed = out.loc[work.index[ok], "allocation"].to_numpy() != new[ok]
    out.loc[work.index[ok], "allocation"] = new[ok]

    stats["cycles"] = len(final)
    stats["no_zero_dte"] = int((~cand.groupby(keys)["is0"].any()).sum())
    stats["rows_changed"] = int(changed.sum())
    return out, stats


def load_csv(file_bytes: bytes) -> pd.DataFrame:
    try:
        df = pd.read_csv(io.BytesIO(file_bytes), encoding="utf-8-sig")
    except UnicodeDecodeError:
        df = pd.read_csv(io.BytesIO(file_bytes), encoding="latin-1")
    df.columns = [c.replace("﻿", "").strip() for c in df.columns]
    df["date"] = pd.to_datetime(df["date"], errors="coerce")
    for col in ("mtm_all", "allocation", "cumulative_mtm"):
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")
    if "user_id" in df.columns:
        df["user_id"] = df["user_id"].map(
            lambda v: v if pd.isna(v) else normalize_target_user_id(v))
    return df


def build_account_rollup(df: pd.DataFrame, pos_map: dict | None = None) -> pd.DataFrame:
    """One row per (algo, user_id): classification + aggregated numbers.

    Users in ALWAYS_INT_USERS are INT.  Algos in ALWAYS_POS_ALGOS are POS.  For the others, with ``pos_map`` (from load_positional_file) an account is POS when its user
    id appears in the positional file on any date it traded in ``df``; otherwise
    INT.  Without it, the DTE-based classify_type rule is used.
    """
    rows = []
    df_sorted = df.sort_values("date")
    # A client running several algos still deploys ONE pot of capital, so the
    # per-algo average allocation must not be summed across algos: 2CR on algo 1
    # for 4 days plus 2CR on algo 7 for 3 days is 2CR of client money, not 4CR.
    # "Weighted AUM" spreads each algo's allocation-days over the number of days
    # the client traded anything, so the per-algo shares add back up to the
    # client's true average deployed capital.  "AUM" stays the nominal per-algo
    # average, which is what the allocation buckets and the 1.25CR split key off.
    user_days = (df_sorted.dropna(subset=["date"])
                 .groupby("user_id")["date"].nunique().to_dict())
    for (algo, uid), g in df_sorted.groupby(["algo", "user_id"], sort=False):
        if is_int_user(uid):
            acct_type = "INT"
        elif is_pos_algo(algo):
            acct_type = "POS"
        elif pos_map is None:
            acct_type = classify_type(g["dte"])
        else:
            pos_dates = pos_map.get(uid_key(uid), set())
            # A 0DTE row that spills into the next month still belongs to a
            # positional cycle (pos_cycle, from apply_final_allocation).
            in_pos_cycle = "pos_cycle" in g.columns and g["pos_cycle"].any()
            acct_type = ("POS" if in_pos_cycle
                         or not pos_dates.isdisjoint(g["date"].dropna().dt.date)
                         else "INT")
        last = g.iloc[-1]
        aum = g["allocation"].mean() * 100
        days = int(user_days.get(uid, 0)) or len(g)
        w_aum = (g["allocation"].sum() * 100 / days) if days else float("nan")
        total_mtm = g["mtm_all"].sum()
        mtm_pct = (total_mtm / aum * 100) if aum else float("nan")
        rows.append(
            {
                "Algo": algo,
                "Type": acct_type,
                "Alias": last.get("alias"),
                "UserID": uid,
                "AUM": aum,
                "Weighted AUM": w_aum,
                "User Days": days,
                "Total MTM": total_mtm,
                "MTM%": mtm_pct,
                "Trading Days": len(g),
                "Broker": last.get("broker"),
                "Server": last.get("server"),
            }
        )
    out = pd.DataFrame(rows)
    if not out.empty:
        out = out.sort_values(["Algo", "Type", "Total MTM"], ascending=[True, True, False])
    return out


def build_summary(rollup: pd.DataFrame) -> pd.DataFrame:
    """One row per (Algo, Type) with totals + a grand-total row."""
    if rollup.empty:
        return pd.DataFrame()
    grp = rollup.groupby(["Algo", "Type"], as_index=False).agg(
        Accounts=("Alias", "count"),
        Total_AUM=("Weighted AUM", "sum"),   # de-duplicated client capital
        Total_MTM=("Total MTM", "sum"),
    )
    grp["MTM%"] = grp.apply(
        lambda r: (r["Total_MTM"] / r["Total_AUM"] * 100) if r["Total_AUM"] else float("nan"),
        axis=1,
    )
    grp = grp.rename(columns={"Total_AUM": "Total AUM", "Total_MTM": "Total MTM", "Accounts": "Accounts"})
    grp = grp[["Algo", "Type", "Accounts", "Total AUM", "Total MTM", "MTM%"]]
    grp = grp.sort_values(["Algo", "Type"]).reset_index(drop=True)

    total_aum = grp["Total AUM"].sum()
    total_mtm = grp["Total MTM"].sum()
    grand = {
        "Algo": "TOTAL",
        "Type": "",
        "Accounts": grp["Accounts"].sum(),
        "Total AUM": total_aum,
        "Total MTM": total_mtm,
        "MTM%": (total_mtm / total_aum * 100) if total_aum else float("nan"),
    }
    return pd.concat([grp, pd.DataFrame([grand])], ignore_index=True)


def safe_sheet_name(name: str) -> str:
    name = re.sub(r"[\[\]\:\*\?\/\\]", "_", name)
    return name[:31]


# --- Excel styling / formula helpers ---------------------------------------

HEADER_FILL = PatternFill("solid", fgColor="1F2A44")
HEADER_FONT = Font(bold=True, color="FFFFFF")
TOTAL_FONT = Font(bold=True)
TOTAL_TOP = Border(top=Side(style="thin", color="38BDF8"))
RED_FONT = Font(color="D12F2F")
GREEN_FONT = Font(color="1E9E5A")
CENTER = Alignment(horizontal="center")

MONEY_FMT = "#,##0"
PCT_FMT = '0.00"%"'

ALGO_BANDS_XL = [
    ("F3D9D1", "E6B3A5"),
    ("DCEBD6", "BCD8B3"),
    ("E5DDF3", "C8BCE8"),
    ("D7E7F4", "B0D0EC"),
    ("D5EDE5", "AAD9C9"),
    ("F6E6CF", "ECD0A4"),
]
GRAND_FILL = PatternFill("solid", fgColor="D9DEE8")
ALGO_BANDS_WEB = [
    ("#f5ddd5", "#ecc2b5"),
    ("#deecd8", "#c3dcbb"),
    ("#e7e0f4", "#d0c4ec"),
    ("#dae9f5", "#b9d6ef"),
    ("#d9efe8", "#b6ddce"),
    ("#f7ead2", "#eed6ab"),
]


def _cell_val(v):
    """Clean a pandas value for openpyxl."""
    if v is None:
        return None
    with suppress(TypeError, ValueError):
        if pd.isna(v):
            return None
    if hasattr(v, "item"):
        try:
            return v.item()
        except (ValueError, TypeError):
            return v
    return v


def _algo_criteria(v):
    """Excel criteria literal for an algo value."""
    try:
        fv = float(v)
        return str(int(fv)) if fv.is_integer() else repr(fv)
    except (TypeError, ValueError):
        return '"' + str(v).replace('"', '""') + '"'


def _style_header(ws, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(1, c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER
    ws.freeze_panes = "A2"


def _add_sign_colors(ws, ranges):
    """Red font for negative values, green for positive."""
    for rng in ranges:
        ws.conditional_formatting.add(
            rng, CellIsRule(operator="lessThan", formula=["0"], font=RED_FONT))
        ws.conditional_formatting.add(
            rng, CellIsRule(operator="greaterThan", formula=["0"], font=GREEN_FONT))


def build_excel(rollup: pd.DataFrame, raw: pd.DataFrame,
                pos_map: dict | None = None) -> bytes:
    """Build the workbook with every figure as a live Excel formula."""
    buf = io.BytesIO()
    wb = Workbook()
    ws_sum = wb.active
    ws_sum.title = "Summary"

    # INT/POS column: the type each row's account (algo + user) was counted as in
    # this report, i.e. which "Algo<n> INT" / "Algo<n> POS" sheet its MTM lands in.
    acct_types = ({} if rollup.empty else
                  dict(zip(zip(rollup["Algo"], rollup["UserID"]), rollup["Type"])))

    ws_data = wb.create_sheet("Data")
    ws_data.append(["Date", "Algo", "Alias", "UserID", "Allocation", "MTM_all", "DTE", "Cycle",
                    "INT/POS"])
    sub = raw.reindex(columns=["date", "algo", "alias", "user_id", "allocation",
                               "mtm_all", "dte", "cycle"])
    for row in sub.itertuples(index=False):
        d = row.date
        d = d.to_pydatetime() if pd.notna(d) else None
        ws_data.append([d, _cell_val(row.algo), _cell_val(row.alias), _cell_val(row.user_id),
                        _cell_val(row.allocation), _cell_val(row.mtm_all),
                        _cell_val(row.dte), _cell_val(row.cycle),
                        acct_types.get((row.algo, row.user_id))])
    data_last = len(sub) + 1
    for r in range(2, data_last + 1):
        ws_data.cell(r, 1).number_format = "yyyy-mm-dd"
        ws_data.cell(r, 5).number_format = MONEY_FMT
        ws_data.cell(r, 6).number_format = MONEY_FMT
        ws_data.cell(r, 7).alignment = CENTER
        ws_data.cell(r, 8).alignment = CENTER
        ws_data.cell(r, 9).alignment = CENTER
    _style_header(ws_data, 9)
    for col, w in zip("ABCDEFGHI", (13, 10, 22, 12, 16, 16, 14, 16, 10)):
        ws_data.column_dimensions[col].width = w

    algo_rng = f"Data!$B$2:$B${data_last}"
    uid_rng = f"Data!$D$2:$D${data_last}"
    alloc_rng = f"Data!$E$2:$E${data_last}"
    mtm_rng = f"Data!$F$2:$F${data_last}"

    # Distinct days each client traded (across every algo).  Dividing a client's
    # allocation-days by this turns the per-algo averages into shares that add up
    # to the client's real deployed capital instead of multiplying it per algo.
    ws_users = wb.create_sheet("Users")
    ws_users.append(["UserID", "Trading Days"])
    if not rollup.empty and "User Days" in rollup.columns:
        seen = rollup.drop_duplicates(subset=["UserID"])
        for _, u in seen.iterrows():
            ws_users.append([_cell_val(u["UserID"]), _cell_val(u["User Days"])])
    _style_header(ws_users, 2)
    ws_users.column_dimensions["A"].width = 16
    ws_users.column_dimensions["B"].width = 14

    summary_rows = []

    if not rollup.empty:
        headers = ["Alias", "UserID", "AUM", "Weighted AUM", "Total MTM", "MTM%",
                   "Avg MTM%", "Below Avg", "Trading Days", "Broker", "Server"]
        days_lookup = "Users!$A:$B"
        for (algo, acct_type), g in rollup.groupby(["Algo", "Type"], sort=True):
            sheet = safe_sheet_name(f"Algo{algo} {acct_type}")
            ws = wb.create_sheet(sheet)
            ws.append(headers)
            algo_lit = _algo_criteria(algo)
            last_data = 1 + len(g)  # last data row index (row 1 is header)
            # Block MTM% = SUM(Total MTM) / SUM(Weighted AUM) * 100, i.e. the
            # same figure as the TOTAL row's MTM%.  The weighted column is the
            # one that is safe to add up across accounts and algos.
            wavg_formula = (f'=IFERROR(SUM($E$2:$E${last_data})/'
                            f'SUM($D$2:$D${last_data})*100,"")')

            r = 2
            for _, rec in g.iterrows():
                ws.cell(r, 1, _cell_val(rec["Alias"]))
                ws.cell(r, 2, _cell_val(rec.get("UserID")))
                ws.cell(r, 3, (f"=IFERROR(AVERAGEIFS({alloc_rng},{algo_rng},"
                               f"{algo_lit},{uid_rng},$B{r})*100,0)"))
                ws.cell(r, 4, (f"=IFERROR(SUMIFS({alloc_rng},{algo_rng},{algo_lit},"
                               f"{uid_rng},$B{r})*100/"
                               f"VLOOKUP($B{r},{days_lookup},2,FALSE),0)"))
                ws.cell(r, 5, (f"=SUMIFS({mtm_rng},{algo_rng},{algo_lit},"
                               f"{uid_rng},$B{r})"))
                ws.cell(r, 6, f'=IF(C{r}=0,"",E{r}/C{r}*100)')
                ws.cell(r, 7, wavg_formula)
                ws.cell(r, 8, f'=IF(AND(ISNUMBER(F{r}),ISNUMBER(G{r}),F{r}<G{r}),TRUE,FALSE)')
                ws.cell(r, 9, _cell_val(rec.get("Trading Days")))
                ws.cell(r, 10, _cell_val(rec.get("Broker")))
                ws.cell(r, 11, _cell_val(rec.get("Server")))
                r += 1

            tr = r
            ws.cell(tr, 1, "TOTAL")
            ws.cell(tr, 3, f"=SUM(C2:C{tr - 1})")
            ws.cell(tr, 4, f"=SUM(D2:D{tr - 1})")
            ws.cell(tr, 5, f"=SUM(E2:E{tr - 1})")
            ws.cell(tr, 6, f'=IF(D{tr}=0,"",E{tr}/D{tr}*100)')
            ws.cell(tr, 7, wavg_formula)

            for rr in range(2, tr + 1):
                ws.cell(rr, 3).number_format = MONEY_FMT
                ws.cell(rr, 4).number_format = MONEY_FMT
                ws.cell(rr, 5).number_format = MONEY_FMT
                ws.cell(rr, 6).number_format = PCT_FMT
                ws.cell(rr, 7).number_format = PCT_FMT
                ws.cell(rr, 8).alignment = CENTER
            for c in range(1, 12):
                ws.cell(tr, c).font = TOTAL_FONT
                ws.cell(tr, c).border = TOTAL_TOP
            _style_header(ws, 11)
            _add_sign_colors(ws, [f"E2:E{tr}", f"F2:F{tr}", f"G2:G{tr}"])
            for col, w in zip("ABCDEFGHIJK",
                              (20, 16, 14, 15, 14, 11, 11, 11, 13, 16, 14)):
                ws.column_dimensions[col].width = w

            summary_rows.append((algo, acct_type, len(g), sheet, tr))

    ws_sum.append(["Algo", "Type", "Accounts", "Total AUM", "Total MTM", "MTM%"])
    r = 2
    for band_i, (algo, items_iter) in enumerate(
            groupby(summary_rows, key=lambda x: x[0])):
        items = list(items_iter)
        light, mid = ALGO_BANDS_XL[band_i % len(ALGO_BANDS_XL)]
        light_fill = PatternFill("solid", fgColor=light)
        mid_fill = PatternFill("solid", fgColor=mid)
        block_start = r
        for _, acct_type, count, sheet, tr in items:
            ws_sum.cell(r, 1, _cell_val(algo))
            ws_sum.cell(r, 2, acct_type)
            ws_sum.cell(r, 3, count)
            ws_sum.cell(r, 4, f"='{sheet}'!D{tr}")
            ws_sum.cell(r, 5, f"='{sheet}'!E{tr}")
            ws_sum.cell(r, 6, f'=IF(D{r}=0,"",E{r}/D{r}*100)')
            for c in range(1, 7):
                ws_sum.cell(r, c).fill = light_fill
            r += 1
        block_end = r - 1
        ws_sum.cell(r, 1, _cell_val(algo))
        ws_sum.cell(r, 2, "Total")
        ws_sum.cell(r, 3, f"=SUM(C{block_start}:C{block_end})")
        ws_sum.cell(r, 4, f"=SUM(D{block_start}:D{block_end})")
        ws_sum.cell(r, 5, f"=SUM(E{block_start}:E{block_end})")
        ws_sum.cell(r, 6, f'=IF(D{r}=0,"",E{r}/D{r}*100)')
        for c in range(1, 7):
            ws_sum.cell(r, c).fill = mid_fill
            ws_sum.cell(r, c).font = TOTAL_FONT
        r += 1

    if summary_rows:
        data_last = r - 1
        b_rng = f"$B$2:$B${data_last}"
        c_rng = f"$C$2:$C${data_last}"
        d_rng = f"$D$2:$D${data_last}"
        e_rng = f"$E$2:$E${data_last}"
        int_row = r
        ws_sum.cell(r, 1, "TOTAL INT")
        ws_sum.cell(r, 3, f'=SUMIF({b_rng},"INT",{c_rng})')
        ws_sum.cell(r, 4, f'=SUMIF({b_rng},"INT",{d_rng})')
        ws_sum.cell(r, 5, f'=SUMIF({b_rng},"INT",{e_rng})')
        ws_sum.cell(r, 6, f'=IF(D{r}=0,"",E{r}/D{r}*100)')
        r += 1
        pos_row = r
        ws_sum.cell(r, 1, "TOTAL POS")
        ws_sum.cell(r, 3, f'=SUMIF({b_rng},"POS",{c_rng})')
        ws_sum.cell(r, 4, f'=SUMIF({b_rng},"POS",{d_rng})')
        ws_sum.cell(r, 5, f'=SUMIF({b_rng},"POS",{e_rng})')
        ws_sum.cell(r, 6, f'=IF(D{r}=0,"",E{r}/D{r}*100)')
        r += 1
        ws_sum.cell(r, 1, "TOTAL OVERALL")
        ws_sum.cell(r, 3, f"=C{int_row}+C{pos_row}")
        ws_sum.cell(r, 4, f"=D{int_row}+D{pos_row}")
        ws_sum.cell(r, 5, f"=E{int_row}+E{pos_row}")
        ws_sum.cell(r, 6, f'=IF(D{r}=0,"",E{r}/D{r}*100)')
        grand_last = r

        for rr, c in product(range(int_row, grand_last + 1), range(1, 7)):
            cell = ws_sum.cell(rr, c)
            cell.fill = GRAND_FILL
            cell.font = TOTAL_FONT
            cell.border = TOTAL_TOP
        for rr in range(2, grand_last + 1):
            ws_sum.cell(rr, 3).number_format = "#,##0"
            ws_sum.cell(rr, 4).number_format = MONEY_FMT
            ws_sum.cell(rr, 5).number_format = MONEY_FMT
            ws_sum.cell(rr, 6).number_format = PCT_FMT
        _add_sign_colors(ws_sum, [f"E2:E{grand_last}", f"F2:F{grand_last}"])
    _style_header(ws_sum, 6)
    for col, w in zip("ABCDEF", (14, 8, 12, 18, 18, 10)):
        ws_sum.column_dimensions[col].width = w

    # Allocation × MTM% analysis sheet (placed right after Summary).
    ws_alloc = wb.create_sheet("Allocation Report")
    write_alloc_sheet(ws_alloc, compute_alloc_report(rollup))
    wb.move_sheet(ws_alloc, offset=1 - wb.sheetnames.index("Allocation Report"))

    # Month-to-month INT / POS table (placed right after Summary).
    ws_month = wb.create_sheet("Month Summary")
    write_month_sheet(ws_month, build_month_summary(raw, pos_map))
    wb.move_sheet(ws_month, offset=1 - wb.sheetnames.index("Month Summary"))

    wb.move_sheet(ws_users, offset=len(wb.sheetnames) - 1 - wb.sheetnames.index("Users"))
    wb.move_sheet(ws_data, offset=len(wb.sheetnames) - 1 - wb.sheetnames.index("Data"))
    wb.active = 0

    wb.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# Flask app
# ---------------------------------------------------------------------------

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 100 * 1024 * 1024

_EXCEL_CACHE: dict[str, tuple[str, bytes]] = {}
_DATA_CACHE: dict[str, tuple[str, bytes]] = {}
_FILTER_CACHE: dict[str, tuple[pd.DataFrame, dict]] = {}  # token -> (df, filter_state)
_POS_CACHE: dict[str, tuple[str, dict]] = {}  # token -> (file name, {user_id: {dates}})


def _skey(x) -> str:
    return str(x).strip().removesuffix(".0")


def _unique_options(df: pd.DataFrame, col: str) -> list[str]:
    if col not in df.columns:
        return []
    vals = (_skey(v) for v in df[col].dropna())
    uniq = [v for v in dict.fromkeys(vals) if v and v.lower() != "nan"]

    def key(x):
        try:
            return (0, float(x))
        except (TypeError, ValueError):
            return (1, x.lower())

    return sorted(uniq, key=key)


def _filter_items_html(options, selected, name: str, filter_type: str = "") -> str:
    """Checkbox items for a filter panel."""
    parts = []
    for v in options:
        chk = "checked" if (selected is None or v in selected) else ""
        safe = html_lib.escape(str(v))
        # Add data attribute for filtering
        parts.append(
            f'<label class="fitem" data-filter-type="{filter_type}">'
            f'<input type="checkbox" name="{name}" value="{safe}" {chk}> '
            f'<span>{safe}</span></label>'
        )
    return "".join(parts)


PAGE = """
<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>INT / POS Algo Calculator</title>
  <script>
    /* Apply saved theme BEFORE first paint to avoid a flash of the wrong theme. */
    (function () {
      try {
        var t = localStorage.getItem('theme');
        if (!t) t = window.matchMedia('(prefers-color-scheme: light)').matches ? 'light' : 'dark';
        document.documentElement.setAttribute('data-theme', t);
      } catch (e) {
        document.documentElement.setAttribute('data-theme', 'dark');
      }
    })();
  </script>
  <style>
    /* ---------- Theme tokens ---------- */
    :root, :root[data-theme="dark"] {
      --bg:#0b1120; --bg2:#0f172a; --card:#151f34; --card2:#1a2540;
      --ink:#e8eefc; --muted:#8ea0bf; --accent:#38bdf8; --accent2:#818cf8;
      --green:#34d399; --red:#fb7185; --line:#25324e; --line2:#334155;
      --input:#0a1122; --input2:#0b1220; --chip-ink:#9fc7ff;
      --glow1:rgba(56,189,248,.10); --glow2:rgba(129,140,248,.12);
      --card-shadow:0 18px 40px -24px rgba(0,0,0,.7);
      --hover-tint:rgba(255,255,255,.03); --row-hover:rgba(56,189,248,.06);
      --h1a:#ffffff; --h1b:#a9c7ff;
    }
    :root[data-theme="light"] {
      --bg:#eef2fb; --bg2:#ffffff; --card:#ffffff; --card2:#f3f7fd;
      --ink:#0f1e38; --muted:#5a6b88; --accent:#0ea5e9; --accent2:#6366f1;
      --green:#0f9d58; --red:#e11d48; --line:#e3e9f4; --line2:#cdd8ea;
      --input:#f6f9ff; --input2:#f1f5fd; --chip-ink:#2563eb;
      --glow1:rgba(14,165,233,.16); --glow2:rgba(99,102,241,.14);
      --card-shadow:0 18px 40px -26px rgba(30,58,120,.22);
      --hover-tint:rgba(15,30,60,.04); --row-hover:rgba(14,165,233,.08);
      --h1a:#0b2a63; --h1b:#3b82f6;
    }

    * { box-sizing:border-box; }
    html { scroll-behavior:smooth; }
    body {
      margin:0; font-family:'Inter',system-ui,Segoe UI,Roboto,Arial,sans-serif;
      color:var(--ink); min-height:100vh;
      background:
        radial-gradient(900px 500px at 12% -8%, var(--glow1), transparent 60%),
        radial-gradient(760px 460px at 100% 0%, var(--glow2), transparent 55%),
        var(--bg);
      transition:background-color .45s ease, color .45s ease;
    }
    .wrap { max-width:1240px; margin:0 auto; padding:36px 22px 72px; }

    /* ---------- Header ---------- */
    .head { display:flex; align-items:center; gap:14px; margin-bottom:6px; }
    .logo {
      width:46px; height:46px; border-radius:13px; display:grid; place-items:center;
      font-size:24px; background:linear-gradient(135deg,var(--accent),var(--accent2));
      box-shadow:0 8px 22px rgba(56,189,248,.28);
      animation:pop .5s cubic-bezier(.2,.9,.3,1.4) both;
    }
    h1 {
      font-size:26px; margin:0; letter-spacing:-.4px; font-weight:800;
      background:linear-gradient(90deg,var(--h1a),var(--h1b));
      -webkit-background-clip:text; background-clip:text; -webkit-text-fill-color:transparent;
    }
    .sub { color:var(--muted); margin:0 0 26px 60px; font-size:14px; }

    /* ---------- Theme toggle ---------- */
    .theme-toggle {
      margin-left:auto; display:inline-flex; align-items:center; gap:9px;
      background:var(--card); border:1px solid var(--line2); color:var(--ink);
      border-radius:99px; padding:8px 15px 8px 12px; cursor:pointer; font-weight:700;
      font-size:13px; box-shadow:var(--card-shadow);
      transition:transform .15s ease, border-color .2s, background-color .3s;
    }
    .theme-toggle:hover { transform:translateY(-1px); border-color:var(--accent); }
    .theme-toggle .tt-icon { font-size:16px; display:inline-block; transition:transform .5s cubic-bezier(.2,.9,.3,1.4); }
    .theme-toggle:hover .tt-icon { transform:rotate(40deg) scale(1.1); }

    /* ---------- Cards ---------- */
    .card {
      background:linear-gradient(180deg,var(--card),var(--bg2));
      border:1px solid var(--line); border-radius:16px;
      padding:22px; margin-bottom:24px;
      box-shadow:0 1px 0 rgba(255,255,255,.03) inset, var(--card-shadow);
      transition:background-color .45s ease, border-color .45s ease, box-shadow .3s;
      animation:fadeUp .5s ease both;
    }

    form { display:flex; flex-wrap:wrap; gap:18px; align-items:end; }
    .field { display:flex; flex-direction:column; }
    label { font-size:12px; color:var(--muted); margin-bottom:7px; font-weight:600;
            text-transform:uppercase; letter-spacing:.5px; }
    input[type=file], input[type=date] {
      background:var(--input); border:1px solid var(--line2); color:var(--ink);
      border-radius:10px; padding:11px 12px; font-size:14px;
      transition:border-color .15s, box-shadow .15s, background-color .3s;
    }
    input[type=file]:hover, input[type=date]:hover { border-color:var(--accent); }
    input[type=file]:focus, input[type=date]:focus {
      outline:0; border-color:var(--accent); box-shadow:0 0 0 3px rgba(56,189,248,.18);
    }
    input[type=file]::file-selector-button {
      background:var(--card2); color:var(--ink); border:1px solid var(--line2); border-radius:7px;
      padding:7px 12px; margin-right:12px; cursor:pointer; font-weight:600;
      transition:background-color .2s, transform .1s;
    }
    input[type=file]::file-selector-button:hover { background:var(--accent); color:#04121f; }

    button {
      background:linear-gradient(135deg,var(--accent),var(--accent2)); color:#051426;
      border:0; border-radius:10px; padding:12px 22px; font-weight:800; font-size:14px;
      cursor:pointer; transition:transform .12s, box-shadow .12s, filter .12s;
      box-shadow:0 10px 22px -8px rgba(56,189,248,.6);
    }
    button:hover { transform:translateY(-1px); box-shadow:0 14px 26px -8px rgba(56,189,248,.7); filter:brightness(1.05); }
    button:active { transform:translateY(0) scale(.98); }
    .btn-upload { background:linear-gradient(135deg,#6366f1,#818cf8); color:#eef2ff;
                  box-shadow:0 10px 22px -8px rgba(99,102,241,.6); }
    .btn-calc { background:linear-gradient(135deg,var(--green),#10b981); color:#04231a;
                box-shadow:0 10px 22px -8px rgba(52,211,153,.6); width:100%; margin-top:4px;
                font-size:15px; padding:14px 22px; }
    .btn-calc:hover { box-shadow:0 14px 26px -8px rgba(52,211,153,.75); }
    .btn-apply { background:linear-gradient(135deg,#f59e0b,#d97706); color:#3a1d00;
                 box-shadow:0 10px 22px -8px rgba(245,158,11,.6); }
    .ok { background:linear-gradient(180deg,rgba(16,185,129,.16),rgba(6,95,70,.14));
          border:1px solid var(--green); color:var(--ink);
          padding:14px 16px; border-radius:12px; }
    .fileinfo { margin-top:7px; font-size:12px; color:var(--green); font-weight:600; }

    /* ---------- Filters ---------- */
    .filters { width:100%; margin-top:15px; }
    .filtergrid { display:grid; grid-template-columns:repeat(auto-fit,minmax(220px,1fr)); gap:14px; }
    .filterbox { border:1px solid var(--line2); border-radius:12px;
                 background:var(--input); padding:12px;
                 transition:border-color .2s, transform .15s, box-shadow .2s, background-color .3s;
                 animation:fadeUp .5s ease both; }
    .filterbox:hover { border-color:var(--accent); transform:translateY(-2px);
                       box-shadow:0 14px 30px -20px rgba(56,189,248,.5); }
    .filterbox:nth-child(1){animation-delay:.05s} .filterbox:nth-child(2){animation-delay:.1s}
    .filterbox:nth-child(3){animation-delay:.15s} .filterbox:nth-child(4){animation-delay:.2s}
    .flabel { display:flex; align-items:center; gap:8px; font-size:11px;
              text-transform:uppercase; letter-spacing:.5px; color:var(--muted);
              font-weight:700; margin-bottom:8px; }
    .fsearch { width:100%; background:var(--input2); border:1px solid var(--line2);
               color:var(--ink); border-radius:8px; padding:8px 10px; font-size:13px;
               margin-bottom:8px; transition:border-color .15s, box-shadow .15s; }
    .fsearch:focus { outline:0; border-color:var(--accent);
                     box-shadow:0 0 0 3px rgba(56,189,248,.18); }
    .fselectall { border-bottom:1px solid var(--line2); padding-bottom:8px; margin-bottom:8px; }
    .fselectall label { display:flex; align-items:center; gap:8px; font-size:12px;
                        font-weight:700; color:var(--accent); cursor:pointer;
                        text-transform:none; }
    .flist { max-height:160px; overflow:auto; display:flex; flex-direction:column; gap:6px; }
    .flist .fitem { display:flex; align-items:center; gap:8px; font-size:12px; cursor:pointer;
                    border-radius:6px; padding:2px 4px; transition:background-color .12s; }
    .flist .fitem:hover { background:var(--hover-tint); }
    .flist .fitem span { color:var(--chip-ink); word-break:break-all; }
    .fhint { color:var(--muted); font-size:12px; padding:6px 2px; }
    input[type=checkbox] { accent-color:var(--accent); width:15px; height:15px; cursor:pointer; }

    .filter-actions { display:flex; gap:14px; margin-top:12px; flex-wrap:wrap; align-items:center; }
    .filter-qs { display:flex; align-items:center; gap:8px; color:var(--ink);
                 font-size:13px; font-weight:600; cursor:pointer;
                 border:1px solid var(--line2); background:var(--input); border-radius:10px;
                 padding:9px 14px; transition:border-color .2s, background-color .2s; }
    .filter-qs:hover { border-color:var(--accent); }
    .filter-qs input[type=checkbox] { width:18px; height:18px; }

    .err { background:linear-gradient(180deg,rgba(225,29,72,.16),rgba(127,29,29,.16));
           border:1px solid var(--red); color:var(--ink);
           padding:14px 16px; border-radius:12px; }

    /* ---------- Results ---------- */
    .bar { display:flex; justify-content:space-between; align-items:center;
           flex-wrap:wrap; gap:12px; margin-bottom:16px; }
    .bar h2 { margin:0; font-size:19px; font-weight:700; }
    .range { color:var(--muted); font-weight:500; font-size:14px; }
    .dl {
      display:inline-flex; align-items:center; gap:7px; text-decoration:none;
      background:linear-gradient(135deg,var(--green),#10b981); color:#04231a;
      padding:11px 18px; border-radius:10px; font-weight:800; font-size:14px;
      box-shadow:0 10px 22px -10px rgba(52,211,153,.7); transition:transform .12s, box-shadow .12s;
    }
    .dl:hover { transform:translateY(-1px); box-shadow:0 14px 26px -10px rgba(52,211,153,.8); }

    .section-title { font-size:15px; font-weight:700; color:var(--muted);
                     text-transform:uppercase; letter-spacing:.6px; margin:4px 2px 14px; }

    table { border-collapse:collapse; width:100%; font-size:13px; }
    th, td { padding:9px 12px; border-bottom:1px solid var(--line); text-align:right;
             white-space:nowrap; font-variant-numeric:tabular-nums; }
    th:first-child, td:first-child, th:nth-child(2), td:nth-child(2) { text-align:left; }
    thead th { color:var(--muted); font-weight:700; position:sticky; top:0;
               background:var(--card2); font-size:11px; text-transform:uppercase;
               letter-spacing:.5px; border-bottom:1px solid var(--line2); }
    tbody tr { transition:background .12s; }
    tbody tr:hover { background:var(--row-hover); }
    tr.total td { font-weight:800; border-top:2px solid var(--accent);
                  background:var(--row-hover); }
    .neg { color:var(--red); font-weight:600; } .pos { color:var(--green); font-weight:600; }

    /* Summary stays a "paper" panel (matches the Excel look) in both themes. */
    .sumwrap { background:#ffffff; color:#0f172a; border-radius:12px; padding:2px;
               overflow:auto; box-shadow:0 10px 30px -18px rgba(0,0,0,.6); }
    .sumtbl { border-collapse:collapse; width:100%; font-size:13px; color:#0f172a; }
    .sumtbl th, .sumtbl td { padding:8px 12px; border-bottom:1px solid #e6ebf2;
                             text-align:right; white-space:nowrap; font-variant-numeric:tabular-nums; }
    .sumtbl th:first-child, .sumtbl td:first-child,
    .sumtbl th:nth-child(2), .sumtbl td:nth-child(2) { text-align:left; }
    .sumtbl thead th { background:#1f2a44; color:#fff; position:sticky; top:0;
                       font-size:11px; text-transform:uppercase; letter-spacing:.5px; }
    .sumtbl tr.grand td { background:#e2e8f0; font-weight:800;
                          border-top:2px solid #94a3b8; }
    .sumtbl tbody tr { transition:filter .12s; }
    .sumtbl tbody tr:hover { filter:brightness(.97); }

    details {
      background:linear-gradient(180deg,var(--card),var(--bg2));
      border:1px solid var(--line); border-radius:13px; margin-bottom:13px; overflow:hidden;
      transition:border-color .2s, box-shadow .2s, background-color .45s ease;
      animation:fadeUp .45s ease both;
    }
    details:hover { border-color:var(--line2); }
    details[open] { box-shadow:var(--card-shadow); }
    summary { cursor:pointer; padding:14px 18px; font-weight:700; list-style:none;
              display:flex; align-items:center; gap:10px; transition:background .12s; }
    summary::-webkit-details-marker { display:none; }
    summary::before { content:"▸"; color:var(--muted); transition:transform .2s; font-size:12px; }
    details[open] summary::before { transform:rotate(90deg); }
    summary:hover { background:var(--hover-tint); }
    .count { margin-left:auto; color:var(--muted); font-weight:500; font-size:13px; }
    .scroll { max-height:440px; overflow:auto; padding:0 10px 10px; }
    details[open] .scroll { animation:revealDown .3s ease both; }
    .badge { font-size:10.5px; padding:3px 10px; border-radius:99px; font-weight:800;
             letter-spacing:.5px; }
    .badge.int { background:rgba(14,116,144,.35); color:#67e8f9; border:1px solid #0e7490; }
    .badge.pos { background:rgba(147,51,234,.30); color:#e9d5ff; border:1px solid #9333ea; }

    .filter-badge { font-size:11px; color:var(--muted); background:var(--card2);
                    padding:6px 14px; border-radius:20px; border:1px solid var(--line2);
                    transition:background-color .3s, color .3s; }

    /* ---------- Report tabs ---------- */
    .tabbar { display:flex; flex-wrap:wrap; gap:8px; margin:4px 0 20px;
              padding:6px; background:var(--card); border:1px solid var(--line);
              border-radius:14px; box-shadow:var(--card-shadow); }
    .tab { background:transparent; color:var(--muted); border:1px solid transparent;
           border-radius:10px; padding:10px 16px; font-weight:700; font-size:13.5px;
           cursor:pointer; display:inline-flex; align-items:center; gap:8px;
           box-shadow:none; transition:background-color .18s, color .18s, transform .12s; }
    .tab:hover { background:var(--hover-tint); color:var(--ink); transform:none; }
    .tab.active { background:linear-gradient(135deg,var(--accent),var(--accent2));
                  color:#051426; box-shadow:0 8px 20px -10px rgba(56,189,248,.7); }
    .tab .tab-ico { font-size:15px; }
    .tabcount { font-size:11px; font-weight:800; padding:2px 8px; border-radius:99px;
                background:var(--card2); color:var(--muted); }
    .tab.active .tabcount { background:rgba(5,20,38,.18); color:#051426; }
    .report-panel { animation:fadeUp .35s ease both; }

    /* ---------- Below-average flag ---------- */
    .flag-yes { color:var(--red); font-weight:800; font-size:11px; letter-spacing:.4px; }
    .flag-no  { color:var(--muted); font-weight:700; font-size:11px; letter-spacing:.4px; }
    .avgcol { color:var(--accent2); font-weight:700; }

    /* ---------- Allocation report ---------- */
    .alloc-report .section-title { margin:0 0 14px; }
    .alloc-note { color:var(--muted); font-weight:600; text-transform:none;
                  letter-spacing:0; font-size:11px; }
    .alloc-type { margin:18px 0 8px; }
    .alloc-type:first-of-type { margin-top:4px; }
    .alloc-sub { color:var(--muted); font-size:12px; font-weight:700;
                 text-transform:uppercase; letter-spacing:.5px; margin:14px 2px 8px; }
    .alloc-scroll { overflow-x:auto; border:1px solid var(--line); border-radius:12px; }
    .alloc-tbl { border-collapse:collapse; width:100%; font-size:13px; min-width:520px; }
    .alloc-tbl th, .alloc-tbl td { padding:9px 12px; border-bottom:1px solid var(--line);
                                   text-align:right; white-space:nowrap;
                                   font-variant-numeric:tabular-nums; }
    .alloc-tbl th:first-child, .alloc-tbl td:first-child { text-align:left;
                                   position:sticky; left:0; background:var(--card); font-weight:700; }
    .alloc-tbl thead th { color:var(--muted); font-weight:700; background:var(--card2);
                          font-size:11px; text-transform:uppercase; letter-spacing:.4px;
                          border-bottom:1px solid var(--line2); }
    .alloc-tbl thead th:first-child { background:var(--card2); }
    .alloc-tbl tbody tr { transition:background .12s; }
    .alloc-tbl tbody tr:hover { background:var(--row-hover); }
    .alloc-tbl tbody tr:hover td:first-child { background:var(--card2); }
    .alloc-tbl td.allcol { font-weight:800; border-left:1px solid var(--line2); }
    .alloc-tbl th:last-child { border-left:1px solid var(--line2); }
    .alloc-empty { text-align:center !important; color:var(--muted); font-style:italic; }

    /* ---------- Animations ---------- */
    @keyframes fadeUp { from { opacity:0; transform:translateY(14px); } to { opacity:1; transform:none; } }
    @keyframes revealDown { from { opacity:0; transform:translateY(-6px); } to { opacity:1; transform:none; } }
    @keyframes pop { from { opacity:0; transform:scale(.6) rotate(-8deg); } to { opacity:1; transform:none; } }
    @media (prefers-reduced-motion: reduce) {
      *, *::before, *::after { animation:none !important; transition:none !important; }
    }
  </style>
</head>
<body>
  <div class="wrap">
    <div class="head">
      <div class="logo">📊</div>
      <h1>INT / POS Algo Calculator</h1>
      <button type="button" class="theme-toggle" id="themeToggle" onclick="toggleTheme()" aria-label="Toggle color theme">
        <span class="tt-icon" id="ttIcon">🌙</span><span id="ttLabel">Dark</span>
      </button>
    </div>
    <p class="sub">Upload the data CSV, pick a date range, get the INT/POS split per algo plus a summary.</p>

    <div class="card">
      <form method="post" action="/process" enctype="multipart/form-data" id="mainForm">
        <div class="field">
          <label>Data CSV</label>
          <input type="file" name="file" accept=".csv">
          {% if data_name %}<div class="fileinfo">📎 Loaded: <b>{{ data_name }}</b> — choose a new file only to replace it.</div>{% endif %}
        </div>
        <div class="field">
          <label>Positional Algos file (optional)</label>
          <input type="file" name="pos_file" accept=".xlsx,.xlsm">
          {% if pos_name %}<div class="fileinfo">📎 Loaded: <b>{{ pos_name }}</b> — accounts in it are POS, the rest INT; every 4DTE/1DTE leg is calculated on its cycle's 0DTE allocation.</div>
          {% else %}<div class="fhint">Without it, POS/INT is decided from the DTE column.</div>{% endif %}
        </div>
        <div class="field">
          <label>Date from (optional)</label>
          <input type="date" name="date_from" value="{{ date_from or '' }}">
        </div>
        <div class="field">
          <label>Date to (optional)</label>
          <input type="date" name="date_to" value="{{ date_to or '' }}">
        </div>
        <button type="submit" name="action" value="upload" class="btn-upload">⬆️ Upload &amp; load filters</button>

        <input type="hidden" name="data_token" id="data_token" value="{{ data_token }}">
        <input type="hidden" name="pos_token" id="pos_token" value="{{ pos_token }}">

        <!-- Filters Section -->
        <div class="filters">
          <div class="filtergrid">
            <!-- User ID Filter -->
            <div class="filterbox">
              <div class="flabel">👤 User ID</div>
              <input type="text" class="fsearch" placeholder="Search User IDs..."
                     oninput="filterList(this, 'user-list')">
              <div class="fselectall">
                <label><input type="checkbox" onchange="toggleAll(this, 'user_ids')"> Select All Users</label>
              </div>
              <div class="flist" id="user-list">
                {{ users_html|safe }}
              </div>
            </div>

            <!-- Broker Filter -->
            <div class="filterbox">
              <div class="flabel">🏢 Broker</div>
              <input type="text" class="fsearch" placeholder="Search Brokers..."
                     oninput="filterList(this, 'broker-list')">
              <div class="fselectall">
                <label><input type="checkbox" onchange="toggleAll(this, 'brokers')"> Select All Brokers</label>
              </div>
              <div class="flist" id="broker-list">
                {{ brokers_html|safe }}
              </div>
            </div>

            <!-- Algo Filter -->
            <div class="filterbox">
              <div class="flabel">📊 Algo</div>
              <input type="text" class="fsearch" placeholder="Search Algos..."
                     oninput="filterList(this, 'algo-list')">
              <div class="fselectall">
                <label><input type="checkbox" onchange="toggleAll(this, 'algos')"> Select All Algos</label>
              </div>
              <div class="flist" id="algo-list">
                {{ algos_html|safe }}
              </div>
            </div>

            <!-- Server Filter -->
            <div class="filterbox">
              <div class="flabel">🖥️ Server</div>
              <input type="text" class="fsearch" placeholder="Search Servers..."
                     oninput="filterList(this, 'server-list')">
              <div class="fselectall">
                <label><input type="checkbox" onchange="toggleAll(this, 'servers')"> Select All Servers</label>
              </div>
              <div class="flist" id="server-list">
                {{ servers_html|safe }}
              </div>
            </div>
          </div>
          <div class="filter-actions">
            <button type="submit" name="action" value="apply_filters" class="btn-apply">
              🔍 Apply Filters
            </button>
            <span class="filter-badge" id="filterCount">
              {% if filter_summary %}{{ filter_summary }}{% else %}No filters applied{% endif %}
            </span>
          </div>
        </div>

        <button type="submit" name="action" value="calculate" class="btn-calc">▶️ Calculate</button>
      </form>
    </div>

    {% if notice %}<div class="card ok">{{ notice }}</div>{% endif %}

    {% if error %}<div class="card err">⚠️ {{ error }}</div>{% endif %}

    {% if reports %}
      <div class="tabbar" role="tablist">
        {% for rep in reports %}
          <button type="button" class="tab {% if loop.first %}active{% endif %}"
                  data-target="panel-{{ rep.key }}" onclick="showTab(this)">
            <span class="tab-ico">{{ rep.icon }}</span>{{ rep.label }}
            <span class="tabcount">{{ rep.count }}</span>
          </button>
        {% endfor %}
      </div>

      {% for rep in reports %}
      <div class="report-panel" id="panel-{{ rep.key }}" {% if not loop.first %}style="display:none"{% endif %}>
        <div class="card">
          <div class="bar">
            <h2>{{ rep.label }} <span class="range">— {{ range_label }} · {{ rep.count }} accounts</span></h2>
            <a class="dl" href="/download/{{ rep.token }}">⬇️ Download Excel (all sheets)</a>
          </div>
          {% if rep.summary_html %}{{ rep.summary_html|safe }}
          {% else %}<p class="alloc-empty">No accounts in this view.</p>{% endif %}
        </div>

        {% if rep.month_html %}
        <div class="card">
          {{ rep.month_html|safe }}
        </div>
        {% endif %}

        {% if rep.alloc_report_html %}
        <div class="card">
          {{ rep.alloc_report_html|safe }}
        </div>
        {% endif %}

        {% if rep.blocks %}
        <p class="section-title">Per algo / type</p>
        {% for blk in rep.blocks %}
          <details>
            <summary>Algo {{ blk.algo }}
              <span class="badge {{ 'int' if blk.type=='INT' else 'pos' }}">{{ blk.type }}</span>
              <span class="count">{{ blk.count }} accounts · avg {{ blk.avg }}</span></summary>
            <div class="scroll">{{ blk.html|safe }}</div>
          </details>
        {% endfor %}
        {% endif %}
      </div>
      {% endfor %}
    {% endif %}
  </div>

  <script>
    function applyThemeUI(theme) {
      const icon = document.getElementById('ttIcon');
      const label = document.getElementById('ttLabel');
      if (theme === 'light') { icon.textContent = '☀️'; label.textContent = 'Light'; }
      else { icon.textContent = '🌙'; label.textContent = 'Dark'; }
    }

    function toggleTheme() {
      const cur = document.documentElement.getAttribute('data-theme') || 'dark';
      const next = cur === 'dark' ? 'light' : 'dark';
      document.documentElement.setAttribute('data-theme', next);
      try { localStorage.setItem('theme', next); } catch (e) {}
      applyThemeUI(next);
    }

    function showTab(btn) {
      const target = btn.getAttribute('data-target');
      document.querySelectorAll('.tab').forEach(t => t.classList.remove('active'));
      btn.classList.add('active');
      document.querySelectorAll('.report-panel').forEach(p => {
        p.style.display = (p.id === target) ? '' : 'none';
      });
    }

    function filterList(input, listId) {
      const filter = input.value.toLowerCase();
      const list = document.getElementById(listId);
      const items = list.getElementsByClassName('fitem');
      for (let item of items) {
        const text = item.textContent.toLowerCase();
        item.style.display = text.includes(filter) ? 'flex' : 'none';
      }
    }

    function toggleAll(checkbox, name) {
      const checkboxes = document.querySelectorAll(`input[name="${name}"]`);
      for (let cb of checkboxes) { cb.checked = checkbox.checked; }
      updateFilterCount();
    }

    function updateFilterCount() {
      const userChecks = document.querySelectorAll('input[name="user_ids"]:checked');
      const brokerChecks = document.querySelectorAll('input[name="brokers"]:checked');
      const algoChecks = document.querySelectorAll('input[name="algos"]:checked');
      const serverChecks = document.querySelectorAll('input[name="servers"]:checked');
      const qsEl = document.getElementById('qs_filter');
      const qsChecked = qsEl ? qsEl.checked : false;

      let parts = [];
      if (userChecks.length > 0) parts.push(`👤 ${userChecks.length}`);
      if (brokerChecks.length > 0) parts.push(`🏢 ${brokerChecks.length}`);
      if (algoChecks.length > 0) parts.push(`📊 ${algoChecks.length}`);
      if (serverChecks.length > 0) parts.push(`🖥️ ${serverChecks.length}`);
      if (qsChecked) parts.push('⭐ QS');

      const el = document.getElementById('filterCount');
      el.textContent = parts.length > 0 ? 'Filters: ' + parts.join(' | ') : 'No filters applied';
    }

    document.addEventListener('DOMContentLoaded', function () {
      applyThemeUI(document.documentElement.getAttribute('data-theme') || 'dark');
      const checkboxes = document.querySelectorAll('input[type="checkbox"]');
      for (let cb of checkboxes) { cb.addEventListener('change', updateFilterCount); }
      updateFilterCount();
    });
  </script>
</body>
</html>
"""


def _fmt_money(x):
    try:
        return f"{x:,.0f}"
    except (ValueError, TypeError):
        return x


def _fmt_pct(x):
    try:
        cls = "neg" if x < 0 else "pos"
        return f'<span class="{cls}">{x:.2f}%</span>'
    except (ValueError, TypeError):
        return x


def _fmt_avg_pct(x):
    """Average-MTM% column: coloured accent value."""
    try:
        return f'<span class="avgcol">{x:.2f}%</span>'
    except (ValueError, TypeError):
        return x


def _fmt_below_flag(x):
    """Render the Below-Avg boolean as a coloured TRUE/FALSE flag."""
    if x is True or (isinstance(x, str) and x.lower() == "true"):
        return '<span class="flag-yes">TRUE</span>'
    return '<span class="flag-no">FALSE</span>'


def _table_html(df: pd.DataFrame, money_cols, pct_cols, total_label_col=None,
                avg_cols=(), flag_cols=()) -> str:
    d = df.copy()
    for c in money_cols:
        if c in d.columns:
            d[c] = d[c].map(_fmt_money)
    for c in pct_cols:
        if c in d.columns:
            d[c] = d[c].map(_fmt_pct)
    for c in avg_cols:
        if c in d.columns:
            d[c] = d[c].map(_fmt_avg_pct)
    for c in flag_cols:
        if c in d.columns:
            d[c] = d[c].map(_fmt_below_flag)
    html = d.to_html(index=False, escape=False, border=0)
    if total_label_col:
        html = html.replace("<tr>\n      <td>TOTAL", '<tr class="total">\n      <td>TOTAL')
    return html


def _render_summary(rollup: pd.DataFrame) -> str:
    """Algo-banded summary with INT/POS rows + subtotals + grand rows."""
    if rollup.empty:
        return ""
    g = (rollup.groupby(["Algo", "Type"], as_index=False)
         .agg(Accounts=("Alias", "count"), AUM=("Weighted AUM", "sum"),
              MTM=("Total MTM", "sum")))
    g = g.sort_values(["Algo", "Type"]).reset_index(drop=True)

    def money(x):
        try:
            return f"{x:,.0f}"
        except (ValueError, TypeError):
            return ""

    def signed(x):
        try:
            col = "#c0392b" if x < 0 else "#178f52"
            return f'<span style="color:{col};font-weight:600">{x:,.0f}</span>'
        except (ValueError, TypeError):
            return ""

    def pct(aum, mtm):
        if not aum:
            return ""
        v = mtm / aum * 100
        col = "#c0392b" if v < 0 else "#178f52"
        return f'<span style="color:{col};font-weight:600">{v:.2f}%</span>'

    def cells(algo, typ, acc, aum, mtm):
        return (f"<td>{algo}</td><td>{typ}</td><td>{int(acc):,}</td>"
                f"<td>{money(aum)}</td><td>{signed(mtm)}</td><td>{pct(aum, mtm)}</td>")

    out = ["<div class='sumwrap'><table class='sumtbl'><thead><tr>"
           "<th>Algo</th><th>Type</th><th>Accounts</th>"
           "<th>Total AUM</th><th>Total MTM</th><th>MTM%</th></tr></thead><tbody>"]

    for i, algo in enumerate(dict.fromkeys(g["Algo"].tolist())):
        light, mid = ALGO_BANDS_WEB[i % len(ALGO_BANDS_WEB)]
        block = g[g["Algo"] == algo]
        for _, row in block.iterrows():
            out.append(f"<tr style='background:{light}'>"
                       f"{cells(algo, row['Type'], row['Accounts'], row['AUM'], row['MTM'])}</tr>")
        out.append(f"<tr style='background:{mid};font-weight:700'>"
                   f"{cells(algo, 'Total', block['Accounts'].sum(), block['AUM'].sum(), block['MTM'].sum())}</tr>")

    def grand(label, sub):
        return (f"<tr class='grand'><td colspan='2'>{label}</td>"
                f"<td>{int(sub['Accounts'].sum()):,}</td><td>{money(sub['AUM'].sum())}</td>"
                f"<td>{signed(sub['MTM'].sum())}</td><td>{pct(sub['AUM'].sum(), sub['MTM'].sum())}</td></tr>")

    out.append(grand("TOTAL INT", g[g["Type"] == "INT"]))
    out.append(grand("TOTAL POS", g[g["Type"] == "POS"]))
    out.append(grand("TOTAL OVERALL", g))
    out.append("</tbody></table></div>")
    return "".join(out)


# ---------------------------------------------------------------------------
# Allocation-bucket × MTM% analysis report
# ---------------------------------------------------------------------------
# A pivot: two sections (POS / INT) -> rows = Algo -> columns = allocation
# bucket, each cell = AUM-weighted MTM% (sum of MTM / sum of AUM * 100) for the
# accounts landing in that Algo + Type + bucket. AUM = allocation * 100, so
# allocation 25k -> 25L ... 225k -> 2.25CR.  Algo 8 lives at crore-level
# allocations, so instead of one column each it is split into ODD (3,5,7,9 CR)
# vs EVEN (2,4,6,8 CR) crore buckets.

ALGO8 = 8
STD_STEP = 2_500_000                     # 25L step in AUM terms
STD_MAX = 22_500_000                     # top of the fixed ladder = 2.25CR
STD_BUCKETS = [                          # (label, AUM value)
    ("25L", 2_500_000), ("50L", 5_000_000), ("75L", 7_500_000),
    ("1CR", 10_000_000), ("1.25CR", 12_500_000), ("1.5CR", 15_000_000),
    ("1.75CR", 17_500_000), ("2CR", 20_000_000), ("2.25CR", 22_500_000),
]
STD_BUCKET_VALUES = {v: l for l, v in STD_BUCKETS}
OVERFLOW_LABEL = "≥2.5CR"
ALGO8_ODD_LABEL = "ODD (3,5,7,9 CR)"
ALGO8_EVEN_LABEL = "EVEN (2,4,6,8 CR)"


def _std_bucket_label(aum: float) -> str:
    """Map an account's AUM to the nearest 25L rung of the fixed ladder."""
    rounded = max(int(round(aum / STD_STEP)) * STD_STEP, STD_STEP)
    return OVERFLOW_LABEL if rounded > STD_MAX else STD_BUCKET_VALUES[rounded]


def _algo8_bucket_label(aum: float) -> str:
    """Algo 8: nearest crore, then odd vs even crore grouping."""
    cr = max(int(round(aum / 10_000_000)), 1)
    return ALGO8_ODD_LABEL if cr % 2 == 1 else ALGO8_EVEN_LABEL


def compute_alloc_report(rollup: pd.DataFrame):
    """Aggregate MTM and AUM into (Type, Algo, bucket) cells for the report."""
    if rollup is None or rollup.empty:
        return None
    r = rollup.dropna(subset=["AUM", "Weighted AUM", "Total MTM"]).copy()
    if r.empty:
        return None

    types_order = [t for t in ("POS", "INT") if t in set(r["Type"])]
    std = {}          # (type, algo) -> {label: [mtm_sum, aum_sum]}
    algo8 = {}        # type -> {label: [mtm_sum, aum_sum]}
    std_algos = set()
    has_overflow = False

    for _, row in r.iterrows():
        typ, algo = row["Type"], row["Algo"]
        # Bucket by the nominal allocation the client is on; total the
        # de-duplicated share so a multi-algo client is not counted twice.
        aum, mtm = float(row["AUM"]), float(row["Total MTM"])
        w_aum = float(row["Weighted AUM"])
        if algo == ALGO8:
            lbl = _algo8_bucket_label(aum)
            bucket = algo8.setdefault(typ, {})
        else:
            lbl = _std_bucket_label(aum)
            if lbl == OVERFLOW_LABEL:
                has_overflow = True
            std_algos.add(algo)
            bucket = std.setdefault((typ, algo), {})
        cell = bucket.setdefault(lbl, [0.0, 0.0])
        cell[0] += mtm
        cell[1] += w_aum

    std_labels = [l for l, _ in STD_BUCKETS] + ([OVERFLOW_LABEL] if has_overflow else [])
    return {
        "types": types_order,
        "std_labels": std_labels,
        "std_algos": sorted(std_algos),
        "std": std,
        "algo8": algo8,
    }


def _wpct_cell(mtm: float, aum: float) -> str:
    """AUM-weighted MTM% as a coloured HTML cell (blank when no AUM)."""
    if not aum:
        return ""
    v = mtm / aum * 100
    cls = "neg" if v < 0 else "pos"
    return f'<span class="{cls}">{v:.2f}%</span>'


def _alloc_report_html(rep) -> str:
    """Render the allocation-bucket pivot as themed HTML tables."""
    if not rep:
        return ""
    std_labels = rep["std_labels"]
    out = [
        '<div class="alloc-report">',
        '<p class="section-title">Allocation × MTM% analysis '
        '<span class="alloc-note">— AUM-weighted MTM% per allocation bucket</span></p>',
    ]

    for typ in rep["types"]:
        badge = "int" if typ == "INT" else "pos"
        # Badge, then the standard ladder table header (all algos except 8).
        out.extend([
            f'<div class="alloc-type"><span class="badge {badge}">{typ}</span></div>',
            '<div class="alloc-scroll"><table class="alloc-tbl"><thead><tr>'
            '<th>Algo</th>',
        ])
        out.extend(f"<th>{html_lib.escape(lbl)}</th>" for lbl in std_labels)
        out.append('<th>All</th></tr></thead><tbody>')

        any_std = False
        for algo in rep["std_algos"]:
            cell = rep["std"].get((typ, algo))
            if not cell:
                continue
            any_std = True
            out.append(f"<tr><td>Algo {html_lib.escape(str(algo))}</td>")
            tm = ta = 0.0
            for lbl in std_labels:
                if pair := cell.get(lbl):
                    out.append(f"<td>{_wpct_cell(pair[0], pair[1])}</td>")
                    tm += pair[0]
                    ta += pair[1]
                else:
                    out.append("<td></td>")
            out.append(f'<td class="allcol">{_wpct_cell(tm, ta)}</td></tr>')
        if not any_std:
            out.append(f'<tr><td colspan="{len(std_labels) + 2}" '
                       f'class="alloc-empty">No standard-ladder accounts</td></tr>')
        out.append("</tbody></table></div>")

        # Algo 8 crore-split table.
        if a8 := rep["algo8"].get(typ):
            odd = a8.get(ALGO8_ODD_LABEL)
            even = a8.get(ALGO8_EVEN_LABEL)
            om, oa = (odd[0], odd[1]) if odd else (0.0, 0.0)
            em, ea = (even[0], even[1]) if even else (0.0, 0.0)
            out.extend([
                '<div class="alloc-sub">Algo 8 — crore split</div>',
                '<div class="alloc-scroll"><table class="alloc-tbl"><thead><tr>'
                '<th>Algo</th>'
                '<th>ODD ALLOCATION<br><span class="alloc-note">3, 5, 7, 9 CR</span></th>'
                '<th>EVEN ALLOCATION<br><span class="alloc-note">2, 4, 6, 8 CR</span></th>'
                '<th>All</th></tr></thead><tbody><tr><td>Algo 8</td>',
                f"<td>{_wpct_cell(om, oa) if odd else ''}</td>",
                f"<td>{_wpct_cell(em, ea) if even else ''}</td>",
                f'<td class="allcol">{_wpct_cell(om + em, oa + ea)}</td>',
                '</tr></tbody></table></div>',
            ])

    out.append("</div>")
    return "".join(out)


def _put_pct(ws, row, col, mtm, aum):
    """Write an AUM-weighted MTM% value into an Excel cell with sign colour."""
    if not aum:
        return
    v = mtm / aum * 100
    cell = ws.cell(row, col, v)
    cell.number_format = PCT_FMT
    cell.font = RED_FONT if v < 0 else GREEN_FONT


def _alloc_header_row(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row, c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER


def write_alloc_sheet(ws, rep):
    """Write the allocation-bucket pivot onto an Excel worksheet (computed values)."""
    title = ws.cell(1, 1, "Allocation × MTM% Analysis  —  AUM-weighted MTM% per allocation bucket")
    title.font = Font(bold=True, size=12)
    if not rep:
        ws.cell(3, 1, "No data.")
        return

    std_labels = rep["std_labels"]
    ncols = len(std_labels) + 2  # Algo + buckets + All
    row = 3
    for typ in rep["types"]:
        tcell = ws.cell(row, 1, typ)
        tcell.font = Font(bold=True, color="FFFFFF")
        band = PatternFill("solid", fgColor=("6D28D9" if typ == "POS" else "0E7490"))
        for c in range(1, ncols + 1):
            ws.cell(row, c).fill = band
        ws.cell(row, 1).font = Font(bold=True, color="FFFFFF")
        row += 1

        headers = ["Algo"] + std_labels + ["All"]
        for c, h in enumerate(headers, 1):
            ws.cell(row, c, h)
        _alloc_header_row(ws, row, len(headers))
        row += 1

        for algo in rep["std_algos"]:
            cell = rep["std"].get((typ, algo))
            if not cell:
                continue
            ws.cell(row, 1, f"Algo {algo}")
            tm = ta = 0.0
            for i, lbl in enumerate(std_labels):
                if pair := cell.get(lbl):
                    _put_pct(ws, row, 2 + i, pair[0], pair[1])
                    tm += pair[0]
                    ta += pair[1]
            _put_pct(ws, row, 2 + len(std_labels), tm, ta)
            ws.cell(row, 2 + len(std_labels)).font = TOTAL_FONT
            row += 1

        if a8 := rep["algo8"].get(typ):
            ws.cell(row, 1, "Algo 8 — crore split").font = TOTAL_FONT
            row += 1
            for c, h in enumerate(["Algo", ALGO8_ODD_LABEL, ALGO8_EVEN_LABEL, "All"], 1):
                ws.cell(row, c, h)
            _alloc_header_row(ws, row, 4)
            row += 1
            odd = a8.get(ALGO8_ODD_LABEL)
            even = a8.get(ALGO8_EVEN_LABEL)
            om, oa = (odd[0], odd[1]) if odd else (0.0, 0.0)
            em, ea = (even[0], even[1]) if even else (0.0, 0.0)
            ws.cell(row, 1, "Algo 8")
            if odd:
                _put_pct(ws, row, 2, om, oa)
            if even:
                _put_pct(ws, row, 3, em, ea)
            _put_pct(ws, row, 4, om + em, oa + ea)
            ws.cell(row, 4).font = TOTAL_FONT
            row += 1

        row += 1  # blank spacer between sections

    ws.column_dimensions["A"].width = 18
    for c in range(2, ncols + 1):
        ws.column_dimensions[get_column_letter(c)].width = 11


# ---------------------------------------------------------------------------
# Scoped reports (Overall / 1.25CR+ / Below 1.25CR) + per-account detail blocks
# ---------------------------------------------------------------------------

THRESH_125CR = 12_500_000  # AUM = allocation * 100, so 1.25CR = 12,500,000

# Columns shown in each per-algo/type detail table, including the two new
# analysis columns: the peer-group average MTM% and the below-average flag.
DETAIL_COLS = ["Alias", "UserID", "AUM", "Weighted AUM", "Total MTM", "MTM%",
               "Avg MTM%", "Below Avg", "Trading Days", "Broker", "Server"]


def _scope_rollups(rollup: pd.DataFrame):
    """Yield (key, label, icon, scoped_rollup) for the three report views."""
    if rollup is None or rollup.empty:
        empty = rollup if rollup is not None else pd.DataFrame()
        return [
            ("overall", "Overall", "🌐", empty),
            ("ge125cr", "1.25CR & above", "💎", empty),
            ("lt125cr", "Below 1.25CR", "🔹", empty),
        ]
    aum = rollup["AUM"]
    return [
        ("overall", "Overall", "🌐", rollup),
        ("ge125cr", "1.25CR & above", "💎", rollup[aum >= THRESH_125CR]),
        ("lt125cr", "Below 1.25CR", "🔹", rollup[aum < THRESH_125CR]),
    ]


def _scope_raw(df_range: pd.DataFrame, scoped_rollup: pd.DataFrame) -> pd.DataFrame:
    """Slice raw rows down to the accounts present in a scoped rollup."""
    if scoped_rollup is None or scoped_rollup.empty:
        return df_range.iloc[:0]
    ids = set(zip(scoped_rollup["Algo"].tolist(), scoped_rollup["UserID"].tolist()))
    pairs = zip(df_range["algo"].tolist(), df_range["user_id"].tolist())
    mask = [p in ids for p in pairs]
    return df_range.loc[mask]


# ---------------------------------------------------------------------------
# Month-to-month INT / POS summary
# ---------------------------------------------------------------------------

def _split_types(ru: pd.DataFrame) -> dict:
    """{'INT': (accounts, AUM, MTM), 'POS': (...)} for a rollup slice."""
    out = {}
    for t in ("INT", "POS"):
        s = ru[ru["Type"] == t]
        out[t] = (len(s), float(s["Weighted AUM"].sum()), float(s["Total MTM"].sum()))
    return out


def _algo_sort_key(a):
    try:
        return (0, float(a), "")
    except (TypeError, ValueError):
        return (1, 0.0, str(a))


def build_month_summary(raw: pd.DataFrame, pos_map: dict | None = None) -> list:
    """One entry per calendar month: INT/POS (accounts, AUM, MTM) overall and per algo.

    Each month is classified on its own (an account can be INT in one month and
    POS in the next), and AUM is the de-duplicated Weighted AUM of that month.
    """
    if raw is None or raw.empty:
        return []
    d = raw.dropna(subset=["date"])
    out = []
    for period, g in d.groupby(d["date"].dt.to_period("M")):
        ru = build_account_rollup(g, pos_map)
        algos = sorted(ru["Algo"].unique(), key=_algo_sort_key)
        out.append({
            "month": period.strftime("%b-%y"),
            **_split_types(ru),
            "algos": [(_skey(a), _split_types(ru[ru["Algo"] == a])) for a in algos],
        })
    return out


def _combined(entry) -> tuple:
    """(accounts, AUM, MTM) for INT + POS combined."""
    return tuple(a + b for a, b in zip(entry["INT"], entry["POS"]))


def _month_lines(rows: list):
    """Yield (month, algo_label, entry, is_month_total, month_index) display lines."""
    for i, e in enumerate(rows):
        for algo, split in e["algos"]:
            yield e["month"], f"Algo {algo}", split, False, i
        yield e["month"], "Total", e, True, i


def _month_summary_html(rows: list) -> str:
    """Month-wise, algo-wise INT / POS / Total table."""
    if not rows:
        return ""

    def signed(x):
        col = "#c0392b" if x < 0 else "#178f52"
        return f'<span style="color:{col};font-weight:600">{x:,.0f}</span>'

    def pct(aum, mtm):
        if not aum:
            return ""
        v = mtm / aum * 100
        col = "#c0392b" if v < 0 else "#178f52"
        return f'<span style="color:{col};font-weight:600">{v:.2f}%</span>'

    def cells(t):
        acc, aum, mtm = t
        return (f"<td>{int(acc):,}</td><td>{aum:,.0f}</td>"
                f"<td>{signed(mtm)}</td><td>{pct(aum, mtm)}</td>")

    out = ["<p class='section-title'>Month-to-month, algo-wise INT / POS "
           "<span class='alloc-note'>— each month classified on its own</span></p>",
           "<div class='sumwrap'><table class='sumtbl'><thead>"
           "<tr><th rowspan='2'>Month</th><th rowspan='2'>Algo</th>"
           "<th colspan='4'>INT</th><th colspan='4'>POS</th><th colspan='4'>TOTAL</th></tr><tr>"
           + "<th>Accounts</th><th>AUM</th><th>MTM</th><th>MTM%</th>" * 3
           + "</tr></thead><tbody>"]
    for month, label, e, is_total, i in _month_lines(rows):
        light, mid = ALGO_BANDS_WEB[i % len(ALGO_BANDS_WEB)]
        style = f"background:{mid};font-weight:700" if is_total else f"background:{light}"
        out.append(f"<tr style='{style}'><td>{month}</td><td>{label}</td>"
                   f"{cells(e['INT'])}{cells(e['POS'])}{cells(_combined(e))}</tr>")
    # AUM is a per-month average capital, so only MTM is summed across months.
    tot = [sum(e[t][2] for e in rows) for t in ("INT", "POS")]
    blank = "<td></td><td></td>"
    out.append(f"<tr class='grand'><td colspan='2'>TOTAL</td>{blank}<td>{signed(tot[0])}</td><td></td>"
               f"{blank}<td>{signed(tot[1])}</td><td></td>"
               f"{blank}<td>{signed(tot[0] + tot[1])}</td><td></td></tr>")
    out.append("</tbody></table></div>")
    return "".join(out)


def write_month_sheet(ws, rows: list) -> None:
    """Write the month-wise, algo-wise INT / POS / Total table onto an Excel worksheet."""
    if not rows:
        ws.cell(1, 1, "No data.")
        return
    ncols = 14
    for c, name in ((1, "Month"), (2, "Algo")):
        ws.cell(1, c, name)
        ws.merge_cells(start_row=1, start_column=c, end_row=2, end_column=c)
    for gi, name in enumerate(("INT", "POS", "TOTAL")):
        c0 = 3 + gi * 4
        ws.cell(1, c0, name)
        ws.merge_cells(start_row=1, start_column=c0, end_row=1, end_column=c0 + 3)
        for j, h in enumerate(("Accounts", "AUM", "MTM", "MTM%")):
            ws.cell(2, c0 + j, h)
    for r in (1, 2):
        for c in range(1, ncols + 1):
            cell = ws.cell(r, c)
            cell.fill, cell.font, cell.alignment = HEADER_FILL, HEADER_FONT, CENTER
    ws.freeze_panes = "C3"

    r = 3
    for month, label, e, is_total, i in _month_lines(rows):
        light, mid = ALGO_BANDS_XL[i % len(ALGO_BANDS_XL)]
        fill = PatternFill("solid", fgColor=mid if is_total else light)
        ws.cell(r, 1, month)
        ws.cell(r, 2, label)
        for gi, t in enumerate((e["INT"], e["POS"], _combined(e))):
            acc, aum, mtm = t
            c0 = 3 + gi * 4
            ws.cell(r, c0, acc).number_format = "#,##0"
            ws.cell(r, c0 + 1, aum).number_format = MONEY_FMT
            ws.cell(r, c0 + 2, mtm).number_format = MONEY_FMT
            if aum:
                ws.cell(r, c0 + 3, mtm / aum * 100).number_format = PCT_FMT
        for c in range(1, ncols + 1):
            ws.cell(r, c).fill = fill
            if is_total:
                ws.cell(r, c).font = TOTAL_FONT
        r += 1

    ws.cell(r, 1, "TOTAL")
    ints, poss = (sum(e[t][2] for e in rows) for t in ("INT", "POS"))
    for col, v in ((5, ints), (9, poss), (13, ints + poss)):
        ws.cell(r, col, v).number_format = MONEY_FMT
    for c in range(1, ncols + 1):
        ws.cell(r, c).font = TOTAL_FONT
        ws.cell(r, c).border = TOTAL_TOP
        ws.cell(r, c).fill = GRAND_FILL
    _add_sign_colors(ws, [f"{get_column_letter(c)}3:{get_column_letter(c)}{r}"
                          for c in (5, 6, 9, 10, 13, 14)])
    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 10
    for c in range(3, ncols + 1):
        ws.column_dimensions[get_column_letter(c)].width = 13


def build_detail_blocks(rollup: pd.DataFrame) -> list:
    """Per-algo/type detail tables with aggregate MTM% + below-average flag.

    'Avg MTM%' is the AUM-weighted MTM% of that same algo/type block
    (total MTM / total AUM * 100, i.e. the block's TOTAL-row MTM%), repeated on
    every row; 'Below Avg' is TRUE when the row's MTM% is below that value.
    """
    blocks = []
    if rollup is None or rollup.empty:
        return blocks
    for (algo, acct_type), g in rollup.groupby(["Algo", "Type"], sort=True):
        g = g.copy()
        tot_aum = g["Weighted AUM"].sum()
        tot_mtm = g["Total MTM"].sum()
        avg = (tot_mtm / tot_aum * 100) if tot_aum else float("nan")
        g["Avg MTM%"] = avg
        g["Below Avg"] = g["MTM%"] < avg  # NaN compares False
        cols = [c for c in DETAIL_COLS if c in g.columns]
        html = _table_html(
            g[cols], ["AUM", "Weighted AUM", "Total MTM"], ["MTM%"],
            avg_cols=["Avg MTM%"], flag_cols=["Below Avg"])
        blocks.append({
            "algo": algo, "type": acct_type, "count": len(g),
            "avg": f"{avg:.2f}%" if pd.notna(avg) else "—",
            "html": html,
        })
    return blocks


def _get_filtered_df(df: pd.DataFrame, form_data) -> tuple[pd.DataFrame, str, dict]:
    """Apply filters to the dataframe based on form data."""
    filtered_df = df.copy()
    filter_summary_parts = []
    filter_state = {}

    # Get selected values from form
    user_ids = form_data.getlist('user_ids')
    brokers = form_data.getlist('brokers')
    algos = form_data.getlist('algos')
    servers = form_data.getlist('servers')

    # Apply filters
    if user_ids:
        filtered_df = filtered_df[filtered_df['user_id'].astype(str).isin(user_ids)]
        filter_summary_parts.append(f"👤 {len(user_ids)} users")
        filter_state['user_ids'] = user_ids

    if brokers:
        filtered_df = filtered_df[filtered_df['broker'].astype(str).isin(brokers)]
        filter_summary_parts.append(f"🏢 {len(brokers)} brokers")
        filter_state['brokers'] = brokers

    if algos:
        filtered_df = filtered_df[filtered_df['algo'].astype(str).isin(algos)]
        filter_summary_parts.append(f"📊 {len(algos)} algos")
        filter_state['algos'] = algos

    if servers:
        filtered_df = filtered_df[filtered_df['server'].astype(str).isin(servers)]
        filter_summary_parts.append(f"🖥️ {len(servers)} servers")
        filter_state['servers'] = servers

    filter_summary = " | ".join(filter_summary_parts) if filter_summary_parts else "No filters applied"
    
    return filtered_df, filter_summary, filter_state


_PAGE_DEFAULTS = dict(
    reports=[],
    summary_html=None, alloc_report_html=None,
    error=None, notice=None, blocks=[], token=None, range_label="",
    date_from="", date_to="", data_token="", data_name="",
    pos_token="", pos_name="",
    users_html="", brokers_html="", servers_html="", algos_html="",
    filter_summary="No filters applied", qs_filter=False,
)


def _reset_upload_state() -> None:
    """Clear prior upload, filter, and download caches so a fresh upload starts clean."""
    _DATA_CACHE.clear()
    _FILTER_CACHE.clear()
    _EXCEL_CACHE.clear()


def _page(**kw):
    return render_template_string(PAGE, **{**_PAGE_DEFAULTS, **kw})


@app.route("/")
def index():
    return _page()


@app.route("/process", methods=["POST"])
def process():
    # Optional positional-algos workbook (kept across actions via pos_token).
    # Deliberately not cleared by _reset_upload_state: a new data CSV keeps it.
    pos_token = request.form.get("pos_token") or ""
    pos_file = request.files.get("pos_file")
    if pos_file and pos_file.filename:
        try:
            pos_map = load_positional_file(pos_file.read())
        except Exception as e:  # unreadable / wrong-format workbook
            return _page(error=f"Could not read positional file: {e}")
        pos_token = uuid.uuid4().hex
        _POS_CACHE[pos_token] = (pos_file.filename, pos_map)
        for k in list(_POS_CACHE)[:-3]:
            _POS_CACHE.pop(k, None)
    pos_name, pos_map = _POS_CACHE.get(pos_token, ("", None))
    if pos_map is None:
        pos_token = ""

    # Get the CSV bytes
    f = request.files.get("file")
    data_token = request.form.get("data_token") or ""

    if f and f.filename:
        raw = f.read()
        data_name = f.filename
        _reset_upload_state()
        data_token = uuid.uuid4().hex
        _DATA_CACHE[data_token] = (data_name, raw)
        if len(_DATA_CACHE) > 5:
            for k in list(_DATA_CACHE)[:-5]:
                _DATA_CACHE.pop(k, None)
    elif data_token and data_token in _DATA_CACHE:
        data_name, raw = _DATA_CACHE[data_token]
    else:
        return _page(error="Please choose a CSV file.",
                     pos_token=pos_token, pos_name=pos_name)

    opts_ctx = dict(data_token=data_token, data_name=data_name,
                    pos_token=pos_token, pos_name=pos_name)

    try:
        df = load_csv(raw)
    # EmptyDataError and UnicodeDecodeError are both subclasses of ValueError.
    except (ValueError, OSError) as e:
        return _page(error=f"Could not read CSV: {e}", **opts_ctx)

    # Get filter values for display
    selected_users = request.form.getlist('user_ids')
    selected_brokers = request.form.getlist('brokers')
    selected_algos = request.form.getlist('algos')
    selected_servers = request.form.getlist('servers')
    qs_checked = request.form.get('qs_filter') == 'on'

    # Prepare filter HTML with selected states
    user_options = _unique_options(df, "user_id")
    broker_options = _unique_options(df, "broker")
    algo_options = _unique_options(df, "algo")
    server_options = _unique_options(df, "server")

    users_html = _filter_items_html(user_options, selected_users, "user_ids", "user")
    brokers_html = _filter_items_html(broker_options, selected_brokers, "brokers", "broker")
    algos_html = _filter_items_html(algo_options, selected_algos, "algos", "algo")
    servers_html = _filter_items_html(server_options, selected_servers, "servers", "server")

    # Handle Upload action
    if request.form.get("action") == "upload":
        if df["date"].notna().sum() > 0:
            df_from = request.form.get("date_from") or str(df["date"].min().date())
            df_to = request.form.get("date_to") or str(df["date"].max().date())
        else:
            df_from = request.form.get("date_from") or ""
            df_to = request.form.get("date_to") or ""
        notice = f"✓ Loaded {len(df):,} rows. Select dates and click Calculate."
        return _page(
            date_from=df_from, date_to=df_to, notice=notice,
            users_html=users_html, brokers_html=brokers_html,
            algos_html=algos_html, servers_html=servers_html,
            qs_filter=qs_checked,
            **opts_ctx
        )

    # Handle Apply Filters action
    if request.form.get("action") == "apply_filters":
        # Apply filters to show preview
        filtered_df, filter_summary, _ = _get_filtered_df(df, request.form)
        
        # Get date range
        if df["date"].notna().sum() > 0:
            min_d, max_d = df["date"].min().date(), df["date"].max().date()
            df_from = request.form.get("date_from") or str(min_d)
            df_to = request.form.get("date_to") or str(max_d)
        else:
            df_from = request.form.get("date_from") or ""
            df_to = request.form.get("date_to") or ""
        
        # Show how many rows after filtering
        notice = f"✓ Filters applied: {len(filtered_df):,} rows after filtering (out of {len(df):,} total). Click Calculate to see results."
        
        # Store filter state for calculation
        _FILTER_CACHE[data_token] = (filtered_df, dict(request.form))
        
        return _page(
            date_from=df_from, date_to=df_to, notice=notice,
            users_html=users_html, brokers_html=brokers_html,
            algos_html=algos_html, servers_html=servers_html,
            filter_summary=filter_summary,
            qs_filter=qs_checked,
            **opts_ctx
        )

    # Handle Calculate action
    if df["date"].notna().sum() == 0:
        return _page(error="Could not parse the 'date' column.", **opts_ctx)

    # Real expiry days come from the FULL data, so a filter that hides other
    # users' 0DTE rows cannot hide a holiday-shifted expiry day.
    expiry_days = zero_dte_days(df)

    # Check if we have a cached filtered dataframe from Apply Filters
    if data_token in _FILTER_CACHE:
        cached_df, _ = _FILTER_CACHE[data_token]
        # Use the cached filtered dataframe
        df = cached_df
        # Get filter summary
        _, filter_summary, _ = _get_filtered_df(cached_df, request.form)
    else:
        # No filters applied, use full dataframe
        filter_summary = "No filters applied"

    # Whole cycles are re-denominated at their 0DTE allocation BEFORE the date
    # range cut, so a range that starts on the 1DTE leg still sees the 0DTE row.
    df, alloc_stats = apply_final_allocation(df, pos_map, expiry_days)
    calc_notice = (f"✓ 0DTE allocation applied to {alloc_stats['rows_changed']:,} leg rows "
                   f"across {alloc_stats['cycles']:,} positional cycles"
                   + (f" ({alloc_stats['no_zero_dte']:,} never reached 0DTE — last leg's "
                      f"allocation used)" if alloc_stats["no_zero_dte"] else "")
                   + ".") if pos_map else None

    min_d, max_d = df["date"].min().date(), df["date"].max().date()
    df_from = request.form.get("date_from") or str(min_d)
    df_to = request.form.get("date_to") or str(max_d)

    try:
        d_from = pd.to_datetime(df_from).date()
        d_to = pd.to_datetime(df_to).date()
    except (ValueError, TypeError):
        return _page(error="Invalid date(s).", **opts_ctx)
    
    if d_from > d_to:
        return _page(
            error="'Date from' must be on or before 'Date to'.",
            date_from=df_from, date_to=df_to,
            users_html=users_html, brokers_html=brokers_html,
            algos_html=algos_html, servers_html=servers_html,
            qs_filter=qs_checked,
            **opts_ctx
        )

    mask = (df["date"].dt.date >= d_from) & (df["date"].dt.date <= d_to)
    df_range = df.loc[mask].copy()
    
    if df_range.empty:
        return _page(
            error="No rows in the selected date range.",
            date_from=df_from, date_to=df_to,
            users_html=users_html, brokers_html=brokers_html,
            algos_html=algos_html, servers_html=servers_html,
            qs_filter=qs_checked,
            **opts_ctx
        )

    rollup = build_account_rollup(df_range, pos_map)

    # Build three scoped reports: Overall, 1.25CR & above, Below 1.25CR.
    reports = []
    for key, label, icon, rl in _scope_rollups(rollup):
        raw_scope = _scope_raw(df_range, rl)
        token = uuid.uuid4().hex
        _EXCEL_CACHE[token] = (
            f"int_pos_{key}_{d_from}_{d_to}.xlsx", build_excel(rl, raw_scope, pos_map))
        reports.append({
            "key": key, "label": label, "icon": icon, "count": len(rl),
            "token": token,
            "summary_html": "" if rl.empty else _render_summary(rl),
            "month_html": _month_summary_html(build_month_summary(raw_scope, pos_map)),
            "alloc_report_html": _alloc_report_html(compute_alloc_report(rl)),
            "blocks": build_detail_blocks(rl),
        })

    if len(_EXCEL_CACHE) > 30:
        for k in list(_EXCEL_CACHE)[:-30]:
            _EXCEL_CACHE.pop(k, None)

    return _page(
        reports=reports, notice=calc_notice,
        range_label=f"{d_from} to {d_to}",
        date_from=df_from, date_to=df_to,
        users_html=users_html, brokers_html=brokers_html,
        algos_html=algos_html, servers_html=servers_html,
        filter_summary=filter_summary,
        qs_filter=qs_checked,
        **opts_ctx
    )


@app.route("/download/<token>")
def download(token):
    item = _EXCEL_CACHE.get(token)
    if not item:
        abort(404, "Download expired — please re-run the calculation.")
    fname, data = item
    return send_file(
        io.BytesIO(data), as_attachment=True, download_name=fname,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    app.run(debug=True, port=5000)
