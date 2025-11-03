# rebalance_multi_portfolio_v9a.py
# (Full standalone script) — see comments inside for details.
import os
import re
import argparse
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Set, Tuple

import numpy as np
import pandas as pd
import requests
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter

DATA_DIR = Path(r"C:\Users\markr\OneDrive\FandI\FIdb\data\rebalance")
OUTPUT_DIR = Path(r"C:\Users\markr\OneDrive\FandI\Investment\Investment Management\HedgeyeCAP")

PORTFOLIOS = ["Joint", "Roth", "Rollover"]
CSV_PATTERN = re.compile(r"^(Joint|Roth|Rollover)\s(\d{4}-\d{2}-\d{2})-PositionStatement\.csv$", re.IGNORECASE)

CURRENT_TOTALS_BOOK = OUTPUT_DIR / "Current_Totals.xlsx"
TARGET_CLEANED_AUDIT = OUTPUT_DIR / "Target_Allocation_Cleaned.xlsx"

TARGET_NAME_RE = re.compile(r"^4_MP_Changes_(\d{1,2})_([A-Za-z]+)_(\d{4}).*\.xlsx$", re.IGNORECASE)
MONTHS = {m.lower(): i for i, m in enumerate(
    ["", "January","February","March","April","May","June","July","August","September","October","November","December"]
)}

EXCLUDE_FILE_CANDIDATES = [
    OUTPUT_DIR / "Exlude.xlsx",
    OUTPUT_DIR / "Exclude.xlsx",
]

_TICKER_RE = re.compile(r"^[A-Z][A-Z0-9\.\-]{0,6}$")

def load_fmp_api_key() -> str:
    abs_path = r"C:\Users\markr\OneDrive\FandI\FIdb\secure_info\FMP.env"
    if os.path.exists(abs_path):
        load_dotenv(dotenv_path=abs_path)
    elif os.path.exists("./secure_info/FMP.env"):
        load_dotenv(dotenv_path="./secure_info/FMP.env")
    else:
        from dotenv import find_dotenv
        found = find_dotenv(usecwd=True)
        if found:
            load_dotenv(found)
    return os.getenv("FT_API_KEY", "")

def _chunked(items: List[str], n: int):
    for i in range(0, len(items), n):
        yield items[i:i+n]

def fetch_prices_fmp(tickers: List[str], api_key: Optional[str]) -> Dict[str, float]:
    out: Dict[str, float] = {}
    if not api_key:
        return out
    uniq = [t for t in sorted(set(tickers)) if isinstance(t, str) and t.strip()]
    if not uniq:
        return out
    base_url = "https://financialmodelingprep.com/api/v3/quote"
    for batch in _chunked(uniq, 50):
        url = f"{base_url}/{','.join(batch)}?apikey={api_key}"
        try:
            r = requests.get(url, timeout=10)
            r.raise_for_status()
            data = r.json()
            if isinstance(data, list):
                for item in data:
                    sym = item.get("symbol")
                    price = item.get("price") or item.get("previousClose") or item.get("open")
                    try:
                        if sym and price and float(price) > 0:
                            out[str(sym).upper()] = float(price)
                    except Exception:
                        continue
        except Exception:
            continue
    return out

def to_weight_generic(x):
    if pd.isna(x):
        return None
    if isinstance(x, str):
        xs = x.strip().replace('%', '')
        try:
            v = float(xs)
        except Exception:
            return None
        return v/100.0 if v > 1 else v
    try:
        v = float(x)
        return v if 0 <= v <= 1 else (v/100.0)
    except Exception:
        return None

def _find_latest_portfolio_csvs(data_dir: Path) -> Dict[str, Path]:
    buckets: Dict[str, List[Tuple[str, Path]]] = {p: [] for p in PORTFOLIOS}
    if not data_dir.exists():
        return {}
    for f in data_dir.iterdir():
        if not f.is_file():
            continue
        m = CSV_PATTERN.match(f.name)
        if not m:
            continue
        portfolio = m.group(1).capitalize()
        date_str = m.group(2)
        buckets.setdefault(portfolio, []).append((date_str, f))
    latest: Dict[str, Path] = {}
    for p, items in buckets.items():
        if not items:
            continue
        items.sort(key=lambda x: x[0])
        latest[p] = items[-1][1]
    return latest

def _resolve_target_file_from_pattern(base_dir: Path) -> Path:
    candidates: List[Tuple[datetime, Path]] = []
    for p in base_dir.iterdir():
        if not p.is_file():
            continue
        m = TARGET_NAME_RE.match(p.name)
        if not m:
            continue
        day_s, month_s, year_s = m.groups()
        mon = MONTHS.get(month_s.lower())
        if not mon:
            continue
        try:
            dt = datetime(int(year_s), mon, int(day_s))
        except Exception:
            continue
        candidates.append((dt, p))
    if not candidates:
        raise FileNotFoundError(
            "No target allocation files found matching '4_MP_Changes_dd_FullMonthName_YYYY*.xlsx' "
            f"in: {base_dir}"
        )
    candidates.sort(key=lambda x: (x[0], x[1].stat().st_mtime), reverse=True)
    return candidates[0][1]

def _load_exclusions_for_portfolio(portfolio: str) -> Set[str]:
    path = next((p for p in EXCLUDE_FILE_CANDIDATES if p.exists()), None)
    if path is None:
        return set()
    try:
        xls = pd.ExcelFile(path)
        df = pd.read_excel(xls, sheet_name=xls.sheet_names[0])
    except Exception:
        return set()
    cols = {str(c).strip().lower(): c for c in df.columns}
    if "ticker" in cols and "portfolio" not in cols:
        series = df[cols["ticker"]]
        return set(str(v).strip().upper() for v in series.dropna().tolist() if str(v).strip())
    if "ticker" in cols and "portfolio" in cols:
        mask = df[cols["portfolio"]].astype(str).str.strip().str.casefold() == portfolio.casefold()
        series = df.loc[mask, cols["ticker"]]
        return set(str(v).strip().upper() for v in series.dropna().tolist() if str(v).strip())
    for c in df.columns:
        if str(c).strip().casefold() == portfolio.casefold():
            series = df[c]
            return set(str(v).strip().upper() for v in series.dropna().tolist() if str(v).strip())
    return set()

def _parse_money_series(series: pd.Series) -> pd.Series:
    s = series.astype(str).fillna("")
    is_paren = s.str.match(r"^\(.*\)$")
    s = s.str.replace(r"[^\d\.\-]", "", regex=True)
    s = s.mask(is_paren, "-" + s.str.replace("-", "", regex=False))
    return pd.to_numeric(s, errors="coerce")

def _parse_number_series(series: pd.Series) -> pd.Series:
    s = series.astype(str).fillna("")
    s = s.str.replace(",", "", regex=False).str.replace("%", "", regex=False)
    return pd.to_numeric(s, errors="coerce")

def _read_csv_skip_first3(p: Path) -> pd.DataFrame:
    return pd.read_csv(p, header=None, skiprows=3, engine="python")

def preprocess_current_from_portfolio_csv(csv_path: Path) -> pd.DataFrame:
    df_raw = _read_csv_skip_first3(csv_path)
    col0 = df_raw.iloc[:,0].astype(str).fillna("")
    cash_val = None
    cash_rows = df_raw[col0.str.fullmatch(r"\s*Cash\s*&\s*Sweep\s*Vehicle\s*", case=False)]
    if not cash_rows.empty:
        cash_candidate = cash_rows.iloc[0,1]
        try:
            import re as _re
            cash_val = float(_re.sub(r"[^\d\.\-]", "", str(cash_candidate)))
        except Exception:
            cash_val = None
    mask_sub = col0.str.strip().str.casefold()=="subtotals:"
    if mask_sub.any():
        cut = mask_sub[mask_sub].index[0]
        df_raw = df_raw.iloc[:cut,:].copy()
    keep = [i for i in [0,1,3,7] if i < df_raw.shape[1]]
    df = df_raw.iloc[:, keep].copy()
    if df.shape[0] == 0:
        raise ValueError(f"{csv_path.name}: no rows after trimming.")
    headers = df.iloc[0,:].astype(str).tolist()
    df = df.iloc[1:,:].copy()
    expected = ["Instrument","Qty","Mark","Net Liq"]
    if len(headers)==4:
        norm = [h.strip().lower() for h in headers]
        known = {"instrument","qty","mark","net liq","netliq","net liquidation","net_liq"}
        if sum(1 for h in norm if h in known) < 2:
            headers = expected
    else:
        headers = expected
    df.columns = headers[:df.shape[1]]
    df = df.reset_index(drop=True).iloc[::2,:].copy()
    if "Qty" in df.columns:  df["Qty"] = _parse_number_series(df["Qty"])
    if "Mark" in df.columns: df["Mark"] = _parse_number_series(df["Mark"])
    if "Net Liq" in df.columns: df["Net Liq"] = _parse_money_series(df["Net Liq"])
    if cash_val is not None:
        cash_row = pd.DataFrame([{"Instrument":"Cash","Qty":cash_val,"Mark":1.0,"Net Liq":cash_val}])
        df = pd.concat([cash_row, df], ignore_index=True)
    if "Net Liq" in df.columns:
        subtotal = float(pd.to_numeric(df["Net Liq"], errors="coerce").fillna(0).sum())
        df = pd.concat([df, pd.DataFrame([{"Instrument":"Subtotals:","Qty":np.nan,"Mark":np.nan,"Net Liq":subtotal}])], ignore_index=True)
    engine = pd.DataFrame({
        "Ticker": df["Instrument"].astype(str).str.strip().str.upper(),
        "Quantity": pd.to_numeric(df.get("Qty"), errors="coerce").fillna(0.0),
        "Price": pd.to_numeric(df.get("Mark"), errors="coerce"),
        "MarketValue": pd.to_numeric(df.get("Net Liq"), errors="coerce").fillna(0.0)
    })
    engine = engine[engine["Ticker"].astype(str).str.strip().str.casefold()!="subtotals:"]
    grouped = (engine.groupby("Ticker", as_index=False)
                     .agg(Quantity=("Quantity","sum"),
                          Price=("Price","last"),
                          MarketValue=("MarketValue","sum")))
    return grouped

def _clean_number(x) -> float:
    if pd.isna(x): return np.nan
    if isinstance(x,(int,float,np.number)): return float(x)
    s = str(x).replace(",","").strip()
    if s in {"","--"}: return np.nan
    if s.endswith("%"):
        try: return float(s[:-1]) / 100.0
        except Exception: return np.nan
    try: return float(s)
    except Exception: return np.nan

def _save_cleaned_target_excel(df_clean: pd.DataFrame, out_path: Path):
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Target"
    headers = list(df_clean.columns)
    ws.append(headers)
    for _, row in df_clean.iterrows():
        ws.append(list(row.values))
    total_row = ws.max_row + 1
    ws.cell(row=total_row, column=1, value="Total")
    ws.cell(row=total_row, column=3, value=f"=SUM(C2:C{total_row-1})")
    ws.column_dimensions[get_column_letter(1)].width = 40
    ws.column_dimensions[get_column_letter(2)].width = 15
    for r in range(2, total_row+1):
        ws.cell(row=r, column=3).number_format = "0.00%"
    ws.sheet_view.showGridLines = False
    wb.save(out_path)

def preprocess_target_from_latest_mp(target_path: Optional[Path] = None) -> pd.DataFrame:
    src = Path(target_path) if target_path else _resolve_target_file_from_pattern(OUTPUT_DIR)
    raw = pd.read_excel(src, sheet_name=0, header=None)
    if raw.shape[1] < 4:
        raise ValueError(f"Target sheet in '{src.name}' must have at least 4 columns (found {raw.shape[1]}).")
    df = raw.iloc[:, [0,1,3]].copy()
    df.columns = ["InstrumentName","Instrument","CurrentAllocation"]
    df["Instrument"] = df["Instrument"].astype(str).str.strip().str.upper()
    df = df[~df["Instrument"].isin(["", "NAN", "PRIOR", "CURRENT", "TICKER", "SYMBOL"])].copy()
    df = df[df["Instrument"].apply(lambda x: bool(_TICKER_RE.match(x)))].copy()
    df["CurrentAllocation"] = df["CurrentAllocation"].apply(_clean_number)
    df = df[pd.to_numeric(df["CurrentAllocation"], errors="coerce").notna()].copy()
    api_key = load_fmp_api_key()
    valid_price_map = fetch_prices_fmp(df["Instrument"].unique().tolist(), api_key) if api_key else {}
    if valid_price_map:
        df = df[df["Instrument"].isin(set(valid_price_map.keys()))].copy()
    vals = df["CurrentAllocation"].fillna(0.0).abs()
    if (vals.max() > 1.0) or (vals.sum() > 1.5):
        df["CurrentAllocation"] = df["CurrentAllocation"] / 100.0
    _save_cleaned_target_excel(df, TARGET_CLEANED_AUDIT)
    out = pd.DataFrame({
        "Ticker": df["Instrument"].values,
        "TargetWeight": df["CurrentAllocation"].values
    })
    tw = pd.to_numeric(out["TargetWeight"], errors="coerce").fillna(0.0)
    s = tw.sum()
    if s > 0:
        out["TargetWeight"] = tw / s
    out = out[out["TargetWeight"] > 0].reset_index(drop=True)
    return out

def build_rebalanced_dataframe(current_df: pd.DataFrame, target_df: pd.DataFrame, lot_size: int = 1):
    for col in ["Ticker","Quantity","MarketValue"]:
        if col not in current_df.columns:
            raise ValueError(f"current_df missing '{col}'")
    for col in ["Ticker","TargetWeight"]:
        if col not in target_df.columns:
            raise ValueError(f"target_df missing '{col}'")
    cur = current_df.copy()
    tgt = target_df.copy()
    cur["Quantity"]    = pd.to_numeric(cur["Quantity"], errors="coerce").fillna(0.0)
    cur["MarketValue"] = pd.to_numeric(cur["MarketValue"], errors="coerce").fillna(0.0)
    if "Price" not in cur.columns:
        cur["Price"] = np.nan
    cur["Price"] = pd.to_numeric(cur["Price"], errors="coerce")
    total_mv = float(cur["MarketValue"].sum())
    merged = pd.merge(
        tgt[["Ticker","TargetWeight"]].copy(),
        cur[["Ticker","Quantity","Price","MarketValue"]].copy(),
        on="Ticker",
        how="outer",
        suffixes=("_tgt", "_cur")
    )
    merged["Quantity"]     = pd.to_numeric(merged["Quantity"], errors="coerce").fillna(0.0)
    merged["MarketValue"]  = pd.to_numeric(merged["MarketValue"], errors="coerce").fillna(0.0)
    merged["TargetWeight"] = pd.to_numeric(merged["TargetWeight"], errors="coerce").fillna(0.0)
    merged["Price"]        = pd.to_numeric(merged["Price"], errors="coerce")
    need_prices = merged.loc[(merged["Price"].isna()) | (merged["Price"] <= 0), "Ticker"]
    price_map = fetch_prices_fmp(need_prices.dropna().astype(str).str.upper().tolist(), load_fmp_api_key())
    merged["ClosingPrice"] = merged.apply(
        lambda r: r["Price"] if pd.notna(r["Price"]) and r["Price"] > 0
        else price_map.get(str(r["Ticker"]).upper(), np.nan),
        axis=1
    )
    merged["ClosingPrice"] = pd.to_numeric(merged["ClosingPrice"], errors="coerce")
    merged["DesiredDollar"] = merged["TargetWeight"].clip(lower=0.0) * total_mv
    merged["DesiredQty"] = np.where(
        (merged["ClosingPrice"] > 0),
        merged["DesiredDollar"] / merged["ClosingPrice"],
        0.0
    )
    def _round_to_lot(x: float, lot: int) -> int:
        if pd.isna(x):
            return 0
        if lot <= 1:
            return int(round(x))
        return int(round(x / lot) * lot)
    merged["TargetQty"] = merged["DesiredQty"].apply(lambda x: _round_to_lot(float(x), lot_size))
    merged["EstimatedMarketValue"] = merged["TargetQty"] * merged["ClosingPrice"]
    merged["OrderQty"] = merged["TargetQty"] - merged["Quantity"]
    orders = merged.loc[merged["OrderQty"] != 0, ["Ticker","OrderQty"]].copy()
    orders["Side"] = orders["OrderQty"].apply(lambda q: "BUY" if q > 0 else "SELL")
    if not orders.empty:
        orders = orders[["Side","Ticker","OrderQty"]].copy()
        orders["Side"] = orders["Side"].astype(str).str.upper()
        cat = pd.CategoricalDtype(categories=["SELL","BUY"], ordered=True)
        orders["Side"] = orders["Side"].astype(cat)
        orders = orders.sort_values(["Side","Ticker"], ascending=[True, True], ignore_index=True)
    rebalanced = merged[["Ticker","Quantity","TargetQty","TargetWeight","MarketValue","ClosingPrice","EstimatedMarketValue"]].copy()
    return rebalanced, orders

def _auto_fit_widths(ws):
    for col_idx in range(1, ws.max_column+1):
        col_letter = get_column_letter(col_idx)
        header = str(ws.cell(row=1, column=col_idx).value or "")
        max_len = len(header)
        for row_idx in range(2, ws.max_row+1):
            v = ws.cell(row=row_idx, column=col_idx).value
            max_len = max(max_len, len(str(v)) if v is not None else 0)
        ws.column_dimensions[col_letter].width = min(max_len + 2, 60)

def _format_numbers(ws):
    headers = [str(ws.cell(row=1, column=c).value or "") for c in range(1, ws.max_column+1)]
    last_row = ws.max_row
    for idx, h in enumerate(headers, start=1):
        if h == "TargetWeight":
            for r in range(2, last_row+1):
                ws.cell(row=r, column=idx).number_format = "0.00%"
        elif h in ("MarketValue","EstimatedMarketValue"):
            for r in range(2, last_row+1):
                ws.cell(row=r, column=idx).number_format = "$#,##0"
        elif h == "ClosingPrice":
            for r in range(2, last_row+1):
                ws.cell(row=r, column=idx).number_format = "#,##0.00"
        elif h in ("Quantity","TargetQty","OrderQty"):
            for r in range(2, last_row+1):
                ws.cell(row=r, column=idx).number_format = "#,##0"

def _add_table(ws, name: str, style: str = "TableStyleMedium2", totals: bool = False):
    last_row = ws.max_row
    last_col = ws.max_column
    if totals and (str(ws.cell(row=last_row, column=1).value or "").lower() != "total"):
        ws.cell(row=last_row+1, column=1, value="Total")
        last_row = ws.max_row
    ref = f"A1:{get_column_letter(last_col)}{last_row}"
    tbl = Table(displayName=name, ref=ref)
    tbl.tableStyleInfo = TableStyleInfo(name=style, showRowStripes=True, showColumnStripes=False)
    tbl.totalsRowShown = bool(totals)
    ws.add_table(tbl)
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A2"
    _auto_fit_widths(ws)

def _set_totals_formulas(ws, total_row_index: int):
    headers = [str(ws.cell(row=1, column=c).value or "") for c in range(1, ws.max_column+1)]
    for idx, h in enumerate(headers, start=1):
        col_letter = get_column_letter(idx)
        if h == "TargetWeight":
            ws.cell(row=total_row_index, column=idx).value = f"=SUBTOTAL(109,{col_letter}2:{col_letter}{total_row_index-1})"
            ws.cell(row=total_row_index, column=idx).number_format = "0.00%"
        elif h in ("MarketValue","EstimatedMarketValue"):
            ws.cell(row=total_row_index, column=idx).value = f"=SUBTOTAL(109,{col_letter}2:{col_letter}{total_row_index-1})"
            ws.cell(row=total_row_index, column=idx).number_format = "$#,##0"

def _write_current_totals_formatted(sheets: Dict[str,pd.DataFrame], out_path: Path):
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(out_path, engine="openpyxl") as xw:
        for name, df in sheets.items():
            df.to_excel(xw, index=False, sheet_name=name[:31])
        wb = xw.book
        for name in sheets.keys():
            ws = wb[name[:31]]
            _add_table(ws, f"Tbl_{re.sub(r'[^A-Za-z0-9]', '', name)[:20]}", style="TableStyleMedium2", totals=True)
            total_row_idx = ws.max_row
            _set_totals_formulas(ws, total_row_idx)
            _format_numbers(ws)

def _write_rebalanced_file_formatted(out_path: Path, rebalanced: pd.DataFrame, orders: pd.DataFrame):
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(out_path, engine="openpyxl") as xw:
        rebalanced.to_excel(xw, index=False, sheet_name="RebalancedPortfolio")
        orders.to_excel(xw, index=False, sheet_name="Orders")
        wb = xw.book
        ws = wb["RebalancedPortfolio"]
        _add_table(ws, "RebalancedTable", style="TableStyleMedium2", totals=True)
        total_row_idx = ws.max_row
        _set_totals_formulas(ws, total_row_idx)
        _format_numbers(ws)
        wso = wb["Orders"]
        if wso.max_row >= 1 and wso.max_column >= 1:
            _add_table(wso, "OrdersTable", style="TableStyleMedium9", totals=False)
            _format_numbers(wso)

def _normalize_target_weights(tgt_df: pd.DataFrame) -> pd.DataFrame:
    df = tgt_df.copy()
    tw = pd.to_numeric(df["TargetWeight"], errors="coerce").fillna(0.0)
    s = tw.sum()
    if s>0:
        df["TargetWeight"] = tw/s
    return df

def _apply_exclusions(cur_df: pd.DataFrame, tgt_df: pd.DataFrame, excluded: Set[str]):
    if not excluded:
        return cur_df, tgt_df
    cur = cur_df[~cur_df["Ticker"].astype(str).str.upper().isin(excluded)].copy()
    tgt = tgt_df[~tgt_df["Ticker"].astype(str).str.upper().isin(excluded)].copy()
    tgt = _normalize_target_weights(tgt)
    return cur, tgt

def main(lot_size: int, target_path: Optional[str] = None):
    latest = _find_latest_portfolio_csvs(DATA_DIR)
    if not latest:
        print(f"No portfolio CSVs found in {DATA_DIR}.")
        return
    tgt_master = preprocess_target_from_latest_mp(Path(target_path) if target_path else None)
    current_sheets: Dict[str,pd.DataFrame] = {}
    for portfolio, csv_path in latest.items():
        print(f"Processing {portfolio}: {csv_path.name}")
        cur_df = preprocess_current_from_portfolio_csv(csv_path)
        excluded = _load_exclusions_for_portfolio(portfolio)
        if excluded:
            print(f"  - Excluding: {sorted(excluded)}")
        cur_df, tgt_df = _apply_exclusions(cur_df, tgt_master.copy(), excluded)
        rebalanced, orders = build_rebalanced_dataframe(cur_df, tgt_df, lot_size=lot_size)
        per_path = OUTPUT_DIR / f"{portfolio} Rebalanced_Portfolio_Output.xlsx"
        _write_rebalanced_file_formatted(per_path, rebalanced, orders)
        print(f"  - Wrote: {per_path}")
        current_sheets[portfolio] = cur_df.copy()

    _write_current_totals_formatted(current_sheets, CURRENT_TOTALS_BOOK)
    print(f"Wrote multi-sheet current (formatted): {CURRENT_TOTALS_BOOK}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="Multi-portfolio rebalancing (V9a).")
    ap.add_argument("--lot-size", type=int, default=1, help="Round desired quantities to nearest lot size.")
    ap.add_argument("--target-path", type=str, default=None, help="Optional explicit target workbook path.")
    args = ap.parse_args()
    main(lot_size=args.lot_size, target_path=args.target_path)

    args = ap.parse_args()
    main(lot_size=args.lot_size, target_path=args.target_path)
