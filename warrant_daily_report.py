"""
台股權證盤後日報生成器（合併「以權追股」與「以股追權」）
支援本機執行與 Google Colab + Google 雲端硬碟自動存檔。

資料來源（全官方免費端點）：
1. TWSE OpenAPI: t187ap42_L (權證日成交), t187ap37_L (基本資料), t187ap36_L (標的對照)
2. TWSE RWD: MI_INDEX (全市場收盤價與揭示買賣價), T86 (三大法人含自營商避險)
3. TPEx OpenAPI: tpex_warrant_daily_quts (上櫃權證日行情), tpex_warrant_issue (基本資料),
                 tpex_3insti_daily_trading (上櫃三大法人)
"""

from __future__ import annotations

import math
import os
import re
import smtplib
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timedelta
from email.message import EmailMessage
from pathlib import Path
from typing import Any

import pandas as pd
import requests
import urllib3
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
}

# === 參數設定（可依個人交易習慣微調）===
RISK_FREE_RATE = 0.015  # 年化無風險利率 (1.5%)
MIN_DAYS_TO_EXPIRY = 30
MAX_DAYS_TO_EXPIRY = 240
MIN_MONEYNESS_PCT = -20.0  # 價外 20% 以內
MAX_MONEYNESS_PCT = 15.0   # 價內 15% 以內
MIN_WARRANT_TRADE_VALUE = 100_000  # 單檔權證日成交金額門檻（10 萬元）
MIN_EFFECTIVE_LEVERAGE = 2.0

# 以權追股精選條件
W2S_MIN_TOTAL_WAN = 1000.0   # 權證總成交金額(萬) >= 1,000
W2S_MIN_CALL_RATIO = 85.0    # 多方：認購佔比(%) >= 85
W2S_MIN_PUT_RATIO = 30.0     # 空方：認售佔比(%) >= 30
W2S_MIN_HEDGE_LOTS = 100.0   # 自營商避險買超 > 100 張 (空方則 < -100 張)

# 以股追權多空優選條件（進階嚴選 SOP）
S2W_TOP_MIN_DAYS = 90          # 剩餘天數 >= 90 天
S2W_TOP_MIN_MONEYNESS = -15.0  # 價內外 >= -15%
S2W_TOP_MAX_MONEYNESS = 5.0    # 價內外 <= +5%
S2W_TOP_MIN_LEVERAGE = 3.0     # 實質槓桿 >= 3.0
S2W_TOP_MIN_VALUE_WAN = 50.0   # 成交金額 >= 50 萬
S2W_TOP_MAX_SPREAD_PCT = 1.5   # 揭示價差 <= 1.5%（TPEx 無資料者保留）

# 事件追蹤與歷史量價回補參數
EVENT_DAYS_AHEAD = 45             # 追蹤未來幾天內的除權息/股東會
EVENT_DAYS_PAST = 3               # 保留過去幾天剛發生的事件（觀察填息/貼息）
EVENT_BACKFILL_MONTHS = 2         # 歷史股價與成交量回補月數（至少 2 個月以計算 20 日均量）
EVENT_BACKFILL_WARRANT_ONLY = True  # True: 僅回補「有權證」的事件股（速度快、約3~5秒）；False: 回補全部事件股
MIN_REV_YOY_PCT = 30.0            # 營收爆發篩選：年增率 YoY >= 30%
MIN_REV_MOM_PCT = 15.0            # 或月增率 MoM >= 15%（搭配 YoY > 0）
# ==========================================


def get_base_dir() -> Path:
    """取得基礎輸出目錄：Colab 中優先使用/掛載 Google 雲端硬碟，失敗則自動退回暫存目錄。"""
    try:
        from google.colab import drive  # type: ignore

        mydrive = Path("/content/drive/MyDrive")
        if not mydrive.exists():
            drive.mount("/content/drive", force_remount=False)
        if mydrive.exists():
            base_dir = mydrive / "XQ_Warrant_Reports"
            print(f"[Colab 環境] 已連接 Google 雲端硬碟，輸出目錄：{base_dir}")
        else:
            raise RuntimeError("MyDrive 目錄未就緒")
    except ImportError:
        base_dir = Path.cwd() / "reports"
        print(f"[本機環境] 輸出目錄：{base_dir}")
    except Exception as e:
        base_dir = Path.cwd() / "reports"
        print(f"[Colab 警告] 雲端硬碟掛載失敗 ({e})，改存於 Colab 暫存目錄：{base_dir}")
    base_dir.mkdir(parents=True, exist_ok=True)
    return base_dir


def get_output_dir(base_dir: Path, trade_date_str: str) -> Path:
    out_dir = base_dir / trade_date_str
    out_dir.mkdir(parents=True, exist_ok=True)
    return out_dir


def roc_to_ad_str(roc_str: str) -> str:
    """民國日期 (如 '1151217' 或 '115/12/17') 轉西元 'YYYYMMDD'。"""
    s = str(roc_str).strip().replace("/", "").replace("-", "")
    if not s.isdigit():
        return ""
    if len(s) == 7:
        year = int(s[:3]) + 1911
        return f"{year}{s[3:]}"
    if len(s) == 8:
        return s
    return ""


def parse_date_any(date_str: str) -> datetime | None:
    """將西元 YYYYMMDD 或民國 YYYMMDD 轉為 datetime。"""
    ad = roc_to_ad_str(date_str)
    if len(ad) != 8:
        return None
    try:
        return datetime.strptime(ad, "%Y%m%d")
    except ValueError:
        return None


def to_float(val: Any, default: float = 0.0) -> float:
    """安全轉換含逗號或特殊符號的數值字串。"""
    if val is None:
        return default
    s = str(val).strip().replace(",", "")
    if s in ("", "--", "---", "N/A", "nan", "None"):
        return default
    try:
        return float(s)
    except ValueError:
        return default


# === Black-Scholes 選擇權定價與希臘字母（無需 scipy）===
def _norm_cdf(x: float) -> float:
    return 0.5 * (1.0 + math.erf(x / math.sqrt(2.0)))


def bs_price_and_delta(
    S: float, K: float, T: float, r: float, sigma: float, is_call: bool
) -> tuple[float, float]:
    """回傳 (理論每股選擇權價格, Delta)。"""
    if S <= 0 or K <= 0 or T <= 0 or sigma <= 0:
        return 0.0, 0.0
    sqrt_t = math.sqrt(T)
    d1 = (math.log(S / K) + (r + 0.5 * sigma * sigma) * T) / (sigma * sqrt_t)
    d2 = d1 - sigma * sqrt_t
    if is_call:
        price = S * _norm_cdf(d1) - K * math.exp(-r * T) * _norm_cdf(d2)
        delta = _norm_cdf(d1)
    else:
        price = K * math.exp(-r * T) * _norm_cdf(-d2) - S * _norm_cdf(-d1)
        delta = _norm_cdf(d1) - 1.0
    return price, delta


def implied_volatility(
    market_price_per_share: float,
    S: float,
    K: float,
    T: float,
    r: float,
    is_call: bool,
) -> float | None:
    """使用二分法反推隱含波動率 (IV)。"""
    if market_price_per_share <= 0 or S <= 0 or K <= 0 or T <= 0:
        return None
    intrinsic = max(0.0, S - K) if is_call else max(0.0, K - S)
    if market_price_per_share <= intrinsic * 0.99:
        return None

    low, high = 0.01, 4.0
    p_low, _ = bs_price_and_delta(S, K, T, r, low, is_call)
    p_high, _ = bs_price_and_delta(S, K, T, r, high, is_call)
    if market_price_per_share < p_low or market_price_per_share > p_high:
        return None

    for _ in range(40):
        mid = 0.5 * (low + high)
        p_mid, _ = bs_price_and_delta(S, K, T, r, mid, is_call)
        if abs(p_mid - market_price_per_share) < 1e-4:
            return mid
        if p_mid < market_price_per_share:
            low = mid
        else:
            high = mid
    return 0.5 * (low + high)


def fetch_json(
    url: str,
    params: dict | None = None,
    retries: int = 3,
    timeout: tuple[int, int] | int = (15, 120),
) -> Any:
    """帶自動重試與逾時保護的 JSON 下載函式（因應 Colab/GitHub 跨國連線至 TWSE/TPEx）。"""
    last_err: Exception | None = None
    for attempt in range(1, retries + 1):
        try:
            resp = requests.get(
                url, params=params, headers=HEADERS, timeout=timeout, verify=False
            )
            resp.raise_for_status()
            return resp.json()
        except Exception as e:
            last_err = e
            if attempt < retries:
                time.sleep(3 * attempt)
    raise last_err  # type: ignore[misc]


def load_twse_data() -> tuple[str, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """
    抓取上市權證與現股資料。
    改以盤後最快更新 (約 15:00~15:30) 的 MI_INDEX 為主，不再依賴較晚更新的 t187ap42_L。
    回傳: (交易日YYYYMMDD, 上市權證整合表, 上市現股行情表, 上市自營商避險表)
    """
    print("1/6 下載 TWSE 每日收盤行情 (MI_INDEX，含全市場現股與權證價量)...")
    mi = fetch_json(
        "https://www.twse.com.tw/rwd/zh/afterTrading/MI_INDEX",
        params={"type": "ALL", "response": "json"},
    )
    trade_date_ad = str(mi.get("date", "")).strip()
    if len(trade_date_ad) != 8:
        raise RuntimeError(f"MI_INDEX 未回傳有效交易日期: {trade_date_ad}")
    print(f"    TWSE 最新交易日：{trade_date_ad}")

    print("2/6 下載 TWSE 三大法人 (T86) 與權證基本資料檔 (t187ap37_L / t187ap36_L)...")
    t86 = fetch_json(
        "https://www.twse.com.tw/rwd/zh/fund/T86",
        params={"date": trade_date_ad, "selectType": "ALLBUT0999", "response": "json"},
    )
    df_basic = pd.DataFrame(fetch_json("https://openapi.twse.com.tw/v1/opendata/t187ap37_L"))
    df_issue = pd.DataFrame(fetch_json("https://openapi.twse.com.tw/v1/opendata/t187ap36_L"))

    # 解析 MI_INDEX 每日收盤行情(全部)
    mi_table = next(
        (t for t in mi.get("tables", []) if t.get("fields") and "證券代號" in t["fields"]),
        None,
    )
    if mi_table is None:
        raise RuntimeError(f"MI_INDEX 找不到每日收盤行情表 (日期 {trade_date_ad})")
    df_mi = pd.DataFrame(mi_table["data"], columns=mi_table["fields"])
    df_mi["權證或現股收盤價"] = df_mi["收盤價"].map(to_float)
    df_mi["成交金額_num"] = df_mi["成交金額"].map(to_float)
    df_mi["成交張數_num"] = df_mi["成交股數"].map(to_float) / 1000.0
    df_mi["漲跌價差_num"] = df_mi["漲跌價差"].map(to_float)
    df_mi["漲跌方向"] = df_mi["漲跌(+/-)"].astype(str).apply(
        lambda x: -1.0 if "-" in x else (1.0 if "+" in x else 0.0)
    )
    df_mi["漲跌幅(%)"] = df_mi.apply(
        lambda r: round(
            (r["漲跌方向"] * r["漲跌價差_num"])
            / (r["權證或現股收盤價"] - r["漲跌方向"] * r["漲跌價差_num"])
            * 100,
            2,
        )
        if (r["權證或現股收盤價"] - r["漲跌方向"] * r["漲跌價差_num"]) > 0
        else 0.0,
        axis=1,
    )
    df_mi["買價"] = df_mi["最後揭示買價"].map(to_float)
    df_mi["賣價"] = df_mi["最後揭示賣價"].map(to_float)

    # 解析 T86 自營商避險
    df_t86 = pd.DataFrame(t86["data"], columns=t86["fields"])
    df_t86["自營商避險買賣超(張)"] = df_t86["自營商買賣超股數(避險)"].map(to_float) / 1000.0
    df_t86_sub = df_t86[["證券代號", "自營商避險買賣超(張)"]].rename(
        columns={"證券代號": "標的代號"}
    )

    # 建立權證代號 -> 發行人對照（僅在權證名稱完全相符時採納，避免舊代號回收誤配）
    df_issue_map = df_issue[["權證代號", "名稱", "發行人名稱"]].drop_duplicates(
        subset=["權證代號", "名稱"]
    )

    # 先從 MI_INDEX 建立「標的簡稱 -> 標的代號」對照（當日即時最準確）
    df_stocks = df_mi[
        ["證券代號", "證券名稱", "權證或現股收盤價", "成交金額_num", "漲跌幅(%)"]
    ].rename(
        columns={
            "證券代號": "標的代號",
            "證券名稱": "標的簡稱",
            "權證或現股收盤價": "標的收盤價",
            "成交金額_num": "現股成交金額",
            "漲跌幅(%)": "標的漲跌幅(%)",
        }
    )
    # 過濾掉權證本身，只保留現股/ETF（4~6碼且非權證）作為名稱對照
    stock_name_map = (
        df_stocks[~df_stocks["標的代號"].str.match(r"^\d{5,6}[A-Z]?$", na=False) | df_stocks["標的代號"].str.match(r"^\d{4}$", na=False)]
        .drop_duplicates(subset=["標的簡稱"])
    )

    # 合併 TWSE 權證表：直接從 MI_INDEX 取得當日權證價量與買賣價
    w = df_basic.merge(
        df_issue_map,
        left_on=["權證代號", "權證簡稱"],
        right_on=["權證代號", "名稱"],
        how="left",
    )
    w = w.merge(
        df_mi[
            ["證券代號", "權證或現股收盤價", "成交金額_num", "成交張數_num", "買價", "賣價"]
        ].rename(
            columns={
                "證券代號": "權證代號",
                "權證或現股收盤價": "權證收盤價",
                "成交金額_num": "權證成交金額",
                "成交張數_num": "權證成交張數",
            }
        ),
        on="權證代號",
        how="left",
    )
    w = w.merge(
        stock_name_map,
        left_on="標的證券/指數",
        right_on="標的簡稱",
        how="left",
    )

    # 計算 TWSE 剩餘發行張數（原始發行 + 增額 - 註銷；優先採用備註最新「剩餘權證」）
    def _twse_remaining_lots(row: pd.Series) -> float:
        base = to_float(row.get("發行單位數量(仟單位)"))
        note = str(row.get("備註", "") or "")
        rem_matches = re.findall(r"剩餘權證([\d,]+)仟單位", note)
        if rem_matches:
            return to_float(rem_matches[-1])
        add_matches = re.findall(r"增額上市([\d,]+)仟單位", note)
        add_total = sum(to_float(x) for x in add_matches)
        return max(0.0, base + add_total)

    w["剩餘發行張數"] = w.apply(_twse_remaining_lots, axis=1)

    # 統一欄位格式
    twse_warrants = pd.DataFrame(
        {
            "市場": "TWSE",
            "權證代號": w["權證代號"],
            "權證名稱": w["權證簡稱"],
            "權證類型": w["權證類型"],
            "標的代號": w["標的代號"].fillna(""),
            "標的名稱": w["標的證券/指數"].fillna(""),
            "標的收盤價": w["標的收盤價"].fillna(0.0),
            "標的漲跌幅(%)": w["標的漲跌幅(%)"].fillna(0.0),
            "現股成交金額": w["現股成交金額"].fillna(0.0),
            "權證收盤價": w["權證收盤價"].fillna(0.0),
            "買價": w["買價"].fillna(0.0),
            "賣價": w["賣價"].fillna(0.0),
            "成交金額": w["權證成交金額"].fillna(0.0),
            "成交張數": w["權證成交張數"].fillna(0.0),
            "剩餘發行張數": w["剩餘發行張數"],
            "最新履約價": w["最新履約價格(元)/履約指數"].map(to_float),
            # TWSE「每仟單位配發數量」除以 1000 即為單張(1單位)行使比例
            "行使比例": w["最新標的履約配發數量(每仟單位權證)"].map(to_float) / 1000.0,
            "最後交易日": w["最後交易日"].astype(str),
            "發行人": w["發行人名稱"].fillna(""),
        }
    )

    return trade_date_ad, twse_warrants, df_stocks, df_t86_sub


def load_tpex_data() -> tuple[pd.DataFrame, pd.DataFrame]:
    """抓取上櫃權證、上櫃現股成交額與三大法人資料。"""
    print("3/6 下載 TPEx 上櫃權證、現股行情與三大法人 OpenAPI...")
    df_quts = pd.DataFrame(fetch_json("https://www.tpex.org.tw/openapi/v1/tpex_warrant_daily_quts"))
    df_issue = pd.DataFrame(fetch_json("https://www.tpex.org.tw/openapi/v1/tpex_warrant_issue"))
    df_3insti = pd.DataFrame(
        fetch_json("https://www.tpex.org.tw/openapi/v1/tpex_3insti_daily_trading")
    )
    try:
        df_otc_quotes = pd.DataFrame(
            fetch_json("https://www.tpex.org.tw/openapi/v1/tpex_mainboard_quotes")
        )
        df_otc_amt = (
            df_otc_quotes[["SecuritiesCompanyCode", "TransactionAmount"]]
            .drop_duplicates(subset=["SecuritiesCompanyCode"])
            .rename(
                columns={
                    "SecuritiesCompanyCode": "UnderlyingStockCode",
                    "TransactionAmount": "現股成交金額_otc",
                }
            )
        )
    except Exception as e:
        print(f"    [警告] TPEx 上櫃現股成交額下載逾時 ({e})，暫以 0 替代")
        df_otc_amt = pd.DataFrame(columns=["UnderlyingStockCode", "現股成交金額_otc"])

    w = df_quts.merge(
        df_issue[
            [
                "Code",
                "Type",
                "ExpiryDate",
                "LatestExercisePrice",
                "Latest ExerciseRatio",
                "InitialIssuance",
                "Accum.Accum.Issuance",
                "Accum.CanceledWarrant",
            ]
        ].drop_duplicates(subset=["Code"]),
        on="Code",
        how="left",
    )
    w = w.merge(df_otc_amt, on="UnderlyingStockCode", how="left")

    def _tpex_remaining_lots(row: pd.Series) -> float:
        init_u = to_float(row.get("InitialIssuance"))
        add_u = to_float(row.get("Accum.Accum.Issuance"))
        can_u = to_float(row.get("Accum.CanceledWarrant"))
        return max(0.0, init_u + add_u - can_u)

    def _calc_pct(row: pd.Series) -> float:
        close = to_float(row.get("UnderlyingStockClosePrice"))
        chg = to_float(row.get("UnderlyingStock PriceChange"))
        prev = close - chg
        return round(chg / prev * 100, 2) if prev > 0 else 0.0

    tpex_warrants = pd.DataFrame(
        {
            "市場": "TPEx",
            "權證代號": w["Code"],
            "權證名稱": w["Name"],
            "權證類型": w["Type"],
            "標的代號": w["UnderlyingStockCode"],
            "標的名稱": w["UnderlyingStock"],
            "標的收盤價": w["UnderlyingStockClosePrice"].map(to_float),
            "標的漲跌幅(%)": w.apply(_calc_pct, axis=1),
            "現股成交金額": w["現股成交金額_otc"].map(to_float),
            "權證收盤價": w["Close"].map(to_float),
            "買價": 0.0,
            "賣價": 0.0,
            "成交金額": w["TradeValue"].map(to_float),
            "成交張數": w["TradeVol."].map(to_float) / 1000.0,
            "剩餘發行張數": w.apply(_tpex_remaining_lots, axis=1),
            "最新履約價": w["LatestExercisePrice"].map(to_float),
            "行使比例": w["Latest ExerciseRatio"].map(to_float),
            "最後交易日": w["ExpiryDate"].astype(str),
            "發行人": "",
        }
    )

    df_tpex_dealer = pd.DataFrame(
        {
            "標的代號": df_3insti["SecuritiesCompanyCode"],
            "自營商避險買賣超(張)": df_3insti["Dealers-Difference"].map(to_float) / 1000.0,
        }
    )
    return tpex_warrants, df_tpex_dealer


def enrich_greeks(df: pd.DataFrame, trade_date_ad: str) -> pd.DataFrame:
    """計算剩餘天數、價內外(%)、隱含波動率(IV)、Delta 與實質槓桿。"""
    print("4/6 計算 Black-Scholes 隱含波動率 (IV)、Delta 與實質槓桿...")
    trade_dt = datetime.strptime(trade_date_ad, "%Y%m%d")

    days_list, moneyness_list, iv_list, delta_list, lev_list, spread_list = (
        [],
        [],
        [],
        [],
        [],
        [],
    )

    for row in df.itertuples(index=False):
        exp_dt = parse_date_any(row.最後交易日)
        days = (exp_dt - trade_dt).days if exp_dt else -1
        days_list.append(days)

        S = row.標的收盤價
        K = row.最新履約價
        ratio = row.行使比例
        w_price = row.權證收盤價
        is_call = row.權證類型 == "認購"

        # 價內外(%)：正值=價內，負值=價外
        if S > 0 and K > 0:
            m_pct = ((S - K) / K * 100.0) if is_call else ((K - S) / K * 100.0)
        else:
            m_pct = None
        moneyness_list.append(round(m_pct, 2) if m_pct is not None else None)

        # 揭示買賣價差(%)
        if row.買價 > 0 and row.賣價 > 0 and row.賣價 >= row.買價:
            spread_list.append(round((row.賣價 - row.買價) / row.賣價 * 100.0, 2))
        else:
            spread_list.append(None)

        # Black-Scholes IV & Delta
        if days > 0 and S > 0 and K > 0 and ratio > 0 and w_price > 0 and row.權證類型 in ("認購", "認售"):
            T = days / 365.0
            per_share_price = w_price / ratio
            iv = implied_volatility(per_share_price, S, K, T, RISK_FREE_RATE, is_call)
            if iv is not None:
                _, delta = bs_price_and_delta(S, K, T, RISK_FREE_RATE, iv, is_call)
                eff_lev = abs(delta) * (S * ratio / w_price)
                iv_list.append(round(iv * 100.0, 2))
                delta_list.append(round(delta, 4))
                lev_list.append(round(eff_lev, 2))
            else:
                iv_list.append(None)
                delta_list.append(None)
                lev_list.append(None)
        else:
            iv_list.append(None)
            delta_list.append(None)
            lev_list.append(None)

    df = df.copy()
    df["剩餘天數"] = days_list
    df["價內外(%)"] = moneyness_list
    df["隱含波動率_IV(%)"] = iv_list
    df["Delta"] = delta_list
    df["實質槓桿"] = lev_list
    df["揭示價差(%)"] = spread_list
    return df


def build_warrant_to_stock_report(
    df_all: pd.DataFrame, df_dealer: pd.DataFrame
) -> pd.DataFrame:
    """產出報表 1：【以權追股】標的權證成交額與自營商避險排行。"""
    active = df_all[df_all["標的代號"].notna() & (df_all["標的代號"] != "")].copy()
    active["認購成交金額"] = active["成交金額"].where(active["權證類型"] == "認購", 0.0)
    active["認售成交金額"] = active["成交金額"].where(active["權證類型"] == "認售", 0.0)
    active["有量檔數"] = (active["成交金額"] > 0).astype(int)

    grp = (
        active.groupby(["標的代號", "市場"], as_index=False)
        .agg(
            標的名稱=("標的名稱", "first"),
            標的收盤價=("標的收盤價", "max"),
            標的漲跌幅=("標的漲跌幅(%)", "first"),
            現股成交金額=("現股成交金額", "max"),
            認購成交金額=("認購成交金額", "sum"),
            認售成交金額=("認售成交金額", "sum"),
            權證總成交金額=("成交金額", "sum"),
            活絡權證檔數=("有量檔數", "sum"),
        )
        .rename(columns={"標的漲跌幅": "標的漲跌幅(%)"})
    )

    grp = grp[grp["權證總成交金額"] > 0].copy()
    grp = grp.merge(df_dealer, on="標的代號", how="left")
    grp["自營商避險買賣超(張)"] = grp["自營商避險買賣超(張)"].fillna(0.0).round(1)

    grp["認購成交金額(萬)"] = (grp["認購成交金額"] / 10_000.0).round(1)
    grp["認售成交金額(萬)"] = (grp["認售成交金額"] / 10_000.0).round(1)
    grp["權證總成交金額(萬)"] = (grp["權證總成交金額"] / 10_000.0).round(1)
    grp["認購佔比(%)"] = (grp["認購成交金額"] / grp["權證總成交金額"] * 100.0).round(1)
    grp["認售佔比(%)"] = (grp["認售成交金額"] / grp["權證總成交金額"] * 100.0).round(1)
    grp["現股成交金額(萬)"] = (grp["現股成交金額"] / 10_000.0).round(1)
    grp["權證佔現股成交比(%)"] = grp.apply(
        lambda r: round(r["權證總成交金額"] / r["現股成交金額"] * 100.0, 2)
        if r["現股成交金額"] > 0
        else None,
        axis=1,
    )

    cols = [
        "標的代號",
        "標的名稱",
        "市場",
        "標的收盤價",
        "標的漲跌幅(%)",
        "權證總成交金額(萬)",
        "認購成交金額(萬)",
        "認售成交金額(萬)",
        "認購佔比(%)",
        "認售佔比(%)",
        "活絡權證檔數",
        "自營商避險買賣超(張)",
        "現股成交金額(萬)",
        "權證佔現股成交比(%)",
    ]
    return grp[cols].sort_values("權證總成交金額(萬)", ascending=False).reset_index(drop=True)


def filter_warrant_to_stock_signals(df_w2s: pd.DataFrame) -> pd.DataFrame:
    """依三大條件篩選【以權追股】多空精選訊號清單。"""
    bull_cond = (
        (df_w2s["權證總成交金額(萬)"] >= W2S_MIN_TOTAL_WAN)
        & (df_w2s["認購佔比(%)"] >= W2S_MIN_CALL_RATIO)
        & (df_w2s["自營商避險買賣超(張)"] > W2S_MIN_HEDGE_LOTS)
    )
    bear_cond = (
        (df_w2s["權證總成交金額(萬)"] >= W2S_MIN_TOTAL_WAN)
        & (df_w2s["認售佔比(%)"] >= W2S_MIN_PUT_RATIO)
        & (df_w2s["自營商避險買賣超(張)"] < -W2S_MIN_HEDGE_LOTS)
    )
    df_sig = df_w2s[bull_cond | bear_cond].copy()
    df_sig.insert(
        0,
        "訊號方向",
        df_sig.apply(
            lambda r: "多方精選" if r["自營商避險買賣超(張)"] > 0 else "空方精選", axis=1
        ),
    )
    return df_sig.reset_index(drop=True)


def build_stock_to_warrant_report(df_all: pd.DataFrame) -> pd.DataFrame:
    """產出報表 2：【以股追權】依剩餘天數、價內外、IV 與實質槓桿篩選最佳權證。"""
    cond = (
        df_all["權證類型"].isin(["認購", "認售"])
        & (df_all["剩餘天數"] >= MIN_DAYS_TO_EXPIRY)
        & (df_all["剩餘天數"] <= MAX_DAYS_TO_EXPIRY)
        & (df_all["價內外(%)"] >= MIN_MONEYNESS_PCT)
        & (df_all["價內外(%)"] <= MAX_MONEYNESS_PCT)
        & (df_all["成交金額"] >= MIN_WARRANT_TRADE_VALUE)
        & (df_all["實質槓桿"] >= MIN_EFFECTIVE_LEVERAGE)
        & (df_all["隱含波動率_IV(%)"] > 0)
        & (df_all["隱含波動率_IV(%)"] < 150)
    )
    filtered = df_all[cond].copy()
    filtered["成交金額(萬)"] = (filtered["成交金額"] / 10_000.0).round(1)
    filtered["成交張數"] = filtered["成交張數"].round(1)
    filtered["剩餘發行張數"] = filtered["剩餘發行張數"].round(0)
    filtered["當日換手率(%)"] = filtered.apply(
        lambda r: round(r["成交張數"] / r["剩餘發行張數"] * 100.0, 2)
        if r["剩餘發行張數"] > 0
        else None,
        axis=1,
    )

    cols = [
        "標的代號",
        "標的名稱",
        "市場",
        "標的收盤價",
        "權證代號",
        "權證名稱",
        "權證類型",
        "權證收盤價",
        "成交金額(萬)",
        "成交張數",
        "剩餘發行張數",
        "當日換手率(%)",
        "剩餘天數",
        "最新履約價",
        "行使比例",
        "價內外(%)",
        "隱含波動率_IV(%)",
        "Delta",
        "實質槓桿",
        "揭示價差(%)",
        "發行人",
    ]
    return (
        filtered[cols]
        .sort_values(["成交金額(萬)", "實質槓桿"], ascending=[False, False])
        .reset_index(drop=True)
    )


def filter_stock_to_warrant_top(
    df_s2w: pd.DataFrame, df_w2s_sig: pd.DataFrame
) -> pd.DataFrame:
    """套用進階 SOP 條件，產出【以股追權】多空優選清單（依 IV 由低到高排序）。"""
    spread_ok = df_s2w["揭示價差(%)"].isna() | (df_s2w["揭示價差(%)"] <= S2W_TOP_MAX_SPREAD_PCT)
    cond = (
        (df_s2w["剩餘天數"] >= S2W_TOP_MIN_DAYS)
        & (df_s2w["價內外(%)"] >= S2W_TOP_MIN_MONEYNESS)
        & (df_s2w["價內外(%)"] <= S2W_TOP_MAX_MONEYNESS)
        & (df_s2w["實質槓桿"] >= S2W_TOP_MIN_LEVERAGE)
        & (df_s2w["成交金額(萬)"] >= S2W_TOP_MIN_VALUE_WAN)
        & spread_ok
    )
    top = df_s2w[cond].copy()
    if top.empty:
        return top

    # 標註該標的與權證方向是否命中「以權追股_精選訊號」
    sig_map = df_w2s_sig.set_index("標的代號")["訊號方向"].to_dict()
    top["以權追股訊號"] = top["標的代號"].map(sig_map).fillna("")
    top["多空方向"] = top["權證類型"].map({"認購": "多方優選(認購)", "認售": "空方優選(認售)"})

    # 若權證方向與「以權追股訊號」一致（認購+多方精選 或 認售+空方精選），排在最前面
    top["_match"] = (
        ((top["權證類型"] == "認購") & (top["以權追股訊號"] == "多方精選"))
        | ((top["權證類型"] == "認售") & (top["以權追股訊號"] == "空方精選"))
    ).astype(int)

    cols = [
        "多空方向",
        "以權追股訊號",
        "標的代號",
        "標的名稱",
        "市場",
        "標的收盤價",
        "權證代號",
        "權證名稱",
        "權證類型",
        "權證收盤價",
        "成交金額(萬)",
        "成交張數",
        "剩餘發行張數",
        "當日換手率(%)",
        "剩餘天數",
        "價內外(%)",
        "隱含波動率_IV(%)",
        "Delta",
        "實質槓桿",
        "揭示價差(%)",
        "發行人",
    ]
    return (
        top.sort_values(
            ["_match", "多空方向", "標的代號", "隱含波動率_IV(%)"],
            ascending=[False, True, True, True],
        )[cols]
        .reset_index(drop=True)
    )


# ==========================================
# 事件追蹤與歷史量價回補模組
# ==========================================
def _month_starts(anchor_dt: datetime, months: int) -> list[datetime]:
    """取得含基準日所在月份往前 N 個月的月初日期列表。"""
    res: list[datetime] = []
    y, m = anchor_dt.year, anchor_dt.month
    for _ in range(months):
        res.append(datetime(y, m, 1))
        m -= 1
        if m == 0:
            m = 12
            y -= 1
    return sorted(res)


def _fetch_stock_month_history(code: str, market: str, month_dt: datetime) -> list[dict]:
    """從 TWSE STOCK_DAY 或 TPEx tradingStock 抓取單檔個股單月日價量。"""
    rows: list[dict] = []
    try:
        if market == "TWSE":
            data = fetch_json(
                "https://www.twse.com.tw/rwd/zh/afterTrading/STOCK_DAY",
                params={
                    "date": month_dt.strftime("%Y%m%d"),
                    "stockNo": code,
                    "response": "json",
                },
            )
            if data.get("stat") != "OK":
                return rows
            for r in data.get("data", []):
                dt = parse_date_any(r[0])
                close_p = to_float(r[6])
                vol_lots = to_float(r[1]) / 1000.0
                if dt and close_p > 0:
                    rows.append(
                        {
                            "標的代號": code,
                            "日期": dt.strftime("%Y-%m-%d"),
                            "收盤價": close_p,
                            "成交張數": round(vol_lots, 1),
                        }
                    )
        elif market == "TPEx":
            roc_y = month_dt.year - 1911
            data = fetch_json(
                "https://www.tpex.org.tw/www/zh-tw/afterTrading/tradingStock",
                params={
                    "date": f"{roc_y}/{month_dt.month:02d}/01",
                    "code": code,
                    "response": "json",
                },
            )
            tables = data.get("tables", [])
            if not tables:
                return rows
            for r in tables[0].get("data", []):
                dt = parse_date_any(r[0])
                close_p = to_float(r[6])
                vol_lots = to_float(r[1])  # TPEx 成交張數單位即為張
                if dt and close_p > 0:
                    rows.append(
                        {
                            "標的代號": code,
                            "日期": dt.strftime("%Y-%m-%d"),
                            "收盤價": close_p,
                            "成交張數": round(vol_lots, 1),
                        }
                    )
    except Exception:
        return []
    return rows


def backfill_and_compute_volume_stats(
    base_dir: Path,
    target_stocks: list[tuple[str, str]],
    trade_date_ad: str,
) -> pd.DataFrame:
    """
    回補事件股近 N 個月歷史價量（含本地/雲端硬碟快取），並計算異常量與區間漲跌幅。
    """
    cache_dir = base_dir / "cache"
    cache_dir.mkdir(parents=True, exist_ok=True)
    cache_path = cache_dir / "stock_history_cache.csv"

    trade_dt = datetime.strptime(trade_date_ad, "%Y%m%d")
    trade_iso = trade_dt.strftime("%Y-%m-%d")

    if cache_path.exists():
        df_cache = pd.read_csv(cache_path, dtype={"標的代號": str, "日期": str})
    else:
        df_cache = pd.DataFrame(columns=["標的代號", "日期", "收盤價", "成交張數"])

    # 判斷哪些標的需要回補（資料不足 21 天，或最新日期落後於交易日）
    counts = df_cache.groupby("標的代號")["日期"].agg(["count", "max"]).to_dict("index")
    need_backfill: list[tuple[str, str]] = []
    for code, market in target_stocks:
        info = counts.get(code)
        if not info or info["count"] < 21 or str(info["max"]) < trade_iso:
            need_backfill.append((code, market))

    if need_backfill:
        months = _month_starts(trade_dt, EVENT_BACKFILL_MONTHS)
        tasks = [(c, m, m_dt) for (c, m) in need_backfill for m_dt in months]
        print(
            f"6/6 回補歷史價量：{len(need_backfill)} 檔事件股（{len(tasks)} 次月檔請求）..."
        )
        new_rows: list[dict] = []
        with ThreadPoolExecutor(max_workers=4) as pool:
            futs = [
                pool.submit(_fetch_stock_month_history, c, m, m_dt)
                for (c, m, m_dt) in tasks
            ]
            for fut in as_completed(futs):
                new_rows.extend(fut.result())

        if new_rows:
            df_new = pd.DataFrame(new_rows)
            df_cache = pd.concat([df_cache, df_new], ignore_index=True)
            df_cache = (
                df_cache.drop_duplicates(subset=["標的代號", "日期"], keep="last")
                .sort_values(["標的代號", "日期"])
                .groupby("標的代號", as_index=False)
                .tail(65)
                .reset_index(drop=True)
            )
            df_cache.to_csv(cache_path, index=False, encoding="utf-8-sig")
    else:
        print("6/6 歷史價量快取已最新，直接計算事件異常量...")

    # 計算每檔事件股的異常量與區間漲跌幅
    stats: list[dict] = []
    target_codes = {c for c, _ in target_stocks}
    sub = df_cache[df_cache["標的代號"].isin(target_codes)].sort_values(["標的代號", "日期"])

    for code, grp in sub.groupby("標的代號"):
        grp = grp.reset_index(drop=True)
        if grp.empty:
            continue
        latest = grp.iloc[-1]
        vol_today = float(latest["成交張數"])
        close_today = float(latest["收盤價"])

        # 取前 20 個交易日計算均量（若不足 20 日則取全部前幾日，避免當日爆量扭曲基準）
        hist_vols = grp["成交張數"].iloc[:-1].tail(20) if len(grp) > 1 else grp["成交張數"]
        ma20_vol = float(hist_vols.mean()) if not hist_vols.empty else 0.0
        vol_ratio = round(vol_today / ma20_vol, 2) if ma20_vol > 0 else None

        if vol_ratio is None:
            vol_flag = ""
        elif vol_ratio >= 2.0:
            vol_flag = "爆量(>=2.0x)"
        elif vol_ratio >= 1.5:
            vol_flag = "放量(>=1.5x)"
        elif vol_ratio < 0.6:
            vol_flag = "量縮(<0.6x)"
        else:
            vol_flag = "正常"

        ret_5d = (
            round((close_today / float(grp["收盤價"].iloc[-6]) - 1.0) * 100.0, 2)
            if len(grp) >= 6 and float(grp["收盤價"].iloc[-6]) > 0
            else None
        )
        ret_20d = (
            round((close_today / float(grp["收盤價"].iloc[-21]) - 1.0) * 100.0, 2)
            if len(grp) >= 21 and float(grp["收盤價"].iloc[-21]) > 0
            else None
        )

        stats.append(
            {
                "標的代號": str(code),
                "最新價量日": str(latest["日期"]),
                "現股收盤價": close_today,
                "當日成交量(張)": round(vol_today, 1),
                "近20日均量(張)": round(ma20_vol, 1),
                "量比(倍)": vol_ratio,
                "量能異常": vol_flag,
                "近5日漲跌(%)": ret_5d,
                "近20日漲跌(%)": ret_20d,
            }
        )

    return pd.DataFrame(stats)


def build_event_tracking_reports(
    base_dir: Path,
    trade_date_ad: str,
    warrant_codes: set[str],
    df_w2s: pd.DataFrame,
    df_w2s_sig: pd.DataFrame,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """產出【事件追蹤_行事曆事件】(含異常量回補與權證共振) 與【事件追蹤_營收爆發股】。"""
    print("5/6 下載事件追蹤資料（除權息、股東會、月營收）...")
    today_dt = datetime.strptime(trade_date_ad, "%Y%m%d")

    twse_ex = fetch_json("https://openapi.twse.com.tw/v1/exchangeReport/TWT48U_ALL")
    twse_agm = fetch_json("https://openapi.twse.com.tw/v1/opendata/t187ap38_L")
    twse_rev = fetch_json("https://openapi.twse.com.tw/v1/opendata/t187ap05_L")

    try:
        tpex_ex = fetch_json("https://www.tpex.org.tw/openapi/v1/tpex_exright_prepost")
    except Exception as e:
        print(f"    [警告] TPEx 除權息預告下載失敗 ({e})，略過上櫃除權息")
        tpex_ex = []

    try:
        tpex_rev = fetch_json("https://www.tpex.org.tw/openapi/v1/mopsfin_t187ap05_O")
    except Exception as e:
        print(f"    [警告] TPEx 上櫃月營收下載失敗 ({e})，略過上櫃營收")
        tpex_rev = []

    cal_rows: list[dict] = []
    for r in twse_ex:
        ev_dt = parse_date_any(r.get("Date", ""))
        if not ev_dt:
            continue
        days_diff = (ev_dt - today_dt).days
        if -EVENT_DAYS_PAST <= days_diff <= EVENT_DAYS_AHEAD:
            code = str(r.get("Code", "")).strip()
            cash_div = to_float(r.get("CashDividend"))
            stk_div = to_float(r.get("StockDividendRatio"))
            sub_price = to_float(r.get("SubscriptionPricePerShare"))
            detail = f"除{r.get('Exdividend', '')} | 現金:{cash_div:.2f}"
            if stk_div > 0:
                detail += f" 股票:{stk_div:.2f}"
            if sub_price > 0:
                detail += f" 現增價:{sub_price:.2f}"
            cal_rows.append(
                {
                    "事件類型": f"除權息({r.get('Exdividend', '')})",
                    "市場": "TWSE",
                    "標的代號": code,
                    "標的名稱": str(r.get("Name", "")).strip(),
                    "事件日期": ev_dt.strftime("%Y-%m-%d"),
                    "距離天數": days_diff,
                    "有權證": "Y" if code in warrant_codes else "N",
                    "事件內容摘要": detail,
                }
            )

    for r in tpex_ex:
        ev_dt = parse_date_any(r.get("ExRrightsExDividendDate", ""))
        if not ev_dt:
            continue
        days_diff = (ev_dt - today_dt).days
        if -EVENT_DAYS_PAST <= days_diff <= EVENT_DAYS_AHEAD:
            code = str(r.get("SecuritiesCompanyCode", "")).strip()
            cash_div = to_float(r.get("CashDividend"))
            stk_div = to_float(r.get("StockDividendRatio"))
            sub_price = to_float(r.get("SubscriptionPricePerShare"))
            ex_type = str(r.get("ExRrightsExDividend", "")).strip()
            detail = f"{ex_type} | 現金:{cash_div:.2f}"
            if stk_div > 0:
                detail += f" 股票:{stk_div:.2f}"
            if sub_price > 0:
                detail += f" 現增價:{sub_price:.2f}"
            cal_rows.append(
                {
                    "事件類型": f"除權息({ex_type})",
                    "市場": "TPEx",
                    "標的代號": code,
                    "標的名稱": str(r.get("CompanyName", "")).strip(),
                    "事件日期": ev_dt.strftime("%Y-%m-%d"),
                    "距離天數": days_diff,
                    "有權證": "Y" if code in warrant_codes else "N",
                    "事件內容摘要": detail,
                }
            )

    for r in twse_agm:
        ev_dt = parse_date_any(r.get("股東常(臨時)會日期-日期", ""))
        if not ev_dt:
            continue
        days_diff = (ev_dt - today_dt).days
        if -EVENT_DAYS_PAST <= days_diff <= EVENT_DAYS_AHEAD:
            code = str(r.get("公司代號", "")).strip()
            kind = str(r.get("股東常(臨時)會日期-常或臨時", "")).strip()
            stop_start = roc_to_ad_str(r.get("停止過戶起訖日期-起", ""))
            stop_end = roc_to_ad_str(r.get("停止過戶起訖日期-訖", ""))
            cal_rows.append(
                {
                    "事件類型": f"股東{kind}",
                    "市場": "TWSE",
                    "標的代號": code,
                    "標的名稱": str(r.get("公司名稱", "")).strip(),
                    "事件日期": ev_dt.strftime("%Y-%m-%d"),
                    "距離天數": days_diff,
                    "有權證": "Y" if code in warrant_codes else "N",
                    "事件內容摘要": f"停止過戶: {stop_start}~{stop_end}",
                }
            )

    df_cal = pd.DataFrame(cal_rows)
    if not df_cal.empty:
        # 篩選要回補歷史價量的事件股
        target_df = df_cal[df_cal["有權證"] == "Y"] if EVENT_BACKFILL_WARRANT_ONLY else df_cal
        target_stocks = sorted(
            {(str(r["標的代號"]), str(r["市場"])) for _, r in target_df.iterrows()}
        )
        df_vol_stats = backfill_and_compute_volume_stats(base_dir, target_stocks, trade_date_ad)

        if not df_vol_stats.empty:
            df_cal = df_cal.merge(df_vol_stats, on="標的代號", how="left")

        # 跨表對齊：關聯【以權追股】權證成交與自營商避險欄位（相容欄位名稱）
        w2s_cols = df_w2s[
            ["標的代號", "權證總成交金額(萬)", "認購佔比(%)", "自營商避險買賣超(張)"]
        ].drop_duplicates(subset=["標的代號"])
        sig_cols = df_w2s_sig[["標的代號", "訊號方向"]].rename(
            columns={"訊號方向": "以權追股訊號"}
        )
        df_cal = df_cal.merge(w2s_cols, on="標的代號", how="left")
        df_cal = df_cal.merge(sig_cols, on="標的代號", how="left")
        df_cal["以權追股訊號"] = df_cal["以權追股訊號"].fillna("")

        df_cal = df_cal.sort_values(
            ["有權證", "量比(倍)", "距離天數", "標的代號"],
            ascending=[False, False, True, True],
            na_position="last",
        ).reset_index(drop=True)

    # 月營收爆發股
    rev_rows: list[dict] = []
    for market, dataset in [("TWSE", twse_rev), ("TPEx", tpex_rev)]:
        for r in dataset:
            code = str(r.get("公司代號", "")).strip()
            mom = to_float(r.get("營業收入-上月比較增減(%)"))
            yoy = to_float(r.get("營業收入-去年同月增減(%)"))
            cum_yoy = to_float(r.get("累計營業收入-前期比較增減(%)"))
            rev_k = to_float(r.get("營業收入-當月營收"))

            if (yoy >= MIN_REV_YOY_PCT) or (mom >= MIN_REV_MOM_PCT and yoy > 0):
                rev_rows.append(
                    {
                        "資料年月": str(r.get("資料年月", "")).strip(),
                        "市場": market,
                        "標的代號": code,
                        "標的名稱": str(r.get("公司名稱", "")).strip(),
                        "產業別": str(r.get("產業別", "")).strip(),
                        "有權證": "Y" if code in warrant_codes else "N",
                        "當月營收(億)": round(rev_k / 100_000.0, 2),
                        "月增率_MoM(%)": round(mom, 2),
                        "年增率_YoY(%)": round(yoy, 2),
                        "累計營收YoY(%)": round(cum_yoy, 2),
                        "備註": str(r.get("備註", "")).strip(),
                    }
                )

    df_rev = pd.DataFrame(rev_rows)
    if not df_rev.empty:
        w2s_cols = df_w2s[
            ["標的代號", "權證總成交金額(萬)", "認購佔比(%)", "自營商避險買賣超(張)"]
        ].drop_duplicates(subset=["標的代號"])
        df_rev = df_rev.merge(w2s_cols, on="標的代號", how="left")
        df_rev = df_rev.sort_values(
            ["有權證", "年增率_YoY(%)"], ascending=[False, False]
        ).reset_index(drop=True)

    return df_cal, df_rev


def _display_width(text: str) -> int:
    """估算含中文全形字元的欄寬。"""
    w = 0
    for ch in text:
        w += 2 if ord(ch) > 127 else 1
    return w


def export_to_excel(xlsx_path: Path, sheets: dict[str, pd.DataFrame]) -> None:
    """將多張報表匯出為單一格式化 .xlsx 活頁簿（含凍結首列、自動篩選、自動欄寬）。"""
    header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    header_font = Font(bold=True, name="Microsoft JhengHei")
    header_align = Alignment(horizontal="center", vertical="center")

    with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
        for name, df in sheets.items():
            sheet_name = name[:31]
            df.to_excel(writer, sheet_name=sheet_name, index=False)
            ws = writer.sheets[sheet_name]
            ws.freeze_panes = "A2"
            if ws.max_row >= 1 and ws.max_column >= 1:
                ws.auto_filter.ref = ws.dimensions

            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = header_align

            for col_idx in range(1, ws.max_column + 1):
                col_letter = get_column_letter(col_idx)
                max_w = 0
                for row_idx in range(1, min(ws.max_row, 300) + 1):
                    val = ws.cell(row=row_idx, column=col_idx).value
                    if val is not None:
                        max_w = max(max_w, _display_width(str(val)))
                ws.column_dimensions[col_letter].width = min(max(max_w + 3, 10), 45)


def send_email_report(
    xlsx_path: Path,
    trade_date_ad: str,
    df_w2s_sig: pd.DataFrame,
    df_s2w_top: pd.DataFrame,
    df_cal: pd.DataFrame,
) -> None:
    """若環境變數已設定 GMAIL_USER 與 GMAIL_APP_PASSWORD，自動寄送日報摘要與 .xlsx 附件。"""
    gmail_user = os.environ.get("GMAIL_USER", "").strip()
    gmail_pass = os.environ.get("GMAIL_APP_PASSWORD", "").strip()
    email_to = os.environ.get("EMAIL_TO", "").strip() or gmail_user

    if not gmail_user or not gmail_pass:
        print(
            "[Email] 略過寄信 — 偵測狀態："
            f"GMAIL_USER={'已設定' if gmail_user else '未設定'}, "
            f"GMAIL_APP_PASSWORD={'已設定' if gmail_pass else '未設定'}, "
            f"EMAIL_TO={'已設定' if os.environ.get('EMAIL_TO', '').strip() else '未設定(將預設寄給GMAIL_USER)'}"
        )
        return

    msg = EmailMessage()
    msg["Subject"] = (
        f"台股權證盤後日報 ({trade_date_ad}) | "
        f"以權追股 {len(df_w2s_sig)} 檔 / 以股追權優選 {len(df_s2w_top)} 檔"
    )
    msg["From"] = gmail_user
    msg["To"] = email_to

    cal_w = df_cal[df_cal["有權證"] == "Y"].head(10) if not df_cal.empty else df_cal
    html_parts = [
        f"<h2>台股權證盤後日報（交易日：{trade_date_ad}）</h2>",
        "<p>完整 6 張報表請見附件 Excel 檔案。</p>",
        f"<h3>1. 以權追股_精選訊號（{len(df_w2s_sig)} 檔）</h3>",
        df_w2s_sig.to_html(index=False, border=1) if not df_w2s_sig.empty else "<p>今日無達標標的</p>",
        f"<h3>2. 以股追權_多空優選（前 15 筆 / 共 {len(df_s2w_top)} 檔）</h3>",
        df_s2w_top.head(15).to_html(index=False, border=1) if not df_s2w_top.empty else "<p>今日無達標權證</p>",
        "<h3>3. 事件追蹤_行事曆事件（有權證前 10 筆）</h3>",
        cal_w.to_html(index=False, border=1) if not cal_w.empty else "<p>近期無有權證之行事曆事件</p>",
    ]
    msg.set_content("請使用支援 HTML 的郵件用戶端檢視本報告，完整資料請參閱附件 Excel。")
    msg.add_alternative("\n".join(html_parts), subtype="html")

    with open(xlsx_path, "rb") as f:
        msg.add_attachment(
            f.read(),
            maintype="application",
            subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=xlsx_path.name,
        )

    with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=30) as smtp:
        smtp.login(gmail_user, gmail_pass)
        smtp.send_message(msg)
    print(f"[Email] 已成功寄送至 {email_to}")


def main() -> None:
    base_dir = get_base_dir()
    trade_date_ad, twse_w, _, twse_dealer = load_twse_data()
    try:
        tpex_w, tpex_dealer = load_tpex_data()
    except Exception as e:
        print(f"    [警告] TPEx 上櫃權證主檔下載失敗 ({e})，本次僅產出 TWSE 上市報表")
        tpex_w = pd.DataFrame(columns=twse_w.columns)
        tpex_dealer = pd.DataFrame(columns=twse_dealer.columns)

    df_all = pd.concat([twse_w, tpex_w], ignore_index=True)
    df_dealer = pd.concat([twse_dealer, tpex_dealer], ignore_index=True).drop_duplicates(
        subset=["標的代號"]
    )
    warrant_codes = {
        str(c).strip() for c in df_all["標的代號"].dropna().unique() if str(c).strip()
    }

    df_enriched = enrich_greeks(df_all, trade_date_ad)

    df_w2s = build_warrant_to_stock_report(df_enriched, df_dealer)
    df_w2s_sig = filter_warrant_to_stock_signals(df_w2s)
    df_s2w = build_stock_to_warrant_report(df_enriched)
    df_s2w_top = filter_stock_to_warrant_top(df_s2w, df_w2s_sig)

    df_cal, df_rev = build_event_tracking_reports(
        base_dir, trade_date_ad, warrant_codes, df_w2s, df_w2s_sig
    )

    out_dir = get_output_dir(base_dir, trade_date_ad)
    xlsx_path = out_dir / f"XQ_權證盤後日報_{trade_date_ad}.xlsx"

    sheets = {
        "以權追股_精選訊號": df_w2s_sig,
        "以股追權_多空優選": df_s2w_top,
        "事件追蹤_行事曆事件": df_cal,
        "以權追股_每日排行": df_w2s,
        "以股追權_精選清單": df_s2w,
        "事件追蹤_營收爆發股": df_rev,
    }
    export_to_excel(xlsx_path, sheets)
    send_email_report(xlsx_path, trade_date_ad, df_w2s_sig, df_s2w_top, df_cal)

    # 若在 Colab 環境但未成功存進 MyDrive，自動觸發瀏覽器下載 Excel
    if "/content/drive/MyDrive" not in str(xlsx_path):
        try:
            from google.colab import files  # type: ignore

            files.download(str(xlsx_path))
        except Exception:
            pass

    print(f"\n=== 盤後日報產出完成 ({trade_date_ad}) ===")
    print(f"Excel 總表：{xlsx_path}")
    for sname, sdf in sheets.items():
        print(f"  - [{sname}]：{len(sdf)} 筆")
    if not df_s2w_top.empty:
        print("\n[以股追權_多空優選 前 10 筆預覽]")
        print(df_s2w_top.head(10).to_string(index=False))


if __name__ == "__main__":
    main()
