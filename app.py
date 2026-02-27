import itertools
import math
import os
from dataclasses import dataclass
from typing import Dict, List, Optional, Tuple

import numpy as np
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Profit Mix Optimizer", page_icon="📊", layout="wide")

DARK_CSS = '''
<style>
html, body, [class*="css"]  { direction: rtl; text-align: right; }
section.main > div { direction: rtl; }
.block-container { padding-top: 1.2rem; padding-bottom: 2rem; max-width: 1500px; }

/* dataframe dark */
[data-testid="stDataFrame"] { direction: rtl; }
[data-testid="stDataFrame"] * { direction: rtl; }
[data-testid="stDataFrame"] div[role="grid"]{
  background: #0f1115 !important;
  color: #e8eaf0 !important;
  border-radius: 14px !important;
  border: 1px solid rgba(255,255,255,0.08) !important;
}
[data-testid="stDataFrame"] div[role="columnheader"]{
  background: #131722 !important;
  color: #e8eaf0 !important;
  border-bottom: 1px solid rgba(255,255,255,0.10) !important;
}
[data-testid="stDataFrame"] div[role="gridcell"]{
  background: #0f1115 !important;
  color: #e8eaf0 !important;
  border-bottom: 1px solid rgba(255,255,255,0.06) !important;
}

/* KPI cards */
.kpiwrap{
  display: grid;
  grid-template-columns: repeat(3, minmax(220px, 1fr));
  gap: 14px;
  margin: 0.5rem 0 1rem 0;
}
.kpicard{
  background:#0f1115;
  border:1px solid rgba(255,255,255,0.08);
  border-radius:16px;
  padding:14px 16px;
}
.kpititle{ font-size:0.9rem; opacity:0.85; margin-bottom:6px; }
.kpivalue{ font-size:1.6rem; font-weight:800; }
.kpisub{ font-size:0.85rem; opacity:0.85; margin-top:6px; line-height:1.35; }

/* Buttons */
.stButton>button { border-radius: 14px; padding: 0.6rem 1rem; font-weight: 800; }

/* Slider mobile: keep tooltip more centered by using LTR internals */
div[data-testid="stSlider"] { direction: ltr; }
div[data-testid="stSlider"] * { direction: ltr; }
div[data-testid="stSlider"] label, div[data-testid="stSlider"] p, div[data-testid="stSlider"] span {
  direction: rtl !important;
  unicode-bidi: plaintext !important;
}
</style>
'''
st.markdown(DARK_CSS, unsafe_allow_html=True)

EXCEL_DEFAULT = "קרנות_השתלמות_חשיפות.xlsx"
AUTO_EXCLUDE_SHEET_KEYWORDS = []  # ביטול סינון אוטומטי לפי שם גיליון

# Internal fixed "no-questions" constraints (effectively disabled)
MAX_ILLIQ_INTERNAL = 10_000.0
MAX_FX_INTERNAL = 10_000.0

@dataclass(frozen=True)
class Fund:
    sheet: str
    name: str
    provider: str
    abroad: float
    equity: float
    fx: float
    illiquid: float
    sharpe: float
    stdev: float

def _find_excel_in_repo() -> Optional[str]:
    try:
        files = os.listdir(".")
    except Exception:
        return None
    candidates = [fn for fn in files if fn.lower().endswith(".xlsx")]
    if EXCEL_DEFAULT in candidates:
        return EXCEL_DEFAULT
    return candidates[0] if candidates else None

def _to_float(x) -> float:
    if x is None or (isinstance(x, float) and math.isnan(x)):
        return float("nan")
    if isinstance(x, (int, float, np.integer, np.floating)):
        return float(x)
    s = str(x).strip().replace(",", "")
    if s.endswith("%"):
        s = s[:-1].strip()
    try:
        return float(s)
    except Exception:
        return float("nan")

def _pct(x: float) -> float:
    if math.isnan(x):
        return float("nan")
    return x * 100.0 if 0.0 <= x <= 1.0 else x

def _provider_from_name(fund_name: str) -> str:
    return fund_name.split(" - ", 1)[0].strip() if " - " in fund_name else fund_name.strip()

def kpi_card(title: str, badge: str, score: float, abroad: float, equity: float, fx: float, illiq: float, sharpe: float, service: float) -> str:
    return (
        '<div class="kpicard">'
        f'<div class="kpititle">{title} · {badge}</div>'
        f'<div class="kpivalue">{score:.1f}</div>'
        '<div class="kpisub">'
        f'חו״ל {abroad:.1f}% · מניות {equity:.1f}% · מט״ח {fx:.1f}% · לא־סחיר {illiq:.1f}%<br/>'
        f'שארפ {sharpe:.2f} · שירות {service:.1f}'
        '</div></div>'
    )

@st.cache_data(show_spinner=False)
def load_funds_from_excel(file_bytes: bytes) -> tuple[List[Fund], dict]:
    """טוען מסלולים מתוך קובץ Excel.

    תומך בשני מבנים נפוצים:
    1) מבנה "ארוך" (גיליון = מסלול): שתי עמודות - "פרמטר" ו"ערך" (או דומה).
    2) מבנה "מטריצה" (מספר מסלולים באותו גיליון): עמודה ראשונה "פרמטר", וכל עמודה נוספת היא שם מסלול.

    מחזיר: (funds, report)
    """

    report = {
        "sheets_total": 0,
        "sheets_loaded": 0,
        "sheets_skipped": [],  # {sheet, reason}
        "funds_loaded": 0,
        "funds_skipped": [],   # {sheet, fund_name, reason}
    }

    xls = pd.ExcelFile(io.BytesIO(file_bytes))
    report["sheets_total"] = len(xls.sheet_names)

    def _norm(s: str) -> str:
        if s is None:
            return ""
        s = str(s).strip()
        s = s.replace('״', '"').replace('׳', "'")
        s = re.sub(r"\s+", " ", s)
        return s

    aliases = {
        "equity": ["סך חשיפה למניות", "חשיפה למניות", "מניות", "אחוז מניות"],
        "abroad": ["סך חשיפה לנכסים המושקעים בחו\"ל", "חשיפה לחו\"ל", "חו\"ל", "השקעות בחו\"ל"],
        "fx": ["חשיפה למט\"ח", "מט\"ח", "חשיפה למטבע חוץ", "מטבע חוץ"],
        "illiquid": ["נכסים לא סחירים", "לא סחיר", "חשיפה ללא-סחיר", "לא סחירים", "אלטרנטיבי"],
        "sharpe": ["מדד שארפ", "שארפ", "Sharpe", "sharpe"],
    }

    def find_row(param_series: pd.Series, keys: list[str]) -> int | None:
        vals = param_series.fillna("").astype(str).map(_norm)
        for idx, v in vals.items():
            for k in keys:
                if k and k in v:
                    return int(idx)
        return None

    def parse_value(v) -> float | None:
        if v is None or (isinstance(v, float) and pd.isna(v)):
            return None
        s = str(v).strip()
        if not s:
            return None
        s = s.replace('%', '').replace(',', '').strip()
        try:
            return float(s)
        except Exception:
            return None

    funds: list[Fund] = []

    for sheet in xls.sheet_names:
        try:
            df = pd.read_excel(xls, sheet_name=sheet)
        except Exception as e:
            report["sheets_skipped"].append({"sheet": sheet, "reason": f"לא ניתן לקרוא גיליון: {e}"})
            continue

        if df is None or df.empty:
            report["sheets_skipped"].append({"sheet": sheet, "reason": "גיליון ריק"})
            continue

        df.columns = [str(c).strip() for c in df.columns]

        # מצא עמודת פרמטר
        param_col = None
        for c in df.columns:
            if _norm(c).lower() in ("פרמטר", "parameter", "param"):
                param_col = c
                break
        if param_col is None:
            param_col = df.columns[0]

        param_series = df[param_col]

        # מטריצה: הרבה עמודות מסלול
        if len(df.columns) >= 3:
            value_cols = [c for c in df.columns if c != param_col]

            r_equity = find_row(param_series, aliases["equity"])
            r_abroad = find_row(param_series, aliases["abroad"])
            r_fx = find_row(param_series, aliases["fx"])
            r_ill = find_row(param_series, aliases["illiquid"])
            r_sh = find_row(param_series, aliases["sharpe"])

            missing = []
            if r_equity is None: missing.append("מניות")
            if r_abroad is None: missing.append("חו\"ל")
            if r_ill is None: missing.append("לא-סחיר")
            if r_sh is None: missing.append("שארפ")
            if missing:
                report["sheets_skipped"].append({"sheet": sheet, "reason": "חסרים שורות פרמטר: " + ", ".join(missing)})
                continue

            loaded_any = False
            for col in value_cols:
                fund_name = _norm(col)
                provider = _norm(fund_name.split(' ')[0]) if fund_name else _norm(sheet)

                equity = parse_value(df.loc[r_equity, col])
                abroad = parse_value(df.loc[r_abroad, col])
                illiq = parse_value(df.loc[r_ill, col])
                sharpe = parse_value(df.loc[r_sh, col])
                fx = parse_value(df.loc[r_fx, col]) if r_fx is not None else 0.0

                if any(v is None for v in (equity, abroad, illiq, sharpe)):
                    report["funds_skipped"].append({"sheet": sheet, "fund_name": fund_name, "reason": "חסרים ערכי חובה"})
                    continue

                funds.append(
                    Fund(
                        id=f"{sheet}::{fund_name}",
                        provider=provider,
                        fund_name=fund_name,
                        sheet_name=sheet,
                        equity_pct=float(equity),
                        abroad_pct=float(abroad),
                        fx_pct=float(fx) if fx is not None else 0.0,
                        illiquid_pct=float(illiq),
                        sharpe=float(sharpe),
                    )
                )
                loaded_any = True

            if loaded_any:
                report["sheets_loaded"] += 1
            else:
                report["sheets_skipped"].append({"sheet": sheet, "reason": "לא נמצאו עמודות עם ערכים תקינים"})
            continue

        # מבנה ארוך: גיליון=מסלול
        # מצא עמודת ערך
        value_col = None
        for c in df.columns:
            if c == param_col:
                continue
            if _norm(c).lower() in ("ערך", "value", "val"):
                value_col = c
                break
        if value_col is None:
            if len(df.columns) >= 2:
                value_col = df.columns[1]
            else:
                report["sheets_skipped"].append({"sheet": sheet, "reason": "אין עמודת ערך"})
                continue

        r_equity = find_row(param_series, aliases["equity"])
        r_abroad = find_row(param_series, aliases["abroad"])
        r_fx = find_row(param_series, aliases["fx"])
        r_ill = find_row(param_series, aliases["illiquid"])
        r_sh = find_row(param_series, aliases["sharpe"])

        missing = []
        if r_equity is None: missing.append("מניות")
        if r_abroad is None: missing.append("חו\"ל")
        if r_ill is None: missing.append("לא-סחיר")
        if r_sh is None: missing.append("שארפ")
        if missing:
            report["sheets_skipped"].append({"sheet": sheet, "reason": "חסרים שורות פרמטר: " + ", ".join(missing)})
            continue

        equity = parse_value(df.loc[r_equity, value_col])
        abroad = parse_value(df.loc[r_abroad, value_col])
        illiq = parse_value(df.loc[r_ill, value_col])
        sharpe = parse_value(df.loc[r_sh, value_col])
        fx = parse_value(df.loc[r_fx, value_col]) if r_fx is not None else 0.0

        if any(v is None for v in (equity, abroad, illiq, sharpe)):
            report["sheets_skipped"].append({"sheet": sheet, "reason": "חסרים ערכי חובה"})
            continue

        provider = _norm(sheet.split(' ')[0]) if sheet else ""
        fund_name = _norm(sheet)

        funds.append(
            Fund(
                id=f"{sheet}",
                provider=provider,
                fund_name=fund_name,
                sheet_name=sheet,
                equity_pct=float(equity),
                abroad_pct=float(abroad),
                fx_pct=float(fx) if fx is not None else 0.0,
                illiquid_pct=float(illiq),
                sharpe=float(sharpe),
            )
        )
        report["sheets_loaded"] += 1

    report["funds_loaded"] = len(funds)
    return funds, report

def score_mix(values: Dict[str, float], target: Dict[str, float], weights: Dict[str, float]) -> float:
    return (
        abs(values["abroad"] - target["abroad"]) * weights["abroad"]
        + abs(values["equity"] - target["equity"]) * weights["equity"]
        + abs(values["fx"] - target["fx"]) * weights["fx"]
        + abs(values["illiquid"] - target["illiquid"]) * weights["illiquid"]
    )

def service_mix(providers: List[str], w: List[float], service_scores: Dict[str, float], default_service: float) -> float:
    return sum(ww * float(service_scores.get(p, default_service)) for p, ww in zip(providers, w))

def mix1(f1: Fund) -> Dict[str, float]:
    return {"w":[1.0], "abroad":f1.abroad, "equity":f1.equity, "fx":f1.fx, "illiquid":f1.illiquid, "sharpe":f1.sharpe}

def mix2(f1: Fund, f2: Fund, w1: float) -> Dict[str, float]:
    w1 = float(np.clip(w1, 0.0, 1.0))
    w2 = 1.0 - w1
    return {
        "w": [w1, w2],
        "abroad": w1 * f1.abroad + w2 * f2.abroad,
        "equity": w1 * f1.equity + w2 * f2.equity,
        "fx": w1 * f1.fx + w2 * f2.fx,
        "illiquid": w1 * f1.illiquid + w2 * f2.illiquid,
        "sharpe": w1 * f1.sharpe + w2 * f2.sharpe,
    }

def mix3(f1: Fund, f2: Fund, f3: Fund, w1: float, w2: float) -> Dict[str, float]:
    w1 = float(np.clip(w1, 0.0, 1.0))
    w2 = float(np.clip(w2, 0.0, 1.0))
    w3 = 1.0 - w1 - w2
    if w3 < -1e-9:
        return {}
    w3 = float(np.clip(w3, 0.0, 1.0))
    return {
        "w": [w1, w2, w3],
        "abroad": w1 * f1.abroad + w2 * f2.abroad + w3 * f3.abroad,
        "equity": w1 * f1.equity + w2 * f2.equity + w3 * f3.equity,
        "fx": w1 * f1.fx + w2 * f2.fx + w3 * f3.fx,
        "illiquid": w1 * f1.illiquid + w2 * f2.illiquid + w3 * f3.illiquid,
        "sharpe": w1 * f1.sharpe + w2 * f2.sharpe + w3 * f3.sharpe,
    }

def advantage(rank: int, dev: float, sharpe: float, service: float) -> str:
    if rank == 1:
        return f"הכי קרוב ליעד (סטייה כוללת {dev:.1f})"
    if rank == 2:
        return f"שירות+שארפ חזקים (שירות {service:.1f}, שארפ {sharpe:.2f})"
    return f"שירות משוקלל הגבוה ביותר (שירות {service:.1f})"

def compute_alternatives(
    funds: List[Fund],
    target: Dict[str, float],
    weights: Dict[str, float],
    service_scores: Dict[str, float],
    default_service: float,
    service_weight_strong: float,
    sharpe_weight: float,
    require_same_provider_only: bool,
    mix_count: int,
) -> Tuple[pd.DataFrame, str]:
    if mix_count not in (1, 2, 3):
        return pd.DataFrame(), "mix_count חייב להיות 1/2/3"
    if len(funds) < mix_count:
        return pd.DataFrame(), "אין מספיק מסלולים אחרי הסינון."

    rows = []

    if mix_count == 1:
        for f1 in funds:
            m = mix1(f1)
            dev = score_mix(m, target, weights)
            svc = service_mix([f1.provider], m["w"], service_scores, default_service)
            metric = dev - sharpe_weight * m["sharpe"] - service_weight_strong * (svc / 100.0)
            rows.append({"funds":[f1], "w":m["w"], **{k:m[k] for k in ["abroad","equity","fx","illiquid","sharpe"]},
                         "service":svc, "deviation":dev, "metric":metric})

    elif mix_count == 2:
        grid = [i / 100.0 for i in range(0, 101)]
        for f1, f2 in itertools.combinations(funds, 2):
            if require_same_provider_only and f1.provider != f2.provider:
                continue

            best = None
            for w1 in grid:
                m = mix2(f1, f2, w1)

                # internal constraints disabled (but keep safe bounds)
                if m["illiquid"] > MAX_ILLIQ_INTERNAL or m["fx"] > MAX_FX_INTERNAL:
                    continue

                dev = score_mix(m, target, weights)
                svc = service_mix([f1.provider, f2.provider], m["w"], service_scores, default_service)
                metric = dev - sharpe_weight * m["sharpe"] - service_weight_strong * (svc / 100.0)

                if best is None or metric < best["metric"]:
                    best = {"funds":[f1,f2], "w":m["w"], **{k:m[k] for k in ["abroad","equity","fx","illiquid","sharpe"]},
                            "service":svc, "deviation":dev, "metric":metric}
            if best is not None:
                rows.append(best)

    else:
        step = 0.05
        w_vals = np.arange(0.0, 1.0 + 1e-9, step).round(2).tolist()
        for f1, f2, f3 in itertools.combinations(funds, 3):
            providers = [f1.provider, f2.provider, f3.provider]
            if require_same_provider_only and not (providers[0] == providers[1] == providers[2]):
                continue

            best = None
            for w1 in w_vals:
                for w2 in w_vals:
                    if w1 + w2 > 1.0 + 1e-9:
                        continue
                    m = mix3(f1, f2, f3, w1, w2)
                    if not m:
                        continue

                    if m["illiquid"] > MAX_ILLIQ_INTERNAL or m["fx"] > MAX_FX_INTERNAL:
                        continue

                    dev = score_mix(m, target, weights)
                    svc = service_mix(providers, m["w"], service_scores, default_service)
                    metric = dev - sharpe_weight * m["sharpe"] - service_weight_strong * (svc / 100.0)

                    if best is None or metric < best["metric"]:
                        best = {"funds":[f1,f2,f3], "w":m["w"], **{k:m[k] for k in ["abroad","equity","fx","illiquid","sharpe"]},
                                "service":svc, "deviation":dev, "metric":metric}
            if best is not None:
                rows.append(best)

    if not rows:
        return pd.DataFrame(), "לא נמצאו פתרונות."

    cand = pd.DataFrame(rows).sort_values("metric", ascending=True).reset_index(drop=True)

    chosen = []
    used_provider_sets = []
    used_funds = set()

    for _, r in cand.iterrows():
        funds_list: List[Fund] = r["funds"]
        providers_set = tuple(sorted({f.provider for f in funds_list}))
        funds_names_set = tuple(sorted({f.name for f in funds_list}))

        # avoid repeating exact funds across alternatives
        if any(fn in used_funds for fn in funds_names_set):
            continue

        # if not forcing same-provider-only, try to diversify providers between alternatives
        if not require_same_provider_only:
            if any(set(prev) & set(providers_set) for prev in used_provider_sets):
                continue

        chosen.append(r)
        used_provider_sets.append(providers_set)
        for fn in funds_names_set:
            used_funds.add(fn)

        if len(chosen) == 3:
            break

    if not chosen:
        chosen = [cand.iloc[i] for i in range(min(3, len(cand)))]

    out_rows = []
    for i, r in enumerate(chosen, start=1):
        funds_list: List[Fund] = r["funds"]
        w_list: List[float] = r["w"]

        row = {
            "חלופה": f"חלופה #{i}",
            "סטייה מהיעד (Score)": float(r["deviation"]),
            "חו״ל (%)": float(r["abroad"]),
            "מניות (%)": float(r["equity"]),
            "מט״ח (%)": float(r["fx"]),
            "לא־סחיר (%)": float(r["illiquid"]),
            "שארפ משוקלל": float(r["sharpe"]),
            "ציון שירות": float(r["service"]),
            "יתרון": advantage(i, float(r["deviation"]), float(r["sharpe"]), float(r["service"])),
        }

        for j, (f, w) in enumerate(zip(funds_list, w_list), start=1):
            row[f"מסלול #{j}"] = f.name
            row[f"משקל #{j}"] = f"{w*100:.1f}%"
            row[f"מנהל #{j}"] = f.provider
            row[f"גיליון #{j}"] = f.sheet

        # ensure columns exist even if fewer tracks
        for jj in range(len(funds_list)+1, 4):
            row[f"מסלול #{jj}"] = ""
            row[f"משקל #{jj}"] = ""
            row[f"מנהל #{jj}"] = ""
            row[f"גיליון #{jj}"] = ""

        out_rows.append(row)

    return pd.DataFrame(out_rows), ""


st.title("Profit Mix Optimizer")
st.caption("מחשב 3 חלופות לשילוב בין 1/2/3 מסלולי השקעה, עם דגש חזק על איכות שירות + עמידה ביעדים.")

with st.sidebar:
    st.markdown("### הגדרות")
    if st.button("איפוס הגדרות", use_container_width=True):
        for k in list(st.session_state.keys()):
            del st.session_state[k]
        st.rerun()
    st.divider()
    uploaded = st.file_uploader("העלה Excel (אופציונלי)", type=["xlsx"])
    st.caption("אם לא תעלה — האפליקציה משתמשת בקובץ שבאותה תיקייה בריפו.")

excel_path = uploaded if uploaded is not None else _find_excel_in_repo()
if excel_path is None:
    st.error("לא נמצא קובץ Excel. העלה ‎.xlsx‎ או הוסף אותו לריפו.")
    st.stop()

tabs = st.tabs(["הגדרות יעד", "תוצאות (3 חלופות)", "פירוט / שקיפות"])

with tabs[0]:
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        target_abroad = st.slider("יעד חו״ל (%)", 0, 100, 60)
    with c2:
        target_equity = st.slider("יעד מניות (%)", 0, 100, 40)
    with c3:
        target_fx = st.slider("יעד מט״ח (%)", 0, 100, 50)
    with c4:
        target_ill = st.slider("יעד לא־סחיר (%)", 0, 40, 10)

    st.markdown("#### מספר מסלולים בשילוב")
    mix_count = st.radio("שילוב של", options=[1, 2, 3], horizontal=True, format_func=lambda x: f"{x} מסלולים")

    st.markdown("#### משקולות ליעדים (כמה חשוב להתקרב)")
    w1, w2, w3, w4 = st.columns(4)
    with w1:
        w_abroad = st.slider("חשיבות חו״ל", 0.0, 3.0, 1.0, 0.1)
    with w2:
        w_equity = st.slider("חשיבות מניות", 0.0, 3.0, 1.0, 0.1)
    with w3:
        w_fx = st.slider("חשיבות מט״ח", 0.0, 3.0, 1.0, 0.1)
    with w4:
        w_ill = st.slider("חשיבות לא־סחיר", 0.0, 3.0, 1.0, 0.1)

    st.markdown("#### שארפ + שירות (שירות תמיד מקבל משקל גדול)")
    s1, s2 = st.columns(2)
    with s1:
        sharpe_weight = st.slider("משקל לשארפ", 0.0, 5.0, 1.0, 0.1)
    with s2:
        service_weight_strong = st.slider("משקל לשירות", 0.0, 8.0, 4.0, 0.1)

    st.markdown("#### אפשרויות נוספות")
    o1, o2 = st.columns(2)
    with o1:
        require_same_provider_only = st.toggle("חייב שילובים רק מאותו גוף מנהל", value=False)
    with o2:
        default_service = st.slider("ברירת מחדל לציון שירות (אם לא הוגדר)", 0, 100, 70)

    st.markdown("#### ציוני שירות")
    svc_csv = st.file_uploader("CSV ציוני שירות (provider, score)", type=["csv"])
    service_scores: Dict[str, float] = {}
    if svc_csv is not None:
        try:
            svc_df = pd.read_csv(svc_csv)
            for _, rr in svc_df.iterrows():
                p = str(rr.get("provider", "")).strip()
                sc = _to_float(rr.get("score", float("nan")))
                if p and not math.isnan(sc):
                    service_scores[p] = float(sc)
            st.success(f"נטענו ציוני שירות ל-{len(service_scores)} מנהלים.")
        except Exception as e:
            st.error(f"לא הצלחתי לקרוא CSV: {e}")

    st.info("המערכת תומכת גם בקובץ מטריצה (פרמטרים בשורות ומסלולים בעמודות) וגם בקובץ גיליון-למסלול.")

    st.session_state["TARGET"] = {"abroad": float(target_abroad), "equity": float(target_equity), "fx": float(target_fx), "illiquid": float(target_ill)}
    st.session_state["WEIGHTS"] = {"abroad": float(w_abroad), "equity": float(w_equity), "fx": float(w_fx), "illiquid": float(w_ill)}
    st.session_state["sharpe_weight"] = float(sharpe_weight)
    st.session_state["service_weight_strong"] = float(service_weight_strong)
    st.session_state["require_same_provider_only"] = bool(require_same_provider_only)
    st.session_state["mix_count"] = int(mix_count)
    st.session_state["service_scores"] = service_scores
    st.session_state["default_service"] = float(default_service)

    # ✅ explicit calculate button (was missing)
    if st.button("חשב", use_container_width=True, type="primary"):
        st.session_state["RUN_CALC"] = True
        st.session_state["LAST_RUN_ID"] = st.session_state.get("LAST_RUN_ID", 0) + 1
        st.success("עודכן ✔️ עבור לטאב 'תוצאות'")
        st.rerun()

    if "RUN_CALC" not in st.session_state:
        st.session_state["RUN_CALC"] = False

with tabs[1]:
    st.subheader("תוצאות (3 חלופות)")

    if not st.session_state.get("RUN_CALC", False):
        st.info("לחץ על 'חשב' בטאב 'הגדרות יעד' כדי להציג תוצאות.")
        st.stop()

    funds, excel_report = load_funds_from_excel(excel_bytes)
    st.session_state["TRANSPARENCY"]["excel_report"] = excel_report
    if len(funds) < 1:
        st.warning("לא נמצאו מסלולים תקינים בקובץ (ראה בטאב 'שקיפות' פירוט לגבי גיליונות/עמודות שנדחו).")
        st.stop()

    out, err = compute_alternatives(
        funds=funds,
        target=st.session_state["TARGET"],
        weights=st.session_state["WEIGHTS"],
        service_scores=st.session_state.get("service_scores", {}),
        default_service=st.session_state.get("default_service", 70.0),
        service_weight_strong=st.session_state["service_weight_strong"],
        sharpe_weight=st.session_state["sharpe_weight"],
        require_same_provider_only=st.session_state["require_same_provider_only"],
        mix_count=st.session_state["mix_count"],
    )

    if err:
        st.warning(err)
        st.stop()

    cards = []
    for i in range(min(3, len(out))):
        r = out.iloc[i]
        badge = "קרוב ביותר" if i == 0 else ("חלופה חזקה" if i == 1 else "חלופת שירות")
        cards.append(kpi_card(
            title=r["חלופה"],
            badge=badge,
            score=float(r["סטייה מהיעד (Score)"]),
            abroad=float(r["חו״ל (%)"]),
            equity=float(r["מניות (%)"]),
            fx=float(r["מט״ח (%)"]),
            illiq=float(r["לא־סחיר (%)"]),
            sharpe=float(r["שארפ משוקלל"]),
            service=float(r["ציון שירות"]),
        ))
    st.markdown('<div class="kpiwrap">' + "".join(cards) + "</div>", unsafe_allow_html=True)

    df = out.copy()
    for col in ["חו״ל (%)", "מניות (%)", "מט״ח (%)", "לא־סחיר (%)"]:
        df[col] = df[col].map(lambda x: f"{float(x):.1f}%")
    df["שארפ משוקלל"] = df["שארפ משוקלל"].map(lambda x: f"{float(x):.2f}")
    df["ציון שירות"] = df["ציון שירות"].map(lambda x: f"{float(x):.1f}")
    df["סטייה מהיעד (Score)"] = df["סטייה מהיעד (Score)"].map(lambda x: f"{float(x):.1f}")

    column_config = {
        "מסלול #1": st.column_config.TextColumn(width="large"),
        "מסלול #2": st.column_config.TextColumn(width="large"),
        "מסלול #3": st.column_config.TextColumn(width="large"),
        "יתרון": st.column_config.TextColumn(width="large"),
    }
    st.dataframe(df, use_container_width=True, hide_index=True, column_config=column_config)

with tabs[2]:
    st.subheader("פירוט חישוב / שקיפות")

    with st.expander("פירוט טעינת נתונים", expanded=True):
        rep = st.session_state.get("TRANSPARENCY", {}).get("excel_report")
        if rep:
            c1, c2, c3 = st.columns(3)
            c1.metric("גיליונות בקובץ", rep.get("sheets_total", 0))
            c2.metric("גיליונות שנקראו", rep.get("sheets_loaded", 0))
            c3.metric("מסלולים שנטענו", rep.get("funds_loaded", 0))

            skipped = rep.get("sheets_skipped") or []
            if skipped:
                st.markdown("### גיליונות שלא נטענו")
                st.dataframe(pd.DataFrame(skipped), use_container_width=True, hide_index=True)

            fsk = rep.get("funds_skipped") or []
            if fsk:
                st.markdown("### מסלולים שנדחו בתוך גיליונות")
                st.dataframe(pd.DataFrame(fsk).head(300), use_container_width=True, hide_index=True)
        else:
            st.info("העלה קובץ Excel כדי לראות פירוט טעינה.")

    with st.expander("פירוט חישוב", expanded=False):
        dbg = st.session_state.get("TRANSPARENCY", {}).get("debug_rows")
        if dbg is not None:
            st.dataframe(dbg, use_container_width=True, hide_index=True)
        else:
            st.info("לא בוצע עדיין חישוב.")
