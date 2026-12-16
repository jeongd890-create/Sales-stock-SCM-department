import base64
import io
import json
import os
import re
import zlib
from datetime import date, timedelta
import altair as alt
import openpyxl
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="통합재고현황",
    page_icon="📦",
    layout="wide",
)

st.markdown(
    """
    <style>
    .block-container { padding-top: 1.1rem; padding-bottom: 2rem; }
    div[data-testid="stMetric"] {
        background-color: #f8fafc;
        border: 1px solid #e2e8f0;
        padding: 12px 16px;
        border-radius: 10px;
    }
    .section-title {
        font-size: 1.15rem;
        font-weight: 700;
        color: #1e293b;
        margin-top: 1rem;
        margin-bottom: 0.5rem;
        border-left: 4px solid #2563eb;
        padding-left: 10px;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

DEFAULT_MASTER_FILE = "브랜드_제품코드_마스터.xlsx"
FALLBACK_MASTER_FILE = "통합 문서1.xlsx"
EMBEDDED_SALES_REPORT_B64 = """
eNrNvVtzHceVJvpXKqwIDWgV5MpbXR7OAwgQoBsAhSA4lnwm5sHjVqgdx7IjPI4YzxttwQp2E25xbNKiZFCmwrJFTavDlEx1U6ep
6B/jN+6N6L9wcmXV3pWXlVVZmQXNeWjPSCL3WpW5ct3Xt/7Lf/nG8y9vPv/8q+V7J9/Iv7Gx/MOzS8t37ywfPFk8vbv406fLr+6e
/+rZ4uEt+W+Wv7wv/8jhlaYoKdna3ZH/sLx3cv7zTxcnHy3/4aPs/J1PF49/tfzd6fL2WbZx7fX/ke28/t9/8MaPMlpQeinbYOXy
g19e+kZe5VTQ/Bvy35abhGyy4hs5qUVZv8z/ax7BTqHYOaxsdhb/+xH8qX/4aPn5/ez87uniD/DPi9+cEVEcHmQblK/Z4cJkh1aM
vUziudk+PnIO51fPzv/xvfN/eJot374LrPzyfib//fnp77Pz00fLL+9nG5KvFUeE2QfE6qJ5WUSx1BSCkoMbcECLP30luWqPJTu/
/eT89mN5INny3z5d/P7TTP41+KcXeJ1t/I8f/PTvsmsvb/3t3/5EcsTzurIYKhgVL7MEhgo6wNCXzxYPnmXZJohOtnH0Svbt4+P/
fEVyQvN6dTRFqTiphChfbiIZkZe190ot/+H83v3F7Y8k0cVfnmTP//Jw+e8Pl398nJ3//Mni4eny43vZ8v5HS8nSBqFwSdnG/nVg
jkiWyrwm1uEIwV4uU86Gwdl8/NHy4593R7G4+/T508fuefC8JOZ5EEJJHXsghFJy9eiGOpCn8iYWnz+Er17862N5M/IVnci/uPjz
0+W7Jxn8xJf3QbzhD/zp0/N/vL/87ZMMflZKuTomEOWysN5W3ZQv1xHc7XeHc7jNbMFBTqqVYlBCQFweFMt5bXJSMc5fLuIFZ2vb
VYFSXOTf+O2T5T35D+/dlX8FDsPQjC+wMtt4dev4akYYKKJsMzvcOsqWt+7LE5PE5KlvrB9e6XBdSkVZpOgBMaoHQGfKs3z4O+cQ
ec5KS9TLgqUo7t2dErMjHz/SNeb9T5cPni5/d2f9+q5deVVZFXl2y7c+Wv79nZ/BUTG+4q1QvMlbitRQirWj48shWnzx+O7i7t3u
ckVRvPlDxQuzVQKpkgzcdeoYuF/dXXx8Sz49kDn5NNWL/LePFp/DI83gz/3pWcYlP5myvPAYGTFPiDU00s51wsRGdTjda6XIEfLM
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
"""
SALES_REPORT_MONTHS_SPAN = 21


def _build_sales_report_from_local_files() -> pd.DataFrame | None:
    sr_file = "2627 판매 세일즈리포트.xlsx"
    out_file = "일일출고 현황.xlsx"
    if not os.path.exists(sr_file):
        return None
    sr_local = pd.read_excel(sr_file, sheet_name="2627 판매 이력", engine="openpyxl")
    sr_local["Customer_clean"] = sr_local["Customer"].fillna("").astype(str).str.replace("\xa0", " ", regex=False).str.strip()
    sr_local["담당자_clean"] = sr_local["담당자"].fillna("").astype(str).str.replace("\xa0", " ", regex=False).str.strip()
    sr_local["제품코드_clean"] = sr_local["제품코드"].fillna("").astype(str).str.strip()
    sr_local["제품명_clean"] = sr_local["제품명"].fillna("").astype(str).str.replace("\xa0", " ", regex=False).str.strip()
    sr_local["수량_num"] = pd.to_numeric(sr_local["수량"], errors="coerce").fillna(0.0)
    sr_local = sr_local[
        (sr_local["Customer_clean"] != "") & (sr_local["Customer_clean"].str.lower() != "nan")
        & (sr_local["담당자_clean"] != "") & (sr_local["담당자_clean"].str.lower() != "nan")
        & (sr_local["제품코드_clean"] != "") & (sr_local["제품코드_clean"].str.lower() != "nan")
    ].copy()

    j_kw = ("태산글로벌", "디에이치", "야긴통상", "여민생활건강", "위너스")
    def _is_j(cn: str) -> bool:
        n = str(cn or "").replace(" ", "").lower()
        return any(k in n for k in j_kw)

    sr_local.loc[sr_local["Customer_clean"].apply(_is_j), "담당자_clean"] = "조환필"
    sr_local = sr_local[sr_local["담당자_clean"] != "마케팅"].copy()

    agg_local = (
        sr_local.groupby(["담당자_clean", "Customer_clean", "제품코드_clean"], as_index=False)
        .agg(제품명=("제품명_clean", "first"), 출고건수=("제품코드_clean", "count"), 누적출고수량=("수량_num", "sum"))
        .sort_values(by=["담당자_clean", "Customer_clean", "누적출고수량", "제품코드_clean"], ascending=[True, True, False, True])
        .reset_index(drop=True)
    )
    agg_local["마지막출고일"] = "-"
    agg_local["전체월평균출고"] = 0.0

    if os.path.exists(out_file):
        o1 = pd.read_excel(out_file, sheet_name="2526 일일출고", engine="openpyxl")
        o2 = pd.read_excel(out_file, sheet_name="2627 일일출고", engine="openpyxl")
        o_all = pd.concat([o1, o2], ignore_index=True)
        o_all["Customer_clean"] = o_all["Customer"].fillna("").astype(str).str.replace("\xa0", " ", regex=False).str.strip()
        o_all["담당자_clean"] = o_all["담당자"].fillna("").astype(str).str.replace("\xa0", " ", regex=False).str.strip()
        o_all["제품코드_clean"] = o_all["제품코드"].fillna("").astype(str).str.strip()
        o_all["수량_num"] = pd.to_numeric(o_all["수량"], errors="coerce").fillna(0.0)
        o_all["dt"] = pd.to_datetime(o_all["Date"], errors="coerce")
        o_all.loc[o_all["Customer_clean"].apply(_is_j), "담당자_clean"] = "조환필"
        o_all = o_all[o_all["담당자_clean"] != "마케팅"].copy()
        v_ship = o_all[(o_all["수량_num"] > 0) & (o_all["dt"].notna())].copy()
        if not v_ship.empty:
            m_min, m_max = v_ship["dt"].min(), v_ship["dt"].max()
            m_span = max((m_max.year - m_min.year) * 12 + (m_max.month - m_min.month) + 1, 1)
            c_last = v_ship.groupby(["Customer_clean", "제품코드_clean"], as_index=False).agg(cust_last_dt=("dt", "max"))
            c_last["cust_last_str"] = c_last["cust_last_dt"].dt.strftime("%Y-%m-%d")
            s_stat = v_ship.groupby("제품코드_clean", as_index=False).agg(sku_last_dt=("dt", "max"), sku_qty=("수량_num", "sum"))
            s_stat["sku_last_str"] = s_stat["sku_last_dt"].dt.strftime("%Y-%m-%d")
            s_stat["sku_m_avg"] = (s_stat["sku_qty"] / float(m_span)).round(1)
            agg_local = agg_local.merge(c_last[["Customer_clean", "제품코드_clean", "cust_last_str"]], on=["Customer_clean", "제품코드_clean"], how="left")
            agg_local = agg_local.merge(s_stat[["제품코드_clean", "sku_last_str", "sku_m_avg"]], on="제품코드_clean", how="left")
            agg_local["마지막출고일"] = agg_local["cust_last_str"].fillna(agg_local["sku_last_str"]).fillna("-")
            agg_local["전체월평균출고"] = agg_local["sku_m_avg"].fillna(0.0)

    return agg_local.rename(columns={"담당자_clean": "담당자", "Customer_clean": "Customer", "제품코드_clean": "제품코드"})[
        ["담당자", "Customer", "제품코드", "제품명", "출고건수", "누적출고수량", "마지막출고일", "전체월평균출고"]
    ]


@st.cache_data(show_spinner=False)
def get_embedded_sales_report_df() -> pd.DataFrame:
    cols = ["담당자", "Customer", "제품코드", "제품명", "출고건수", "누적출고수량", "마지막출고일", "전체월평균출고"]
    try:
        cleaned_b64 = re.sub(r"[^A-Za-z0-9+/=]", "", EMBEDDED_SALES_REPORT_B64 or "")
        if cleaned_b64:
            raw_bytes = zlib.decompress(base64.b64decode(cleaned_b64))
            rows = json.loads(raw_bytes.decode("utf-8"))
            if isinstance(rows, list) and len(rows) > 0:
                return pd.DataFrame(rows, columns=cols)
    except Exception:
        pass
    local_df = _build_sales_report_from_local_files()
    if local_df is not None and not local_df.empty:
        return local_df
    return pd.DataFrame(columns=cols)


NEW_SKU_TEMPLATE_FILE = "신규_제품코드_등록양식.xlsx"

EXCLUDED_KEYWORDS = ("겔", "베르가못", "플라스타", "플라스마")
GIFT_KEYWORDS = ("증정용", "증정", "사은품", "기프트", "gift", "샘플", "sample", "견본")

FORCE_LIPCARE_CODES = {"ME90521DME", "ME90521WC4", "ME90521WC5", "LIPCARE0006", "ME00521PLD"}
FORCE_LIPCARE_SET_CODES = {"LIPCARE0006", "ME00521PLD"}
FORCE_SPRAY_COOL_CODES = {"ME00421200", "ME00421301"}
FORCE_ROLLON_HOT_CODES = {"ME80421DTD", "ME80421DR2"}

LOTION_CODE_MIGRATION = {
    "ME90421075": "ME90421001",
    "ME90421100": "ME90421002",
    "ME90421450": "ME90421003",
}


def map_lotion_code(code: str) -> str:
    c = str(code or "").strip()
    if c in LOTION_CODE_MIGRATION:
        return LOTION_CODE_MIGRATION[c]
    if c.startswith("ME") and len(c) >= 6:
        if c.endswith("1075"):
            return c[:-4] + "1001"
        if c.endswith("1100"):
            return c[:-4] + "1002"
        if c.endswith("1450"):
            return c[:-4] + "1003"
    return c


def _shift_years_safe(dt_obj: date, years_delta: int) -> date:
    target_year = dt_obj.year + years_delta
    try:
        return dt_obj.replace(year=target_year)
    except ValueError:
        return dt_obj.replace(year=target_year, month=2, day=28)


def calc_three_year_expiry_from_mfg(mfg_val, shelf_life_years: int = 3) -> date | None:
    """제조일 기준 3년 만기일 계산 (예: 2026-09-02 -> 2029-09-01)."""
    mfg_ts = pd.to_datetime(mfg_val, errors="coerce")
    if pd.isna(mfg_ts) or mfg_ts.year < 1950:
        return None
    mfg_d = mfg_ts.date()
    return _shift_years_safe(mfg_d, int(shelf_life_years)) - timedelta(days=1)


def evaluate_shelf_life(
    mfg_val,
    exp_val,
    brand_name: str = "",
    ref_date: date | None = None,
    shelf_life_years: int = 3,
) -> dict:
    b_clean = str(brand_name or "").strip()
    if b_clean in {"부자재", "사은품"}:
        return {
            "잔여일수": None,
            "총수명일수": None,
            "잔여비율(%)": None,
            "유효일자_관리구분": "제외(부자재/사은품)",
            "유효일자_관리대상": False,
        }

    today_d = ref_date or date.today()
    if str(exp_val or "").strip().startswith("1899-12-29"):
        return {
            "잔여일수": "X",
            "총수명일수": None,
            "잔여비율(%)": None,
            "유효일자_관리구분": "일자미기재",
            "유효일자_관리대상": False,
        }
    exp_ts = pd.to_datetime(exp_val, errors="coerce")
    if pd.isna(exp_ts):
        return {
            "잔여일수": None,
            "총수명일수": None,
            "잔여비율(%)": None,
            "유효일자_관리구분": "일자미기재",
            "유효일자_관리대상": False,
        }

    exp_d = exp_ts.date()
    mfg_ts = pd.to_datetime(mfg_val, errors="coerce")
    has_valid_mfg = pd.notna(mfg_ts) and mfg_ts.year >= 1950

    calc_exp_d = calc_three_year_expiry_from_mfg(mfg_val, shelf_life_years=shelf_life_years) if has_valid_mfg else None
    if calc_exp_d is not None:
        exp_d = calc_exp_d
        mfg_d = mfg_ts.date()
    elif pd.notna(exp_ts):
        exp_d = exp_ts.date()
        mfg_d = _shift_years_safe(exp_d, -int(shelf_life_years))
    else:
        return {
            "잔여일수": None,
            "총수명일수": None,
            "잔여비율(%)": None,
            "유효일자_관리구분": "일자미기재",
            "유효일자_관리대상": False,
        }

    total_days = max((exp_d - mfg_d).days, 1)
    rem_days = (exp_d - today_d).days
    rem_ratio_pct = round((rem_days / float(total_days)) * 100.0, 1)

    if rem_days < 0:
        status_label, is_manage = "유효일자 만료", True
    elif rem_ratio_pct < 50.0:
        status_label, is_manage = "유효일자 관리 필요", True
    else:
        status_label, is_manage = "정상(50% 이상)", False

    return {
        "잔여일수": int(rem_days),
        "총수명일수": int(total_days),
        "잔여비율(%)": rem_ratio_pct,
        "유효일자_관리구분": status_label,
        "유효일자_관리대상": is_manage,
    }


PORTFOLIO_OPTIONS = {
    "Lotion": ["75ml", "100ml", "450ml", "미분류(확인필요)"],
    "Spray": ["쿨", "딥앤쿨", "익스트림", "미분류(확인필요)"],
    "HADALABO": ["고쿠쥰", "프리미엄", "탄력", "시로쥰", "키와미즈", "타마고하다", "미분류(확인필요)"],
    "Roll on Lotion": ["핫", "쿨", "핫&쿨 번들", "미분류(확인필요)"],
    "Hand": ["리치네일", "리치네일 리페어코트", "기획세트", "미분류(확인필요)"],
    "Melano": ["엔자임페이스 워시", "안티스팟 화이트닝에센스", "미분류(확인필요)"],
    "Acnes": ["다이소 출고 제품", "스킨케어", "클렌징", "스팟패치", "바디케어", "포 맨", "더마 스킨케어", "미분류(확인필요)"],
    "Lipcare": ["Lipcare 세트", "립아이스 프루티", "딥 모이스트", "매직컬러 / 틴티드컬러 라인", "메디케이티드", "소프트립스", "미분류(확인필요)"],
}

BRAND_CHOICES = [
    "Acnes",
    "Lipcare",
    "HADALABO",
    "Lotion",
    "Spray",
    "Roll on Lotion",
    "Melano",
    "Hand",
    "Hot&Cool",
    "단종 예상 재고",
    "부자재",
    "사은품",
    "미분류",
]


def normalize_brand_name(val: str) -> str:
    s = str(val or "").strip()
    mapping = {
        "ACNES": "Acnes",
        "acnes": "Acnes",
        "MELANO": "Melano",
        "melano": "Melano",
        "hadalabo": "HADALABO",
        "Hadalabo": "HADALABO",
        "lipcare": "Lipcare",
        "LIPCARE": "Lipcare",
        "다이소아크네스": "Acnes",
        "다이소-아크네스": "Acnes",
        "0": "미분류",
        "nan": "미분류",
        "": "미분류",
    }
    return mapping.get(s, s)


@st.cache_data(show_spinner=False)
def load_default_master(
    primary_path: str = DEFAULT_MASTER_FILE, fallback_path: str = FALLBACK_MASTER_FILE
) -> pd.DataFrame:
    target_path = (
        primary_path
        if os.path.exists(primary_path)
        else (fallback_path if os.path.exists(fallback_path) else None)
    )
    if target_path is None:
        return pd.DataFrame(columns=["제품코드", "브랜드", "제품군"])
    df = pd.read_excel(target_path, sheet_name=0, engine="openpyxl")
    df.columns = [str(c).strip() for c in df.columns]
    for col in ["제품코드", "브랜드", "제품군"]:
        if col not in df.columns:
            df[col] = ""
    df["제품코드"] = df["제품코드"].astype(str).str.strip()
    df["브랜드"] = df["브랜드"].apply(normalize_brand_name)
    df["제품군"] = df["제품군"].astype(str).str.strip()
    df = df[df["제품코드"].notna() & (df["제품코드"] != "") & (df["제품코드"] != "nan")]
    df = df.drop_duplicates(subset=["제품코드"], keep="first").reset_index(drop=True)
    return df[["제품코드", "브랜드", "제품군"]]


def _find_col_index(row1: list, row2: list, target_name: str, fallback_idx: int) -> int:
    for idx, val in enumerate(row1):
        if val is not None and str(val).strip() == target_name:
            return idx
    for idx, val in enumerate(row2):
        if val is not None and str(val).strip() == target_name:
            return idx
    return fallback_idx


@st.cache_data(show_spinner=False)
def parse_warehouse_bytes(file_bytes: bytes, file_name: str) -> tuple[pd.DataFrame, dict]:
    fname = (file_name or "").lower()

    if fname.endswith(".csv"):
        df = pd.read_csv(io.BytesIO(file_bytes))
        df.columns = [str(c).strip() for c in df.columns]
        qty_col = "정상수량_환산" if "정상수량_환산" in df.columns else ("환산" if "환산" in df.columns else None)
        box_col = next((c for c in df.columns if "입수량" in c and "BOX" in c.upper()), None)
        out = pd.DataFrame(
            {
                "센터": df["센터"].fillna("-").astype(str).str.strip() if "센터" in df.columns else "-",
                "셀": df["셀"].fillna("-").astype(str).str.strip() if "셀" in df.columns else "-",
                "상품": df["상품"].astype(str).str.strip() if "상품" in df.columns else "",
                "상품명": df["상품명"].fillna("").astype(str).str.strip() if "상품명" in df.columns else "",
                "화주LOT": df["화주LOT"].fillna("-").astype(str).str.strip() if "화주LOT" in df.columns else "-",
                "제조일자_raw": df["제조일자"] if "제조일자" in df.columns else None,
                "유효일자_raw": df["유효일자"] if "유효일자" in df.columns else None,
                "입수량(BOX)": pd.to_numeric(df[box_col], errors="coerce").fillna(0) if box_col else 0,
                "정상환산": pd.to_numeric(df[qty_col], errors="coerce").fillna(0.0) if qty_col else 0.0,
                "불량환산": pd.to_numeric(df["불량수량_환산"], errors="coerce").fillna(0.0)
                if "불량수량_환산" in df.columns
                else 0.0,
                "합계수량_raw": pd.to_numeric(df["합계수량"], errors="coerce") if "합계수량" in df.columns else None,
            }
        )
        raw_total_rows = len(out)
        source_label = "CSV 재고파일"
    else:
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
        sheet_names = wb.sheetnames
        sheet_name = (
            "재고파일" if "재고파일" in sheet_names else ("sheet1" if "sheet1" in sheet_names else sheet_names[0])
        )
        ws = wb[sheet_name]
        rows = list(ws.iter_rows(values_only=True))
        wb.close()

        if len(rows) < 2:
            raise ValueError(f"'{sheet_name}' 시트에 데이터가 없습니다.")

        row1 = rows[0]
        row2 = rows[1]

        idx_seq = _find_col_index(row1, row2, "순번", 0)
        idx_center = _find_col_index(row1, row2, "센터", 1)
        idx_cell = _find_col_index(row1, row2, "셀", 2)
        idx_prod = _find_col_index(row1, row2, "상품", 3)
        idx_name = _find_col_index(row1, row2, "상품명", 4)
        idx_lot = _find_col_index(row1, row2, "화주LOT", 6)
        idx_mfg = _find_col_index(row1, row2, "제조일자", 12)
        idx_exp = _find_col_index(row1, row2, "유효일자", 13)
        idx_box_qty = _find_col_index(row1, row2, "입수량(BOX)", 17)
        idx_total = _find_col_index(row1, row2, "합계수량", 31)

        idx_norm_conv = 27
        for idx, r1_val in enumerate(row1):
            if r1_val is not None and "정상수량" in str(r1_val).strip():
                for off in range(4):
                    c_pos = idx + off
                    if c_pos < len(row2) and row2[c_pos] is not None and "환산" in str(row2[c_pos]).strip():
                        idx_norm_conv = c_pos
                        break
                break

        idx_bad_conv = 30
        for idx, r1_val in enumerate(row1):
            if r1_val is not None and "불량수량" in str(r1_val).strip():
                for off in range(4):
                    c_pos = idx + off
                    if c_pos < len(row2) and row2[c_pos] is not None and "환산" in str(row2[c_pos]).strip():
                        idx_bad_conv = c_pos
                        break
                break

        has_sub_header = any(
            v is not None and str(v).strip() in {"BOX", "EA", "환산", "창고", "LOCATION"} for v in row2
        )
        start_idx = 2 if has_sub_header else 1

        records = []
        for r in rows[start_idx:]:
            if not r:
                continue
            seq_v = r[idx_seq] if idx_seq < len(r) else None
            prod_v = r[idx_prod] if idx_prod < len(r) else None
            if seq_v is None and (prod_v is None or str(prod_v).strip() == ""):
                continue
            p_str = str(prod_v or "").strip()
            if not p_str or p_str.lower() == "nan":
                continue

            records.append(
                {
                    "센터": str(r[idx_center] or "-").strip() if idx_center < len(r) else "-",
                    "셀": str(r[idx_cell] or "-").strip() if idx_cell < len(r) else "-",
                    "상품": p_str,
                    "상품명": str(r[idx_name] or "").strip() if idx_name < len(r) else "",
                    "화주LOT": str(r[idx_lot] or "-").strip() if idx_lot < len(r) else "-",
                    "제조일자_raw": r[idx_mfg] if idx_mfg < len(r) else None,
                    "유효일자_raw": r[idx_exp] if idx_exp < len(r) else None,
                    "입수량(BOX)": r[idx_box_qty] if idx_box_qty < len(r) else 0,
                    "정상환산": r[idx_norm_conv] if idx_norm_conv < len(r) else 0,
                    "불량환산": r[idx_bad_conv] if idx_bad_conv < len(r) else 0,
                    "합계수량_raw": r[idx_total] if idx_total < len(r) else None,
                }
            )

        out = pd.DataFrame(records)
        raw_total_rows = len(out)
        source_label = f"물류창고 '{sheet_name}' 시트"

    if out.empty:
        raise ValueError("업로드 파일에서 유효한 재고 데이터를 찾지 못했습니다.")

    out = out[out["상품"].notna() & (out["상품"] != "") & (out["상품"].str.lower() != "nan")].copy()
    out["센터"] = out["센터"].replace({"": "-", "nan": "-", "None": "-"})
    out["셀"] = out["셀"].replace({"": "-", "nan": "-", "None": "-"})
    out["화주LOT"] = out["화주LOT"].replace({"": "-", "nan": "-", "None": "-"})

    out["입수량(BOX)"] = pd.to_numeric(out["입수량(BOX)"], errors="coerce").fillna(0).astype(int)
    out["정상환산"] = pd.to_numeric(out["정상환산"], errors="coerce").fillna(0.0)
    out["불량환산"] = pd.to_numeric(out["불량환산"], errors="coerce").fillna(0.0)
    tot_num = pd.to_numeric(out["합계수량_raw"], errors="coerce")
    out["합계수량"] = tot_num.fillna(out["정상환산"] + out["불량환산"])

    mfg_dt = pd.to_datetime(out["제조일자_raw"], errors="coerce")
    raw_mfg_str = out["제조일자_raw"].astype(str).str.strip().replace({"None": "-", "nan": "-", "NaT": "-", "": "-"})
    out["제조일자"] = mfg_dt.dt.strftime("%Y-%m-%d").fillna(raw_mfg_str)

    exp_dt = pd.to_datetime(out["유효일자_raw"], errors="coerce")
    raw_exp_str = out["유효일자_raw"].astype(str).str.strip().replace({"None": "-", "nan": "-", "NaT": "-", "": "-"})
    out["유효일자"] = exp_dt.dt.strftime("%Y-%m-%d").fillna(raw_exp_str)
    out.loc[out["유효일자"] == "1899-12-29", "유효일자"] = "X"

    excl_pattern = "|".join(re.escape(k) for k in EXCLUDED_KEYWORDS)
    excl_mask = out["상품명"].str.contains(excl_pattern, case=False, na=False)
    excluded_rows = int(excl_mask.sum())
    excluded_qty = float(out.loc[excl_mask, "합계수량"].sum())

    filtered = out[~excl_mask].drop(columns=["합계수량_raw"]).reset_index(drop=True)

    meta = {
        "source_label": source_label,
        "raw_total_rows": raw_total_rows,
        "excluded_rows": excluded_rows,
        "excluded_qty": excluded_qty,
        "final_rows": len(filtered),
        "unique_skus": int(filtered["상품"].nunique()),
    }
    return filtered, meta


@st.cache_data(show_spinner=False)
def classify_skus_cached(
    unique_sku_df: pd.DataFrame,
    master_records: tuple[tuple[str, str], ...],
    brand_overrides_tuple: tuple[tuple[str, str], ...],
    port_overrides_tuple: tuple[tuple[str, str], ...],
) -> pd.DataFrame:
    master_map = dict(master_records)
    brand_ov = dict(brand_overrides_tuple)
    port_ov = dict(port_overrides_tuple)

    brands = []
    auto_ports = []
    final_ports = []
    statuses = []
    reasons = []

    for row in unique_sku_df.itertuples(index=False):
        code = str(row.상품 or "").strip()
        code_upper = code.upper()
        name = str(row.상품명 or "").strip()
        name_clean = re.sub(r"\s+", "", name).lower()
        is_gift_name = any(k in name_clean for k in GIFT_KEYWORDS)

        if code in brand_ov:
            b = normalize_brand_name(brand_ov[code])
        elif code_upper in FORCE_SPRAY_COOL_CODES:
            b = "Spray"
        elif code_upper in FORCE_ROLLON_HOT_CODES:
            b = "Roll on Lotion"
        elif code_upper in FORCE_LIPCARE_CODES:
            b = "Lipcare"
        elif "용기" in name_clean:
            b = "부자재"
        elif is_gift_name:
            b = "사은품"
        else:
            m_brand = normalize_brand_name(master_map.get(code, "미분류"))
            if m_brand in ("미분류", "부자재", "사은품"):
                if "아크네스" in name_clean or "acnes" in name_clean:
                    b = "Acnes"
                elif "립" in name_clean or "lip" in name_clean:
                    b = "Lipcare"
                elif "하다라보" in name_clean or "hadalabo" in name_clean:
                    b = "HADALABO"
                elif "멜라노" in name_clean or "melano" in name_clean:
                    b = "Melano"
                elif "롤온" in name_clean:
                    b = "Roll on Lotion"
                elif "핸드베일" in name_clean or "리치네일" in name_clean:
                    b = "Hand"
                elif "스프레이" in name_clean:
                    b = "Spray"
                elif "로션" in name_clean and "멘소래담" in name_clean:
                    b = "Lotion"
                else:
                    b = m_brand
            else:
                b = m_brand

        if b == "부자재":
            ap, st_val, rsn = "부자재", "✅ 정상매칭", "제품명에 '용기' 포함 → 부자재 자동 분류"
        elif b == "사은품":
            ap, st_val, rsn = "사은품", "✅ 정상매칭", "증정용/사은품 키워드 포함 → 사은품 분류"
        elif b == "Lotion":
            if "75ml" in name_clean or code_upper.endswith(("1075", "1001", "175S")):
                ap, st_val, rsn = "75ml", "✅ 정상매칭", "Lotion 75ml 용량 분류"
            elif "100ml" in name_clean or code_upper.endswith(("1100", "1002", "110S")):
                ap, st_val, rsn = "100ml", "✅ 정상매칭", "Lotion 100ml 용량 분류"
            elif "450ml" in name_clean or code_upper.endswith(("1450", "1003")):
                ap, st_val, rsn = "450ml", "✅ 정상매칭", "Lotion 450ml 용량 분류"
            else:
                ap, st_val, rsn = "미분류(확인필요)", "⚠️ 확인필요", "Lotion 용량(75/100/450ml) 확인 필요"
        elif b == "Spray":
            if code_upper in FORCE_SPRAY_COOL_CODES:
                ap, st_val, rsn = "쿨", "✅ 정상매칭", "지정 코드(ME00421200/ME00421301) → Spray 쿨 분류"
            elif "딥앤쿨" in name_clean:
                ap, st_val, rsn = "딥앤쿨", "✅ 정상매칭", "Spray 딥앤쿨 라인"
            elif "익스트림" in name_clean:
                ap, st_val, rsn = "익스트림", "✅ 정상매칭", "Spray 익스트림 라인"
            elif "쿨" in name_clean or code_upper in {"ME0042118N", "ME00421185", "ME00421186", "ME00421175"}:
                ap, st_val, rsn = "쿨", "✅ 정상매칭", "Spray 쿨 라인"
            else:
                ap, st_val, rsn = "미분류(확인필요)", "⚠️ 확인필요", "Spray 세부 라인 확인 필요"
        elif b == "HADALABO":
            if "프리미엄" in name_clean or "premium" in name_clean:
                ap, st_val, rsn = "프리미엄", "✅ 정상매칭", "HADALABO 프리미엄 라인"
            elif "탄력" in name_clean:
                ap, st_val, rsn = "탄력", "✅ 정상매칭", "HADALABO 탄력 라인"
            elif "시로쥰" in name_clean or "shirojyun" in name_clean:
                ap, st_val, rsn = "시로쥰", "✅ 정상매칭", "HADALABO 시로쥰 라인"
            elif "키와미즈" in name_clean or "kiwamizu" in name_clean:
                ap, st_val, rsn = "키와미즈", "✅ 정상매칭", "HADALABO 키와미즈 라인"
            elif "타마고하다" in name_clean or "tamagohada" in name_clean:
                ap, st_val, rsn = "타마고하다", "✅ 정상매칭", "HADALABO 타마고하다 라인"
            elif "고쿠쥰" in name_clean or "gokujyun" in name_clean or "하다라보" in name_clean:
                ap, st_val, rsn = "고쿠쥰", "✅ 정상매칭", "HADALABO 고쿠쥰 기본 라인"
            else:
                ap, st_val, rsn = "미분류(확인필요)", "⚠️ 확인필요", "HADALABO 세부 라인 확인 필요"
        elif b == "Roll on Lotion":
            if code_upper in FORCE_ROLLON_HOT_CODES:
                ap, st_val, rsn = "핫", "✅ 정상매칭", "지정 코드(ME80421DTD/ME80421DR2) → Roll on Lotion 핫 분류"
            elif "핫&쿨" in name_clean or "핫앤쿨" in name_clean:
                ap, st_val, rsn = "핫&쿨 번들", "✅ 정상매칭", "Roll on Lotion 핫&쿨 혼합 기획"
            elif "핫" in name_clean or code_upper in {"ME80421DRD", "ME80422DHE"}:
                ap, st_val, rsn = "핫", "✅ 정상매칭", "Roll on Lotion 핫 라인"
            elif "쿨" in name_clean or code_upper in {"ME80421DCH", "ME80422DHD", "ME80421DRC"}:
                ap, st_val, rsn = "쿨", "✅ 정상매칭", "Roll on Lotion 쿨 라인"
            else:
                ap, st_val, rsn = "미분류(확인필요)", "⚠️ 확인필요", "Roll on Lotion 핫/쿨 구분 확인 필요"
        elif b == "Hand":
            if "기획세트" in name_clean or "기획" in name_clean or "&" in name_clean:
                ap, st_val, rsn = "기획세트", "✅ 정상매칭", "Hand 리치네일&리페어코트 기획세트"
            elif "리페어코트" in name_clean:
                ap, st_val, rsn = "리치네일 리페어코트", "✅ 정상매칭", "Hand 리치네일 리페어코트 단품"
            elif "리치네일" in name_clean:
                ap, st_val, rsn = "리치네일", "✅ 정상매칭", "Hand 리치네일 단품"
            else:
                ap, st_val, rsn = "미분류(확인필요)", "⚠️ 확인필요", "Hand 세부 라인 확인 필요"
        elif b == "Melano":
            if "에센스" in name_clean or "안티스팟" in name_clean or "화이트닝" in name_clean:
                ap, st_val, rsn = "안티스팟 화이트닝에센스", "✅ 정상매칭", "Melano 안티스팟 화이트닝에센스"
            elif "워시" in name_clean or "엔자임" in name_clean or code_upper in {"ME90621MAF", "ME90621MAM", "ME90621MAK"}:
                ap, st_val, rsn = "엔자임페이스 워시", "✅ 정상매칭", "Melano 엔자임페이스 워시"
            else:
                ap, st_val, rsn = "미분류(확인필요)", "⚠️ 확인필요", "Melano 세부 라인 확인 필요"
        elif b == "Acnes":
            if "티트리" in name_clean:
                ap, st_val, rsn = "다이소 출고 제품", "✅ 정상매칭", "Acnes 제품명에 '티트리' 포함 → 다이소 출고 제품"
            elif "마스크" in name_clean or "패드" in name_clean:
                ap, st_val, rsn = "스킨케어", "✅ 정상매칭", "Acnes 제품명에 '마스크' 또는 '패드' 포함 → 스킨케어"
            elif "포맨" in name_clean or "formen" in name_clean:
                ap, st_val, rsn = "포 맨", "✅ 정상매칭", "Acnes 포맨 라인 일치"
            elif "더마릴리프" in name_clean or "더마" in name_clean:
                if any(k in name_clean for k in ["클렌저", "워시", "폼"]):
                    ap, st_val, rsn = "클렌징", "✅ 정상매칭", "Acnes 더마 클렌징 라인 일치"
                elif any(k in name_clean for k in ["리커버리", "밸런싱", "크림", "스킨"]):
                    ap, st_val, rsn = "더마 스킨케어", "✅ 정상매칭", "Acnes 더마 스킨케어 라인 일치"
                else:
                    ap, st_val, rsn = "미분류(확인필요)", "⚠️ 확인필요", "더마 세부 카테고리 모호"
            elif any(k in name_clean for k in ["바디워시", "바디미스트", "바디로션", "바디"]):
                ap, st_val, rsn = "바디케어", "✅ 정상매칭", "Acnes 바디케어 라인"
            elif any(k in name_clean for k in ["스팟패치", "진정패치", "패치"]):
                ap, st_val, rsn = "스팟패치", "✅ 정상매칭", "Acnes 스팟패치 라인 일치"
            elif any(k in name_clean for k in ["세범밸런싱", "모이스처플루이드", "모이스처크림", "선크림", "토너", "스팟크림", "스킨"]):
                ap, st_val, rsn = "스킨케어", "✅ 정상매칭", "Acnes 스킨케어 라인"
            elif any(k in name_clean for k in ["포밍워시", "클렌저", "크리미워시", "클렌징오일", "클렌징", "포하", "4ha"]):
                ap, st_val, rsn = "클렌징", "✅ 정상매칭", "Acnes 클렌징 라인"
            else:
                ap, st_val, rsn = "미분류(확인필요)", "⚠️ 확인필요", "Acnes 포트폴리오 키워드 미일치"
        elif b == "Lipcare":
            if code_upper in FORCE_LIPCARE_SET_CODES:
                ap, st_val, rsn = "Lipcare 세트", "✅ 정상매칭", "지정 코드(LIPCARE0006/ME00521PLD) → Lipcare 세트 분류"
            elif "딥모이스트" in name_clean or "deepmoist" in name_clean or code_upper == "ME90521DME":
                ap, st_val, rsn = "딥 모이스트", "✅ 정상매칭", "Lipcare 딥 모이스트 라인 일치"
            elif "메디케이티드" in name_clean or "메디케이트" in name_clean or "medicated" in name_clean:
                ap, st_val, rsn = "메디케이티드", "✅ 정상매칭", "Lipcare 메디케이티드 라인 일치"
            elif "소프트립" in name_clean or "softlips" in name_clean:
                ap, st_val, rsn = "소프트립스", "✅ 정상매칭", "Lipcare 소프트립스 라인 일치"
            elif (
                any(k in name_clean for k in ["매직컬러", "매직칼라", "틴티드컬러", "틴티드칼라", "워터컬러"])
                or code_upper in {"ME90521WC4", "ME90521WC5"}
            ):
                ap, st_val, rsn = "매직컬러 / 틴티드컬러 라인", "✅ 정상매칭", "Lipcare 컬러/틴티드 라인 일치"
            elif "립아이스" in name_clean or "lipice" in name_clean:
                ap, st_val, rsn = "립아이스 프루티", "✅ 정상매칭", "립아이스 프루티 라인"
            else:
                ap, st_val, rsn = "미분류(확인필요)", "⚠️ 확인필요", "Lipcare 세부 라인 확인 필요"
        else:
            ap, st_val, rsn = "-", "해당없음", "기타/미분류 브랜드"

        if code in port_ov:
            fp = port_ov[code]
            st_val = "✏️ 사용자수정완료"
        else:
            fp = ap

        brands.append(b)
        auto_ports.append(ap)
        final_ports.append(fp)
        statuses.append(st_val)
        reasons.append(rsn)

    res = unique_sku_df[["상품", "상품명"]].copy()
    res["브랜드"] = brands
    res["자동_포트폴리오"] = auto_ports
    res["최종_포트폴리오"] = final_ports
    res["검수상태"] = statuses
    res["판별근거"] = reasons
    return res


def to_excel_bytes(df: pd.DataFrame, sheet_name: str = "Sheet1") -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)
    return buf.getvalue()


def build_styled_excel_sheets(sheets: dict[str, pd.DataFrame]) -> bytes:
    """여러 시트 또는 단일 시트를 깔끔한 서식(헤더, 총합계, 천단위 쉼표, 틀고정, 자동 열 너비)의 엑셀로 생성."""
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    buf = io.BytesIO()
    wb = openpyxl.Workbook()
    # remove default empty sheet
    wb.remove(wb.active)

    header_font = Font(name="맑은 고딕", size=10, bold=True, color="1E293B")
    body_font = Font(name="맑은 고딕", size=10, bold=False, color="0F172A")
    total_font = Font(name="맑은 고딕", size=10, bold=True, color="0F172A")

    header_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    total_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")

    thin_side = Side(style="thin", color="CBD5E1")
    med_top = Side(style="medium", color="475569")
    double_bottom = Side(style="double", color="475569")

    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    total_border = Border(left=thin_side, right=thin_side, top=med_top, bottom=double_bottom)

    for raw_title, df in sheets.items():
        safe_title = re.sub(r"[\/*?:\[\]]", "_", str(raw_title or "Sheet1"))[:31] or "Sheet1"
        ws = wb.create_sheet(title=safe_title)

        cols_list = list(df.columns)
        ws.append(cols_list)

        for c_idx in range(1, len(cols_list) + 1):
            c_cell = ws.cell(row=1, column=c_idx)
            c_cell.font = header_font
            c_cell.fill = header_fill
            c_cell.border = cell_border
            c_cell.alignment = Alignment(horizontal="center", vertical="center")

        num_rows = len(df)
        for r_offset, row_tup in enumerate(df.itertuples(index=False), start=2):
            vals = list(row_tup)
            ws.append(vals)
            is_total_row = (len(vals) > 0 and str(vals[0]).strip() == "총합계")
            for c_idx in range(1, len(cols_list) + 1):
                cell_obj = ws.cell(row=r_offset, column=c_idx)
                cell_obj.font = total_font if is_total_row else body_font
                if is_total_row:
                    cell_obj.fill = total_fill
                    cell_obj.border = total_border
                else:
                    cell_obj.border = cell_border

                val = cell_obj.value
                if isinstance(val, (int, float)) and not isinstance(val, bool):
                    cell_obj.number_format = "#,##0"
                    cell_obj.alignment = Alignment(horizontal="right", vertical="center")
                elif c_idx == 1 and is_total_row:
                    cell_obj.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell_obj.alignment = Alignment(horizontal="left", vertical="center")

        for c_idx in range(1, len(cols_list) + 1):
            col_letter = get_column_letter(c_idx)
            max_len = 0.0
            for r_i in range(1, ws.max_row + 1):
                v = ws.cell(row=r_i, column=c_idx).value
                s_v = "" if v is None else str(v)
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    s_v = f"{int(round(v)):,}"
                w_len = sum(2.0 if ord(ch) > 127 else 1.15 for ch in s_v)
                if w_len > max_len:
                    max_len = w_len
            ws.column_dimensions[col_letter].width = max(min(max_len + 4.0, 65.0), 12.0)

        ws.freeze_panes = "A2"

    wb.save(buf)
    return buf.getvalue()


def get_template_bytes() -> bytes:
    if os.path.exists(NEW_SKU_TEMPLATE_FILE):
        with open(NEW_SKU_TEMPLATE_FILE, "rb") as f:
            return f.read()
    cols = [
        "제품코드",
        "브랜드",
        "제품명(제품군)",
        "포트폴리오",
        "입수량(BOX)",
        "수입리드타임(일)",
        "안전재고일수(일)",
        "비고(채널/규격/특이사항)",
    ]
    sample = [["ME00999NEW", "Acnes", "아크네스 화이트 티트리 시카 세럼 30mL (다이소)", "다이소 출고 제품", 24, 90, 30, "수입 리드타임 반영"]]
    return to_excel_bytes(pd.DataFrame(sample, columns=cols), sheet_name="신규제품_등록")


if "master_df" not in st.session_state:
    st.session_state["master_df"] = load_default_master()
if "custom_skus" not in st.session_state:
    st.session_state["custom_skus"] = {}
if "brand_overrides" not in st.session_state:
    st.session_state["brand_overrides"] = {}
if "portfolio_overrides" not in st.session_state:
    st.session_state["portfolio_overrides"] = {}
if "selected_brand" not in st.session_state:
    st.session_state["selected_brand"] = "Lotion"
if "active_tab" not in st.session_state:
    st.session_state["active_tab"] = "📊 브랜드·포트폴리오 현황"
if "sales_stock_selected_sku" not in st.session_state:
    st.session_state["sales_stock_selected_sku"] = ""

top_l, top_r = st.columns([1.35, 1.15])
with top_l:
    st.title("📦 통합재고현황")
    st.caption("브랜드/포트폴리오 세분화 · sales stock 피벗 및 LOT/유효일자/박스입수 조회 · 거래처별 출고이력 재고 대조")

with top_r:
    with st.container(border=True):
        hdr_c1, hdr_c2 = st.columns([1.4, 1.0])
        with hdr_c1:
            st.markdown("**➕ 신규 제품코드 즉시 등록**")
        with hdr_c2:
            st.download_button(
                label="📄 신규등록 양식(.xlsx)",
                data=get_template_bytes(),
                file_name=NEW_SKU_TEMPLATE_FILE,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )

        with st.form("quick_new_sku_form", clear_on_submit=True):
            f_c1, f_c2, f_c3 = st.columns([1.1, 1.1, 1.3])
            with f_c1:
                new_code = st.text_input("제품코드*", placeholder="예: ME00999NEW")
            with f_c2:
                new_brand = st.selectbox("브랜드*", options=BRAND_CHOICES, index=0)
            with f_c3:
                new_name = st.text_input("제품명(제품군)", placeholder="예: 아크네스 화이트 티트리 세럼")

            f_c4, f_c5, f_c6 = st.columns([1.1, 1.0, 1.1])
            with f_c4:
                p_opts = PORTFOLIO_OPTIONS.get(new_brand, ["기본"])
                new_port = st.selectbox("포트폴리오", options=p_opts)
            with f_c5:
                new_lt = st.number_input("수입LT(일)", min_value=1, max_value=365, value=90, step=5)
            with f_c6:
                st.write("")
                submitted_new = st.form_submit_button("⚡ 즉시 연동", type="primary", use_container_width=True)

            if submitted_new:
                clean_c = str(new_code or "").strip()
                if not clean_c:
                    st.error("제품코드를 입력해주세요.")
                else:
                    clean_nm = str(new_name or "").strip() or f"신규등록품목 ({clean_c})"
                    st.session_state["custom_skus"][clean_c] = {
                        "상품명": clean_nm,
                        "브랜드": new_brand,
                        "포트폴리오": new_port,
                        "수입LT": int(new_lt),
                    }
                    st.session_state["brand_overrides"][clean_c] = new_brand
                    st.session_state["portfolio_overrides"][clean_c] = new_port
                    st.success(f"신규 제품코드 '{clean_c}' ({new_brand})가 즉시 연동되었습니다.")
                    st.rerun()

# 수정사항 1: 고정 연동 '일일출고 현황' 파일 업로드 완전 삭제 -> 물류창고 재고파일 업로드만 유지
with st.container(border=True):
    uploaded_inv = st.file_uploader(
        "📂 물류창고 재고파일 업로드",
        type=["xlsx", "csv"],
        key="uploader_inv_main",
    )

if uploaded_inv is None:
    st.info("👆 물류창고 재고파일을 업로드하면 재고 분석이 시작됩니다.")
    st.stop()

try:
    inv_df, meta = parse_warehouse_bytes(uploaded_inv.getvalue(), uploaded_inv.name)
except Exception as e:
    st.error(f"❌ 재고파일 파싱 오류: {e}")
    st.stop()

if st.session_state["custom_skus"]:
    existing_codes = set(inv_df["상품"].unique())
    extra_rows = []
    for c_code, c_info in st.session_state["custom_skus"].items():
        if c_code not in existing_codes:
            extra_rows.append(
                {
                    "센터": "신규등록(대기)",
                    "셀": "-",
                    "상품": c_code,
                    "상품명": c_info.get("상품명", c_code),
                    "화주LOT": "-",
                    "제조일자": "-",
                    "유효일자": "-",
                    "제조일자_raw": None,
                    "유효일자_raw": None,
                    "입수량(BOX)": 0,
                    "정상환산": 0.0,
                    "불량환산": 0.0,
                    "합계수량": 0.0,
                }
            )
    if extra_rows:
        inv_df = pd.concat([inv_df, pd.DataFrame(extra_rows)], ignore_index=True)

st.success(
    f"✅ {meta['source_label']} 로드 완료 | 전체 {meta['raw_total_rows']:,}건 중 제외({', '.join(EXCLUDED_KEYWORDS)}) {meta['excluded_rows']:,}건 "
    f"({int(meta['excluded_qty']):,} EA) 반영 → **분석 대상 {meta['final_rows']:,}건 (고유 SKU {meta['unique_skus']:,}종)**"
)

master_df = st.session_state["master_df"]
master_map = dict(zip(master_df["제품코드"], master_df["브랜드"]))
for k_code, k_val in st.session_state["custom_skus"].items():
    master_map[k_code] = k_val.get("브랜드", "미분류")

unique_sku_df = inv_df[["상품", "상품명"]].drop_duplicates(subset=["상품"]).reset_index(drop=True)
for k_code, k_val in st.session_state["custom_skus"].items():
    mask_c = unique_sku_df["상품"] == k_code
    if mask_c.any() and k_val.get("상품명"):
        unique_sku_df.loc[mask_c, "상품명"] = k_val["상품명"]

sku_classified = classify_skus_cached(
    unique_sku_df,
    tuple(sorted(master_map.items())),
    tuple(sorted(st.session_state["brand_overrides"].items())),
    tuple(sorted(st.session_state["portfolio_overrides"].items())),
)

inv_merged = inv_df.merge(
    sku_classified[["상품", "브랜드", "최종_포트폴리오", "검수상태", "판별근거"]],
    on="상품",
    how="left",
)
inv_merged["브랜드"] = inv_merged["브랜드"].fillna("미분류")
inv_merged["최종_포트폴리오"] = inv_merged["최종_포트폴리오"].fillna("-")
inv_merged["검수상태"] = inv_merged["검수상태"].fillna("해당없음")

today_ref = date.today()
shelf_eval_rows = [
    evaluate_shelf_life(r.제조일자_raw, r.유효일자_raw, brand_name=r.브랜드, ref_date=today_ref, shelf_life_years=3)
    for r in inv_merged.itertuples(index=False)
]
shelf_eval_df = pd.DataFrame(shelf_eval_rows, index=inv_merged.index)
inv_merged = pd.concat([inv_merged, shelf_eval_df], axis=1)

calc_exp_dates = [
    calc_three_year_expiry_from_mfg(r.제조일자_raw, shelf_life_years=3)
    if r.브랜드 not in {"부자재", "사은품"}
    else None
    for r in inv_merged.itertuples(index=False)
]
for idx_i, d_exp in enumerate(calc_exp_dates):
    if d_exp is not None and inv_merged.at[idx_i, "유효일자"] != "X":
        inv_merged.at[idx_i, "유효일자"] = d_exp.strftime("%Y-%m-%d")

qty_metric = st.radio(
    "수량 기준 선택",
    options=["정상환산", "합계수량", "불량환산"],
    format_func=lambda x: {
        "정상환산": "정상재고 (환산 EA)",
        "합계수량": "총재고 (정상+불량 합계)",
        "불량환산": "불량재고 (환산 EA)",
    }[x],
    horizontal=True,
)

exp_manage_qty = int(
    inv_merged[(inv_merged["유효일자_관리대상"]) & (~inv_merged["브랜드"].isin(["부자재", "사은품"]))][qty_metric].sum()
)

k1, k2, k3, k4, k5 = st.columns(5)
k1.metric("선택 기준 총 재고 (EA)", f"{int(inv_merged[qty_metric].sum()):,}")
k2.metric("Acnes", f"{int(inv_merged[inv_merged['브랜드'] == 'Acnes'][qty_metric].sum()):,}")
k3.metric("Lipcare", f"{int(inv_merged[inv_merged['브랜드'] == 'Lipcare'][qty_metric].sum()):,}")
k4.metric("HADALABO", f"{int(inv_merged[inv_merged['브랜드'] == 'HADALABO'][qty_metric].sum()):,}")
k5.metric("⏳ 유효일자 관리(부자재·사은품 제외)", f"{exp_manage_qty:,}")

sku_qty = inv_merged.groupby("상품", as_index=False)[["정상환산", "불량환산", "합계수량"]].sum()
sku_view = sku_classified.merge(sku_qty, on="상품", how="left").fillna(0)

# 수정사항 3 & 7: 3개 탭 구성 (1. 브랜드·포트폴리오 현황 & 매핑 수정 / 2. sales stock / 3. 거래처별 출고이력 재고 조회)
TAB_1 = "📊 브랜드·포트폴리오 현황 & 매핑 수정"
TAB_2 = "📑 sales stock"
TAB_3 = "🏢 거래처별 출고이력 재고 조회"

if st.session_state["active_tab"] not in {TAB_1, TAB_2, TAB_3}:
    st.session_state["active_tab"] = TAB_1

v_col1, v_col2, v_col3 = st.columns([1, 1, 1])
with v_col1:
    if st.button(
        TAB_1,
        type="primary" if st.session_state["active_tab"] == TAB_1 else "secondary",
        use_container_width=True,
    ):
        st.session_state["active_tab"] = TAB_1
        st.rerun()
with v_col2:
    if st.button(
        TAB_2,
        type="primary" if st.session_state["active_tab"] == TAB_2 else "secondary",
        use_container_width=True,
    ):
        st.session_state["active_tab"] = TAB_2
        st.rerun()
with v_col3:
    if st.button(
        TAB_3,
        type="primary" if st.session_state["active_tab"] == TAB_3 else "secondary",
        use_container_width=True,
    ):
        st.session_state["active_tab"] = TAB_3
        st.rerun()

# ==============================================================================
# TAB 1: 브랜드 · 포트폴리오 현황 & 매핑 수정
# ==============================================================================
if st.session_state["active_tab"] == TAB_1:
    unassigned_sku_cnt = int((sku_view["브랜드"] == "미분류").sum())

    with st.expander(
        f"🛠️ SKU별 브랜드 매핑 수정 (고유 품목 {len(sku_view)}종 | 미분류 {unassigned_sku_cnt}종)",
        expanded=(unassigned_sku_cnt > 0),
    ):
        m_c1, m_c2 = st.columns([2, 1])
        with m_c1:
            q_search = st.text_input("🔍 제품코드 또는 제품명 검색", placeholder="예: ME00621DCP, 아크네스, 립, 하다라보...")
        with m_c2:
            q_only_un = st.checkbox("미분류 품목만 보기", value=False)

        edit_df = sku_view[["상품", "상품명", "브랜드"]].copy()
        if q_search:
            mask = edit_df["상품"].str.contains(q_search, case=False, na=False) | edit_df["상품명"].str.contains(
                q_search, case=False, na=False
            )
            edit_df = edit_df[mask]
        if q_only_un:
            edit_df = edit_df[edit_df["브랜드"] == "미분류"]

        edited_b = st.data_editor(
            edit_df,
            column_config={
                "상품": st.column_config.TextColumn("제품코드", disabled=True),
                "상품명": st.column_config.TextColumn("제품명", disabled=True),
                "브랜드": st.column_config.SelectboxColumn("브랜드 (클릭 수정)", options=BRAND_CHOICES, required=True),
            },
            use_container_width=True,
            hide_index=True,
            height=240,
            key="sku_brand_editor_v20",
        )

        changed_pairs = {}
        orig_b_map = dict(zip(edit_df["상품"], edit_df["브랜드"]))
        for r in edited_b.itertuples(index=False):
            if r.브랜드 != orig_b_map.get(r.상품):
                changed_pairs[r.상품] = r.브랜드
        if changed_pairs:
            st.session_state["brand_overrides"].update(changed_pairs)
            st.rerun()

        updated_master_export = sku_view[["상품", "브랜드", "상품명"]].rename(
            columns={"상품": "제품코드", "상품명": "제품군"}
        )
        st.download_button(
            label="💾 반영된 '브랜드_제품코드_마스터.xlsx' 다운로드",
            data=to_excel_bytes(updated_master_export, sheet_name="Sheet1"),
            file_name=DEFAULT_MASTER_FILE,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    st.markdown('<div class="section-title">📊 브랜드별 전체 재고 현황</div>', unsafe_allow_html=True)
    brand_sum = (
        inv_merged.groupby("브랜드", as_index=False)[qty_metric]
        .sum()
        .sort_values(by=qty_metric, ascending=False)
    )
    st.bar_chart(
        data=brand_sum.rename(columns={qty_metric: "재고수량(EA)"}),
        x="브랜드",
        y="재고수량(EA)",
        color="브랜드",
        height=360,
        use_container_width=True,
    )

    st.markdown('<div class="section-title">🔎 브랜드 선택 및 포트폴리오 조회</div>', unsafe_allow_html=True)
    brands_list = brand_sum["브랜드"].tolist()
    if st.session_state["selected_brand"] not in brands_list and brands_list:
        st.session_state["selected_brand"] = brands_list[0]

    b_cols = st.columns(min(len(brands_list), 6))
    for i, b_name in enumerate(brands_list):
        target_col = b_cols[i % len(b_cols)]
        b_val = int(brand_sum.loc[brand_sum["브랜드"] == b_name, qty_metric].values[0])
        is_sel = st.session_state["selected_brand"] == b_name
        if target_col.button(
            f"{'✅ ' if is_sel else ''}{b_name} ({b_val:,})",
            key=f"sel_b_{b_name}",
            type="primary" if is_sel else "secondary",
            use_container_width=True,
        ):
            st.session_state["selected_brand"] = b_name
            st.rerun()

    sel_brand = st.session_state["selected_brand"]
    brand_rows = inv_merged[inv_merged["브랜드"] == sel_brand]
    st.markdown(f"### 📌 [{sel_brand}] 포트폴리오 분석")

    if sel_brand in PORTFOLIO_OPTIONS:
        c_left, c_right = st.columns([1.15, 1.85])
        with c_left:
            p_sum = (
                brand_rows.groupby("최종_포트폴리오", as_index=False)[qty_metric]
                .sum()
                .sort_values(by=qty_metric, ascending=False)
            )
            p_chart_df = p_sum.rename(columns={"최종_포트폴리오": "포트폴리오", qty_metric: "재고수량(EA)"})

            if sel_brand == "Melano":
                maf_qty = int(brand_rows[brand_rows["상품"] == "ME90621MAF"][qty_metric].sum())
                mam_qty = int(brand_rows[brand_rows["상품"] == "ME90621MAM"][qty_metric].sum())
                mak_qty = int(brand_rows[brand_rows["상품"] == "ME90621MAK"][qty_metric].sum())

                p_chart_df["maf (디에이치, 메이크)"] = p_chart_df["포트폴리오"].apply(
                    lambda x: f"{maf_qty:,} EA" if x == "엔자임페이스 워시" else "-"
                )
                p_chart_df["mam (마트)"] = p_chart_df["포트폴리오"].apply(
                    lambda x: f"{mam_qty:,} EA" if x == "엔자임페이스 워시" else "-"
                )
                p_chart_df["mak (수입상태)"] = p_chart_df["포트폴리오"].apply(
                    lambda x: f"{mak_qty:,} EA" if x == "엔자임페이스 워시" else "-"
                )

                melano_chart = (
                    alt.Chart(p_chart_df)
                    .mark_bar(cornerRadiusTopLeft=4, cornerRadiusTopRight=4)
                    .encode(
                        x=alt.X("포트폴리오:N", sort="-y", title="포트폴리오"),
                        y=alt.Y("재고수량(EA):Q", title="재고수량(EA)"),
                        color=alt.Color("포트폴리오:N", legend=None),
                        tooltip=[
                            alt.Tooltip("포트폴리오:N", title="포트폴리오"),
                            alt.Tooltip("재고수량(EA):Q", title="합계 재고(EA)", format=","),
                            alt.Tooltip("maf (디에이치, 메이크):N", title="maf (디에이치, 메이크)"),
                            alt.Tooltip("mam (마트):N", title="mam (마트)"),
                            alt.Tooltip("mak (수입상태):N", title="mak (수입상태)"),
                        ],
                    )
                    .properties(height=320)
                )
                st.altair_chart(melano_chart, use_container_width=True)
            else:
                st.bar_chart(
                    data=p_chart_df,
                    x="포트폴리오",
                    y="재고수량(EA)",
                    color="포트폴리오",
                    height=320,
                    use_container_width=True,
                )

        with c_right:
            b_sku_df = sku_view[sku_view["브랜드"] == sel_brand][
                ["상품", "상품명", "최종_포트폴리오", "검수상태", qty_metric]
            ].sort_values(by=["검수상태", qty_metric], ascending=[True, False])

            need_cnt = int((b_sku_df["검수상태"] == "⚠️ 확인필요").sum())
            if need_cnt > 0:
                st.warning(f"⚠️ **{sel_brand}** 내 확인이 필요한 품목 **{need_cnt}종**이 있습니다. 아래 표에서 포트폴리오를 수정하세요.")
            else:
                st.success(f"✅ **{sel_brand}** 포트폴리오 분류가 완료되었습니다.")

            only_rev = st.checkbox("⚠️ 확인필요 품목만 보기", value=(need_cnt > 0), key=f"only_rev_{sel_brand}")
            show_p = (
                b_sku_df[b_sku_df["검수상태"] == "⚠️ 확인필요"].drop(columns=["검수상태"]).copy()
                if only_rev
                else b_sku_df.drop(columns=["검수상태"]).copy()
            )

            edited_p = st.data_editor(
                show_p,
                column_config={
                    "상품": st.column_config.TextColumn("제품코드", disabled=True),
                    "상품명": st.column_config.TextColumn("제품명", disabled=True),
                    "최종_포트폴리오": st.column_config.SelectboxColumn(
                        "포트폴리오 (클릭 수정)", options=PORTFOLIO_OPTIONS[sel_brand], required=True
                    ),
                    qty_metric: st.column_config.NumberColumn("재고수량", format="%d", disabled=True),
                },
                use_container_width=True,
                hide_index=True,
                height=260,
                key=f"p_edit_{sel_brand}",
            )

            orig_p_map = dict(zip(show_p["상품"], show_p["최종_포트폴리오"]))
            p_changes = {}
            for r in edited_p.itertuples(index=False):
                if r.최종_포트폴리오 != orig_p_map.get(r.상품):
                    p_changes[r.상품] = r.최종_포트폴리오
            if p_changes:
                st.session_state["portfolio_overrides"].update(p_changes)
                st.rerun()

    # 수정사항 2 & 4: 선 그래프 및 상세 재고 내역은 sales stock 탭으로 이동됨을 안내
    st.info("ℹ️ **상세 재고 내역 (센터 · 셀 · LOT · 유효일자별)**은 **📑 sales stock** 탭에서 선택한 브랜드와 연동되어 조회됩니다.")

# ==============================================================================
# TAB 2: sales stock (피벗 + 클릭 시 즉시 배치·유효일자·박스입수 상세 연동)
# ==============================================================================
elif st.session_state["active_tab"] == TAB_2:
    st.markdown('<div class="section-title">📑 sales stock</div>', unsafe_allow_html=True)

    sales_stock_base = inv_merged[
        ~inv_merged["셀"].astype(str).str.strip().str.lower().str.startswith("rr", na=False)
    ].copy()

    piv_grp = (
        sales_stock_base.groupby(["상품", "상품명", "브랜드", "최종_포트폴리오"], as_index=False)
        .agg(
            합계_환산=("정상환산", "sum"),
            합계_불량=("불량환산", "sum"),
            합계_총재고=("합계수량", "sum"),
        )
    )
    piv_grp["합계_환산"] = piv_grp["합계_환산"].round(0).astype(int)
    piv_grp["합계_불량"] = piv_grp["합계_불량"].round(0).astype(int)
    piv_grp["합계_총재고"] = piv_grp["합계_총재고"].round(0).astype(int)

    pv_c1, pv_c2, pv_c3 = st.columns([1.4, 1.2, 1.4])
    with pv_c1:
        all_piv_brands = sorted(piv_grp["브랜드"].unique().tolist())
        piv_brand_sel = st.multiselect(
            "브랜드 필터(전체 시 미선택)",
            options=all_piv_brands,
            default=[],
            key="piv_sheet2_brand_filter",
        )
    with pv_c2:
        piv_hide_zero = st.checkbox("합계 : 환산 0 제외", value=True, key="piv_sheet2_hide_zero")
    with pv_c3:
        piv_search = st.text_input(
            "상품코드 / 상품명 검색",
            placeholder="예: ME00421150, 스프레이...",
            key="piv_sheet2_search",
        )

    view_piv = piv_grp.copy()
    if piv_brand_sel:
        view_piv = view_piv[view_piv["브랜드"].isin(piv_brand_sel)]
    if piv_hide_zero:
        view_piv = view_piv[view_piv["합계_환산"] > 0]
    if str(piv_search or "").strip():
        q_s = str(piv_search).strip().lower()
        view_piv = view_piv[
            view_piv["상품"].str.lower().str.contains(q_s, na=False)
            | view_piv["상품명"].str.lower().str.contains(q_s, na=False)
        ]

    view_piv = view_piv.sort_values(by=["상품", "상품명"]).reset_index(drop=True)

    sheet2_like_df = view_piv[["상품", "상품명", "합계_환산", "합계_불량"]].rename(
        columns={"합계_환산": "합계 : 환산", "합계_불량": "합계 : 불량"}
    )

    tot_환산 = int(sheet2_like_df["합계 : 환산"].sum()) if not sheet2_like_df.empty else 0
    tot_불량 = int(sheet2_like_df["합계 : 불량"].sum()) if not sheet2_like_df.empty else 0

    total_row_df = pd.DataFrame(
        [{"상품": "총합계", "상품명": "", "합계 : 환산": tot_환산, "합계 : 불량": tot_불량}]
    )
    display_sheet2_df = pd.concat([sheet2_like_df, total_row_df], ignore_index=True)

    pm1, pm2, pm3 = st.columns(3)
    pm1.metric("피벗 품목 수", f"{len(sheet2_like_df):,}종")
    pm2.metric("합계 : 환산(정상)", f"{tot_환산:,}")
    pm3.metric("합계 : 불량", f"{tot_불량:,}")

    st.caption("👇 아래 피벗 표에서 **상품코드(ME코드) 행을 클릭**하면 바로 아래에 해당 제품의 **배치(화주LOT) · 유효일자 · 박스 입수**가 즉시 표시됩니다.")
    piv_event = st.dataframe(
        display_sheet2_df,
        use_container_width=True,
        hide_index=True,
        height=360,
        on_select="rerun",
        selection_mode="single-row",
        key="sales_stock_pivot_table",
    )

    candidate_skus = sheet2_like_df["상품"].tolist()
    if piv_event and getattr(piv_event, "selection", None) and piv_event.selection.rows:
        sel_row_idx = piv_event.selection.rows[0]
        if 0 <= sel_row_idx < len(sheet2_like_df):
            clicked_sku = str(sheet2_like_df.iloc[sel_row_idx]["상품"]).strip()
            st.session_state["sales_stock_selected_sku"] = clicked_sku
            st.session_state["sales_stock_me_detail_picker"] = clicked_sku

    if candidate_skus:
        if st.session_state.get("sales_stock_selected_sku") not in candidate_skus:
            st.session_state["sales_stock_selected_sku"] = candidate_skus[0]
        if st.session_state.get("sales_stock_me_detail_picker") not in candidate_skus:
            st.session_state["sales_stock_me_detail_picker"] = st.session_state["sales_stock_selected_sku"]

        sku_disp_map = {
            r.상품: f"{r.상품} | {r.상품명}" for r in sheet2_like_df.itertuples(index=False)
        }
        picked_me = st.selectbox(
            "🔎 선택된 ME코드의 배치(화주LOT) · 유효일자 · 박스 입수 상세 확인",
            options=candidate_skus,
            format_func=lambda c: sku_disp_map.get(c, c),
            key="sales_stock_me_detail_picker",
        )
        st.session_state["sales_stock_selected_sku"] = picked_me

        me_lot_df = sales_stock_base[sales_stock_base["상품"] == picked_me][
            ["상품", "상품명", "센터", "셀", "화주LOT", "유효일자", "입수량(BOX)", "정상환산", "불량환산", "합계수량"]
        ].rename(columns={"화주LOT": "배치(화주LOT)", "입수량(BOX)": "박스 입수"})

        me_lot_df = me_lot_df.sort_values(by=["유효일자", "배치(화주LOT)", "센터", "셀"]).reset_index(drop=True)
        st.dataframe(me_lot_df, use_container_width=True, hide_index=True, height=220)

    st.download_button(
        label="📥 sales stock 피벗 엑셀 다운로드",
        data=build_styled_excel_sheets({"sales stock": display_sheet2_df}),
        file_name="sales_stock.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

# ==============================================================================
# TAB 3: 거래처별 출고이력 재고 조회 (내장 세일즈리포트 + 일일출고현황 분석 기반)
# ==============================================================================
else:
    st.markdown('<div class="section-title">🏢 거래처별 출고 이력 제품코드 현재고 · 미보유 · 월평균 미달 재고 조회</div>', unsafe_allow_html=True)
    st.caption("코드에 내장된 판매 세일즈리포트 및 출고 이력(F열 담당자 · A열 Customer)과 업로드된 물류창고 재고파일을 대조합니다.")

    sr_df = get_embedded_sales_report_df()
    # 수정사항 1: 담당자에서 '마케팅' 제외
    sr_df = sr_df[sr_df["담당자"] != "마케팅"].copy()

    managers = sorted(sr_df["담당자"].unique().tolist())
    sel_c1, sel_c2 = st.columns([1.0, 1.4])
    with sel_c1:
        picked_manager = st.selectbox(
            "1️⃣ 담당자 선택 (F열 기준 · 마케팅 제외)",
            options=managers,
            index=0,
            key="tab3_manager_select",
        )

    mgr_df = sr_df[sr_df["담당자"] == picked_manager].copy()
    customers_for_mgr = sorted(mgr_df["Customer"].unique().tolist())

    # 수정사항 2: Customer 선택 전(전체)에는 해당 담당자가 출고한 전체 코드의 재고 내역을 보고, 특정 Customer 선택 시 해당 거래처 출고 코드 조회
    customer_options = ["전체 (담당자 출고 전체 코드)"] + customers_for_mgr
    with sel_c2:
        picked_customer = st.selectbox(
            f"2️⃣ Customer 선택 (A열 기준 · '{picked_manager}' 담당 거래처 {len(customers_for_mgr)}곳 · 미선택 시 담당자 전체 코드 표시)",
            options=customer_options,
            index=0,
            key="tab3_customer_select",
        )

    is_all_customers = picked_customer == "전체 (담당자 출고 전체 코드)"
    target_scope_label = f"{picked_manager} (전체 거래처)" if is_all_customers else f"{picked_customer}"

    if is_all_customers:
        scope_hist_df = mgr_df.copy()
    else:
        scope_hist_df = mgr_df[mgr_df["Customer"] == picked_customer].copy()

    cust_sku_summary = (
        scope_hist_df.groupby("제품코드", as_index=False)
        .agg(
            세일즈리포트_제품명=("제품명", "first"),
            거래처수=("Customer", "nunique"),
            출고건수=("출고건수", "sum"),
            누적출고수량=("누적출고수량", "sum"),
            마지막출고일자=("마지막출고일", lambda s: max([str(x) for x in s if str(x) not in {"", "-", "nan"}] or ["-"])),
            월평균출고수량=("전체월평균출고", "max"),
        )
        .sort_values(by=["누적출고수량", "제품코드"], ascending=[False, True])
        .reset_index(drop=True)
    )

    inv_positive = inv_merged[pd.to_numeric(inv_merged["정상환산"], errors="coerce").fillna(0) > 0].copy()
    inv_positive["_mapped_code"] = inv_positive["상품"].astype(str).str.strip().apply(map_lotion_code)

    hist_raw_codes = set(cust_sku_summary["제품코드"].astype(str).str.strip())
    hist_mapped_codes = {map_lotion_code(c) for c in hist_raw_codes}
    all_target_codes = hist_raw_codes | hist_mapped_codes

    in_stock_rows = inv_positive[
        inv_positive["상품"].astype(str).str.strip().isin(all_target_codes)
        | inv_positive["_mapped_code"].isin(all_target_codes)
    ].copy()

    available_codes = set(in_stock_rows["상품"].astype(str).str.strip()) | set(in_stock_rows["_mapped_code"])

    # 수정사항 3 & 4: 없는 재고(현재고 0 / 미보유)에는 배치·유효일자 제외, 마지막 출고일자를 열로 추가
    out_of_stock_skus = cust_sku_summary[
        ~cust_sku_summary["제품코드"].astype(str).str.strip().isin(available_codes)
        & ~cust_sku_summary["제품코드"].astype(str).str.strip().apply(map_lotion_code).isin(available_codes)
    ].copy()

    inv_box_info = (
        inv_merged.groupby("상품", as_index=False)
        .agg(박스_입수=("입수량(BOX)", "max"))
    )
    out_of_stock_df = out_of_stock_skus.merge(
        inv_box_info, left_on="제품코드", right_on="상품", how="left"
    ).drop(columns=["상품"], errors="ignore")
    out_of_stock_df["박스_입수"] = out_of_stock_df["박스_입수"].fillna(0).astype(int)
    out_of_stock_df["현재고(정상환산)"] = 0

    out_of_stock_export = out_of_stock_df[
        [
            "제품코드",
            "세일즈리포트_제품명",
            "박스_입수",
            "현재고(정상환산)",
            "마지막출고일자",
            "월평균출고수량",
            "출고건수",
            "누적출고수량",
        ]
    ].rename(
        columns={
            "세일즈리포트_제품명": "제품명",
            "박스_입수": "박스 입수",
            "마지막출고일자": "마지막 출고일자",
            "월평균출고수량": "한달 평균 출고수량",
        }
    )

    in_stock_export = (
        in_stock_rows[
            [
                "상품",
                "상품명",
                "브랜드",
                "최종_포트폴리오",
                "센터",
                "셀",
                "화주LOT",
                "유효일자",
                "입수량(BOX)",
                "정상환산",
                "불량환산",
                "합계수량",
            ]
        ]
        .rename(
            columns={
                "상품": "제품코드",
                "상품명": "제품명",
                "화주LOT": "배치(화주LOT)",
                "입수량(BOX)": "박스 입수",
            }
        )
        .sort_values(by=["제품코드", "유효일자", "배치(화주LOT)"])
        .reset_index(drop=True)
    )

    # 수정사항 7: 한 달치 평균수량보다 현재고(정상환산 합계)가 적은 코드 표 산출
    sku_cur_stock = (
        inv_positive.groupby("상품", as_index=False)
        .agg(
            재고파일_상품명=("상품명", "first"),
            배치_화주LOT=("화주LOT", lambda s: ", ".join(sorted({str(x) for x in s if str(x) not in {"", "-", "nan"}})) or "-"),
            유효일자=("유효일자", lambda s: ", ".join(sorted({str(x) for x in s if str(x) not in {"", "-", "nan"}})) or "-"),
            박스_입수=("입수량(BOX)", "max"),
            현재고_정상환산=("정상환산", "sum"),
        )
    )
    sku_cur_stock["_mapped_code"] = sku_cur_stock["상품"].astype(str).str.strip().apply(map_lotion_code)

    low_stock_candidates = cust_sku_summary.copy()
    low_stock_candidates["_mapped_code"] = low_stock_candidates["제품코드"].astype(str).str.strip().apply(map_lotion_code)

    # Map current normal stock by raw code or mapped code
    stock_by_mapped = (
        sku_cur_stock.groupby("_mapped_code", as_index=False)
        .agg(
            배치_화주LOT=("배치_화주LOT", lambda s: ", ".join(sorted({str(x) for x in s if str(x) not in {"", "-", "nan"}})) or "-"),
            유효일자=("유효일자", lambda s: ", ".join(sorted({str(x) for x in s if str(x) not in {"", "-", "nan"}})) or "-"),
            박스_입수=("박스_입수", "max"),
            현재고_정상환산=("현재고_정상환산", "sum"),
        )
    )

    low_merged = low_stock_candidates.merge(stock_by_mapped, on="_mapped_code", how="left")
    low_merged["현재고_정상환산"] = low_merged["현재고_정상환산"].fillna(0.0)
    low_merged["배치_화주LOT"] = low_merged["배치_화주LOT"].fillna("-")
    low_merged["유효일자"] = low_merged["유효일자"].fillna("-")
    low_merged["박스_입수"] = low_merged["박스_입수"].fillna(0).astype(int)

    # 현재고 < 한 달치 평균수량 (월평균출고수량 > 0 이고 현재고 < 월평균출고수량)
    below_monthly_df = low_merged[
        (low_merged["월평균출고수량"] > 0)
        & (low_merged["현재고_정상환산"] < low_merged["월평균출고수량"])
    ].copy()
    below_monthly_df["부족수량(월평균대비)"] = (
        below_monthly_df["월평균출고수량"] - below_monthly_df["현재고_정상환산"]
    ).round(1)
    below_monthly_df = below_monthly_df.sort_values(
        by=["부족수량(월평균대비)", "제품코드"], ascending=[False, True]
    ).reset_index(drop=True)

    below_monthly_export = below_monthly_df[
        [
            "제품코드",
            "세일즈리포트_제품명",
            "배치_화주LOT",
            "유효일자",
            "박스_입수",
            "현재고_정상환산",
            "월평균출고수량",
            "부족수량(월평균대비)",
            "마지막출고일자",
        ]
    ].rename(
        columns={
            "세일즈리포트_제품명": "제품명",
            "배치_화주LOT": "배치(화주LOT)",
            "박스_입수": "박스 입수",
            "현재고_정상환산": "현재고(정상환산)",
            "월평균출고수량": "한달 평균 출고수량",
            "마지막출고일자": "마지막 출고일자",
        }
    )

    sm1, sm2, sm3, sm4, sm5 = st.columns(5)
    sm1.metric("조회 범위 출고이력 SKU", f"{len(cust_sku_summary):,}종")
    sm2.metric("현재고 보유 SKU", f"{in_stock_export['제품코드'].nunique():,}종")
    sm3.metric("현재고 총 정상수량", f"{int(in_stock_export['정상환산'].sum()):,} EA")
    sm4.metric("없는 재고(결품) SKU", f"{len(out_of_stock_export):,}종")
    sm5.metric("한달 평균 미달 SKU", f"{len(below_monthly_export):,}종")

    st.markdown(f"#### ✅ [{target_scope_label}] 출고 이력 제품 중 **현재고 보유 내역** (배치 · 유효일자 · 박스 입수)")
    st.dataframe(in_stock_export, use_container_width=True, hide_index=True, height=300)

    st.markdown(f"#### 🚨 [{target_scope_label}] 출고 이력 제품 중 **없는 재고 (현재고 0 / 미보유 · 마지막 출고일자)**")
    st.dataframe(out_of_stock_export, use_container_width=True, hide_index=True, height=240)

    st.markdown(f"#### ⚠️ [{target_scope_label}] **한 달치 평균 출고수량({SALES_REPORT_MONTHS_SPAN}개월 평균)보다 현재고가 적은 제품코드**")
    st.dataframe(below_monthly_export, use_container_width=True, hide_index=True, height=240)

    excel_bytes_tab3 = build_styled_excel_sheets(
        {
            "현재고_보유목록": in_stock_export,
            "없는재고_목록": out_of_stock_export,
            "한달평균_미달재고": below_monthly_export,
        }
    )
    safe_scope_name = re.sub(r"[\/*?:\[\]\s]+", "_", target_scope_label).strip("_") or "거래처"
    st.download_button(
        label=f"📥 [{target_scope_label}] 출고이력 재고 대조 결과 엑셀 다운로드 (현재고·없는재고·월평균미달 포함)",
        data=excel_bytes_tab3,
        file_name=f"{safe_scope_name}_출고이력_재고현황.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )
