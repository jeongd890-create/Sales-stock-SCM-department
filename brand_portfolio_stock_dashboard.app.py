import io
import os
import re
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
DEFAULT_SALES_REPORT_FILE = "2627 판매 세일즈리포트.xlsx"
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
def parse_sales_report_bytes(file_bytes: bytes, file_name: str) -> pd.DataFrame:
    """
    2627 판매 세일즈리포트 파싱:
    - A열 (index 0): Customer
    - F열 (index 5): 담당자
    - I열 (index 8) 또는 '제품코드' 열: 제품코드
    - J열 (index 9) 또는 '제품명' 열: 제품명
    - K열 (index 10) 또는 '수량' 열: 출고수량
    """
    fname = (file_name or "").lower()
    if fname.endswith(".csv"):
        df = pd.read_csv(io.BytesIO(file_bytes))
    else:
        xls = pd.ExcelFile(io.BytesIO(file_bytes), engine="openpyxl")
        sheet_name = "2627 판매 이력" if "2627 판매 이력" in xls.sheet_names else xls.sheet_names[0]
        df = pd.read_excel(xls, sheet_name=sheet_name)

    if df.empty or len(df.columns) < 6:
        raise ValueError("세일즈리포트 파일의 열 구조(A열 Customer, F열 담당자)가 올바르지 않습니다.")

    df.columns = [str(c).strip() for c in df.columns]

    col_customer = df.columns[0]
    col_manager = df.columns[5]

    col_code = "제품코드" if "제품코드" in df.columns else (df.columns[8] if len(df.columns) > 8 else df.columns[0])
    col_name = "제품명" if "제품명" in df.columns else (df.columns[9] if len(df.columns) > 9 else "")
    col_qty = "수량" if "수량" in df.columns else (df.columns[10] if len(df.columns) > 10 else "")

    cleaned = pd.DataFrame(
        {
            "Customer": df[col_customer].fillna("").astype(str).str.replace("\xa0", " ", regex=False).str.strip(),
            "담당자": df[col_manager].fillna("").astype(str).str.replace("\xa0", " ", regex=False).str.strip(),
            "제품코드": df[col_code].fillna("").astype(str).str.strip(),
            "제품명": df[col_name].fillna("").astype(str).str.strip() if col_name else "",
            "출고수량": pd.to_numeric(df[col_qty], errors="coerce").fillna(0.0) if col_qty else 0.0,
        }
    )

    cleaned = cleaned[
        (cleaned["Customer"] != "")
        & (cleaned["Customer"].str.lower() != "nan")
        & (cleaned["담당자"] != "")
        & (cleaned["담당자"].str.lower() != "nan")
        & (cleaned["제품코드"] != "")
        & (cleaned["제품코드"].str.lower() != "nan")
    ].copy()

    return cleaned.reset_index(drop=True)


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
        safe_title = re.sub(r"[\\/*?:\[\]]", "_", str(raw_title or "Sheet1"))[:31] or "Sheet1"
        ws = wb.create_sheet(title=safe_title)

        cols_list = list(df.columns)
        ws.append(cols_list)

        for c_idx in range(1, len(cols_list) + 1):
            c_cell = ws.cell(row=1, column=c_idx)
            c_cell.font = header_font
            c_cell.fill = header_fill
            c_cell.border = cell_border
            c_cell.alignment = Alignment(horizontal="center", vertical="center")

        for r_offset, row_tup in enumerate(df.itertuples(index=False), start=2):
            vals = list(row_tup)
            ws.append(vals)
            is_total_row = len(vals) > 0 and str(vals[0]).strip() == "총합계"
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
    st.session_state["active_tab"] = "📊 브랜드·포트폴리오 현황 & 매핑 수정"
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

    st.info("ℹ️ **상세 재고 내역 (센터 · 셀 · LOT · 유효일자별)**은 **📑 sales stock** 탭에서 선택한 브랜드와 연동되어 조회됩니다.")

# ==============================================================================
# TAB 2: sales stock (피벗 + 상세 재고 내역 연동 + ME코드 클릭 시 배치·유효일자·박스입수 조회)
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

    sel_brand_from_tab1 = st.session_state.get("selected_brand", "Lotion")
    sync_with_tab1 = st.checkbox(
        f"🔗 1번 탭에서 선택한 브랜드([{sel_brand_from_tab1}])와 연동하여 보기",
        value=False,
        key="sync_brand_from_tab1_chk",
    )

    pv_c1, pv_c2, pv_c3 = st.columns([1.4, 1.2, 1.4])
    with pv_c1:
        all_piv_brands = sorted(piv_grp["브랜드"].unique().tolist())
        default_brands = [sel_brand_from_tab1] if (sync_with_tab1 and sel_brand_from_tab1 in all_piv_brands) else []
        piv_brand_sel = st.multiselect(
            "브랜드 필터(전체 시 미선택)",
            options=all_piv_brands,
            default=default_brands,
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

    st.caption("👇 아래 피벗 표에서 **ME코드 행을 클릭**하거나 아래 선택창에서 고르면 해당 제품의 **배치(화주LOT) · 유효일자 · 박스 입수**가 바로 표시됩니다.")
    piv_event = st.dataframe(
        display_sheet2_df,
        use_container_width=True,
        hide_index=True,
        height=360,
        on_select="rerun",
        selection_mode="single-row",
        key="sales_stock_pivot_table",
    )

    if piv_event and getattr(piv_event, "selection", None) and piv_event.selection.rows:
        sel_row_idx = piv_event.selection.rows[0]
        if 0 <= sel_row_idx < len(sheet2_like_df):
            clicked_sku = str(sheet2_like_df.iloc[sel_row_idx]["상품"]).strip()
            st.session_state["sales_stock_selected_sku"] = clicked_sku

    candidate_skus = sheet2_like_df["상품"].tolist()
    if candidate_skus:
        default_pick = (
            st.session_state["sales_stock_selected_sku"]
            if st.session_state["sales_stock_selected_sku"] in candidate_skus
            else candidate_skus[0]
        )
        sku_disp_map = {
            r.상품: f"{r.상품} | {r.상품명}" for r in sheet2_like_df.itertuples(index=False)
        }
        picked_me = st.selectbox(
            "🔎 선택된 ME코드의 배치(화주LOT) · 유효일자 · 박스 입수 상세 확인",
            options=candidate_skus,
            index=candidate_skus.index(default_pick),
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

    st.markdown("---")
    active_detail_brands = piv_brand_sel if piv_brand_sel else ([sel_brand_from_tab1] if sync_with_tab1 else [])
    detail_title_tag = ", ".join(active_detail_brands) if active_detail_brands else "전체 브랜드"
    st.markdown(f"#### 📋 [{detail_title_tag}] 상세 재고 내역 (센터 · 셀 · LOT · 유효일자별)")

    detail_source_df = sales_stock_base.copy()
    if active_detail_brands:
        detail_source_df = detail_source_df[detail_source_df["브랜드"].isin(active_detail_brands)]
    if str(piv_search or "").strip():
        q_s = str(piv_search).strip().lower()
        detail_source_df = detail_source_df[
            detail_source_df["상품"].str.lower().str.contains(q_s, na=False)
            | detail_source_df["상품명"].str.lower().str.contains(q_s, na=False)
        ]

    detail_cols = [
        "센터",
        "셀",
        "상품",
        "상품명",
        "브랜드",
        "최종_포트폴리오",
        "화주LOT",
        "유효일자",
        "입수량(BOX)",
        "정상환산",
        "불량환산",
        "합계수량",
    ]
    detail_df = detail_source_df[detail_cols].sort_values(by=["브랜드", "최종_포트폴리오", "상품", "유효일자"]).reset_index(drop=True)
    st.dataframe(detail_df, use_container_width=True, hide_index=True, height=340)

    st.download_button(
        label=f"📥 [{detail_title_tag}] 상세 재고내역 엑셀 다운로드",
        data=build_styled_excel_sheets({"상세재고내역": detail_df}),
        file_name=f"{detail_title_tag}_상세재고내역.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

# ==============================================================================
# TAB 3: 거래처별 출고이력 재고 조회 (2627 판매 세일즈리포트 기반)
# ==============================================================================
else:
    st.markdown('<div class="section-title">🏢 거래처별 출고 이력 제품코드 현재고 · 미보유 재고 조회</div>', unsafe_allow_html=True)
    st.caption("`2627 판매 세일즈리포트`의 **F열(담당자)**과 **A열(Customer)**을 기준으로 거래처별 출고 이력 ME코드를 추출하여 첨부된 재고파일과 대조합니다.")

    sr_df = None
    sr_source_name = ""
    if os.path.exists(DEFAULT_SALES_REPORT_FILE):
        try:
            with open(DEFAULT_SALES_REPORT_FILE, "rb") as f_sr:
                sr_df = parse_sales_report_bytes(f_sr.read(), DEFAULT_SALES_REPORT_FILE)
            sr_source_name = DEFAULT_SALES_REPORT_FILE
        except Exception as e:
            st.warning(f"⚠️ 기본 세일즈리포트 파싱 참고: {e}")

    with st.expander("📂 '2627 판매 세일즈리포트' 파일 변경/업로드 (기본 파일 자동 연결됨)", expanded=(sr_df is None)):
        uploaded_sr = st.file_uploader(
            "세일즈리포트 파일 선택 (.xlsx / .csv)",
            type=["xlsx", "xls", "csv"],
            key="uploader_sales_report_tab3",
        )
        if uploaded_sr is not None:
            sr_df = parse_sales_report_bytes(uploaded_sr.getvalue(), uploaded_sr.name)
            sr_source_name = uploaded_sr.name

    if sr_df is None or sr_df.empty:
        st.info("👆 `2627 판매 세일즈리포트.xlsx` 파일을 업로드하면 담당자 및 거래처별 출고 이력 재고 대조가 시작됩니다.")
        st.stop()

    st.success(f"✅ 세일즈리포트 연동 완료: `{sr_source_name}` (총 {len(sr_df):,}건 출고 이력)")

    managers = sorted(sr_df["담당자"].unique().tolist())
    sel_c1, sel_c2 = st.columns([1.0, 1.4])
    with sel_c1:
        picked_manager = st.selectbox(
            "1️⃣ 담당자 선택 (F열 기준)",
            options=managers,
            index=0,
            key="tab3_manager_select",
        )

    mgr_df = sr_df[sr_df["담당자"] == picked_manager].copy()
    customers_for_mgr = sorted(mgr_df["Customer"].unique().tolist())

    with sel_c2:
        picked_customer = st.selectbox(
            f"2️⃣ Customer 선택 (A열 기준 · '{picked_manager}' 담당 거래처 {len(customers_for_mgr)}곳)",
            options=customers_for_mgr,
            index=0,
            key="tab3_customer_select",
        )

    cust_hist_df = mgr_df[mgr_df["Customer"] == picked_customer].copy()
    cust_sku_summary = (
        cust_hist_df.groupby("제품코드", as_index=False)
        .agg(
            세일즈리포트_제품명=("제품명", "first"),
            출고건수=("제품코드", "count"),
            누적출고수량=("출고수량", "sum"),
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

    out_of_stock_skus = cust_sku_summary[
        ~cust_sku_summary["제품코드"].astype(str).str.strip().isin(available_codes)
        & ~cust_sku_summary["제품코드"].astype(str).str.strip().apply(map_lotion_code).isin(available_codes)
    ].copy()

    inv_ref_info = (
        inv_merged.groupby("상품", as_index=False)
        .agg(
            배치_화주LOT=("화주LOT", lambda s: ", ".join(sorted({str(x) for x in s if str(x) not in {"", "-", "nan"}})) or "-"),
            유효일자=("유효일자", lambda s: ", ".join(sorted({str(x) for x in s if str(x) not in {"", "-", "nan"}})) or "-"),
            박스_입수=("입수량(BOX)", "max"),
        )
    )
    out_of_stock_df = out_of_stock_skus.merge(
        inv_ref_info, left_on="제품코드", right_on="상품", how="left"
    ).drop(columns=["상품"], errors="ignore")
    out_of_stock_df["배치_화주LOT"] = out_of_stock_df["배치_화주LOT"].fillna("-")
    out_of_stock_df["유효일자"] = out_of_stock_df["유효일자"].fillna("-")
    out_of_stock_df["박스_입수"] = out_of_stock_df["박스_입수"].fillna(0).astype(int)
    out_of_stock_df["현재고(정상환산)"] = 0

    out_of_stock_export = out_of_stock_df[
        [
            "제품코드",
            "세일즈리포트_제품명",
            "배치_화주LOT",
            "유효일자",
            "박스_입수",
            "현재고(정상환산)",
            "출고건수",
            "누적출고수량",
        ]
    ].rename(
        columns={
            "세일즈리포트_제품명": "제품명",
            "배치_화주LOT": "배치(화주LOT)",
            "박스_입수": "박스 입수",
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

    sm1, sm2, sm3, sm4 = st.columns(4)
    sm1.metric("거래처 출고이력 SKU", f"{len(cust_sku_summary):,}종")
    sm2.metric("현재고 보유 SKU", f"{in_stock_export['제품코드'].nunique():,}종")
    sm3.metric("현재고 총 정상수량", f"{int(in_stock_export['정상환산'].sum()):,} EA")
    sm4.metric("없는 재고(결품) SKU", f"{len(out_of_stock_export):,}종")

    st.markdown(f"#### ✅ [{picked_customer}] 출고 이력 제품 중 **현재고 보유 내역** (배치 · 유효일자 · 박스 입수)")
    st.dataframe(in_stock_export, use_container_width=True, hide_index=True, height=320)

    st.markdown(f"#### 🚨 [{picked_customer}] 출고 이력 제품 중 **없는 재고 (현재고 0 / 미보유)**")
    st.dataframe(out_of_stock_export, use_container_width=True, hide_index=True, height=260)

    excel_bytes_tab3 = build_styled_excel_sheets(
        {
            "현재고_보유목록": in_stock_export,
            "없는재고_목록": out_of_stock_export,
        }
    )
    safe_cust_name = re.sub(r"[\\/*?:\[\]\s]+", "_", picked_customer).strip("_") or "거래처"
    st.download_button(
        label=f"📥 [{picked_manager}_{picked_customer}] 출고이력 재고 대조 결과 엑셀 다운로드 (배치·유효일자·박스입수 포함)",
        data=excel_bytes_tab3,
        file_name=f"{picked_manager}_{safe_cust_name}_출고이력_재고현황.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )
