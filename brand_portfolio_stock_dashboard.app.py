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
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
Adyb1TkBeIXxGIT/9v8Ajlnd7w==
"""


@st.cache_data(show_spinner=False)
def get_embedded_sales_report_df() -> pd.DataFrame:
    raw_bytes = zlib.decompress(base64.b64decode(EMBEDDED_SALES_REPORT_B64.strip()))
    rows = json.loads(raw_bytes.decode("utf-8"))
    return pd.DataFrame(rows, columns=["담당자", "Customer", "제품코드", "제품명", "출고건수", "누적출고수량"])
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
# TAB 3: 거래처별 출고이력 재고 조회 (고정 세일즈리포트 기반)
# ==============================================================================
else:
    st.markdown('<div class="section-title">🏢 거래처별 출고 이력 제품코드 현재고 · 미보유 재고 조회</div>', unsafe_allow_html=True)
    st.caption("코드에 내장된 판매 세일즈리포트(F열 담당자 · A열 Customer 분석 데이터)와 업로드된 물류창고 재고파일을 자동으로 대조합니다.")

    sr_df = get_embedded_sales_report_df()
    st.success(f"✅ 내장 판매 세일즈리포트 자동 적용 완료 (담당자 {sr_df['담당자'].nunique()}명 · 거래처 {sr_df['Customer'].nunique()}곳 · 품목이력 {len(sr_df):,}건)")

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
            출고건수=("출고건수", "sum"),
            누적출고수량=("누적출고수량", "sum"),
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
