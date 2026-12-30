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
    .block-container { padding-top: 3.2rem; padding-bottom: 2rem; }
    header[data-testid="stHeader"] { height: 2.6rem; background: transparent; }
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
SALES_REPORT_MONTHS_SPAN = 12

EMBEDDED_SALES_REPORT_B64 = (
    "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"
)


@st.cache_data(show_spinner=False)
def get_embedded_sales_report_df() -> pd.DataFrame:
    cols = [
        "담당자",
        "Customer",
        "제품코드",
        "제품명",
        "출고건수",
        "누적출고수량",
        "마지막출고일",
        "전체월평균출고",
        "담당자_월평균출고",
        "거래처_월평균출고",
    ]
    rows = json.loads(zlib.decompress(base64.b64decode(re.sub(r"\s+", "", EMBEDDED_SALES_REPORT_B64))).decode("utf-8"))
    if isinstance(rows, list) and len(rows) > 0:
        df_emb = pd.DataFrame(rows)
        if df_emb.shape[1] == 8:
            df_emb.columns = ["담당자", "Customer", "제품코드", "제품명", "출고건수", "누적출고수량", "마지막출고일", "전체월평균출고"]
            df_emb["담당자_월평균출고"] = df_emb["전체월평균출고"]
            df_emb["거래처_월평균출고"] = df_emb["전체월평균출고"]
        else:
            df_emb.columns = cols[: df_emb.shape[1]]
            if "담당자_월평균출고" not in df_emb.columns:
                df_emb["담당자_월평균출고"] = df_emb["전체월평균출고"]
            if "거래처_월평균출고" not in df_emb.columns:
                df_emb["거래처_월평균출고"] = df_emb["전체월평균출고"]
        df_emb["담당자"] = df_emb["담당자"].astype(str).str.strip()
        df_emb["Customer"] = df_emb["Customer"].astype(str).str.strip()
        df_emb["제품코드"] = df_emb["제품코드"].astype(str).str.strip()

        # 2026년 3월 이후 출고 기준 필터링
        last_dt = pd.to_datetime(df_emb["마지막출고일"], errors="coerce")
        df_emb = df_emb[last_dt.isna() | (last_dt >= pd.Timestamp("2026-03-01"))].copy()

        # 코드 변경된 품목 제외 (LOTION_CODE_MIGRATION 코드 제외)
        changed_codes = set(LOTION_CODE_MIGRATION.keys()) | set(LOTION_CODE_MIGRATION.values())
        df_emb = df_emb[~df_emb["제품코드"].isin(changed_codes)].copy()

        # 12개월 기준 환산
        df_emb["전체월평균출고"] = (pd.to_numeric(df_emb["누적출고수량"], errors="coerce").fillna(0.0) / float(SALES_REPORT_MONTHS_SPAN)).round(1)
        df_emb["담당자_월평균출고"] = df_emb["전체월평균출고"]
        df_emb["거래처_월평균출고"] = df_emb["전체월평균출고"]
        return df_emb[cols].reset_index(drop=True)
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
def parse_inbound_schedule_from_bytes(file_bytes: bytes, file_name: str) -> tuple[pd.DataFrame, str | None]:
    """업로드된 물류창고 엑셀의 2번째 시트(제품 입고예정일)에서 입고요청일(K열)·발주수량(L열)을 파싱합니다."""
    fname = (file_name or "").lower()
    if not fname.endswith((".xlsx", ".xlsm", ".xls")):
        return pd.DataFrame(columns=["제품코드", "입고요청일", "발주수량"]), None

    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
    sheet_names = wb.sheetnames
    if len(sheet_names) < 2:
        wb.close()
        return pd.DataFrame(columns=["제품코드", "입고요청일", "발주수량"]), None

    second_sheet = sheet_names[1]
    ws = wb[second_sheet]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()

    if len(rows) < 2:
        return pd.DataFrame(columns=["제품코드", "입고요청일", "발주수량"]), second_sheet

    raw_header = [str(h or "").strip() for h in rows[0]]
    max_len = max((len(r) for r in rows[1:] if r), default=len(raw_header))
    if len(raw_header) < max_len:
        raw_header = raw_header + [f"Col_{i}" for i in range(len(raw_header), max_len)]
    seen = {}
    header = []
    for h in raw_header:
        base = h if h else "Col"
        if base in seen:
            seen[base] += 1
            header.append(f"{base}_{seen[base]}")
        else:
            seen[base] = 0
            header.append(base)

    data_rows = [list(r)[: len(header)] + [None] * max(0, len(header) - len(r)) for r in rows[1:] if r]
    df_in = pd.DataFrame(data_rows, columns=header)

    def _col_by_pos_or_name(pos: int, candidates: tuple[str, ...]) -> str | None:
        for cand in candidates:
            for col_n in df_in.columns:
                if cand.lower() in str(col_n).strip().lower():
                    return col_n
        if pos < len(df_in.columns):
            return df_in.columns[pos]
        return None

    c_code = _col_by_pos_or_name(5, ("item code1", "item code", "제품코드", "상품코드"))
    c_qty = _col_by_pos_or_name(6, ("q'ty", "qty"))
    c_sub_in = _col_by_pos_or_name(8, ("세부 입고수량", "세부입고수량"))
    c_price = df_in.columns[8] if len(df_in.columns) > 8 else None
    c_req_dt = _col_by_pos_or_name(10, ("입고요청일", "요청일"))
    c_po_qty = _col_by_pos_or_name(11, ("발주수량",))
    c_short = _col_by_pos_or_name(13, ("최종부족수량", "부족수량"))
    c_scm_cmt = df_in.columns[18] if len(df_in.columns) > 18 else None

    if not c_code or not c_req_dt or not c_po_qty:
        return pd.DataFrame(columns=["제품코드", "입고요청일", "발주수량", "price", "scm_comments"]), second_sheet

    work = df_in.copy()
    work["_code"] = work[c_code].fillna("").astype(str).str.strip()
    work = work[(work["_code"] != "") & (work["_code"].str.lower() != "nan")].copy()

    work["_req_dt"] = pd.to_datetime(work[c_req_dt], errors="coerce")
    mask_date = work["_req_dt"] >= pd.Timestamp("2026-11-01")

    if c_sub_in and c_qty:
        s_sub = pd.to_numeric(work[c_sub_in], errors="coerce").fillna(0.0)
        s_qty = pd.to_numeric(work[c_qty], errors="coerce").fillna(0.0)
        mask_sub = s_sub < s_qty
    else:
        mask_sub = pd.Series(True, index=work.index)

    if c_short:
        s_short = pd.to_numeric(work[c_short], errors="coerce").fillna(0.0)
        mask_short = s_short > 0
    else:
        mask_short = pd.Series(True, index=work.index)

    filtered_in = work[mask_date & mask_sub & mask_short].copy()
    if filtered_in.empty:
        return pd.DataFrame(columns=["제품코드", "입고요청일", "발주수량"]), second_sheet

    filtered_in["_req_str"] = filtered_in["_req_dt"].dt.strftime("%Y-%m-%d").fillna("-")
    filtered_in["_po_num"] = pd.to_numeric(filtered_in[c_po_qty], errors="coerce").fillna(0.0)
    if c_price:
        filtered_in["_price_num"] = pd.to_numeric(filtered_in[c_price], errors="coerce").fillna(0.0)
    else:
        filtered_in["_price_num"] = 0.0
    if c_scm_cmt:
        filtered_in["_scm_cmt"] = filtered_in[c_scm_cmt].fillna("").astype(str).str.strip()
    else:
        filtered_in["_scm_cmt"] = ""

    agg_in = (
        filtered_in.groupby("_code", as_index=False)
        .agg(
            입고요청일=("_req_str", lambda s: ", ".join(sorted({str(x) for x in s if str(x) not in {"", "-", "nan"}})) or "-"),
            발주수량=("_po_num", "sum"),
            price=("_price_num", "max"),
            scm_comments=("_scm_cmt", lambda s: " / ".join(sorted({str(x) for x in s if str(x) and str(x).lower() != "nan"})) or "-"),
        )
        .rename(columns={"_code": "제품코드"})
    )
    agg_in["발주수량"] = agg_in["발주수량"].apply(
        lambda v: int(round(v)) if float(v) % 1 == 0 else round(float(v), 1)
    )
    agg_in["price"] = agg_in["price"].apply(
        lambda v: int(round(v)) if float(v) % 1 == 0 else round(float(v), 1)
    )
    return agg_in[["제품코드", "입고요청일", "발주수량", "price", "scm_comments"]], second_sheet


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
                "정상재고": pd.to_numeric(df[qty_col], errors="coerce").fillna(0.0) if qty_col else 0.0,
                "불량재고": pd.to_numeric(df["불량수량_환산"], errors="coerce").fillna(0.0)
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
                    "정상재고": r[idx_norm_conv] if idx_norm_conv < len(r) else 0,
                    "불량재고": r[idx_bad_conv] if idx_bad_conv < len(r) else 0,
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
    out["정상재고"] = pd.to_numeric(out["정상재고"], errors="coerce").fillna(0.0)
    out["불량재고"] = pd.to_numeric(out["불량재고"], errors="coerce").fillna(0.0)
    tot_num = pd.to_numeric(out["합계수량_raw"], errors="coerce")
    out["합계수량"] = tot_num.fillna(out["정상재고"] + out["불량재고"])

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


def _to_positive_int_df(df: pd.DataFrame) -> pd.DataFrame:
    """표시용 데이터프레임의 숫자 값을 양의 정수(0 이상 int)로 정규화."""
    if df is None or df.empty:
        return pd.DataFrame() if df is None else df.copy()
    out = df.copy()
    for col in out.columns:
        if pd.api.types.is_numeric_dtype(out[col]):
            s = pd.to_numeric(out[col], errors="coerce").fillna(0.0)
            s = s.clip(lower=0.0).round(0).astype(int)
            out[col] = s
    return out


def _calc_positive_int_normal_total(
    df: pd.DataFrame,
    candidates: tuple[str, ...] = ("정상재고", "합계 : 재고", "현재고(정상재고)"),
) -> int:
    if df is None or df.empty:
        return 0
    target_col = next((c for c in candidates if c in df.columns), None)
    if target_col is None:
        return 0
    work = df.copy()
    if "상품" in work.columns and str(work.iloc[-1]["상품"]).strip() == "총합계":
        work = work.iloc[:-1]
    if "제품코드" in work.columns and str(work.iloc[-1]["제품코드"]).strip() == "정상재고 합계":
        work = work.iloc[:-1]
    if "상품" in work.columns and str(work.iloc[-1]["상품"]).strip() == "정상재고 합계":
        work = work.iloc[:-1]
    s = pd.to_numeric(work[target_col], errors="coerce").fillna(0.0).clip(lower=0.0)
    return int(round(float(s.sum())))


def render_table_with_drag_sum(
    df: pd.DataFrame,
    key: str,
    height: int = 300,
    normal_col_candidates: tuple[str, ...] = ("정상재고", "합계 : 재고", "현재고(정상재고)"),
    selection_mode: str = "multi-row",
    on_select: str | None = None,
    show_footer: bool = True,
    footer_label: str = "정상재고 합계",
):
    """양의 정수 표 렌더링 + 스크롤과 무관하게 표 최하단에 고정되는 정상재고 합계 행 표시."""
    disp_df = _to_positive_int_df(df)
    total_val = _calc_positive_int_normal_total(disp_df, candidates=normal_col_candidates)
    target_col = next((c for c in normal_col_candidates if c in disp_df.columns), None)
    lbl_col = next((c for c in ("제품코드", "상품") if c in disp_df.columns), disp_df.columns[0] if len(disp_df.columns) > 0 else None)

    col_cfg = {}
    if "유효기간 충족률(%)" in disp_df.columns:
        col_cfg["유효기간 충족률(%)"] = st.column_config.ProgressColumn(
            "유효기간 충족률(%)",
            min_value=0,
            max_value=100,
            format="%d%%",
        )
    if on_select:
        ev = st.dataframe(
            disp_df,
            use_container_width=True,
            hide_index=True,
            height=height,
            column_config=col_cfg if col_cfg else None,
            on_select=on_select,
            selection_mode=selection_mode,
            key=key,
        )
    else:
        ev = st.dataframe(
            disp_df,
            use_container_width=True,
            hide_index=True,
            height=height,
            column_config=col_cfg if col_cfg else None,
            key=key,
        )

    if show_footer:
        cells_html = []
        for col in disp_df.columns:
            if col == lbl_col:
                cells_html.append(
                    f"<td style='padding:7px 10px;font-weight:700;color:#0f172a;text-align:left;white-space:nowrap;'>{footer_label}</td>"
                )
            elif target_col is not None and col == target_col:
                cells_html.append(
                    f"<td style='padding:7px 10px;font-weight:700;color:#0f172a;text-align:right;white-space:nowrap;'>{total_val:,}</td>"
                )
            else:
                cells_html.append("<td style='padding:7px 10px;'></td>")

        st.markdown(
            f"""
            <div style="
                position: sticky;
                bottom: 0;
                z-index: 20;
                width: 100%;
                overflow-x: auto;
                background: #e2e8f0;
                border: 1px solid #94a3b8;
                border-top: 2px solid #0f172a;
                border-radius: 0 0 6px 6px;
            ">
                <table style="width:100%;border-collapse:collapse;font-size:13px;">
                    <tr>{''.join(cells_html)}</tr>
                </table>
            </div>
            """,
            unsafe_allow_html=True,
        )
    return ev


def render_normal_stock_total_footer(df: pd.DataFrame, candidates: tuple[str, ...] = ("정상재고", "합계 : 재고", "현재고(정상재고)")):
    return None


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
    st.session_state["active_tab"] = "📊 브랜드 카테고리별 재고"
if "sales_stock_selected_sku" not in st.session_state:
    st.session_state["sales_stock_selected_sku"] = ""

top_l, top_r = st.columns([1.35, 1.15])
with top_l:
    st.title("📦 통합재고현황")
    st.caption("브랜드/포트폴리오 세분화 · sales stock 피벗 및 LOT/유효일자/박스입수 조회 · 거래처별 출고이력 재고 대조")

with top_r:
    _logo_b64 = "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"
    _logo_html = (
        f'<div style="display:flex;align-items:center;justify-content:flex-end;padding-top:4px;">'
        f'<img src="data:image/png;base64,{_logo_b64}" alt="MENTHOLATUM" style="height:84px;width:auto;object-fit:contain;" />'
        f'</div>'
        if _logo_b64
        else '<div style="display:flex;align-items:center;justify-content:flex-end;padding-top:4px;font-weight:900;font-size:24px;color:#0f766e;">MENTHOLATUM</div>'
    )
    st.markdown(_logo_html, unsafe_allow_html=True)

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
                    "정상재고": 0.0,
                    "불량재고": 0.0,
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

qty_metric = "정상재고"

sku_qty = inv_merged.groupby("상품", as_index=False)[["정상재고", "불량재고", "합계수량"]].sum()
sku_view = sku_classified.merge(sku_qty, on="상품", how="left").fillna(0)

TAB_1 = "🏢 거래처별 출고이력 재고 조회 (영업)"
TAB_2 = "📊 브랜드 카테고리별 재고"
TAB_3 = "📑 sales stock"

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
# TAB 1: 거래처별 출고이력 재고 조회 (영업)
# ==============================================================================
if st.session_state["active_tab"] == TAB_1:
    t3_hdr_l, t3_hdr_r = st.columns([4.2, 1.0])
    with t3_hdr_l:
        st.markdown('<div class="section-title">🏢 거래처별 출고이력 재고 조회 (영업)</div>', unsafe_allow_html=True)
    with t3_hdr_r:
        if st.button("🔄 필터 초기화", key="tab3_reset_filters_btn", use_container_width=True):
            for _k in [
                "tab3_manager_select",
                "tab3_manager_search",
                "tab3_customer_select",
                "tab3_brand_select",
                "tab3_customer_search",
            ]:
                if _k in st.session_state:
                    del st.session_state[_k]
            st.rerun()
    st.caption("코드에 내장된 판매 세일즈리포트 및 출고 이력(F열 담당자 · A열 Customer)과 업로드된 물류창고 재고파일을 대조합니다.")

    sr_df = get_embedded_sales_report_df()
    sr_df = sr_df[sr_df["담당자"] != "마케팅"].copy()

    sku_brand_lookup = dict(zip(inv_merged["상품"].astype(str).str.strip(), inv_merged["브랜드"].astype(str).str.strip()))
    for k_c, k_b in zip(master_df["제품코드"].astype(str).str.strip(), master_df["브랜드"].astype(str).str.strip()):
        if k_c not in sku_brand_lookup or sku_brand_lookup[k_c] == "미분류":
            sku_brand_lookup[k_c] = k_b

    def _resolve_sku_brand(code: str) -> str:
        c = str(code or "").strip()
        m_c = map_lotion_code(c)
        return sku_brand_lookup.get(c) or sku_brand_lookup.get(m_c) or "미분류"

    sr_df["_브랜드"] = sr_df["제품코드"].apply(_resolve_sku_brand)

    managers = sorted([m for m in sr_df["담당자"].dropna().astype(str).str.strip().unique().tolist() if m and m != "마케팅"])
    if not managers:
        st.warning("담당자 데이터가 비어 있습니다.")
        st.stop()
    picked_manager = st.selectbox(
        "1️⃣ 담당자 선택 (F열 기준 · 마케팅 제외)",
        options=managers,
        index=0,
        key="tab3_manager_select",
    )

    mgr_df = sr_df[sr_df["담당자"] == picked_manager].copy()

    mgr_search = st.text_input(
        "🔍 담당자 출고이력 내 제품코드 / 제품명 검색",
        placeholder="예: ME00621, 스프레이, 립...",
        key="tab3_manager_search",
    )
    if str(mgr_search or "").strip():
        q_m = str(mgr_search).strip().lower()
        mgr_df = mgr_df[
            mgr_df["제품코드"].str.lower().str.contains(q_m, na=False)
            | mgr_df["제품명"].str.lower().str.contains(q_m, na=False)
        ].copy()

    customers_for_mgr = sorted(mgr_df["Customer"].unique().tolist())
    customer_options = ["전체 (담당자 출고 전체 코드)"] + customers_for_mgr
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

    f_col1, f_col2 = st.columns([1.2, 1.8])
    with f_col1:
        avail_brands_tab3 = sorted(
            set(scope_hist_df["_브랜드"].dropna().astype(str).str.strip().tolist())
            | set(inv_merged["브랜드"].dropna().astype(str).str.strip().tolist())
        )
        picked_brand_tab3 = st.selectbox(
            "3️⃣ 브랜드 선택 (전체 시 '전체')",
            options=["전체"] + avail_brands_tab3,
            index=0,
            key="tab3_brand_select",
        )
    with f_col2:
        cust_search = st.text_input(
            "🔍 선택된 거래처/범위 내 제품코드 / 제품명 검색",
            placeholder="예: ME00421, 아크네스, 클렌저...",
            key="tab3_customer_search",
        )

    if picked_brand_tab3 != "전체":
        scope_hist_df = scope_hist_df[scope_hist_df["_브랜드"] == picked_brand_tab3].copy()

    if str(cust_search or "").strip():
        q_c = str(cust_search).strip().lower()
        scope_hist_df = scope_hist_df[
            scope_hist_df["제품코드"].str.lower().str.contains(q_c, na=False)
            | scope_hist_df["제품명"].str.lower().str.contains(q_c, na=False)
        ].copy()

    avg_col_target = "담당자_월평균출고" if is_all_customers else "거래처_월평균출고"
    cust_sku_summary = (
        scope_hist_df.groupby("제품코드", as_index=False)
        .agg(
            세일즈리포트_제품명=("제품명", "first"),
            거래처수=("Customer", "nunique"),
            출고건수=("출고건수", "sum"),
            누적출고수량=("누적출고수량", "sum"),
            마지막출고일자=("마지막출고일", lambda s: max([str(x) for x in s if str(x) not in {"", "-", "nan"}] or ["-"])),
            월평균출고수량=(avg_col_target, "max"),
        )
        .sort_values(by=["누적출고수량", "제품코드"], ascending=[False, True])
        .reset_index(drop=True)
    )

    inv_positive = inv_merged[pd.to_numeric(inv_merged["정상재고"], errors="coerce").fillna(0) > 0].copy()
    if picked_brand_tab3 != "전체":
        inv_positive = inv_positive[inv_positive["브랜드"] == picked_brand_tab3].copy()
    if str(cust_search or "").strip():
        q_c = str(cust_search).strip().lower()
        inv_positive = inv_positive[
            inv_positive["상품"].str.lower().str.contains(q_c, na=False)
            | inv_positive["상품명"].str.lower().str.contains(q_c, na=False)
        ].copy()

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

    inv_box_info = (
        inv_merged.groupby("상품", as_index=False)
        .agg(박스_입수=("입수량(BOX)", "max"))
    )
    out_of_stock_df = out_of_stock_skus.merge(
        inv_box_info, left_on="제품코드", right_on="상품", how="left"
    ).drop(columns=["상품"], errors="ignore")
    out_of_stock_df["박스_입수"] = out_of_stock_df["박스_입수"].fillna(0).astype(int)
    out_of_stock_df["현재고(정상재고)"] = 0

    out_of_stock_export = out_of_stock_df[
        [
            "제품코드",
            "세일즈리포트_제품명",
            "박스_입수",
            "마지막출고일자",
            "월평균출고수량",
            "출고건수",
            "누적출고수량",
        ]
    ].rename(
        columns={
            "제품코드": "상품",
            "세일즈리포트_제품명": "상품명",
            "박스_입수": "박스입수",
            "마지막출고일자": "마지막 출고일자",
            "월평균출고수량": "한달 평균 출고수량",
            "출고건수": "출고건수(한달 단위)",
            "누적출고수량": f"누적 출고수량({SALES_REPORT_MONTHS_SPAN}개월)",
        }
    )

    # 채널별 최소 잔여 유효일자 기준 (올리브영: 545일, 쿠팡: 365일, 다이소: 734일, 편의점: 545일)
    _cust_norm = str(picked_customer or "").replace(" ", "").lower()
    _min_rem_days = None
    if not is_all_customers:
        if "올리브영" in _cust_norm:
            _min_rem_days = 545
        elif "쿠팡" in _cust_norm:
            _min_rem_days = 365
        elif "다이소" in _cust_norm:
            _min_rem_days = 734
        elif any(k in _cust_norm for k in ("편의점", "gs25", "cu", "세븐일레븐", "이마트24", "bgf", "코리아세븐", "미니스톱")):
            _min_rem_days = 545

    in_stock_filtered = in_stock_rows.copy()
    if _min_rem_days is not None and not in_stock_filtered.empty:
        _rem_num = pd.to_numeric(in_stock_filtered["잔여일수"], errors="coerce")
        in_stock_filtered = in_stock_filtered[_rem_num.isna() | (_rem_num >= _min_rem_days)].copy()

    def _calc_rem_days_from_exp(exp_str: str) -> int:
        s = str(exp_str or "").strip()
        if not s or s in {"X", "-", "nan"}:
            return 0
        dt_exp = pd.to_datetime(s, errors="coerce")
        if pd.isna(dt_exp):
            return 0
        return max(0, int((dt_exp.date() - today_ref).days))

    in_stock_calc = in_stock_filtered.copy()
    if not in_stock_calc.empty:
        in_stock_calc["_rem_days_int"] = in_stock_calc["유효일자"].apply(_calc_rem_days_from_exp)
        in_stock_calc["_req_days_int"] = int(_min_rem_days) if _min_rem_days is not None else 365
        in_stock_calc["_gauge_pct"] = (
            (in_stock_calc["_rem_days_int"] / float(in_stock_calc["_req_days_int"])) * 100.0
        ).clip(0, 100).round(0).astype(int)
    else:
        in_stock_calc["_rem_days_int"] = pd.Series(dtype=int)
        in_stock_calc["_req_days_int"] = pd.Series(dtype=int)
        in_stock_calc["_gauge_pct"] = pd.Series(dtype=int)

    in_stock_export = (
        in_stock_calc.groupby(["상품", "화주LOT"], as_index=False)
        .agg(
            상품명=("상품명", "first"),
            브랜드=("브랜드", "first"),
            박스입수=("입수량(BOX)", "max"),
            정상재고=("정상재고", "sum"),
            불량재고=("불량재고", "sum"),
            합계수량=("합계수량", "sum"),
            배치_잔여일수=("_rem_days_int", "min"),
            채널_필요잔여일수=("_req_days_int", "max"),
            유효기간_충족률_pct=("_gauge_pct", "min"),
            유효일자=("유효일자", "min"),
        )
        .rename(
            columns={
                "화주LOT": "배치",
                "배치_잔여일수": "잔여일수",
                "채널_필요잔여일수": "필요잔여일수",
                "유효기간_충족률_pct": "유효기간 충족률(%)",
            }
        )[
            [
                "상품",
                "상품명",
                "브랜드",
                "박스입수",
                "정상재고",
                "불량재고",
                "합계수량",
                "배치",
                "유효일자",
                "잔여일수",
                "필요잔여일수",
                "유효기간 충족률(%)",
            ]
        ]
        .sort_values(by=["상품", "유효일자", "배치"])
        .reset_index(drop=True)
    )

    # 한 달치 평균 출고수량(12개월 평균)보다 현재고가 적은 제품코드
    sku_cur_stock = (
        inv_positive.groupby("상품", as_index=False)
        .agg(
            박스_입수=("입수량(BOX)", "max"),
            현재고_정상재고=("정상재고", "sum"),
        )
    )
    sku_cur_stock["_mapped_code"] = sku_cur_stock["상품"].astype(str).str.strip().apply(map_lotion_code)

    low_stock_candidates = cust_sku_summary.copy()
    low_stock_candidates["_mapped_code"] = low_stock_candidates["제품코드"].astype(str).str.strip().apply(map_lotion_code)

    stock_by_mapped = (
        sku_cur_stock.groupby("_mapped_code", as_index=False)
        .agg(
            박스_입수=("박스_입수", "max"),
            현재고_정상재고=("현재고_정상재고", "sum"),
        )
    )

    low_merged = low_stock_candidates.merge(stock_by_mapped, on="_mapped_code", how="left")
    low_merged["현재고_정상재고"] = low_merged["현재고_정상재고"].fillna(0.0)
    low_merged["박스_입수"] = low_merged["박스_입수"].fillna(0).astype(int)

    below_monthly_df = low_merged[
        (low_merged["월평균출고수량"] > 0)
        & (low_merged["현재고_정상재고"] < low_merged["월평균출고수량"])
    ].copy()
    below_monthly_df["부족수량(월평균대비)"] = (
        below_monthly_df["월평균출고수량"] - below_monthly_df["현재고_정상재고"]
    ).round(1)
    below_monthly_df = below_monthly_df.sort_values(
        by=["부족수량(월평균대비)", "제품코드"], ascending=[False, True]
    ).reset_index(drop=True)

    inbound_df, _inbound_sheet = parse_inbound_schedule_from_bytes(
        uploaded_inv.getvalue(), uploaded_inv.name
    )
    if not inbound_df.empty:
        inbound_df["_mapped_code"] = inbound_df["제품코드"].astype(str).str.strip().apply(map_lotion_code)
        inb_by_code = inbound_df.groupby("제품코드", as_index=False).agg(
            입고요청일=("입고요청일", lambda s: ", ".join(sorted({str(x) for x in s if str(x) not in {"", "-", "nan"}})) or "-"),
            발주수량=("발주수량", "sum"),
            price=("price", "max"),
            scm_comments=("scm_comments", lambda s: " / ".join(sorted({str(x) for x in s if str(x) not in {"", "-", "nan"}})) or "-"),
        )
        inb_by_mapped = inbound_df.groupby("_mapped_code", as_index=False).agg(
            입고요청일_m=("입고요청일", lambda s: ", ".join(sorted({str(x) for x in s if str(x) not in {"", "-", "nan"}})) or "-"),
            발주수량_m=("발주수량", "sum"),
            price_m=("price", "max"),
            scm_comments_m=("scm_comments", lambda s: " / ".join(sorted({str(x) for x in s if str(x) not in {"", "-", "nan"}})) or "-"),
        )
        below_monthly_df = below_monthly_df.merge(inb_by_code, on="제품코드", how="left")
        below_monthly_df = below_monthly_df.merge(inb_by_mapped, on="_mapped_code", how="left")
        below_monthly_df["입고요청일"] = below_monthly_df["입고요청일"].fillna(below_monthly_df["입고요청일_m"]).fillna("-")
        below_monthly_df["발주수량"] = below_monthly_df["발주수량"].fillna(below_monthly_df["발주수량_m"]).fillna("-")
        below_monthly_df["price"] = below_monthly_df["price"].fillna(below_monthly_df["price_m"]).fillna(0)
        below_monthly_df["scm_comments"] = below_monthly_df["scm_comments"].fillna(below_monthly_df["scm_comments_m"]).fillna("-")
    else:
        below_monthly_df["입고요청일"] = "-"
        below_monthly_df["발주수량"] = "-"
        below_monthly_df["price"] = 0
        below_monthly_df["scm_comments"] = "-"

    def _to_month_only_str(val: str) -> str:
        raw = str(val or "").strip()
        if not raw or raw in {"-", "nan"}:
            return "-"
        parts = [p.strip() for p in raw.split(",") if p.strip() and p.strip() not in {"-", "nan"}]
        months = []
        for p in parts:
            m_match = re.match(r"^(\d{4}-\d{2})", p)
            months.append(m_match.group(1) if m_match else p)
        uniq_m = sorted(set(months))
        return ", ".join(uniq_m) if uniq_m else "-"

    below_monthly_df["입고요청일"] = below_monthly_df["입고요청일"].apply(_to_month_only_str)

    below_monthly_view = below_monthly_df[
        [
            "제품코드",
            "세일즈리포트_제품명",
            "박스_입수",
            "현재고_정상재고",
            "월평균출고수량",
            "입고요청일",
            "발주수량",
            "price",
            "scm_comments",
        ]
    ].rename(
        columns={
            "제품코드": "상품",
            "세일즈리포트_제품명": "상품명",
            "박스_입수": "박스입수",
            "현재고_정상재고": "정상재고",
            "월평균출고수량": "한달평균출고수량",
            "입고요청일": "입고요청일",
            "scm_comments": "scm comments",
        }
    )

    sm1, sm2, sm3, sm4, sm5 = st.columns(5)
    sm1.metric("조회 범위 출고이력 SKU", f"{len(cust_sku_summary):,}종")
    sm2.metric("현재고 보유 SKU", f"{in_stock_export['상품'].nunique():,}종")
    sm3.metric("현재고 총 정상수량", f"{int(round(float(pd.to_numeric(in_stock_export['정상재고'], errors='coerce').fillna(0.0).clip(lower=0.0).sum()))):,} EA")
    sm4.metric("없는 재고(결품) SKU", f"{len(out_of_stock_export):,}종")
    sm5.metric("한달 평균 미달 SKU", f"{len(below_monthly_view):,}종")

    st.markdown(f"#### ✅ [{target_scope_label}] 출고 이력 제품 중 **현재고 보유 내역** (배치 · 유효일자 · 박스 입수)")
    st.caption("💡 표에서 행/셀을 드래그 또는 클릭 선택하면 아래에 **선택된 재고(정상재고/불량재고/합계수량) 합산**이 표시됩니다.")
    in_stock_event = render_table_with_drag_sum(
        in_stock_export,
        key="tab3_in_stock_table",
        height=300,
        on_select="rerun",
        selection_mode="multi-row",
    )
    render_normal_stock_total_footer(in_stock_export, candidates=("정상재고",))
    sel_rows = (
        in_stock_event.selection.rows
        if (in_stock_event and getattr(in_stock_event, "selection", None) and in_stock_event.selection.rows)
        else []
    )
    if sel_rows:
        valid_sel = [r for r in sel_rows if 0 <= r < len(in_stock_export)]
        sub_sel = in_stock_export.iloc[valid_sel]
        sum_norm = int(round(pd.to_numeric(sub_sel["정상재고"], errors="coerce").fillna(0).sum()))
        sum_bad = int(round(pd.to_numeric(sub_sel["불량재고"], errors="coerce").fillna(0).sum()))
        sum_tot = int(round(pd.to_numeric(sub_sel["합계수량"], errors="coerce").fillna(0).sum()))
        st.info(
            f"📌 **선택({len(valid_sel):,}행) 재고 합산** → "
            f"정상재고: **{sum_norm:,} EA** · 불량재고: **{sum_bad:,} EA** · 합계수량: **{sum_tot:,} EA**"
        )

    safe_scope_name = re.sub(r"[\/*?:\[\]\s]+", "_", target_scope_label).strip("_") or "거래처"
    st.download_button(
        label=f"📥 [{target_scope_label}] 현재고 보유 내역 엑셀 다운로드 (배치·유효일자·박스입수)",
        data=build_styled_excel_sheets({"현재고_보유내역": in_stock_export}),
        file_name=f"{safe_scope_name}_현재고_보유내역.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )

    st.markdown(f"#### 🚨 [{target_scope_label}] 출고 이력 제품 중 **없는 재고 (현재고 0 / 미보유 · 마지막 출고일자)**")
    render_table_with_drag_sum(out_of_stock_export, key="tab3_out_of_stock_table", height=240, show_footer=False)
    render_normal_stock_total_footer(out_of_stock_export, candidates=("현재고(정상재고)", "정상재고"))

    st.markdown(f"#### ⚠️ [{target_scope_label}] **한 달치 평균 출고수량({SALES_REPORT_MONTHS_SPAN}개월 평균)보다 현재고가 적은 제품코드** · 입고요청일 <small style=\"color:#64748b;\">예상</small>", unsafe_allow_html=True)
    render_table_with_drag_sum(below_monthly_view, key="tab3_below_monthly_table", height=240, show_footer=False)
    render_normal_stock_total_footer(below_monthly_view, candidates=("현재고(정상재고)", "정상재고"))

# ==============================================================================
# TAB 2: 브랜드 카테고리별 재고
# ==============================================================================
elif st.session_state["active_tab"] == TAB_2:
    qty_metric = st.radio(
        "수량 기준 선택",
        options=["정상재고", "합계수량", "불량재고"],
        format_func=lambda x: {
            "정상재고": "정상재고 (재고 EA)",
            "합계수량": "총재고 (정상+불량 합계)",
            "불량재고": "불량재고 (재고 EA)",
        }[x],
        horizontal=True,
        key="tab1_qty_metric_radio",
    )

    lotion_stock_qty = int(inv_merged[inv_merged["브랜드"] == "Lotion"][qty_metric].sum())

    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("선택 기준 총 재고 (EA)", f"{int(inv_merged[qty_metric].sum()):,}")
    k2.metric("Acnes", f"{int(inv_merged[inv_merged['브랜드'] == 'Acnes'][qty_metric].sum()):,}")
    k3.metric("Lipcare", f"{int(inv_merged[inv_merged['브랜드'] == 'Lipcare'][qty_metric].sum()):,}")
    k4.metric("HADALABO", f"{int(inv_merged[inv_merged['브랜드'] == 'HADALABO'][qty_metric].sum()):,}")
    k5.metric("로션 재고", f"{lotion_stock_qty:,}")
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

    if sel_brand == "Hot&Cool":
        hc_sku = (
            brand_rows.groupby(["상품", "상품명"], as_index=False)[qty_metric]
            .sum()
            .sort_values(by=qty_metric, ascending=False)
        )
        hc_chart_df = hc_sku.rename(columns={"상품": "제품코드", qty_metric: "재고수량(EA)"})
        c_left, c_right = st.columns([1.2, 1.8])
        with c_left:
            st.bar_chart(
                data=hc_chart_df,
                x="제품코드",
                y="재고수량(EA)",
                color="제품코드",
                height=320,
                use_container_width=True,
            )
        with c_right:
            st.dataframe(hc_chart_df[["제품코드", "상품명", "재고수량(EA)"]], use_container_width=True, hide_index=True, height=320)
    elif sel_brand in PORTFOLIO_OPTIONS:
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

# ==============================================================================
# TAB 3: sales stock (피벗 + 클릭 시 즉시 배치·유효일자·박스입수 상세 연동)
# ==============================================================================
else:
    st.markdown('<div class="section-title">📑 sales stock</div>', unsafe_allow_html=True)

    sales_stock_base = inv_merged[
        ~inv_merged["셀"].astype(str).str.strip().str.lower().str.startswith("rr", na=False)
    ].copy()

    piv_grp = (
        sales_stock_base.groupby(["상품", "상품명", "브랜드", "최종_포트폴리오"], as_index=False)
        .agg(
            합계_재고=("정상재고", "sum"),
            합계_불량=("불량재고", "sum"),
            합계_총재고=("합계수량", "sum"),
        )
    )
    piv_grp["합계_재고"] = piv_grp["합계_재고"].round(0).astype(int)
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
        piv_hide_zero = st.checkbox("합계 : 재고 0 제외", value=True, key="piv_sheet2_hide_zero")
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
        view_piv = view_piv[view_piv["합계_재고"] > 0]
    if str(piv_search or "").strip():
        q_s = str(piv_search).strip().lower()
        view_piv = view_piv[
            view_piv["상품"].str.lower().str.contains(q_s, na=False)
            | view_piv["상품명"].str.lower().str.contains(q_s, na=False)
        ]

    view_piv = view_piv.sort_values(by=["상품", "상품명"]).reset_index(drop=True)

    sheet2_like_df = view_piv[["상품", "상품명", "합계_재고", "합계_불량"]].rename(
        columns={"합계_재고": "합계 : 재고", "합계_불량": "합계 : 불량"}
    )

    tot_재고 = int(round(float(pd.to_numeric(sheet2_like_df["합계 : 재고"], errors="coerce").fillna(0.0).clip(lower=0.0).sum()))) if not sheet2_like_df.empty else 0
    tot_불량 = int(round(float(pd.to_numeric(sheet2_like_df["합계 : 불량"], errors="coerce").fillna(0.0).clip(lower=0.0).sum()))) if not sheet2_like_df.empty else 0

    total_row_df = pd.DataFrame(
        [{"상품": "총합계", "상품명": "", "합계 : 재고": tot_재고, "합계 : 불량": tot_불량}]
    )
    display_sheet2_df = pd.concat([sheet2_like_df, total_row_df], ignore_index=True)

    pm1, pm2, pm3 = st.columns(3)
    pm1.metric("피벗 품목 수", f"{len(sheet2_like_df):,}종")
    pm2.metric("합계 : 재고(정상)", f"{tot_재고:,}")
    pm3.metric("합계 : 불량", f"{tot_불량:,}")

    st.caption("👇 아래 피벗 표에서 **상품코드(ME코드) 행을 클릭**하면 바로 아래에 해당 제품의 **배치(화주LOT) · 유효일자 · 박스 입수**가 즉시 표시됩니다.")
    piv_event = render_table_with_drag_sum(
        sheet2_like_df,
        key="sales_stock_pivot_table",
        height=360,
        normal_col_candidates=("합계 : 재고",),
        on_select="rerun",
        selection_mode="single-row",
    )
    render_normal_stock_total_footer(sheet2_like_df, candidates=("합계 : 재고",))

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
            ["상품", "상품명", "입수량(BOX)", "정상재고", "불량재고", "합계수량", "화주LOT", "유효일자"]
        ].rename(columns={"화주LOT": "배치", "입수량(BOX)": "박스입수"})

        me_lot_df = me_lot_df.sort_values(by=["유효일자", "배치"]).reset_index(drop=True)
        render_table_with_drag_sum(me_lot_df, key="sales_stock_lot_table", height=220)
        render_normal_stock_total_footer(me_lot_df, candidates=("정상재고",))

    full_sales_stock_df = (
        piv_grp[["상품", "상품명", "브랜드", "최종_포트폴리오", "합계_재고", "합계_불량", "합계_총재고"]]
        .rename(
            columns={
                "합계_재고": "합계 : 재고",
                "합계_불량": "합계 : 불량",
                "합계_총재고": "합계 : 총재고",
            }
        )
        .sort_values(by=["브랜드", "상품"])
        .reset_index(drop=True)
    )
    st.download_button(
        label="📥 전체 sales stock 엑셀 다운로드",
        data=build_styled_excel_sheets({
            "전체_sales_stock": full_sales_stock_df,
            "sales_stock_피벗": display_sheet2_df,
        }),
        file_name="전체_sales_stock.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )
