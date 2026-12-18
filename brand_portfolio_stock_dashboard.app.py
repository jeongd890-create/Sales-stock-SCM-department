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
SALES_REPORT_MONTHS_SPAN = 21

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
        return df_emb[cols]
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
    c_req_dt = _col_by_pos_or_name(10, ("입고요청일", "요청일"))
    c_po_qty = _col_by_pos_or_name(11, ("발주수량",))
    c_short = _col_by_pos_or_name(13, ("최종부족수량", "부족수량"))

    if not c_code or not c_req_dt or not c_po_qty:
        return pd.DataFrame(columns=["제품코드", "입고요청일", "발주수량"]), second_sheet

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

    agg_in = (
        filtered_in.groupby("_code", as_index=False)
        .agg(
            입고요청일=("_req_str", lambda s: ", ".join(sorted({str(x) for x in s if str(x) not in {"", "-", "nan"}})) or "-"),
            발주수량=("_po_num", "sum"),
        )
        .rename(columns={"_code": "제품코드"})
    )
    agg_in["발주수량"] = agg_in["발주수량"].apply(
        lambda v: int(round(v)) if float(v) % 1 == 0 else round(float(v), 1)
    )
    return agg_in[["제품코드", "입고요청일", "발주수량"]], second_sheet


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


def _append_normal_stock_total_row(
    df: pd.DataFrame,
    candidates: tuple[str, ...] = ("정상재고", "합계 : 재고", "현재고(정상재고)"),
    label_col: str | None = None,
) -> pd.DataFrame:
    """표의 일부로 '정상재고 합계' 1행만 추가(나머지 행/열 합계는 빈칸/대시 처리)."""
    if df is None:
        return pd.DataFrame()
    out = df.copy()
    target_col = next((c for c in candidates if c in out.columns), None)
    if target_col is None or out.empty:
        total_val = 0
    else:
        s = pd.to_numeric(out[target_col], errors="coerce").fillna(0.0)
        if "상품" in out.columns and str(out.iloc[-1]["상품"]).strip() == "총합계":
            s = s.iloc[:-1]
            out = out.iloc[:-1].copy()
        val = float(s.sum())
        total_val = int(round(val)) if val % 1 == 0 else round(val, 2)

    lbl_c = label_col or next((c for c in ("제품코드", "상품") if c in out.columns), out.columns[0] if len(out.columns) > 0 else None)
    row_dict = {}
    for col in out.columns:
        if col == lbl_c:
            row_dict[col] = "정상재고 합계"
        elif col == target_col:
            row_dict[col] = total_val
        else:
            row_dict[col] = ""
    return pd.concat([out, pd.DataFrame([row_dict])], ignore_index=True)


def render_table_with_drag_sum(
    df: pd.DataFrame,
    key: str,
    height: int = 300,
    normal_col_candidates: tuple[str, ...] = ("정상재고", "합계 : 재고", "현재고(정상재고)"),
    selection_mode: str = "multi-row",
    on_select: str | None = None,
):
    """정상재고 합계를 표의 고정 하단 행으로 포함해 렌더링하고, 마우스 드래그 시 마우스 왼쪽에 숫자 합계를 표시."""
    import streamlit.components.v1 as components

    table_df = _append_normal_stock_total_row(df, candidates=normal_col_candidates)

    def _style_last_row(row):
        if row.name == len(table_df) - 1:
            return ["background-color: #f1f5f9; font-weight: 700; color: #0f172a; border-top: 2px solid #475569;"] * len(row)
        return [""] * len(row)

    styled = table_df.style.apply(_style_last_row, axis=1)

    if on_select:
        ev = st.dataframe(
            styled,
            use_container_width=True,
            hide_index=True,
            height=height,
            on_select=on_select,
            selection_mode=selection_mode,
            key=key,
        )
    else:
        ev = st.dataframe(styled, use_container_width=True, hide_index=True, height=height, key=key)

    components.html(
        f"""
        <script>
        (function() {{
            const pWin = window.parent;
            const pDoc = pWin.document;
            const BADGE_ID = "tm_drag_sum_left_badge";

            function ensureBadge() {{
                let badge = pDoc.getElementById(BADGE_ID);
                if (!badge) {{
                    badge = pDoc.createElement("div");
                    badge.id = BADGE_ID;
                    badge.style.cssText = [
                        "position: fixed",
                        "z-index: 999999",
                        "pointer-events: none",
                        "display: none",
                        "background: #0f172a",
                        "color: #ffffff",
                        "font-family: 'Malgun Gothic', sans-serif",
                        "font-size: 12.5px",
                        "font-weight: 700",
                        "padding: 5px 10px",
                        "border-radius: 6px",
                        "box-shadow: 0 4px 12px rgba(15, 23, 42, 0.25)",
                        "white-space: nowrap",
                        "transform: translate(-100%, -50%)"
                    ].join(";");
                    pDoc.body.appendChild(badge);
                }}
                return badge;
            }}

            function parseNum(v) {{
                if (v === null || v === undefined) return null;
                const s = String(v).trim().replace(/,/g, "").replace(/EA$/i, "").trim();
                if (!s || !/^-?\\d+(\\.\\d+)?$/.test(s)) return null;
                const n = Number(s);
                return Number.isFinite(n) ? n : null;
            }}

            function collectDraggedNumbers(sel) {{
                const nums = [];
                if (!sel || sel.rangeCount === 0 || sel.isCollapsed) return nums;
                const range = sel.getRangeAt(0);
                const container = range.commonAncestorContainer;
                const rootEl = container.nodeType === 1 ? container : container.parentElement;
                const tableRoot = rootEl ? rootEl.closest('[data-testid="stDataFrame"], table, [role="grid"]') : null;

                if (tableRoot) {{
                    const cells = tableRoot.querySelectorAll('td, th, [role="gridcell"]');
                    cells.forEach(c => {{
                        if (sel.containsNode(c, true)) {{
                            const n = parseNum(c.innerText || c.textContent);
                            if (n !== null) nums.push(n);
                        }}
                    }});
                }}
                if (nums.length === 0) {{
                    const raw = sel.toString();
                    raw.split(/[\\r\\n\\t]+/).forEach(line => {{
                        line.split(/\\s+/).forEach(tok => {{
                            const n = parseNum(tok);
                            if (n !== null) nums.push(n);
                        }});
                    }});
                }}
                return nums;
            }}

            if (!pDoc.__tmLeftDragSumBound) {{
                pDoc.__tmLeftDragSumBound = true;
                let lastMouseX = 0;
                let lastMouseY = 0;

                pDoc.addEventListener("mousemove", (e) => {{
                    lastMouseX = e.clientX;
                    lastMouseY = e.clientY;
                }}, true);

                pDoc.addEventListener("mouseup", (e) => {{
                    const mx = (e && typeof e.clientX === "number" && e.clientX > 0) ? e.clientX : lastMouseX;
                    const my = (e && typeof e.clientY === "number" && e.clientY > 0) ? e.clientY : lastMouseY;
                    setTimeout(() => {{
                        const badge = ensureBadge();
                        const sel = pWin.getSelection ? pWin.getSelection() : null;
                        const nums = collectDraggedNumbers(sel);
                        if (nums.length > 0) {{
                            const sum = nums.reduce((a, b) => a + b, 0);
                            const fmt = Number.isInteger(sum) ? sum.toLocaleString() : sum.toLocaleString(undefined, {{maximumFractionDigits: 2}});
                            badge.textContent = `합계: ${{fmt}}`;
                            let anchorX = mx - 14;
                            let anchorY = my;
                            if (sel && sel.rangeCount > 0) {{
                                const rect = sel.getRangeAt(0).getBoundingClientRect();
                                if (rect && (rect.left > 0 || rect.top > 0)) {{
                                    anchorX = Math.max(8, rect.left - 12);
                                    anchorY = rect.top + rect.height / 2;
                                }}
                            }}
                            badge.style.left = `${{anchorX}}px`;
                            badge.style.top = `${{anchorY}}px`;
                            badge.style.display = "block";
                        }} else {{
                            badge.style.display = "none";
                        }}
                    }}, 20);
                }}, true);

                pDoc.addEventListener("mousedown", (e) => {{
                    const badge = pDoc.getElementById(BADGE_ID);
                    if (badge && (!e.buttons || e.buttons === 1)) {{
                        badge.style.display = "none";
                    }}
                }}, true);
            }}
        }})();
        </script>
        """,
        height=0,
    )
    return ev


def render_normal_stock_total_footer(df: pd.DataFrame, candidates: tuple[str, ...] = ("정상재고", "합계 : 재고", "현재고(정상재고)")):
    """정상재고 합계는 표 내부 고정 하단 행으로 처리하므로 별도 하단 배너는 미표시."""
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

TAB_1 = "📊 브랜드·포트폴리오 현황 & 매핑 수정"
TAB_2 = "📑 sales stock"
TAB_3 = "🏢 거래처별 출고이력 재고 조회 (영업)"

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

    tot_재고 = int(sheet2_like_df["합계 : 재고"].sum()) if not sheet2_like_df.empty else 0
    tot_불량 = int(sheet2_like_df["합계 : 불량"].sum()) if not sheet2_like_df.empty else 0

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
            ["상품", "상품명", "센터", "셀", "화주LOT", "유효일자", "입수량(BOX)", "정상재고", "불량재고", "합계수량"]
        ].rename(columns={"화주LOT": "배치(화주LOT)", "입수량(BOX)": "박스 입수"})

        me_lot_df = me_lot_df.sort_values(by=["유효일자", "배치(화주LOT)", "센터", "셀"]).reset_index(drop=True)
        render_table_with_drag_sum(me_lot_df, key="sales_stock_lot_table", height=220)
        render_normal_stock_total_footer(me_lot_df, candidates=("정상재고",))

    st.download_button(
        label="📥 sales stock 피벗 엑셀 다운로드",
        data=build_styled_excel_sheets({"sales stock": display_sheet2_df}),
        file_name="sales_stock.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

# ==============================================================================
# TAB 3: 거래처별 출고이력 재고 조회 (영업)
# ==============================================================================
else:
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
            "현재고(정상재고)",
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

    in_stock_export = (
        in_stock_filtered[
            [
                "상품",
                "상품명",
                "브랜드",
                "최종_포트폴리오",
                "화주LOT",
                "유효일자",
                "입수량(BOX)",
                "정상재고",
                "불량재고",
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
        )
        inb_by_mapped = inbound_df.groupby("_mapped_code", as_index=False).agg(
            입고요청일_m=("입고요청일", lambda s: ", ".join(sorted({str(x) for x in s if str(x) not in {"", "-", "nan"}})) or "-"),
            발주수량_m=("발주수량", "sum"),
        )
        below_monthly_df = below_monthly_df.merge(inb_by_code, on="제품코드", how="left")
        below_monthly_df = below_monthly_df.merge(inb_by_mapped, on="_mapped_code", how="left")
        below_monthly_df["입고요청일"] = below_monthly_df["입고요청일"].fillna(below_monthly_df["입고요청일_m"]).fillna("-")
        below_monthly_df["발주수량"] = below_monthly_df["발주수량"].fillna(below_monthly_df["발주수량_m"]).fillna("-")
    else:
        below_monthly_df["입고요청일"] = "-"
        below_monthly_df["발주수량"] = "-"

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
            "부족수량(월평균대비)",
            "마지막출고일자",
            "입고요청일",
            "발주수량",
        ]
    ].rename(
        columns={
            "세일즈리포트_제품명": "제품명",
            "박스_입수": "박스 입수",
            "현재고_정상재고": "현재고(정상재고)",
            "월평균출고수량": "한달 평균 출고수량",
            "마지막출고일자": "마지막 출고일자",
            "입고요청일": "입고요청일 (예상)",
        }
    )

    sm1, sm2, sm3, sm4, sm5 = st.columns(5)
    sm1.metric("조회 범위 출고이력 SKU", f"{len(cust_sku_summary):,}종")
    sm2.metric("현재고 보유 SKU", f"{in_stock_export['제품코드'].nunique():,}종")
    sm3.metric("현재고 총 정상수량", f"{int(in_stock_export['정상재고'].sum()):,} EA")
    sm4.metric("없는 재고(결품) SKU", f"{len(out_of_stock_export):,}종")
    sm5.metric("한달 평균 미달 SKU", f"{len(below_monthly_view):,}종")

    st.markdown(f"#### ✅ [{target_scope_label}] 출고 이력 제품 중 **현재고 보유 내역** (배치 · 유효일자 · 박스 입수)")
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
    render_table_with_drag_sum(out_of_stock_export, key="tab3_out_of_stock_table", height=240)
    render_normal_stock_total_footer(out_of_stock_export, candidates=("현재고(정상재고)", "정상재고"))

    st.markdown(f"#### ⚠️ [{target_scope_label}] **한 달치 평균 출고수량({SALES_REPORT_MONTHS_SPAN}개월 평균)보다 현재고가 적은 제품코드** · 입고요청일 <small style=\"color:#64748b;\">예상</small>", unsafe_allow_html=True)
    render_table_with_drag_sum(below_monthly_view, key="tab3_below_monthly_table", height=240)
    render_normal_stock_total_footer(below_monthly_view, candidates=("현재고(정상재고)", "정상재고"))
