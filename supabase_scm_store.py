import pandas as pd
import streamlit as st
from supabase import Client, create_client


@st.cache_resource(show_spinner=False)
def _create_client_cached(url: str, key: str) -> Client:
    return create_client(url, key)


def get_supabase_client() -> Client | None:
    url = str(st.secrets.get("SUPABASE_URL", "") or "").strip()
    key = str(st.secrets.get("SUPABASE_KEY", "") or "").strip()
    if not url or not key:
        return None
    return _create_client_cached(url, key)


def load_subcontract_logs(sb: Client) -> pd.DataFrame:
    resp = sb.table("subcontract_logs").select("*").order("id", desc=True).execute()
    df = pd.DataFrame(resp.data or [])
    cols = [
        "id",
        "work_date",
        "vendor_name",
        "sku_code",
        "sku_name",
        "outbound_qty",
        "inbound_qty",
        "unreceived_qty",
        "status",
        "memo",
    ]
    if df.empty:
        return pd.DataFrame(columns=cols)
    for c in cols:
        if c not in df.columns:
            df[c] = "" if c not in {"outbound_qty", "inbound_qty", "unreceived_qty"} else 0
    for n_col in ["outbound_qty", "inbound_qty", "unreceived_qty"]:
        df[n_col] = pd.to_numeric(df[n_col], errors="coerce").fillna(0)
    return df[cols]


def add_subcontract_log(sb: Client, row_dict: dict) -> None:
    sb.table("subcontract_logs").insert(row_dict).execute()


def update_subcontract_log(sb: Client, row_id: int, updates: dict) -> None:
    sb.table("subcontract_logs").update(updates).eq("id", int(row_id)).execute()


def load_unseen_stock(sb: Client) -> pd.DataFrame:
    resp = sb.table("unseen_stock_items").select("*").order("id", desc=True).execute()
    df = pd.DataFrame(resp.data or [])
    cols = [
        "id",
        "sku_code",
        "sku_name",
        "brand",
        "location_note",
        "lot_no",
        "expiry_date",
        "normal_qty",
        "defect_qty",
        "memo",
    ]
    if df.empty:
        return pd.DataFrame(columns=cols)
    for c in cols:
        if c not in df.columns:
            df[c] = "" if c not in {"normal_qty", "defect_qty"} else 0
    for n_col in ["normal_qty", "defect_qty"]:
        df[n_col] = pd.to_numeric(df[n_col], errors="coerce").fillna(0)
    return df[cols]


def add_unseen_stock(sb: Client, row_dict: dict) -> None:
    sb.table("unseen_stock_items").insert(row_dict).execute()


def update_unseen_stock(sb: Client, row_id: int, updates: dict) -> None:
    sb.table("unseen_stock_items").update(updates).eq("id", int(row_id)).execute()
