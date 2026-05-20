
# app.py
# Material Procurement Action Dashboard - Complete Version
# 실행: streamlit run app.py

from __future__ import annotations

import io
import re
from typing import Any, Dict, List, Optional, Tuple

import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st


# =========================================================
# 0. Page Config / CSS
# =========================================================

st.set_page_config(
    page_title="Material Procurement Action Dashboard",
    page_icon="📦",
    layout="wide",
)

st.markdown(
    """
    <style>
    .block-container {
        padding-top: 3.5rem !important;
        padding-bottom: 2rem !important;
    }
    header[data-testid="stHeader"] {height: 0px;}
    .big-title {
        font-size: 2rem;
        font-weight: 800;
        margin-bottom: 0.4rem;
    }
    .sub-text {
        color: #6b7280;
        font-size: 0.95rem;
        margin-bottom: 1rem;
    }
    div[data-testid="stMetricValue"] {font-size: 1.55rem;}
    </style>
    """,
    unsafe_allow_html=True,
)


# =========================================================
# 1. Utility
# =========================================================

def clean(x: Any) -> str:
    if x is None:
        return ""
    try:
        if pd.isna(x):
            return ""
    except Exception:
        pass
    return str(x).replace("\n", " ").replace("\r", " ").strip()


def norm(x: Any) -> str:
    s = clean(x).lower()
    s = re.sub(r"\s+", " ", s)
    s = re.sub(r"[^0-9a-z가-힣#./+\- ]", "", s)
    return s.strip()


def to_num(x: Any, default: float = 0.0) -> float:
    if x is None:
        return default
    try:
        if pd.isna(x):
            return default
    except Exception:
        pass
    if isinstance(x, (int, float, np.number)):
        return float(x)
    s = str(x).strip().replace(",", "").replace("$", "").replace("%", "")
    if s == "" or s.lower() in ["nan", "none"]:
        return default
    try:
        return float(s)
    except Exception:
        return default


def parse_date(x: Any) -> Optional[pd.Timestamp]:
    if x is None:
        return None
    try:
        if pd.isna(x):
            return None
    except Exception:
        pass
    dt = pd.to_datetime(x, errors="coerce")
    if pd.isna(dt):
        return None
    return pd.Timestamp(dt).normalize()


def fmt_qty(x: Any) -> str:
    n = to_num(x, 0)
    if abs(n - round(n)) < 1e-9:
        return f"{n:,.0f}"
    return f"{n:,.2f}"


def fmt_money(x: Any) -> str:
    return f"${to_num(x, 0):,.0f}"


def find_sheet(sheet_names: List[str], candidates: List[str]) -> Optional[str]:
    for c in candidates:
        for s in sheet_names:
            if c in s:
                return s
    return None


def status_label(s: str) -> str:
    if s == "발주필요":
        return "🔴 발주필요"
    if s == "발주됨-입고대기":
        return "🟣 발주됨-입고대기"
    if s == "일부입고":
        return "🟠 일부입고"
    if s == "도착완료":
        return "🟢 도착완료"
    return "⚪ 확인필요"


def item_key(x: Any) -> str:
    s = norm(x)
    s = re.sub(r"\([^)]*\)", "", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def status_rank(s: str) -> int:
    return {
        "발주필요": 0,
        "발주됨-입고대기": 1,
        "일부입고": 2,
        "확인필요": 3,
        "도착완료": 4,
    }.get(s, 9)


# =========================================================
# 2. Load Excel
# =========================================================

@st.cache_data(show_spinner=False)
def load_excel(file_bytes: bytes) -> Tuple[List[str], Dict[str, pd.DataFrame]]:
    xls = pd.ExcelFile(io.BytesIO(file_bytes))
    sheets = {}
    for s in xls.sheet_names:
        try:
            sheets[s] = pd.read_excel(io.BytesIO(file_bytes), sheet_name=s, header=None)
        except Exception:
            sheets[s] = pd.DataFrame()
    return xls.sheet_names, sheets


# =========================================================
# 3. Parsers
# =========================================================

def parse_purchase(raw: pd.DataFrame) -> pd.DataFrame:
    """
    구매데이터 중심 분석.
    기준:
    - Loss 포함 필요량과 현재 재고 + 발주 수량을 비교
    - 발주 수량은 앞으로 입고될 확보 수량으로 봄
    - 입고 수량은 도착 완료/입고대기 상태 판단에 사용
    - 출고 수량은 참고값으로 표시하되, 전체 주문 기준 부족 판단에서는 단순 차감하지 않음

    주요 컬럼 위치:
    3 Supplier, 5 Item, 7 Color, 9 Unit,
    24 TTL CONS, 25 LOSS, 26 Stock,
    29 PO1, 30 PO2, 31 TT ORDER PO,
    41 TT RECEIVED, 42 Q'TY SHIPPED, 43 ETD, 44 ETA
    """
    cols = [
        "source_row", "supplier", "item", "item_key", "spec", "color", "unit",
        "unit_price", "moq", "leadtime", "ttl_cons", "loss_required",
        "stock_qty", "po1_qty", "po2_qty", "order_total_qty",
        "received_qty", "shipped_qty", "etd", "eta", "remark",
        "secured_qty", "need_after_stock_qty", "additional_order_qty",
        "arrival_gap_qty", "open_order_qty", "coverage_rate",
        "status", "action", "basis", "estimated_additional_amount",
        "estimated_total_value"
    ]

    if raw is None or raw.empty or raw.shape[1] < 32:
        return pd.DataFrame(columns=cols)

    rows = []
    for i in range(12, len(raw)):
        r = raw.iloc[i]
        item = clean(r.iloc[5] if len(r) > 5 else "")
        supplier = clean(r.iloc[3] if len(r) > 3 else "")
        if not item or norm(item) in ["item", "nan"]:
            continue

        ttl_cons = to_num(r.iloc[24] if len(r) > 24 else 0)
        loss_required = to_num(r.iloc[25] if len(r) > 25 else 0)
        required = loss_required if loss_required > 0 else ttl_cons

        if required <= 0:
            continue

        stock_qty = to_num(r.iloc[26] if len(r) > 26 else 0)
        po1_qty = to_num(r.iloc[29] if len(r) > 29 else 0)
        po2_qty = to_num(r.iloc[30] if len(r) > 30 else 0)
        tt_order = to_num(r.iloc[31] if len(r) > 31 else 0)
        order_total = tt_order if tt_order > 0 else po1_qty + po2_qty

        received_qty = to_num(r.iloc[41] if len(r) > 41 else 0)
        shipped_qty = to_num(r.iloc[42] if len(r) > 42 else 0)
        unit = clean(r.iloc[9] if len(r) > 9 else "")
        unit_price = to_num(r.iloc[10] if len(r) > 10 else 0)

        secured_qty = stock_qty + order_total
        need_after_stock = max(required - stock_qty, 0)
        additional_order = max(required - secured_qty, 0)
        open_order = max(order_total - received_qty, 0)
        arrival_gap = max(need_after_stock - received_qty, 0)
        coverage = secured_qty / required if required > 0 else 0

        if additional_order > 0:
            status = "발주필요"
            action = f"{supplier or '공급업체 확인'}에 {item} {fmt_qty(additional_order)}{unit} 추가 발주 필요"
            basis = "Loss 포함 필요량 > 현재 재고 + 발주 수량"
        else:
            if stock_qty >= required:
                status = "도착완료"
                action = "현재 재고만으로 필요량 커버 가능"
                basis = "현재 재고 >= Loss 포함 필요량"
            elif received_qty >= need_after_stock:
                status = "도착완료"
                action = "발주분 입고 완료로 필요량 커버 가능"
                basis = "현재 재고 + 입고량 >= Loss 포함 필요량"
            elif received_qty > 0:
                status = "일부입고"
                action = f"{supplier or '공급업체 확인'}에 {item} 잔여 입고 {fmt_qty(max(need_after_stock - received_qty, 0))}{unit} 확인 필요"
                basis = "발주는 충분하나 일부만 입고됨"
            elif order_total > 0:
                status = "발주됨-입고대기"
                action = f"{supplier or '공급업체 확인'}에 {item} 발주 {fmt_qty(order_total)}{unit} 입고/ETA 확인 필요"
                basis = "발주 수량은 필요량을 커버하나 입고량 미확인"
            else:
                status = "확인필요"
                action = f"{supplier or '공급업체 확인'}에 {item} 구매/입고 상태 확인 필요"
                basis = "필요량은 있으나 재고/발주/입고 정보 확인 필요"

        rows.append({
            "source_row": i + 1,
            "supplier": supplier,
            "item": item,
            "item_key": item_key(item),
            "spec": clean(r.iloc[6] if len(r) > 6 else ""),
            "color": clean(r.iloc[7] if len(r) > 7 else ""),
            "unit": unit,
            "unit_price": unit_price,
            "moq": to_num(r.iloc[13] if len(r) > 13 else 0),
            "leadtime": clean(r.iloc[15] if len(r) > 15 else ""),
            "ttl_cons": ttl_cons,
            "loss_required": required,
            "stock_qty": stock_qty,
            "po1_qty": po1_qty,
            "po2_qty": po2_qty,
            "order_total_qty": order_total,
            "received_qty": received_qty,
            "shipped_qty": shipped_qty,
            "etd": parse_date(r.iloc[43] if len(r) > 43 else None),
            "eta": parse_date(r.iloc[44] if len(r) > 44 else None),
            "remark": clean(r.iloc[45] if len(r) > 45 else ""),
            "secured_qty": secured_qty,
            "need_after_stock_qty": need_after_stock,
            "additional_order_qty": additional_order,
            "arrival_gap_qty": arrival_gap,
            "open_order_qty": open_order,
            "coverage_rate": coverage,
            "status": status,
            "action": action,
            "basis": basis,
            "estimated_additional_amount": additional_order * unit_price,
            "estimated_total_value": required * unit_price,
        })

    out = pd.DataFrame(rows, columns=cols)
    if not out.empty:
        out["status_rank"] = out["status"].apply(status_rank)
        out = out.sort_values(["status_rank", "additional_order_qty", "arrival_gap_qty"], ascending=[True, False, False])
    return out


def parse_production(raw: pd.DataFrame) -> pd.DataFrame:
    cols = [
        "source_row", "buyer", "prod_year", "prod_month", "ship_month", "pr_no",
        "buyer_po", "item_code", "style", "color", "prod_qty",
        "sewing_from", "sewing_to", "ship_date", "completed_qty",
        "balance", "completed_pct", "material_status", "remark"
    ]
    if raw is None or raw.empty or raw.shape[1] < 12:
        return pd.DataFrame(columns=cols)

    rows = []
    for i in range(0, len(raw)):
        r = raw.iloc[i]
        buyer = clean(r.iloc[1] if len(r) > 1 else "")
        buyer_po = clean(r.iloc[6] if len(r) > 6 else "")
        style = clean(r.iloc[8] if len(r) > 8 else "")
        color = clean(r.iloc[9] if len(r) > 9 else "")
        qty = to_num(r.iloc[10] if len(r) > 10 else 0)

        if not buyer or not style or qty <= 0:
            continue
        if norm(buyer) in ["buyer", "ppm"] or norm(style) == "style":
            continue
        if "total" in norm(style) or "city" in norm(style):
            continue

        rows.append({
            "source_row": i + 1,
            "buyer": buyer,
            "prod_year": clean(r.iloc[2] if len(r) > 2 else ""),
            "prod_month": clean(r.iloc[3] if len(r) > 3 else ""),
            "ship_month": clean(r.iloc[4] if len(r) > 4 else ""),
            "pr_no": clean(r.iloc[5] if len(r) > 5 else ""),
            "buyer_po": buyer_po,
            "item_code": clean(r.iloc[7] if len(r) > 7 else ""),
            "style": style,
            "color": color,
            "prod_qty": qty,
            "sewing_from": parse_date(r.iloc[18] if len(r) > 18 else None),
            "sewing_to": parse_date(r.iloc[19] if len(r) > 19 else None),
            "ship_date": parse_date(r.iloc[20] if len(r) > 20 else None),
            "completed_qty": to_num(r.iloc[21] if len(r) > 21 else 0),
            "balance": to_num(r.iloc[22] if len(r) > 22 else 0),
            "completed_pct": to_num(r.iloc[23] if len(r) > 23 else 0),
            "material_status": clean(r.iloc[24] if len(r) > 24 else ""),
            "remark": clean(r.iloc[25] if len(r) > 25 else ""),
        })

    out = pd.DataFrame(rows, columns=cols)
    if not out.empty:
        out["schedule_label"] = out["buyer_po"].astype(str) + " | " + out["style"].astype(str) + " / " + out["color"].astype(str)
    return out


def parse_flow(raw: pd.DataFrame, kind: str) -> pd.DataFrame:
    cols = ["kind", "source_row", "buyer", "po", "supplier", "item", "item_key", "color", "unit", "qty", "date"]
    if raw is None or raw.empty:
        return pd.DataFrame(columns=cols)

    rows = []
    for i in range(5, len(raw)):
        r = raw.iloc[i]
        if kind == "입고":
            buyer = clean(r.iloc[1] if len(r) > 1 else "")
            po = clean(r.iloc[2] if len(r) > 2 else "")
            supplier = clean(r.iloc[4] if len(r) > 4 else "")
            item = clean(r.iloc[6] if len(r) > 6 else "")
            color = clean(r.iloc[8] if len(r) > 8 else "")
            unit = clean(r.iloc[10] if len(r) > 10 else "")
            qty = to_num(r.iloc[12] if len(r) > 12 else 0)
            dt = parse_date(r.iloc[16] if len(r) > 16 else None)
        else:
            buyer = clean(r.iloc[0] if len(r) > 0 else "")
            po = clean(r.iloc[1] if len(r) > 1 else "")
            supplier = clean(r.iloc[3] if len(r) > 3 else "")
            item = clean(r.iloc[5] if len(r) > 5 else "")
            color = clean(r.iloc[7] if len(r) > 7 else "")
            unit = clean(r.iloc[9] if len(r) > 9 else "")
            qty = to_num(r.iloc[11] if len(r) > 11 else 0)
            dt = parse_date(r.iloc[15] if len(r) > 15 else None)

        if not item or qty <= 0:
            continue

        rows.append({
            "kind": kind,
            "source_row": i + 1,
            "buyer": buyer,
            "po": po,
            "supplier": supplier,
            "item": item,
            "item_key": item_key(item),
            "color": color,
            "unit": unit,
            "qty": qty,
            "date": dt,
        })

    return pd.DataFrame(rows, columns=cols)


def build_po_view(production: pd.DataFrame, purchase: pd.DataFrame) -> pd.DataFrame:
    """
    구매데이터가 제품 전체 기준 자재 현황이므로, PO별 화면은 생산계획 기반 현황과 전체 자재 확보 KPI를 함께 보여준다.
    정식 BOM/PO-자재 매핑이 없는 경우 PO별 자재 소요량을 정확히 분배하지 않는다.
    """
    if production.empty:
        return pd.DataFrame()

    p = production.copy()
    # 전체 구매 상태 KPI를 공통 배경 정보로 붙임
    if purchase.empty:
        p["발주필요자재"] = 0
        p["입고대기자재"] = 0
        p["일부입고자재"] = 0
        p["도착완료자재"] = 0
    else:
        p["발주필요자재"] = int((purchase["status"] == "발주필요").sum())
        p["입고대기자재"] = int((purchase["status"] == "발주됨-입고대기").sum())
        p["일부입고자재"] = int((purchase["status"] == "일부입고").sum())
        p["도착완료자재"] = int((purchase["status"] == "도착완료").sum())

    def po_status(row):
        mat = norm(row.get("material_status", ""))
        if mat == "ok" or mat.startswith("ok "):
            return "도착완료"
        if "tba" in mat:
            return "확인필요"
        if "eta" in mat:
            return "발주됨-입고대기"
        return "확인필요" if mat else "확인필요"

    p["po_material_status"] = p.apply(po_status, axis=1)
    p["상태"] = p["po_material_status"].apply(status_label)
    return p


# =========================================================
# 4. Filters
# =========================================================

def apply_purchase_filters(df: pd.DataFrame, status_filter: List[str], supplier_filter: List[str], keyword: str) -> pd.DataFrame:
    out = df.copy()
    if status_filter:
        out = out[out["status"].isin(status_filter)]
    if supplier_filter:
        out = out[out["supplier"].replace("", "공급업체 확인").isin(supplier_filter)]
    if keyword:
        k = norm(keyword)
        out = out[
            out["item"].apply(norm).str.contains(k, na=False)
            | out["supplier"].apply(norm).str.contains(k, na=False)
            | out["color"].apply(norm).str.contains(k, na=False)
        ]
    return out


# =========================================================
# 5. UI
# =========================================================

def show_intro():
    st.markdown('<div class="big-title">📦 Material Procurement Action Dashboard</div>', unsafe_allow_html=True)
    st.info("왼쪽 사이드바에서 엑셀 파일을 업로드하면 분석이 시작됩니다.")
    st.markdown(
        """
        ### 분석 기준
        - `구매데이터`를 중심으로 Loss 포함 필요량과 현재 재고 + 발주 수량을 비교합니다.
        - 발주한 수량은 앞으로 재고로 들어올 확보 수량으로 봅니다.
        - `도착완료 / 발주됨-입고대기 / 일부입고 / 발주필요`로 상태를 나눕니다.
        - PO별, 자재별, 날짜별, 공급업체별로 같은 데이터를 다른 관점에서 확인할 수 있습니다.
        """
    )


def show_dashboard(purchase: pd.DataFrame, production: pd.DataFrame):
    st.markdown('<div class="big-title">📦 Material Procurement Action Dashboard</div>', unsafe_allow_html=True)
    st.caption("전체 자재 확보 현황을 먼저 보고, 필요하면 PO별·자재별·날짜별로 내려가서 확인합니다.")

    if purchase.empty:
        st.warning("구매데이터를 읽지 못했습니다. 데이터 점검 탭을 확인해 주세요.")
        return

    order_needed = purchase[purchase["status"] == "발주필요"]
    waiting = purchase[purchase["status"] == "발주됨-입고대기"]
    partial = purchase[purchase["status"] == "일부입고"]
    arrived = purchase[purchase["status"] == "도착완료"]

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("🔴 발주 필요", f"{len(order_needed):,}")
    c2.metric("🟣 발주됨-입고대기", f"{len(waiting):,}")
    c3.metric("🟠 일부입고", f"{len(partial):,}")
    c4.metric("🟢 도착완료", f"{len(arrived):,}")

    st.markdown("---")

    left, right = st.columns([0.9, 1.1])

    with left:
        st.subheader("자재 확보 상태 분포")
        status_count = purchase["status"].value_counts().reset_index()
        status_count.columns = ["status", "count"]
        fig = px.pie(
            status_count,
            names="status",
            values="count",
            hole=0.45,
            color="status",
            color_discrete_map={
                "발주필요": "#ef4444",
                "발주됨-입고대기": "#8b5cf6",
                "일부입고": "#f59e0b",
                "도착완료": "#10b981",
                "확인필요": "#9ca3af",
            },
        )
        fig.update_traces(textposition="inside", textinfo="label+percent")
        fig.update_layout(height=340, margin=dict(l=10, r=10, t=20, b=10), legend_title_text="")
        st.plotly_chart(fig, use_container_width=True)

    with right:
        st.subheader("날짜별 생산 일정")
        if production.empty:
            st.info("생산계획 데이터가 없습니다.")
        else:
            tl = production.copy()
            tl["start"] = pd.to_datetime(tl["sewing_from"], errors="coerce")
            tl["end"] = pd.to_datetime(tl["sewing_to"], errors="coerce")
            tl["end"] = tl["end"].fillna(tl["start"] + pd.Timedelta(days=1))
            tl = tl.dropna(subset=["start"]).head(40)
            if tl.empty:
                st.info("생산일 정보가 없습니다.")
            else:
                fig = px.timeline(
                    tl,
                    x_start="start",
                    x_end="end",
                    y="schedule_label",
                    color="material_status",
                    hover_data=["buyer", "prod_qty", "ship_date", "remark"],
                )
                fig.update_yaxes(autorange="reversed")
                fig.update_layout(height=340, margin=dict(l=10, r=10, t=20, b=10), legend_title_text="MATERIAL")
                st.plotly_chart(fig, use_container_width=True)

    col1, col2 = st.columns([1, 1])

    with col1:
        st.subheader("발주 필요 자재 TOP")
        if order_needed.empty:
            st.success("추가 발주가 필요한 자재가 없습니다.")
        else:
            top = order_needed.sort_values("additional_order_qty", ascending=False).head(10)
            fig = px.bar(
                top,
                x="additional_order_qty",
                y="item",
                orientation="h",
                text="additional_order_qty",
                hover_data=["supplier", "unit", "loss_required", "stock_qty", "order_total_qty"],
            )
            fig.update_traces(texttemplate="%{text:.1f}", textposition="outside")
            fig.update_layout(height=350, margin=dict(l=10, r=10, t=20, b=10), yaxis={"categoryorder": "total ascending"})
            st.plotly_chart(fig, use_container_width=True)

    with col2:
        st.subheader("공급업체별 조치 필요")
        contact = purchase[purchase["status"].isin(["발주필요", "발주됨-입고대기", "일부입고"])].copy()
        contact["supplier"] = contact["supplier"].replace("", "공급업체 확인")
        if contact.empty:
            st.success("공급업체에 확인할 항목이 없습니다.")
        else:
            sup = contact.groupby("supplier", as_index=False).agg(
                발주필요=("status", lambda x: int((x == "발주필요").sum())),
                입고대기=("status", lambda x: int((x == "발주됨-입고대기").sum())),
                일부입고=("status", lambda x: int((x == "일부입고").sum())),
            )
            sup["총건수"] = sup["발주필요"] + sup["입고대기"] + sup["일부입고"]
            sup = sup.sort_values("총건수", ascending=False).head(10)
            melted = sup.melt(id_vars="supplier", value_vars=["발주필요", "입고대기", "일부입고"], var_name="구분", value_name="건수")
            fig = px.bar(
                melted,
                x="supplier",
                y="건수",
                color="구분",
                text="건수",
                color_discrete_map={"발주필요": "#ef4444", "입고대기": "#8b5cf6", "일부입고": "#f59e0b"},
            )
            fig.update_layout(height=350, margin=dict(l=10, r=10, t=20, b=10), xaxis_tickangle=-30, legend_title_text="")
            st.plotly_chart(fig, use_container_width=True)


def show_material_view(purchase: pd.DataFrame):
    st.header("자재별 보기")
    if purchase.empty:
        st.warning("조회 가능한 구매데이터가 없습니다.")
        return

    statuses = ["발주필요", "발주됨-입고대기", "일부입고", "도착완료", "확인필요"]
    suppliers = sorted(purchase["supplier"].replace("", "공급업체 확인").dropna().unique().tolist())

    f1, f2, f3 = st.columns([1.2, 1.2, 1.6])
    with f1:
        status_filter = st.multiselect("상태", statuses, default=["발주필요", "발주됨-입고대기", "일부입고"])
    with f2:
        supplier_filter = st.multiselect("Supplier", suppliers)
    with f3:
        keyword = st.text_input("자재명 / Supplier / Color 검색")

    data = apply_purchase_filters(purchase, status_filter, supplier_filter, keyword)

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("필터 결과 자재", f"{len(data):,}")
    c2.metric("추가 발주 필요량 합계", f"{data['additional_order_qty'].sum():,.1f}")
    c3.metric("잔여 입고 확인량 합계", f"{data['arrival_gap_qty'].sum():,.1f}")
    c4.metric("추가 발주 추정금액", fmt_money(data["estimated_additional_amount"].sum()))

    st.dataframe(
        data[[
            "status", "supplier", "item", "spec", "color", "unit",
            "ttl_cons", "loss_required", "stock_qty", "po1_qty", "po2_qty",
            "order_total_qty", "received_qty", "shipped_qty",
            "additional_order_qty", "arrival_gap_qty", "open_order_qty",
            "coverage_rate", "etd", "eta", "remark", "action", "basis"
        ]].rename(columns={
            "status": "상태",
            "supplier": "Supplier",
            "item": "자재명",
            "spec": "Spec",
            "color": "Color",
            "unit": "단위",
            "ttl_cons": "TTL CONS",
            "loss_required": "Loss 포함 필요량",
            "stock_qty": "현재 재고",
            "po1_qty": "PO1",
            "po2_qty": "PO2",
            "order_total_qty": "TT ORDER PO",
            "received_qty": "TT RECEIVED",
            "shipped_qty": "Q'TY SHIPPED",
            "additional_order_qty": "추가 발주 필요량",
            "arrival_gap_qty": "잔여 입고 확인량",
            "open_order_qty": "미입고 발주잔량",
            "coverage_rate": "확보율",
            "etd": "ETD",
            "eta": "ETA",
            "remark": "Remark",
            "action": "요청 액션",
            "basis": "판단 기준",
        }),
        use_container_width=True,
        hide_index=True,
    )

    st.download_button(
        "현재 필터 결과 CSV 다운로드",
        data=data.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig"),
        file_name="material_view_filtered.csv",
        mime="text/csv",
    )


def show_po_view(po_view: pd.DataFrame, purchase: pd.DataFrame):
    st.header("PO별 보기")
    st.caption("정식 PO-자재 매핑/BOM 전체 데이터가 없으므로, PO별 생산계획과 전체 자재 확보 현황을 함께 보여줍니다.")

    if po_view.empty:
        st.warning("생산계획 데이터를 읽지 못했습니다.")
        return

    buyer_filter = st.multiselect("Buyer", sorted(po_view["buyer"].dropna().unique().tolist()))
    status_filter = st.multiselect("PO MATERIAL 상태", sorted(po_view["po_material_status"].dropna().unique().tolist()))

    data = po_view.copy()
    if buyer_filter:
        data = data[data["buyer"].isin(buyer_filter)]
    if status_filter:
        data = data[data["po_material_status"].isin(status_filter)]

    left, right = st.columns([1, 1])
    with left:
        st.subheader("PO MATERIAL 상태")
        cnt = data["po_material_status"].value_counts().reset_index()
        cnt.columns = ["status", "count"]
        fig = px.bar(cnt, x="status", y="count", color="status", text="count")
        fig.update_layout(height=320, margin=dict(l=10, r=10, t=20, b=10), legend_title_text="")
        st.plotly_chart(fig, use_container_width=True)

    with right:
        st.subheader("생산수량 TOP")
        top = data.sort_values("prod_qty", ascending=False).head(10)
        fig = px.bar(top, x="prod_qty", y="schedule_label", orientation="h", text="prod_qty", color="po_material_status")
        fig.update_traces(texttemplate="%{text:.0f}", textposition="outside")
        fig.update_layout(height=320, margin=dict(l=10, r=10, t=20, b=10), yaxis={"categoryorder": "total ascending"}, legend_title_text="")
        st.plotly_chart(fig, use_container_width=True)

    data["생산시작"] = pd.to_datetime(data["sewing_from"], errors="coerce").dt.strftime("%Y-%m-%d").fillna("-")
    data["생산종료"] = pd.to_datetime(data["sewing_to"], errors="coerce").dt.strftime("%Y-%m-%d").fillna("-")
    data["선적일"] = pd.to_datetime(data["ship_date"], errors="coerce").dt.strftime("%Y-%m-%d").fillna("-")

    st.dataframe(
        data[[
            "상태", "buyer", "buyer_po", "style", "color", "prod_qty",
            "생산시작", "생산종료", "선적일", "material_status", "remark",
            "발주필요자재", "입고대기자재", "일부입고자재", "도착완료자재"
        ]].rename(columns={
            "buyer": "Buyer",
            "buyer_po": "PO No.",
            "style": "Style",
            "color": "Color",
            "prod_qty": "생산수량",
            "material_status": "MATERIAL",
            "remark": "Remark",
        }),
        use_container_width=True,
        hide_index=True,
    )


def show_date_view(purchase: pd.DataFrame, production: pd.DataFrame, inbound: pd.DataFrame, outbound: pd.DataFrame):
    st.header("날짜별 보기")
    st.caption("생산일, ETA, 입고/출고일 기준으로 일정 리스크와 자재 흐름을 확인합니다.")

    tab_a, tab_b, tab_c = st.tabs(["생산 일정", "ETA/입고대기", "입고·출고 흐름"])

    with tab_a:
        if production.empty:
            st.info("생산계획 데이터가 없습니다.")
        else:
            tl = production.copy()
            tl["start"] = pd.to_datetime(tl["sewing_from"], errors="coerce")
            tl["end"] = pd.to_datetime(tl["sewing_to"], errors="coerce")
            tl["end"] = tl["end"].fillna(tl["start"] + pd.Timedelta(days=1))
            tl = tl.dropna(subset=["start"])
            if tl.empty:
                st.info("생산일 정보가 없습니다.")
            else:
                fig = px.timeline(
                    tl.head(80),
                    x_start="start",
                    x_end="end",
                    y="schedule_label",
                    color="material_status",
                    hover_data=["buyer", "prod_qty", "ship_date", "remark"],
                )
                fig.update_yaxes(autorange="reversed")
                fig.update_layout(height=650, margin=dict(l=10, r=10, t=20, b=10), legend_title_text="MATERIAL")
                st.plotly_chart(fig, use_container_width=True)

    with tab_b:
        eta_data = purchase[purchase["eta"].notna()].copy()
        if eta_data.empty:
            st.info("ETA 정보가 없습니다.")
        else:
            eta_data["ETA"] = pd.to_datetime(eta_data["eta"], errors="coerce")
            fig = px.scatter(
                eta_data,
                x="ETA",
                y="supplier",
                size="open_order_qty",
                color="status",
                hover_data=["item", "order_total_qty", "received_qty", "arrival_gap_qty", "action"],
                color_discrete_map={
                    "발주필요": "#ef4444",
                    "발주됨-입고대기": "#8b5cf6",
                    "일부입고": "#f59e0b",
                    "도착완료": "#10b981",
                    "확인필요": "#9ca3af",
                },
            )
            fig.update_layout(height=550, margin=dict(l=10, r=10, t=20, b=10), legend_title_text="")
            st.plotly_chart(fig, use_container_width=True)

            st.dataframe(
                eta_data[["supplier", "item", "unit", "order_total_qty", "received_qty", "open_order_qty", "eta", "status", "action"]],
                use_container_width=True,
                hide_index=True,
            )

    with tab_c:
        flow = pd.concat([inbound, outbound], ignore_index=True) if not inbound.empty or not outbound.empty else pd.DataFrame()
        if flow.empty or "date" not in flow.columns:
            st.info("입고/출고 흐름 데이터가 없습니다.")
        else:
            flow = flow.dropna(subset=["date"]).copy()
            if flow.empty:
                st.info("날짜가 있는 입고/출고 데이터가 없습니다.")
            else:
                daily = flow.groupby(["date", "kind"], as_index=False)["qty"].sum()
                fig = px.bar(daily, x="date", y="qty", color="kind", barmode="group", text="qty")
                fig.update_layout(height=420, margin=dict(l=10, r=10, t=20, b=10), legend_title_text="")
                st.plotly_chart(fig, use_container_width=True)

                st.dataframe(flow.sort_values("date"), use_container_width=True, hide_index=True)


def show_supplier_view(purchase: pd.DataFrame):
    st.header("공급업체별 보기")
    if purchase.empty:
        st.warning("구매데이터가 없습니다.")
        return

    data = purchase.copy()
    data["supplier"] = data["supplier"].replace("", "공급업체 확인")

    sup = data.groupby("supplier", as_index=False).agg(
        자재수=("item", "count"),
        발주필요=("status", lambda x: int((x == "발주필요").sum())),
        입고대기=("status", lambda x: int((x == "발주됨-입고대기").sum())),
        일부입고=("status", lambda x: int((x == "일부입고").sum())),
        도착완료=("status", lambda x: int((x == "도착완료").sum())),
        추가발주량=("additional_order_qty", "sum"),
        추가발주금액=("estimated_additional_amount", "sum"),
        잔여입고확인량=("arrival_gap_qty", "sum"),
    )
    sup["조치필요"] = sup["발주필요"] + sup["입고대기"] + sup["일부입고"]
    sup = sup.sort_values(["조치필요", "추가발주금액"], ascending=[False, False])

    left, right = st.columns([1, 1])
    with left:
        fig = px.bar(sup.head(12), x="supplier", y="조치필요", text="조치필요")
        fig.update_layout(height=360, margin=dict(l=10, r=10, t=20, b=10), xaxis_tickangle=-30)
        st.plotly_chart(fig, use_container_width=True)
    with right:
        fig = px.bar(sup.head(12), x="supplier", y="추가발주금액", text="추가발주금액")
        fig.update_traces(texttemplate="$%{text:,.0f}", textposition="outside")
        fig.update_layout(height=360, margin=dict(l=10, r=10, t=20, b=10), xaxis_tickangle=-30)
        st.plotly_chart(fig, use_container_width=True)

    st.dataframe(sup, use_container_width=True, hide_index=True)


def show_quality(purchase: pd.DataFrame, production: pd.DataFrame, inbound: pd.DataFrame, outbound: pd.DataFrame):
    st.header("데이터 점검")

    q = pd.DataFrame([
        {"데이터": "구매데이터", "행 수": len(purchase), "상태": "OK" if len(purchase) else "확인 필요"},
        {"데이터": "생산계획", "행 수": len(production), "상태": "OK" if len(production) else "선택"},
        {"데이터": "자재입고내역", "행 수": len(inbound), "상태": "OK" if len(inbound) else "선택"},
        {"데이터": "자재출고내역", "행 수": len(outbound), "상태": "OK" if len(outbound) else "선택"},
    ])
    st.dataframe(q, use_container_width=True, hide_index=True)

    with st.expander("파싱된 구매데이터"):
        st.dataframe(purchase.head(300), use_container_width=True)
    with st.expander("파싱된 생산계획"):
        st.dataframe(production.head(300), use_container_width=True)
    with st.expander("파싱된 입고내역"):
        st.dataframe(inbound.head(300), use_container_width=True)
    with st.expander("파싱된 출고내역"):
        st.dataframe(outbound.head(300), use_container_width=True)


# =========================================================
# 6. Main
# =========================================================

def main():
    st.sidebar.title("설정")
    uploaded = st.sidebar.file_uploader("엑셀 업로드", type=["xlsx", "xlsm"])

    if uploaded is None:
        show_intro()
        return

    try:
        sheet_names, sheets = load_excel(uploaded.getvalue())

        sh_purchase = find_sheet(sheet_names, ["구매데이터"])
        sh_prod = find_sheet(sheet_names, ["생산계획"])
        sh_in = find_sheet(sheet_names, ["자재입고"])
        sh_out = find_sheet(sheet_names, ["자재출고"])

        purchase = parse_purchase(sheets.get(sh_purchase, pd.DataFrame()))
        production = parse_production(sheets.get(sh_prod, pd.DataFrame()))
        inbound = parse_flow(sheets.get(sh_in, pd.DataFrame()), "입고")
        outbound = parse_flow(sheets.get(sh_out, pd.DataFrame()), "출고")
        po_view = build_po_view(production, purchase)

    except Exception as e:
        st.error("엑셀 분석 중 오류가 발생했습니다.")
        st.exception(e)
        return

    tab1, tab2, tab3, tab4, tab5, tab6, tab7 = st.tabs([
        "전체 대시보드",
        "자재별",
        "PO별",
        "날짜별",
        "공급업체별",
        "액션 리스트",
        "데이터 점검",
    ])

    with tab1:
        show_dashboard(purchase, production)
    with tab2:
        show_material_view(purchase)
    with tab3:
        show_po_view(po_view, purchase)
    with tab4:
        show_date_view(purchase, production, inbound, outbound)
    with tab5:
        show_supplier_view(purchase)
    with tab6:
        st.header("액션 리스트")
        action_data = purchase[purchase["status"].isin(["발주필요", "발주됨-입고대기", "일부입고", "확인필요"])].copy()
        st.dataframe(
            action_data[[
                "status", "supplier", "item", "color", "unit",
                "loss_required", "stock_qty", "order_total_qty", "received_qty",
                "additional_order_qty", "arrival_gap_qty", "eta", "action", "basis"
            ]].rename(columns={
                "status": "상태",
                "supplier": "Supplier",
                "item": "자재명",
                "color": "Color",
                "unit": "단위",
                "loss_required": "Loss 포함 필요량",
                "stock_qty": "현재 재고",
                "order_total_qty": "발주 수량",
                "received_qty": "입고 수량",
                "additional_order_qty": "추가 발주 필요량",
                "arrival_gap_qty": "잔여 입고 확인량",
                "eta": "ETA",
                "action": "요청 액션",
                "basis": "판단 기준",
            }),
            use_container_width=True,
            hide_index=True,
        )
        st.download_button(
            "액션 리스트 CSV 다운로드",
            data=action_data.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig"),
            file_name="material_action_list.csv",
            mime="text/csv",
        )
    with tab7:
        show_quality(purchase, production, inbound, outbound)


if __name__ == "__main__":
    main()
