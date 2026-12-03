# -*- coding: utf-8 -*-
"""
订单数据分析看板 (Streamlit) - 业务指标精准对齐 & 极致内存优化版
--------------------------------
运行：
    pip install streamlit pandas numpy plotly openpyxl pyecharts pyarrow
    streamlit run app.py
"""

import io
import os
import re
import math
import json
import uuid
from datetime import date, time, timedelta
from typing import Dict, List, Optional, Set

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import streamlit as st
import streamlit.components.v1 as components

# =========================================================
# 0. 检查依赖库
# =========================================================
try:
    from pyecharts.charts import Map
    from pyecharts import options as opts
    from pyecharts.commons.utils import JsCode
    PYECHARTS_AVAILABLE = True
except ImportError:
    PYECHARTS_AVAILABLE = False

# =========================================================
# 全局配置
# =========================================================
APP_TITLE = "订单数据分析看板"
DEFAULT_FILE = "订单数据.xlsx"
DEFAULT_PARQUET_FILE = "订单数据.parquet"
CACHE_PARQUET = "订单数据_cached.parquet"
INTERNAL_FILE = "公司买家账号.xlsx"
STORE_MAPPING_FILE = "店铺映射表.xlsx"
REQUIRED_DERIVED_COLUMNS = {
    "订单应付金额", "订单已付金额", "行级应付金额", "行级已付金额"
}


VALID_LIVES = [
    "小池", "大场", "瑶瑶", "老三", "一一", "七七",
    "婉婉", "家欣", "兔子", "观己", "小谢", "商城", "衔山", "婷婷"
]

MONEY_COLS = {
    "应付金额", "已付金额", "抵扣金额", "运费", "商品税", "运费税", "税金",
    "分销结算金额", "申报总价值", "商品总成交金额", "买家实付金额", "卖家实收金额",
    "政府补贴", "平台补贴", "配送费", "商品单价", "商品金额", "商品明细税",
    "原价", "买家实付", "卖家实收", "成本价", "订单退款金额", "总成本", "毛利额", "有效成本", "有效实收",
    "净实收", "行退款金额", "行级应付金额", "行级已付金额", "订单应付金额", "订单已付金额"
}

NUMERIC_COLS = [
    "应付金额", "已付金额", "抵扣金额", "运费", "商品税", "运费税", "税金", "分销结算金额",
    "实称重量", "订单商品重量", "计算重量", "申报总价值", "申报总重量", "商品总成交金额",
    "订单商品体积", "买家实付金额", "卖家实收金额", "政府补贴", "平台补贴", "配送费",
    "数量", "商品单价", "商品金额", "商品明细税", "原价", "商品重量", "商品体积",
    "买家实付", "卖家实收", "成本价", "订单商品总金额", "收入运费", "优惠抵扣金额",
    "支出运费", "平台佣金", "转账费", "补贴金额", "订单退款金额", "发票金额",
    "速卖通佣金", "兑人民币汇率",
]

DATE_COLS = [
    "下单时间", "付款日期", "发货日期", "最晚发货时间", "确认收货时间",
    "预计送达时间", "预发货时间", "商品最晚发货时间", "订单明细修改时间", "物流签收时间",
]

PREFERRED_VIEW_COLS = [
    "内部订单号", "线上订单号", "平台", "直播间", "店铺简称", "下单时间", "状态", "子订单状态",
    "退款状态", "订单应付金额", "订单已付金额", "商品金额", "抵扣金额", "行级应付金额", "行级已付金额", "数量", "商品单价", "商品名称", "商品编码",
    "商品品类", "供应商", "省份", "城市", "快递公司", "快递单号", "订单备注",
]

st.set_page_config(
    page_title=APP_TITLE,
    layout="wide",
    initial_sidebar_state="expanded",
)

# =========================================================
# 1. 样式
# =========================================================
st.markdown(
    """
    <style>
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}

    .block-container {
        padding-top: 3.5rem !important;
        padding-bottom: 2.4rem;
        padding-left: 2.4rem;
        padding-right: 2.4rem;
        max-width: 1800px;
    }

    .header-container {
        margin-top: 0;
        margin-bottom: 1.5rem;
        padding-bottom: 0.8rem;
        border-bottom: 1px solid rgba(128, 128, 128, 0.15);
    }

    .page-title {
        font-size: 1.65rem;
        font-weight: 800;
        letter-spacing: -0.02em;
        line-height: 1.4;
        margin: 0;
        padding: 0;
        color: inherit;
    }

    .sec-title {
        font-size: 0.95rem;
        font-weight: 700;
        line-height: 1.5;
        margin: 16px 0 8px 0;
        padding-left: 0;
        display: block;
    }

    .kpi-card {
        background: rgba(128, 128, 128, 0.06);
        border: 1px solid rgba(128, 128, 128, 0.18);
        border-radius: 12px;
        padding: 16px 18px;
        min-height: 104px;
        height: 100%;
        display: flex;
        flex-direction: column;
        justify-content: center;
        transition: transform 0.15s ease, box-shadow 0.15s ease;
        cursor: default;
    }
    .kpi-card:hover {
        transform: translateY(-2px);
        box-shadow: 0 6px 18px rgba(0, 0, 0, 0.08);
    }
    .kpi-label {
        font-size: 0.75rem;
        opacity: 0.62;
        letter-spacing: 0.02em;
        margin-bottom: 8px;
    }
    .kpi-value {
        font-size: clamp(1.05rem, 1.3vw, 1.45rem);
        font-weight: 700;
        line-height: 1.2;
        font-variant-numeric: tabular-nums;
        white-space: nowrap;
        overflow: hidden;
        text-overflow: ellipsis;
    }
    .kpi-sub {
        font-size: 0.73rem;
        opacity: 0.58;
        margin-top: 8px;
        min-height: 1em;
    }
    .kpi-sub.warn { color: #ef4444; opacity: 1; font-weight: 600; }

    [data-testid="stDataFrame"] { border-radius: 10px; }

    [data-testid="stFileUploaderDropzoneInstructions"] > div > span { display: none; }
    [data-testid="stFileUploaderDropzoneInstructions"] > div::before {
        content: "将文件拖拽到此处"; font-size: 14px; font-weight: 400;
    }
    [data-testid="stFileUploaderDropzone"] button { font-size: 0; }
    [data-testid="stFileUploaderDropzone"] button::before {
        content: "点击上传文件"; font-size: 14px; font-weight: 400;
    }
    [data-testid="InputInstructions"] { display: none; }
    </style>
    """,
    unsafe_allow_html=True,
)

# =========================================================
# 2. 工具函数
# =========================================================
def _to_num(s: pd.Series) -> pd.Series:
    if pd.api.types.is_numeric_dtype(s):
        return pd.to_numeric(s, errors="coerce")
    txt = (
        s.astype(str)
        .str.replace(",", "", regex=False)
        .str.replace("¥", "", regex=False)
        .str.replace("￥", "", regex=False)
        .str.replace("$", "", regex=False)
        .str.replace("%", "", regex=False)
        .str.strip()
    )
    txt = txt.mask(txt.isin(["", "-", "--", "nan", "None", "NaN", "null", "/", "无"]), np.nan)
    return pd.to_numeric(txt, errors="coerce")


def _to_dt(s: pd.Series) -> pd.Series:
    if pd.api.types.is_datetime64_any_dtype(s):
        return pd.to_datetime(s, errors="coerce")
    if pd.api.types.is_numeric_dtype(s):
        return pd.to_datetime(s, unit="D", origin="1899-12-30", errors="coerce")
    return pd.to_datetime(s.astype(str).str.strip(), errors="coerce")


def normalize_province_name(p: str) -> str:
    if pd.isna(p):
        return ""
    p = str(p).strip()
    if "北京" in p: return "北京市"
    if "天津" in p: return "天津市"
    if "上海" in p: return "上海市"
    if "重庆" in p: return "重庆市"
    if "内蒙古" in p: return "内蒙古自治区"
    if "广西" in p: return "广西壮族自治区"
    if "西藏" in p: return "西藏自治区"
    if "宁夏" in p: return "宁夏回族自治区"
    if "新疆" in p: return "新疆维吾尔自治区"
    if "香港" in p: return "香港特别行政区"
    if "澳门" in p: return "澳门特别行政区"
    if not p.endswith("省") and not p.endswith("市") and not p.endswith("区"):
        return p + "省"
    return p


def _contains_any(s: pd.Series, words: List[str]) -> pd.Series:
    if not isinstance(s, pd.Series):
        s = pd.Series(s)
    text = s.where(s.notna(), "").astype(str)
    mask = pd.Series(False, index=s.index)
    for w in words:
        if w:
            mask |= text.str.contains(w, regex=False, na=False)
    return mask


def _first_valid_amount(s: pd.Series) -> float:
    """Return the source amount carried by one order, without adding item rows."""
    values = _to_num(s).dropna()
    return float(values.iloc[0]) if not values.empty else 0.0


def build_order_amounts(df: pd.DataFrame) -> pd.DataFrame:
    """Build the canonical, one-row-per-internal-order amount table.

    Both source amount fields are normally repeated on every product line.  The
    first non-empty source value is deliberately retained once per internal
    order; it must never be summed over product lines.
    """
    source = df[["内部订单号"]].copy()
    source["应付金额"] = df.get("应付金额", pd.Series(np.nan, index=df.index))
    source["已付金额"] = df.get("已付金额", pd.Series(np.nan, index=df.index))
    return (
        source.groupby("内部订单号", as_index=False, sort=False, observed=True)
        .agg(订单应付金额=("应付金额", _first_valid_amount), 订单已付金额=("已付金额", _first_valid_amount))
    )


def order_level_view(df: pd.DataFrame) -> pd.DataFrame:
    """One representative row per internal order for all order-level metrics."""
    return df.drop_duplicates(subset=["内部订单号"], keep="first").copy()


def _build_cost_and_margin(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    n = len(df)

    if "内部订单号" not in df.columns:
        df["内部订单号"] = np.arange(n).astype(str)
    order = df["内部订单号"].astype(str)

    qty = _to_num(df["数量"]) if "数量" in df.columns else pd.Series(1.0, index=df.index)
    qty = qty.fillna(1).clip(lower=0)

    total_candidates = ["总成本", "订单总成本", "商品总成本", "成本总额", "总成本价", "采购总成本", "成本合计", "总采购成本"]
    unit_candidates = ["成本价", "商品成本价", "成本单价", "采购价", "进价", "单件成本", "商品成本", "成本"]

    total_col = next((c for c in total_candidates if c in df.columns), None)
    if total_col is None:
        for c in df.columns:
            cs = str(c)
            if any(k in cs for k in ["总成本", "成本总额", "成本合计", "采购总成本", "订单总成本", "商品总成本"]) and not any(x in cs for x in ["有效", "毛利"]):
                total_col = c
                break

    unit_col = next((c for c in unit_candidates if c in df.columns), None)
    if unit_col is None:
        for c in df.columns:
            cs = str(c)
            if any(k in cs for k in ["成本价", "成本单价", "进价", "采购价", "单件成本"]) and not any(x in cs for x in ["总", "合计", "总额", "有效", "毛利"]):
                unit_col = c
                break

    if unit_col is None:
        for c in df.columns:
            cs = str(c)
            if cs == "成本" or (cs.endswith("成本") and not any(x in cs for x in ["总", "合计", "总额", "有效", "毛利", "成本价", "成本单价"])):
                unit_col = c
                break

    total_from_col = _to_num(df[total_col]) if total_col else pd.Series(np.nan, index=df.index)
    unit_cost = _to_num(df[unit_col]) if unit_col else pd.Series(np.nan, index=df.index)
    total_from_unit = unit_cost * qty

    if total_col:
        total_cost = total_from_col.where(total_from_col.notna(), total_from_unit)
    else:
        total_cost = total_from_unit

    df["成本价"] = unit_cost.where(unit_cost.notna(), total_cost / qty.replace(0, np.nan))
    df["总成本"] = total_cost
    df["成本有效"] = df["总成本"].notna() & (df["总成本"] > 0)

    if total_col and unit_col:
        df["成本来源"] = str(total_col) + "（空值用" + str(unit_col) + "×数量补）"
    elif total_col:
        df["成本来源"] = str(total_col)
    elif unit_col:
        df["成本来源"] = str(unit_col) + "×数量"
    else:
        df["成本来源"] = "未找到成本列"

    status = df["状态"] if "状态" in df.columns else pd.Series("", index=df.index)
    sub_status = df["子订单状态"] if "子订单状态" in df.columns else pd.Series("", index=df.index)
    refund_status = df["退款状态"] if "退款状态" in df.columns else pd.Series("", index=df.index)

    is_cancel = (
        _contains_any(status, ["取消", "关闭", "作废"]) & ~_contains_any(status, ["退款"])
    ) | (
        _contains_any(sub_status, ["取消", "关闭", "作废"]) & ~_contains_any(sub_status, ["退款"])
    )

    is_refund_success = _contains_any(refund_status, ["退款成功", "成功退款", "已退款", "退款完成", "退款已到账", "退款到账", "已退款成功"])
    is_partial = _contains_any(refund_status, ["部分退款", "部分退"])
    is_full_status = _contains_any(refund_status, ["全额退款", "全部退款", "整单退款", "全退"])

    paid = _to_num(df["行级已付金额"]).fillna(0).clip(lower=0) if "行级已付金额" in df.columns else pd.Series(0.0, index=df.index)
    order_paid = paid.groupby(order).transform("sum")

    cancel_order = is_cancel.groupby(order).transform("max").astype(bool)
    refund_success_order = is_refund_success.groupby(order).transform("max").astype(bool)
    partial_order = is_partial.groupby(order).transform("max").astype(bool)
    full_status_order = is_full_status.groupby(order).transform("max").astype(bool)
    refund_event_order = (is_refund_success | is_cancel).groupby(order).transform("max").astype(bool)

    if "订单退款金额" in df.columns:
        raw_refund = _to_num(df["订单退款金额"]).fillna(0).clip(lower=0)
        order_refund = raw_refund.groupby(order).transform("max")
    else:
        order_refund = pd.Series(0.0, index=df.index)

    order_refund = order_refund.where(refund_event_order, 0.0)
    order_refund = order_refund.mask(cancel_order, order_paid)

    full_refund_like = refund_success_order & (~partial_order | full_status_order)
    order_refund = order_refund.mask((order_refund <= 0.01) & full_refund_like, order_paid)

    order_refund = pd.Series(np.minimum(order_refund.values, order_paid.values), index=df.index)

    share = (paid / order_paid.replace(0, np.nan)).fillna(0)
    row_refund = (order_refund * share).clip(lower=0)

    df["行退款金额"] = row_refund
    df["净实收"] = (paid - row_refund).clip(lower=0)
    df["取消订单"] = cancel_order
    df["成功退款订单"] = refund_success_order
    df["全额退款订单"] = (order_paid > 0) & (order_refund >= order_paid - 0.01)

    df["参与毛利计算"] = (df["净实收"] > 0) & df["成本有效"]
    df["有效实收"] = df["净实收"].where(df["参与毛利计算"], 0.0)
    df["有效成本"] = df["总成本"].where(df["参与毛利计算"], 0.0)
    df["毛利额"] = df["有效实收"] - df["有效成本"]

    valid_mask = df["有效实收"] > 0
    df["毛利率"] = np.nan
    df.loc[valid_mask, "毛利率"] = df.loc[valid_mask, "毛利额"] / df.loc[valid_mask, "有效实收"]

    return df


def _empty_fig(msg: str = "暂无数据", height: int = 340) -> go.Figure:
    fig = go.Figure()
    fig.add_annotation(text=msg, showarrow=False, font=dict(size=14, color="#9ca3af"))
    fig.update_layout(
        height=height,
        xaxis_visible=False,
        yaxis_visible=False,
        margin=dict(l=8, r=8, t=8, b=8),
        meta={"id": str(uuid.uuid4())}
    )
    return fig


def show_fig(fig: go.Figure) -> None:
    st.plotly_chart(
        fig,
        use_container_width=True,
        theme="streamlit",
        config={"displayModeBar": False, "responsive": True},
        key=f"chart_{uuid.uuid4()}"
    )


def kpi_card(label: str, value: str, sub: str = "", is_warn: bool = False, full_value: str = None) -> None:
    sub_class = "kpi-sub warn" if is_warn else "kpi-sub"
    sub_html = f'<div class="{sub_class}">{sub}</div>' if sub else f'<div class="{sub_class}">&nbsp;</div>'
    
    tooltip = full_value if full_value else value
    
    st.markdown(
        f"""
        <div class="kpi-card" title="{tooltip}">
            <div class="kpi-label">{label}</div>
            <div class="kpi-value">{value}</div>
            {sub_html}
        </div>
        """,
        unsafe_allow_html=True,
    )


def fmt_num(x, is_money=False) -> str:
    if pd.isna(x) or x is None:
        return "0" if not is_money else "¥ 0"
    prefix = "¥ " if is_money else ""
    try:
        x = float(x)
    except:
        return str(x)
        
    if abs(x) < 10000:
        if round(x, 2) == int(x): 
            return f"{prefix}{int(x):,}"
        return f"{prefix}{x:,.2f}"
    else:
        v = x / 10000
        if round(v, 2) == int(v): 
            return f"{prefix}{int(v)}万"
        return f"{prefix}{v:,.2f}万"


def fmt_money(x: float) -> str:
    return fmt_num(x, is_money=True)


def fmt_int(x: float) -> str:
    return fmt_num(x, is_money=False)


def get_full_money_str(x: float) -> str:
    if pd.isna(x) or x is None:
        return "¥ 0.00"
    return f"¥ {x:,.2f}"


def get_full_int_str(x: float) -> str:
    if pd.isna(x) or x is None:
        return "0"
    return f"{int(x):,}"


def format_growth(g: Optional[str]) -> str:
    if not g:
        return ""
    color = "#ef4444" if "+" in g else "#10b981"
    return f"<span style='color:{color}; font-weight:600;'>{g}</span>"


# =========================================================
# 3. 公司下单账号与店铺映射加载模块
# =========================================================
def _read_internal_file(filepath: str) -> Set[str]:
    try:
        name = filepath.lower()
        if name.endswith(".csv"):
            df = pd.read_csv(filepath, header=None, dtype=str, encoding="utf-8-sig", usecols=[0])
        else:
            df = pd.read_excel(filepath, header=None, dtype=str, usecols=[0])

        accounts = set(df.values.flatten())
        valid_accounts = set()
        for a in accounts:
            if pd.isna(a) or str(a).strip() == "":
                continue
            txt = str(a).strip()
            if txt.lower() in ("账号", "买家账号", "买家帐号", "买家标识", "公司账号", "账号名", "帐号", "id", "账号id", "买家id", "买家"):
                continue
            valid_accounts.add(txt)
        return valid_accounts
    except Exception:
        return set()


@st.cache_data(show_spinner=False)
def load_internal_accounts() -> Set[str]:
    if os.path.exists(INTERNAL_FILE):
        return _read_internal_file(INTERNAL_FILE)
    base_name = INTERNAL_FILE.rsplit(".", 1)[0]
    for ext in ["csv", "xls"]:
        alt = f"{base_name}.{ext}"
        if os.path.exists(alt):
            return _read_internal_file(alt)
    return set()


@st.cache_data(show_spinner=False)
def load_store_mapping() -> Dict[str, str]:
    mapping = {}
    base_name = STORE_MAPPING_FILE.rsplit(".", 1)[0]
    filepath = None
    for ext in ["xlsx", "xls", "csv"]:
        alt = f"{base_name}.{ext}"
        if os.path.exists(alt):
            filepath = alt
            break

    if not filepath:
        return mapping

    try:
        if filepath.endswith(".csv"):
            mdf = pd.read_csv(filepath, header=None, dtype=str, encoding="utf-8-sig")
        else:
            mdf = pd.read_excel(filepath, header=None, dtype=str)

        if len(mdf) > 0:
            col0 = str(mdf.iloc[0, 0])
            col1 = str(mdf.iloc[0, 1])
            if "店铺" in col0 or "直播间" in col1 or "账号" in col0:
                mdf = mdf.iloc[1:]

        for _, row in mdf.iterrows():
            if pd.isna(row[0]) or pd.isna(row[1]) or len(row) < 2:
                continue
            store = str(row[0]).strip()
            live = str(row[1]).strip()
            if store and live and store != "nan":
                mapping[store] = live
    except Exception:
        pass

    return mapping


# =========================================================
# 4. 数据加载与清洗（加入智能缓存机制）
# =========================================================
@st.cache_data(show_spinner=False)
def read_table(raw: bytes, filename: str) -> pd.DataFrame:
    buf = io.BytesIO(raw)
    name = (filename or "").lower()

    if name.endswith(".parquet"):
        return pd.read_parquet(buf, engine="pyarrow")

    if name.endswith(".csv"):
        last_err: Optional[Exception] = None
        for enc in ("utf-8-sig", "gb18030", "gbk", "utf-8"):
            try:
                buf.seek(0)
                return pd.read_csv(buf, encoding=enc, encoding_errors="replace")
            except UnicodeDecodeError as e:
                last_err = e
            except Exception as e:
                last_err = e
        raise ValueError(f"CSV 编码无法识别：{last_err}")

    if name.endswith(".xlsx") or name.endswith(".xls"):
        try:
            return pd.read_excel(buf, sheet_name=0, engine="calamine")
        except Exception:
            pass

    engine = "xlrd" if name.endswith(".xls") else "openpyxl"
    return pd.read_excel(buf, sheet_name=0, engine=engine)


@st.cache_data(show_spinner=False)
def prepare_dataframe(raw: pd.DataFrame, internal_set: Set[str], store_mapping: Dict[str, str] = None) -> pd.DataFrame:
    df = raw.copy()

    df.columns = [str(c).strip().replace("\n", "") for c in df.columns]
    seen: Dict[str, int] = {}
    new_cols: List[str] = []
    for c in df.columns:
        if c in seen:
            seen[c] += 1
            new_cols.append(f"{c}_{seen[c]}")
        else:
            seen[c] = 0
            new_cols.append(c)
    df.columns = new_cols

    df.dropna(how="all", inplace=True)
    df.drop_duplicates(inplace=True)

    for c in NUMERIC_COLS:
        if c in df.columns:
            df[c] = _to_num(df[c])
    for c in DATE_COLS:
        if c in df.columns:
            df[c] = _to_dt(df[c])

    if "内部订单号" in df.columns:
        s = df["内部订单号"].astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
        df["内部订单号"] = s.replace({"nan": np.nan, "None": np.nan, "": np.nan})
    else:
        df["内部订单号"] = np.arange(len(df)).astype(str)

    if "数量" not in df.columns:
        df["数量"] = 1

    # ================= 订单金额口径（按内部订单号去重） =================
    # 应付金额、已付金额在多商品订单中通常会重复出现在每一行。先固化为
    # 每个内部订单号唯一的一笔金额；所有总额均由这张订单级表得出，绝不
    # 直接累加原始字段。行级金额仅用于商品/品类漏斗的展示性分摊。
    order_amounts = build_order_amounts(df)
    df = df.merge(order_amounts, on="内部订单号", how="left", validate="many_to_one")
    df["订单应付金额"] = df["订单应付金额"].fillna(0)
    df["订单已付金额"] = df["订单已付金额"].fillna(0)

    if "商品金额" in df.columns:
        goods_value = _to_num(df["商品金额"]).fillna(0).clip(lower=0)
    else:
        goods_value = pd.Series(0.0, index=df.index)

    order_total_goods = goods_value.groupby(df["内部订单号"]).transform("sum")
    ratio = goods_value / order_total_goods.replace(0, np.nan)
    qty = _to_num(df["数量"]).fillna(1).clip(lower=0)
    ratio_qty = qty / qty.groupby(df["内部订单号"]).transform("sum").replace(0, np.nan)
    ratio = ratio.fillna(ratio_qty).fillna(0)

    # An order with neither goods value nor quantity still needs all of its
    # amount represented once so that no canonical order total disappears.
    first_row = ~df.duplicated("内部订单号")
    ratio = ratio.where(ratio > 0, first_row.astype(float))
    df["行级应付金额"] = df["订单应付金额"] * ratio
    df["行级已付金额"] = df["订单已付金额"] * ratio
    # =======================================================================

    if "商品编码" in df.columns:
        s_code = df["商品编码"].astype(str)
        df["主商品编码"] = s_code.str.split("-").str[0].str.strip()
    else:
        df["主商品编码"] = "未知"

    df = _build_cost_and_margin(df)

    # ================= 发货与签收判定逻辑 =================
    # 1. 签收判定
    sig_col = None
    for c in df.columns:
        if any(k in str(c) for k in ["签收", "确认收货", "收货时间"]):
            sig_col = c
            break

    if sig_col:
        df[sig_col] = _to_dt(df[sig_col])
        df["是否签收"] = df[sig_col].notna()
        df["签收判定依据"] = f"时间列: {sig_col}"
    else:
        state_cols = [c for c in ["状态", "子订单状态"] if c in df.columns]
        if state_cols:
            mask = pd.Series(False, index=df.index)
            for c in state_cols:
                mask |= df[c].astype(str).str.contains("签收|已完成|交易成功|已收货|完成", na=False)
            df["是否签收"] = mask
            df["签收判定依据"] = "状态列: 包含'签收/已完成'"
        else:
            df["是否签收"] = False
            df["签收判定依据"] = "未找到签收相关字段"

    # 2. 发货判定
    ship_cols = [c for c in df.columns if "发货" in str(c) and ("时间" in str(c) or "日期" in str(c))]
    if ship_cols:
        ship_col = ship_cols[0]
        df[ship_col] = _to_dt(df[ship_col])
        df["是否发货"] = df[ship_col].notna()
        df["发货判定依据"] = f"时间列: {ship_col}"
    else:
        df["是否发货"] = df["状态"].astype(str).str.contains("已发货|已签收|已完成|交易成功|运输中|派送中", na=False)
        df["发货判定依据"] = "状态列: 包含'已发货/运输中'"
    # =========================================================

    src = df.get("订单来源", pd.Series("", index=df.index)).astype(str).str.upper()
    site = df.get("平台站点", pd.Series("", index=df.index)).astype(str)
    
    df["原始平台"] = src.copy()
    mask_empty_src = df["原始平台"].isin(["", "NAN", "NONE"])
    df.loc[mask_empty_src, "原始平台"] = site[mask_empty_src]
    df["原始平台"] = df["原始平台"].replace({"": "未知平台", "NAN": "未知平台", "NONE": "未知平台"})

    cond_dy = src.str.contains("TOUTIAO") | site.str.contains("头条|抖音")
    cond_sph = src.str.contains("WXCHANNEL") | site.str.contains("视频号|微信")
    
    df["平台"] = np.select([cond_dy, cond_sph], ["抖音", "视频号"], default=src)
    df.loc[~df["平台"].isin(["抖音", "视频号"]) & (df["平台"].isin(["", "NAN", "NONE"])), "平台"] = "其他"
    df.loc[~df["平台"].isin(["抖音", "视频号"]) & ~df["平台"].isin(["", "NAN", "NONE"]), "平台"] = "其他"

    if "下单时间" in df.columns:
        df["下单日期"] = df["下单时间"].dt.date
        df["下单小时"] = df["下单时间"].dt.hour
    else:
        df["下单时间"] = pd.NaT
        df["下单日期"] = pd.NaT
        df["下单小时"] = np.nan

    for c in ["店铺简称", "状态", "子订单状态", "退款状态", "商品品类", "省份", "城市"]:
        if c not in df.columns:
            df[c] = "未知"
        df[c] = df[c].astype(str).str.strip().replace({"nan": "未知", "": "未知", "None": "未知"})

    buyer_account = df.get("买家帐号", pd.Series([""] * len(df))).astype(str).str.strip()
    buyer_openid = df.get("买家OpenId", pd.Series([""] * len(df))).astype(str).str.strip()
    buyer_name = df.get("收货人", pd.Series([""] * len(df))).astype(str).str.strip()

    buyer_id = buyer_account.copy()
    buyer_id = buyer_id.mask(buyer_id.isin(["", "nan", "None", "NaN", "null"]), buyer_openid)
    buyer_id = buyer_id.mask(buyer_id.isin(["", "nan", "None", "NaN", "null"]), buyer_name)
    buyer_id = buyer_id.mask(buyer_id.isin(["", "nan", "None", "NaN", "null"]), "未知买家")
    df["买家标识"] = buyer_id

    if internal_set:
        internal_upper = {str(x).upper() for x in internal_set}
        df["是否公司账号"] = df["买家标识"].astype(str).str.upper().isin(internal_upper)
    else:
        df["是否公司账号"] = False

    df["账号类型"] = np.where(df["是否公司账号"], "公司账号", "普通客户")

    if "商品名称" in df.columns:
        prefixes = df["商品名称"].astype(str).str.extract(r"【(.*?)】", expand=False).str.strip().str.replace(" ", "")
    else:
        prefixes = pd.Series([""] * len(df))
    df["商品前缀提取"] = prefixes.fillna("")

    unique_prefixes = prefixes.dropna().unique()
    
    def match_live(text):
        if pd.isna(text) or text == "":
            return None, "空值"
        for live in VALID_LIVES:
            if live in text:
                return live, "包含主播名"
        m = re.search(r"(.*?)专属", text)
        if m:
            name = m.group(1).strip().replace("睿泽&", "").strip()
            if name in VALID_LIVES:
                return name, "解析专属"
        if "泽云珠宝" in text:
            return "商城", "特殊词: 泽云珠宝"
        if "睿泽鉴宝" in text or "睿泽赏宝" in text:
            return "大场", "特殊词: 睿泽"
        if "小红书-清货频道" in text:
            return "七七", "特定店铺"
        if "小红书-精品珠宝" in text:
            return "一一", "特定店铺"
        if "视频号-精选店" in text:
            return "兔子", "特定店铺"
        return None, "未匹配"

    prefix_map = {p: match_live(p) for p in unique_prefixes}
    
    df["直播间"] = "未命中"
    df["命中规则"] = "未命中"

    mapped_res = df["商品前缀提取"].map(lambda x: prefix_map.get(x, (None, "未匹配")))
    p_live = mapped_res.apply(lambda x: x[0] if isinstance(x, tuple) else None)
    p_rule = mapped_res.apply(lambda x: x[1] if isinstance(x, tuple) else "未匹配")

    mask_p = p_live.notna()
    df.loc[mask_p, "直播间"] = p_live[mask_p]
    df.loc[mask_p, "命中规则"] = "商品前缀: " + p_rule[mask_p].astype(str)

    mask_unmatched = (df["直播间"] == "未命中")
    if mask_unmatched.any() and "店铺简称" in df.columns and store_mapping:
        store_series = df.loc[mask_unmatched, "店铺简称"].astype(str).str.strip()
        store_live = store_series.map(store_mapping)
        valid_store_mask = ~store_series.isin(["", "nan", "None", "未知"]) & store_live.notna()

        target_idx = store_live[valid_store_mask].index
        if len(target_idx) > 0:
            df.loc[target_idx, "直播间"] = store_live.loc[target_idx]
            df.loc[target_idx, "命中规则"] = "店铺映射: " + store_live.loc[target_idx].astype(str)

    # 【性能绝杀】将文本列转为 Category 类型，极大降低内存，提升过滤速度
    cat_cols = ["平台", "原始平台", "直播间", "状态", "子订单状态", "退款状态", "省份", "城市", "商品品类", "账号类型", "主商品编码"]
    for c in cat_cols:
        if c in df.columns:
            df[c] = df[c].astype("category")

    return df


# =========================================================
# 5. 数据源与筛选
# =========================================================
def get_source() -> tuple[Optional[bytes], Optional[str]]:
    uploaded = st.sidebar.file_uploader(
        "上传订单", type=["parquet", "xlsx", "xls", "csv"]
    )
    if uploaded is not None:
        return uploaded.getvalue(), uploaded.name

    if os.path.exists(DEFAULT_PARQUET_FILE):
        with open(DEFAULT_PARQUET_FILE, "rb") as f:
            return f.read(), DEFAULT_PARQUET_FILE

    if os.path.exists(DEFAULT_FILE):
        with open(DEFAULT_FILE, "rb") as f:
            return f.read(), DEFAULT_FILE

    return None, None


@st.cache_data(show_spinner=False)
def get_unique_options(df: pd.DataFrame, col: str) -> List[str]:
    if col not in df.columns:
        return []
    return sorted([str(x) for x in df[col].dropna().unique().tolist() if str(x).strip() not in ("", "未知")])


def build_filters(df: pd.DataFrame) -> Dict:
    sb = st.sidebar
    sb.markdown("### 数据筛选")
    
    if "filter_submitted" not in st.session_state:
        st.session_state["filter_submitted"] = False

    valid = df["下单时间"].dropna()
    if len(valid):
        d_min, d_max = valid.min().date(), valid.max().date()
    else:
        d_min = d_max = date.today()
        
    with sb.form("filter_form"):
        picked_date = st.date_input("下单日期区间", value=(d_min, d_max), min_value=d_min, max_value=d_max)
        
        c1, c2 = st.columns(2)
        with c1:
            start_time = st.time_input("开始时间", value=time(0, 0))
        with c2:
            end_time = st.time_input("结束时间", value=time(23, 59, 59))
            
        live_room = st.multiselect("直播间", options=get_unique_options(df, "直播间"), default=st.session_state.get("f_live_room", []))
        status = st.multiselect("订单状态", options=get_unique_options(df, "状态"), default=st.session_state.get("f_status", []))
        keyword = st.text_input("关键词", value=st.session_state.get("f_kw", "")).strip()
            
        submitted = st.form_submit_button("查询", use_container_width=True)
        
        if submitted:
            st.session_state["filter_submitted"] = True
            st.session_state["date_range"] = picked_date
            st.session_state["start_time"] = start_time
            st.session_state["end_time"] = end_time
            st.session_state["f_live_room"] = live_room
            st.session_state["f_status"] = status
            st.session_state["f_kw"] = keyword
            
    if st.session_state["filter_submitted"]:
        start_dt = pd.to_datetime(f"{st.session_state['date_range'][0]} {st.session_state['start_time']}")
        end_dt = pd.to_datetime(f"{st.session_state['date_range'][1]} {st.session_state['end_time']}")
        if start_dt > end_dt:
            start_dt, end_dt = end_dt, start_dt
            sb.warning("开始时间晚于结束时间，已自动调换")
        return {
            "date_range": (start_dt, end_dt),
            "live_room": st.session_state["f_live_room"],
            "status": st.session_state["f_status"],
            "keyword": st.session_state["f_kw"]
        }
    else:
        start_dt = pd.to_datetime(f"{d_min} {time(0, 0)}")
        end_dt = pd.to_datetime(f"{d_max} {time(23, 59, 59)}")
        return {
            "date_range": (start_dt, end_dt),
            "live_room": [],
            "status": [],
            "keyword": ""
        }


def apply_filters(df: pd.DataFrame, f: Dict) -> pd.DataFrame:
    mask = pd.Series(True, index=df.index)

    if "下单时间" in df.columns:
        start, end = f["date_range"]
        d = df["下单时间"]
        mask &= d.notna() & (d >= start) & (d <= end)

    mapping = {
        "live_room": "直播间",
        "status": "状态",
    }
    for key, col in mapping.items():
        if f.get(key) and col in df.columns:
            mask &= df[col].isin(f[key])

    kw = f.get("keyword") or ""
    if kw:
        cols = [c for c in ["内部订单号", "线上订单号", "商品名称", "商品编码", "收货人", "买家帐号"] if c in df.columns]
        if cols:
            m = pd.Series(False, index=df.index)
            for c in cols:
                m |= df[c].astype(str).str.contains(kw, case=False, na=False)
            mask &= m

    return df[mask]

# =========================================================
# 6. 图表缓存与绘制
# =========================================================
@st.cache_data(show_spinner="正在计算买家退货数据（首次较慢，后续秒开）...")
def get_buyer_stats(df, exclude_internal_flag):
    req_cols = ["内部订单号", "买家标识", "账号类型", "是否公司账号", "退款状态", "状态", "行级已付金额", "是否发货", "行级应付金额"]
    df_subset = df[req_cols].copy()
    
    if exclude_internal_flag:
        df_subset = df_subset[~df_subset["是否公司账号"]]

    df_tmp = df_subset.copy()
    
    df_tmp["is_refund"] = df_tmp["退款状态"].astype(str).str.contains("成功退款", na=False)
    df_tmp["is_cancel"] = (df_tmp["状态"] == "取消")
    df_tmp["is_paid"] = df_tmp["行级已付金额"] > 0
    df_tmp["is_shipped"] = df_tmp["是否发货"]

    is_refund = df_tmp["is_refund"].values
    is_cancel = df_tmp["is_cancel"].values
    is_paid = df_tmp["is_paid"].values
    is_shipped = df_tmp["is_shipped"].values
    
    df_tmp["是否退货取消"] = is_refund | is_cancel
    df_tmp["退货金额"] = np.where(df_tmp["是否退货取消"], df_tmp["行级应付金额"], 0)
    
    df_tmp["是否发前退款"] = is_refund & ~is_shipped & is_paid
    df_tmp["发前退款金额"] = np.where(df_tmp["是否发前退款"], df_tmp["行级已付金额"], 0)
    
    df_tmp["是否发后退款"] = is_refund & is_shipped & is_paid
    df_tmp["发后退款金额"] = np.where(df_tmp["是否发后退款"], df_tmp["行级已付金额"], 0)

    order_level = df_tmp.groupby(["买家标识", "账号类型", "内部订单号"], observed=True).agg(
        是否退款=("is_refund", "max"),
        是否取消=("is_cancel", "max"),
        是否退货取消=("是否退货取消", "max"),
        退货金额=("退货金额", "sum"),
        是否发前退款=("是否发前退款", "max"),
        发前退款金额=("发前退款金额", "sum"),
        是否发后退款=("是否发后退款", "max"),
        发后退款金额=("发后退款金额", "sum"),
        行级应付金额=("行级应付金额", "sum"),
        行级已付金额=("行级已付金额", "sum"),
    ).reset_index()

    buyer_stats = order_level.groupby(["买家标识", "账号类型"], observed=True).agg(
        订单总数=("内部订单号", "nunique"),
        成功退款订单数=("是否退款", "sum"),
        取消订单数=("是否取消", "sum"),
        综合退货订单数=("是否退货取消", "sum"),
        综合退货金额=("退货金额", "sum"),
        发前退款订单数=("是否发前退款", "sum"),
        发前退款金额=("发前退款金额", "sum"),
        发后退款订单数=("是否发后退款", "sum"),
        发后退款金额=("发后退款金额", "sum"),
        应付总金额=("行级应付金额", "sum"),
        已付总金额=("行级已付金额", "sum"),
    ).reset_index()

    buyer_stats["退货率"] = buyer_stats["成功退款订单数"] / buyer_stats["订单总数"]
    buyer_stats["取消率"] = buyer_stats["取消订单数"] / buyer_stats["订单总数"]
    buyer_stats["综合退货率"] = buyer_stats["综合退货订单数"] / buyer_stats["订单总数"]
    buyer_stats["发前退款率"] = buyer_stats["发前退款订单数"] / buyer_stats["订单总数"]
    buyer_stats["发后退款率"] = buyer_stats["发后退款订单数"] / buyer_stats["订单总数"]
    buyer_stats = buyer_stats.sort_values("综合退货率", ascending=False)

    return buyer_stats, order_level


@st.cache_data(show_spinner="正在极速计算全链路数据...")
def calculate_full_funnel(df):
    if df.empty:
        return pd.DataFrame()
    
    req_cols = [
        "内部订单号", "主商品编码", "商品名称", "数量", "行级应付金额", 
        "行级已付金额", "退款状态", "是否发货", "是否签收", "总成本", "成本价"
    ]
    df_tmp = df[req_cols].copy()
    
    order_status = df_tmp.groupby("内部订单号", observed=True).agg(
        is_paid=("行级已付金额", "sum"),
        is_ship=("是否发货", "max"),
        is_sign=("是否签收", "max"),
    )
    order_status["is_paid"] = order_status["is_paid"] > 0
    
    df_tmp["o_is_paid"] = df_tmp["内部订单号"].map(order_status["is_paid"])
    df_tmp["o_is_ship"] = df_tmp["内部订单号"].map(order_status["is_ship"])
    df_tmp["o_is_sign"] = df_tmp["内部订单号"].map(order_status["is_sign"])
    
    df_tmp["is_row_ref"] = df_tmp["退款状态"].astype(str).str.contains("退款成功|成功退款|已退款|退款完成|退款到账|部分退款|部分退", na=False)

    df_tmp["下单数_val"] = df_tmp["数量"]
    df_tmp["下单金额_val"] = df_tmp["行级应付金额"]
    
    df_tmp["付款数_val"] = np.where(df_tmp["o_is_paid"], df_tmp["数量"], 0)
    df_tmp["付款金额_val"] = np.where(df_tmp["o_is_paid"], df_tmp["行级已付金额"], 0)
    
    df_tmp["卡单数_val"] = np.where(~df_tmp["o_is_paid"], df_tmp["数量"], 0)
    df_tmp["卡单金额_val"] = np.where(~df_tmp["o_is_paid"], df_tmp["行级应付金额"], 0)
    
    df_tmp["发前退数_val"] = np.where(df_tmp["o_is_paid"] & (~df_tmp["o_is_ship"]) & df_tmp["is_row_ref"], df_tmp["数量"], 0)
    df_tmp["发前退金额_val"] = np.where(df_tmp["o_is_paid"] & (~df_tmp["o_is_ship"]) & df_tmp["is_row_ref"], df_tmp["行级应付金额"], 0)
    
    df_tmp["发出数_val"] = np.where(df_tmp["o_is_ship"], df_tmp["数量"], 0)
    df_tmp["发出金额_val"] = np.where(df_tmp["o_is_ship"], df_tmp["行级应付金额"], 0)
    
    df_tmp["发后退数_val"] = np.where(df_tmp["o_is_ship"] & df_tmp["is_row_ref"], df_tmp["数量"], 0)
    df_tmp["发后退金额_val"] = np.where(df_tmp["o_is_ship"] & df_tmp["is_row_ref"], df_tmp["行级应付金额"], 0)
    
    df_tmp["签收数_val"] = np.where(df_tmp["o_is_sign"], df_tmp["数量"], 0)
    df_tmp["签收金额_val"] = np.where(df_tmp["o_is_sign"], df_tmp["行级应付金额"], 0)
    df_tmp["签收成本_val"] = np.where(df_tmp["o_is_sign"], df_tmp["总成本"], 0)

    agg_dict = {
        "下单数_val": "sum", "下单金额_val": "sum",
        "付款数_val": "sum", "付款金额_val": "sum",
        "卡单数_val": "sum", "卡单金额_val": "sum",
        "发前退数_val": "sum", "发前退金额_val": "sum",
        "发出数_val": "sum", "发出金额_val": "sum",
        "发后退数_val": "sum", "发后退金额_val": "sum",
        "签收数_val": "sum", "签收金额_val": "sum",
        "签收成本_val": "sum",
    }

    name_map = df_tmp.groupby("主商品编码", observed=True)["商品名称"].first().reset_index()
    prod_detail = df_tmp.groupby("主商品编码", observed=True).agg(agg_dict).reset_index()
    
    cost_agg = df_tmp[df_tmp["o_is_sign"]].groupby("主商品编码", observed=True).agg(
        签收单品成本=("成本价", "first")
    ).reset_index()

    prod_detail = name_map.merge(prod_detail, on="主商品编码", how="outer") \
        .merge(cost_agg, on="主商品编码", how="left")

    prod_detail = prod_detail.rename(columns={
        "下单数_val": "下单数", "下单金额_val": "下单金额",
        "付款数_val": "付款数", "付款金额_val": "付款金额",
        "卡单数_val": "卡单数量", "卡单金额_val": "卡单金额",
        "发前退数_val": "发前退数量", "发前退金额_val": "发前退金额",
        "发出数_val": "发出数量", "发出金额_val": "发出金额",
        "发后退数_val": "发后退数量", "发后退金额_val": "发后退金额",
        "签收数_val": "签收数量", "签收金额_val": "签收金额",
        "签收成本_val": "签收成本总金额",
    })
    
    cols_to_fill = ["付款数", "付款金额", "卡单数量", "卡单金额", "发前退数量", "发前退金额", "发出数量", "发出金额", "发后退数量", "发后退金额", "签收数量", "签收金额", "签收成本总金额"]
    prod_detail[cols_to_fill] = prod_detail[cols_to_fill].fillna(0)
    prod_detail["下单数"] = prod_detail["下单数"].fillna(0)
    prod_detail["下单金额"] = prod_detail["下单金额"].fillna(0)

    prod_detail["付款率"] = prod_detail["付款数"] / prod_detail["下单数"]
    prod_detail["卡单率"] = prod_detail["卡单数量"] / prod_detail["下单数"]
    prod_detail["发前退货率"] = prod_detail["发前退数量"] / prod_detail["付款数"]
    prod_detail["发出率"] = prod_detail["发出数量"] / prod_detail["付款数"]
    prod_detail["发后退货率"] = prod_detail["发后退数量"] / prod_detail["发出数量"]
    prod_detail["签收率"] = (prod_detail["签收数量"] / prod_detail["付款数"].replace(0, np.nan))
    prod_detail["发后签收率"] = (prod_detail["签收数量"] / prod_detail["发出数量"].replace(0, np.nan))

    pct_cols = ["付款率", "卡单率", "发前退货率", "发出率", "发后退货率", "签收率", "发后签收率"]
    prod_detail[pct_cols] = prod_detail[pct_cols].replace([np.inf, -np.inf], np.nan).fillna(0)

    final_columns = [
        "主商品编码", "商品名称", 
        "下单数", "下单金额", 
        "付款数", "付款金额", "付款率", 
        "卡单数量", "卡单金额", "卡单率", 
        "发前退数量", "发前退金额", "发前退货率", 
        "发出数量", "发出金额", "发出率", 
        "发后退数量", "发后退金额", "发后退货率", 
        "签收数量", "签收金额", "签收率", "发后签收率", 
        "签收单品成本", "签收成本总金额"
    ]
    prod_detail = prod_detail[final_columns]

    return prod_detail


def fig_trend(daily: pd.DataFrame) -> go.Figure:
    if daily.empty:
        return _empty_fig()

    df = daily.copy()
    df["日期展示"] = pd.to_datetime(df["下单日期"]).dt.strftime("%Y-%m-%d")

    df["应付金额_展示"] = df["应付金额"].apply(fmt_money)
    df["已付金额_展示"] = df["已付金额"].apply(fmt_money)
    df["订单数_展示"] = df["订单数"].apply(fmt_int)

    fig = make_subplots(specs=[[{"secondary_y": True}]])

    fig.add_trace(
        go.Bar(
            x=df["日期展示"], y=df["订单数"], name="订单数",
            marker_color="rgba(96,165,250,.45)",
            customdata=df["订单数_展示"], hovertemplate="订单数: %{customdata} 单<extra></extra>"
        ),
        secondary_y=False
    )

    fig.add_trace(
        go.Scatter(
            x=df["日期展示"], y=df["应付金额"], name="应付金额",
            mode="lines+markers", line=dict(color="#2563eb", width=2.6),
            marker=dict(size=6), customdata=df["应付金额_展示"],
            hovertemplate="应付金额: %{customdata}<extra></extra>"
        ),
        secondary_y=True
    )
    
    fig.add_trace(
        go.Scatter(
            x=df["日期展示"], y=df["已付金额"], name="已付金额",
            mode="lines+markers", line=dict(color="#10b981", width=2.6),
            marker=dict(size=6), customdata=df["已付金额_展示"],
            hovertemplate="已付金额: %{customdata}<extra></extra>"
        ),
        secondary_y=True
    )

    fig.update_layout(
        height=400,
        margin=dict(l=8, r=8, t=36, b=8),
        yaxis=dict(title="订单数 (单)", tickformat=","),
        yaxis2=dict(title="金额 (元)", overlaying="y", side="right", showgrid=False, tickformat=","),
        legend=dict(orientation="h", y=1.12, x=0),
        hovermode="x unified",
        bargap=0.45,
        xaxis=dict(type="category", tickangle=-45),
    )
    return fig


def fig_donut(series: pd.Series, height: int = 360, is_money: bool = False) -> go.Figure:
    if series.empty:
        return _empty_fig(height=height)

    s = series[series > 0].copy()
    if s.empty:
        return _empty_fig(height=height)

    customdata = [fmt_num(v, is_money) for v in s.values]

    fig = px.pie(
        values=s.values, names=s.index, hole=0.5,
        color_discrete_sequence=px.colors.qualitative.Set2,
    )

    unit_str = "元" if is_money else "单"
    fig.update_traces(
        textposition="inside", textinfo="label+percent",
        insidetextorientation="radial", 
        customdata=customdata,
        hovertemplate=f"%{{label}}<br>数值: %{{customdata}} {unit_str}<br>占比: %{{percent}}<extra></extra>"
    )

    fig.update_layout(
        height=height, margin=dict(l=8, r=8, t=10, b=60), showlegend=True,
        legend=dict(orientation="h", yanchor="top", y=-0.1, xanchor="center", x=0.5, font=dict(size=11), itemwidth=30),
    )
    return fig


def fig_bar_h(data: pd.DataFrame, x: str, y: str,
              color: Optional[str] = None, text_col: Optional[str] = None,
              is_money: bool = False, height: int = 400,
              custom_data=None, hovertemplate=None) -> go.Figure:
    if data.empty:
        return _empty_fig(height=height)

    df = data.copy()
    
    text_arg = text_col if text_col else x
    fig = px.bar(
        df, x=x, y=y, orientation="h", color=color,
        text=text_arg, color_discrete_sequence=px.colors.qualitative.Set2,
        custom_data=custom_data
    )

    if hovertemplate:
        fig.update_traces(
            texttemplate="%{text}", textposition="outside", cliponaxis=False, hovertemplate=hovertemplate
        )
    else:
        hover_tmpl = "%{y}<br>" + x + ": %{x:,.0f}<extra></extra>"
        if text_col:
            hover_tmpl = "%{y}<br>" + x + ": %{text}<extra></extra>"
        fig.update_traces(
            texttemplate="%{text}", textposition="outside", cliponaxis=False, hovertemplate=hover_tmpl
        )

    xaxis_opts = dict(title="", tickformat=",")

    fig.update_layout(
        height=height, margin=dict(l=8, r=44, t=8, b=8),
        xaxis=xaxis_opts, yaxis=dict(title="", categoryorder="total ascending"),
    )
    return fig


# =========================================================
# 7. 弹窗下钻
# =========================================================
@st.dialog("买家订单历史详情", width="large")
def show_buyer_dialog(buyer_id, df_all):
    st.markdown(f"**买家账号：** `{buyer_id}`")
    
    cols_needed = ["内部订单号", "下单时间", "商品名称", "行级应付金额", "状态", "退款状态", "买家标识"]
    cols_exist = [c for c in cols_needed if c in df_all.columns]
    
    buyer_orders = df_all[df_all["买家标识"] == buyer_id][cols_exist].copy()
    
    if buyer_orders.empty:
        st.info("暂无订单数据。")
        return

    total_amt = buyer_orders["行级应付金额"].sum()
    refund_amt = buyer_orders[buyer_orders["退款状态"].astype(str).str.contains("退", na=False)]["行级应付金额"].sum()

    c1, c2 = st.columns(2)
    c1.metric("总订单数", f"{buyer_orders['内部订单号'].nunique()} 单")
    c2.metric("总应付金额", fmt_money(total_amt), delta=f"-退款 {fmt_money(refund_amt)}" if refund_amt > 0 else None, delta_color="inverse")

    st.markdown("##### 订单明细")
    display_cols = ["内部订单号", "下单时间", "商品名称", "行级应付金额", "状态", "退款状态"]
    display_cols = [c for c in display_cols if c in buyer_orders.columns]

    view = buyer_orders[display_cols].copy()
    if "下单时间" in view.columns:
        view["下单时间"] = view["下单时间"].dt.strftime("%Y-%m-%d %H:%M")

    st.dataframe(
        view.sort_values("下单时间", ascending=False) if "下单时间" in view.columns else view,
        use_container_width=True, hide_index=True, height=400
    )

# =========================================================
# 8. 主流程
# =========================================================
def main() -> None:
    st.markdown(
        f"""
        <div class="header-container">
            <div class="page-title">{APP_TITLE}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    internal_set = load_internal_accounts()
    store_mapping = load_store_mapping()

    raw_bytes, filename = get_source()
    if raw_bytes is None:
        st.info(
            "请先在左侧上传订单数据文件（.parquet / .xlsx / .xls / .csv），"
            f"或将文件命名为 `{DEFAULT_PARQUET_FILE}` 或 `{DEFAULT_FILE}` 放在应用同级目录下。"
        )
        st.stop()

    use_cache = False
    if os.path.exists(CACHE_PARQUET) and filename != CACHE_PARQUET and not filename.endswith(".parquet"):
        cache_mtime = os.path.getmtime(CACHE_PARQUET)
        use_cache = True

    if use_cache:
        try:
            df = pd.read_parquet(CACHE_PARQUET)
        except Exception:
            use_cache = False

    if not use_cache:
        try:
            with st.spinner("首次加载，正在解析并生成极速缓存..."):
                raw_df = read_table(raw_bytes, filename or "")
                df = prepare_dataframe(raw_df, internal_set, store_mapping)
                df.to_parquet(CACHE_PARQUET, index=False)
        except Exception as e:
            st.error(f"数据读取失败：{e}")
            st.stop()

    if df.empty:
        st.warning("数据文件为空。")
        st.stop()

    filters = build_filters(df)

    if st.sidebar.button("清理本地极速缓存", help="如果数据源发生了变动但未生效，点击此按钮清理"):
        if os.path.exists(CACHE_PARQUET):
            os.remove(CACHE_PARQUET)
        st.rerun()

    if internal_set:
        with st.sidebar.expander(f"已加载 {len(internal_set)} 个公司下单账号 (点击查看)", expanded=False):
            for acc in sorted(internal_set):
                st.write(f"- `{acc}`")
    else:
        st.sidebar.info(f"未找到公司下单账号文件（{INTERNAL_FILE}）")

    if store_mapping:
        with st.sidebar.expander(f"已加载 {len(store_mapping)} 个店铺归属映射 (点击查看)", expanded=False):
            for k, v in store_mapping.items():
                st.write(f"- {k} ➔ {v}")

    with st.sidebar.expander("数据质量概览", expanded=False):
        st.write(f"- 数据行数：**{len(df):,}**")
        st.write(f"- 字段数量：**{df.shape[1]:,}**")
        st.write(f"- 去重订单：**{df['内部订单号'].nunique():,}**")
        st.write(f"- 文件：`{filename}`")
        if "签收判定依据" in df.columns:
            st.write(f"- 签收判定依据：**{df['签收判定依据'].iloc[0]}**")
        if "发货判定依据" in df.columns:
            st.write(f"- 发货判定依据：**{df['发货判定依据'].iloc[0]}**")
        if "成本来源" in df.columns:
            st.write(f"- 成本来源：**{df['成本来源'].iloc[0]}**")

    fdf = apply_filters(df, filters)

    st.markdown("---")
    if fdf.empty:
        st.warning("当前筛选条件下没有匹配数据，请调整左侧筛选条件并点击查询。")
        st.stop()

    # All headline and time-based monetary metrics use one record per order.
    # Product charts continue to use the apportioned columns below by design.
    fdf_orders = order_level_view(fdf)
    n_orders = len(fdf_orders)
    n_items = float(fdf["数量"].sum())

    payable = float(fdf_orders["订单应付金额"].sum())
    paid = float(fdf_orders["订单已付金额"].sum())
    aov = payable / n_orders if n_orders else 0.0

    start_d, end_d = filters["date_range"]
    time_diff = end_d - start_d
    prev_end = start_d - timedelta(seconds=1)
    prev_start = prev_end - time_diff

    prev_mask = (df["下单时间"] >= prev_start) & (df["下单时间"] <= prev_end)
    prev_fdf = df[prev_mask]
    
    if not prev_fdf.empty:
        prev_orders_df = order_level_view(prev_fdf)
        prev_orders = len(prev_orders_df)
        prev_payable = float(prev_orders_df["订单应付金额"].sum())
        prev_paid = float(prev_orders_df["订单已付金额"].sum())
        prev_aov = prev_payable / prev_orders if prev_orders else 0.0
    else:
        prev_orders, prev_payable, prev_paid, prev_aov = 0, 0, 0, 0

    def calc_growth(curr, prev):
        if prev == 0:
            return None
        return f"{(curr - prev) / prev * 100:+.1f}% 环比"

    g_orders = calc_growth(n_orders, prev_orders)
    g_payable = calc_growth(payable, prev_payable)
    g_paid = calc_growth(paid, prev_paid)
    g_aov = calc_growth(aov, prev_aov)

    total_cost = float(fdf["有效成本"].sum())
    valid_paid = float(fdf["有效实收"].sum())
    gross_profit = valid_paid - total_cost
    gross_margin_rate = gross_profit / valid_paid if valid_paid > 0 else 0.0

    sales_df = fdf[fdf["净实收"] > 0]
    if len(sales_df) > 0:
        valid_cost_rate = sales_df["参与毛利计算"].mean() * 100
        miss_cost_rate = 100 - valid_cost_rate
    else:
        valid_cost_rate = 0.0
        miss_cost_rate = 0.0

    signed_n = int(fdf[fdf["是否签收"]]["内部订单号"].nunique())
    shipped_n = int(fdf[fdf["是否发货"]]["内部订单号"].nunique())
    
    order_sign_rate = signed_n / n_orders if n_orders > 0 else 0.0
    if pd.isna(order_sign_rate):
        order_sign_rate = 0.0
        
    post_ship_sign_rate = signed_n / shipped_n if shipped_n > 0 else 0.0
    if pd.isna(post_ship_sign_rate):
        post_ship_sign_rate = 0.0

    k1, k2, k3, k4, k5, k6 = st.columns(6, gap="small")
    with k1:
        kpi_card("应付金额 (元)", fmt_money(payable), f"客单价 {fmt_money(aov)} | {format_growth(g_payable)}", 
                 full_value=f"按内部订单号去重的应付总额: {get_full_money_str(payable)} | 客单价: {get_full_money_str(aov)}")
    with k2:
        kpi_card("已付金额 (元)", fmt_money(paid), f"付款率 {paid / payable * 100 if payable > 0 else 0:.1f}% | {format_growth(g_paid)}", 
                 full_value=f"已付总额: {get_full_money_str(paid)}")
    with k3:
        kpi_card("订单总数 (单)", fmt_int(n_orders), f"{fmt_int(n_items)} 件商品 | {format_growth(g_orders)}", 
                 full_value=f"精确值: {n_orders:,} 单 | 件数: {n_items:,.0f} 件")
    with k4:
        kpi_card("订单签收率", f"{order_sign_rate*100:.1f}%", f"{fmt_int(signed_n)} / {fmt_int(n_orders)} 单", 
                 full_value=f"签收率精确值: {order_sign_rate*100:.2f}% | 已签收 {signed_n:,} 单 / 总订单 {n_orders:,} 单")
    with k5:
        kpi_card("发货订单签收率", f"{post_ship_sign_rate*100:.1f}%", f"{fmt_int(signed_n)} / {fmt_int(shipped_n)} 单", 
                 full_value=f"签收率精确值: {post_ship_sign_rate*100:.2f}% | 已签收 {signed_n:,} 单 / 已发货 {shipped_n:,} 单")
    with k6:
        if valid_paid > 0:
            kpi_card("毛利率", f"{gross_margin_rate * 100:.1f}%", f"毛利额 {fmt_money(gross_profit)}", is_warn=False, 
                     full_value=f"毛利率精确值: {gross_margin_rate * 100:.2f}% | 毛利额: {get_full_money_str(gross_profit)}")
        else:
            if "成本来源" in fdf.columns and (fdf["成本来源"] == "未找到成本列").all():
                sub_msg = "未找到【成本价/总成本】列"
            elif (fdf["总成本"].fillna(0) <= 0).all():
                sub_msg = "当前订单成本均为空或0"
            elif (fdf["净实收"] > 0).sum() == 0:
                sub_msg = "筛选订单均未付款/已全额退款/取消"
            elif fdf["参与毛利计算"].sum() == 0:
                sub_msg = "有实收订单均无有效成本"
            else:
                sub_msg = "无有效实收/成本数据"
            kpi_card("毛利率", "--", sub_msg, is_warn=True, full_value="无法计算毛利率")

    if miss_cost_rate >= 5.0 and len(sales_df) > 0:
        st.warning(
            f"**成本数据缺失提醒**：当前有净实收的订单中，有 **{miss_cost_rate:.1f}%** "
            f"缺失有效【成本价/总成本】（空白或为0）。这些订单已从毛利率分母中剔除，"
            f"当前毛利率仅基于剩余 **{valid_cost_rate:.1f}%** 有有效成本的订单计算。"
        )
    elif 0 < miss_cost_rate < 5.0 and len(sales_df) > 0:
        st.caption(
            f"注：当前有 {miss_cost_rate:.1f}% 的已付款订单缺失成本价（已自动剔除），"
            f"毛利率基于剩余 {valid_cost_rate:.1f}% 的有效数据计算。"
        )

    st.markdown("<div style='height:12px'></div>", unsafe_allow_html=True)

    tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs(
        ["经营概览", "直播间分析", "商品分析", "商品履约分析", "地域分布", "客户退货分析"]
    )

    # ============ Tab1 概览 ============
    with tab1:
        daily_sub = fdf_orders[["下单日期", "内部订单号", "订单应付金额", "订单已付金额"]].dropna(subset=["下单日期"])
        daily_orders = (
            daily_sub
            .groupby("下单日期", as_index=False)
            .agg(订单数=("内部订单号", "nunique"), 应付金额=("订单应付金额", "sum"), 已付金额=("订单已付金额", "sum"))
        )
        daily_items = fdf.dropna(subset=["下单日期"]).groupby("下单日期", as_index=False).agg(件数=("数量", "sum"))
        daily = pd.merge(daily_orders, daily_items, on="下单日期", how="outer").fillna(0).sort_values("下单日期")

        st.markdown('<div class="sec-title">订单与金额趋势</div>', unsafe_allow_html=True)
        show_fig(fig_trend(daily))

        c1, c2, c3 = st.columns(3, gap="medium")
        
        with c1:
            st.markdown('<div class="sec-title">订单状态分布 (单)</div>', unsafe_allow_html=True)
            status_cnt_series = fdf.groupby("状态", observed=True)["内部订单号"].nunique().sort_values(ascending=False)
            main_status = {"已发货": 0, "待发货": 0, "取消": 0}
            detail_status = {"已发货": [], "待发货": [], "取消": []}
            
            for status_name, count in status_cnt_series.items():
                sn = str(status_name)
                if any(k in sn for k in ["取消", "关闭", "作废"]):
                    cat = "取消"
                elif any(k in sn for k in ["已发货", "已签收", "已完成", "交易成功", "运输中", "派送中", "已收货", "已退"]):
                    cat = "已发货"
                else:
                    cat = "待发货"
                
                main_status[cat] += count
                detail_status[cat].append(f"{status_name}: {count} 单")
                
            hover_texts = {}
            for k, v in main_status.items():
                if v > 0:
                    hover_texts[k] = "<br>".join(detail_status[k]) if detail_status[k] else "无明细"
                    
            status_df = pd.DataFrame({
                "主分类": list(main_status.keys()),
                "数量": list(main_status.values()),
                "明细": [hover_texts.get(k, "") for k in main_status.keys()]
            })
            status_df = status_df[status_df["数量"] > 0]
            
            if not status_df.empty:
                fig_status = px.pie(
                    status_df, values="数量", names="主分类", hole=0.5,
                    color_discrete_sequence=px.colors.qualitative.Set2,
                    custom_data=["明细"],
                    category_orders={"主分类": ["已发货", "待发货", "取消"]}
                )
                fig_status.update_traces(
                    textposition="inside", textinfo="label+percent", insidetextorientation="radial",
                    hovertemplate="%{label}<br>数量: %{value} 单<br>占比: %{percent}<br><br><b>包含状态明细：</b><br>%{customdata[0]}<extra></extra>"
                )
                fig_status.update_layout(
                    height=360, margin=dict(l=8, r=8, t=10, b=60), showlegend=True,
                    legend=dict(orientation="h", yanchor="top", y=-0.1, xanchor="center", x=0.5, font=dict(size=11), itemwidth=30),
                )
                show_fig(fig_status)
            else:
                show_fig(_empty_fig(height=360))

        with c2:
            st.markdown('<div class="sec-title">平台来源分布 (单)</div>', unsafe_allow_html=True)
            plat_col = "原始平台" if "原始平台" in fdf.columns else "平台"
            plat_cnt_series = fdf.groupby(plat_col, observed=True)["内部订单号"].nunique().sort_values(ascending=False)
            
            main_plat = {"抖音": 0, "视频号": 0, "其他": 0}
            detail_plat = {"抖音": [], "视频号": [], "其他": []}
            
            for plat_name, count in plat_cnt_series.items():
                pn = str(plat_name)
                if "抖音" in pn or "TOUTIAO" in pn.upper() or "头条" in pn:
                    cat = "抖音"
                elif "视频号" in pn or "微信" in pn or "WXCHANNEL" in pn.upper():
                    cat = "视频号"
                else:
                    cat = "其他"
                
                main_plat[cat] += count
                detail_plat[cat].append(f"{plat_name}: {count} 单")
                
            hover_texts_plat = {}
            for k, v in main_plat.items():
                if v > 0:
                    hover_texts_plat[k] = "<br>".join(detail_plat[k]) if detail_plat[k] else "无明细"
                    
            plat_df = pd.DataFrame({
                "平台": list(main_plat.keys()),
                "数量": list(main_plat.values()),
                "明细": [hover_texts_plat.get(k, "") for k in main_plat.keys()]
            })
            plat_df = plat_df[plat_df["数量"] > 0]
            
            if not plat_df.empty:
                fig_plat = px.pie(
                    plat_df, values="数量", names="平台", hole=0.5,
                    color_discrete_sequence=px.colors.qualitative.Set2,
                    custom_data=["明细"]
                )
                fig_plat.update_traces(
                    textposition="inside", textinfo="label+percent", insidetextorientation="radial",
                    hovertemplate="%{label}<br>数量: %{value} 单<br>占比: %{percent}<br><br><b>包含平台明细：</b><br>%{customdata[0]}<extra></extra>"
                )
                fig_plat.update_layout(
                    height=360, margin=dict(l=8, r=8, t=10, b=60), showlegend=True,
                    legend=dict(orientation="h", yanchor="top", y=-0.1, xanchor="center", x=0.5, font=dict(size=11), itemwidth=30),
                )
                show_fig(fig_plat)
            else:
                show_fig(_empty_fig(height=360))

        with c3:
            st.markdown('<div class="sec-title">下单时段分布（0-23 时）</div>', unsafe_allow_html=True)
            hourly_orders = (
                fdf_orders.dropna(subset=["下单小时"])
                .groupby("下单小时", as_index=False)
                .agg(订单数=("内部订单号", "nunique"), 应付金额=("订单应付金额", "sum"), 已付金额=("订单已付金额", "sum"))
            )
            hourly = hourly_orders.set_index("下单小时").reindex(range(24), fill_value=0).reset_index()
            
            fig = make_subplots(specs=[[{"secondary_y": True}]])
            fig.add_trace(
                go.Bar(x=hourly["下单小时"], y=hourly["订单数"], name="订单数", marker_color="rgba(96,165,250,.45)",
                       customdata=hourly["订单数"].apply(fmt_int), hovertemplate="订单数: %{customdata} 单<extra></extra>"),
                secondary_y=False
            )
            fig.add_trace(
                go.Scatter(x=hourly["下单小时"], y=hourly["应付金额"], name="应付金额", mode="lines+markers",
                           line=dict(color="#2563eb", width=2),
                           customdata=hourly["应付金额"].apply(fmt_money), hovertemplate="应付金额: %{customdata}<extra></extra>"),
                secondary_y=True
            )
            fig.add_trace(
                go.Scatter(x=hourly["下单小时"], y=hourly["已付金额"], name="已付金额", mode="lines+markers",
                           line=dict(color="#10b981", width=2),
                           customdata=hourly["已付金额"].apply(fmt_money), hovertemplate="已付金额: %{customdata}<extra></extra>"),
                secondary_y=True
            )
            fig.update_layout(
                height=360, margin=dict(l=8, r=8, t=8, b=8),
                xaxis=dict(dtick=2, title="小时"),
                yaxis=dict(title="订单数 (单)", tickformat=","),
                yaxis2=dict(title="金额 (元)", tickformat=",", overlaying="y", side="right", showgrid=False),
                legend=dict(orientation="h", y=1.12, x=0),
                hovermode="x unified"
            )
            show_fig(fig)

    # ============ Tab2 直播间分析 ============
    with tab2:
        st.markdown('<div class="sec-title">直播间业绩概览</div>', unsafe_allow_html=True)

        with st.expander("归属排查明细与匹配规则说明", expanded=False):
            only_unmatched = st.checkbox("只看【未命中】的数据", value=False)
            mapping_check = fdf[["商品名称", "商品前缀提取", "店铺简称", "命中规则", "直播间"]].copy()
            if only_unmatched:
                mapping_check = mapping_check[mapping_check["直播间"] == "未命中"]

            mapping_check["商品名称"] = mapping_check["商品名称"].astype(str).str.slice(0, 40)
            mapping_check["商品前缀提取"] = mapping_check["商品前缀提取"].replace("", "（无前缀）")

            mapping_check_agg = mapping_check.groupby(
                ["商品名称", "商品前缀提取", "店铺简称", "命中规则", "直播间"], as_index=False, observed=True
            ).size().rename(columns={"size": "单据行数"}).sort_values("单据行数", ascending=False)

            st.dataframe(mapping_check_agg, use_container_width=True, hide_index=True, height=400)
            st.warning("""
            **归属说明：**
            系统优先通过【商品名称】提取前缀匹配直播间。
            如果商品名称没有写主播名，系统会再次通过【店铺简称】查询【店铺映射表】进行补全归属。
            如果都匹配不到，才会归入【未命中】！
            """)

        live_agg = (
            fdf.groupby("直播间", as_index=False, observed=True)
            .agg(
                件数=("数量", "sum"),
                应付金额=("行级应付金额", "sum"),
                已付金额=("行级已付金额", "sum"),
                有效实收=("有效实收", "sum"),
                有效成本=("有效成本", "sum"),
                毛利额=("毛利额", "sum"),
            )
        )
        live_orders = fdf.groupby("直播间", as_index=False, observed=True).agg(订单数=("内部订单号", "nunique"))
        live_agg = live_agg.merge(live_orders, on="直播间", how="left").fillna({"订单数": 0})
        
        live_agg["客单价"] = live_agg["应付金额"] / live_agg["订单数"].replace(0, np.nan)
        live_agg["毛利率"] = live_agg["毛利额"] / live_agg["有效实收"].replace(0, np.nan)
        live_agg = live_agg.sort_values("应付金额", ascending=False)

        core_lives = live_agg[live_agg["直播间"] != "未命中"].copy()

        if core_lives.empty:
            st.info("当前筛选条件下暂无核心直播间数据。")
        else:
            total_sales = live_agg["应付金额"].sum()
            core_sales = core_lives["应付金额"].sum()
            core_ratio = core_sales / total_sales if total_sales else 0

            k1, k2, k3 = st.columns(3, gap="small")
            with k1:
                kpi_card("核心直播间总应付金额 (元)", fmt_money(core_sales), f"占大盘 {core_ratio*100:.1f}%", full_value=get_full_money_str(core_sales))
            with k2:
                top_live = core_lives.iloc[0]
                kpi_card("业绩冠军", str(top_live["直播间"]), f"应付金额: {fmt_money(top_live['应付金额'])}", full_value=f"{top_live['直播间']}: {get_full_money_str(top_live['应付金额'])}")
            with k3:
                overall_aov = total_sales / live_agg["订单数"].sum() if live_agg["订单数"].sum() else 0
                core_aov = core_sales / core_lives["订单数"].sum() if core_lives["订单数"].sum() else 0
                kpi_card("核心直播间客单价 (元)", fmt_money(core_aov), f"大盘客单价: {fmt_money(overall_aov)}", full_value=f"核心客单价: {get_full_money_str(core_aov)} | 大盘: {get_full_money_str(overall_aov)}")

            st.markdown("<div style='height:12px'></div>", unsafe_allow_html=True)

            c1, c2 = st.columns([3, 2], gap="medium")
            with c1:
                st.markdown('<div class="sec-title">各直播间 销售业绩排行</div>', unsafe_allow_html=True)
                top_lives = core_lives.head(15).copy()
                
                top_lives_melt = top_lives.melt(
                    id_vars=["直播间"], 
                    value_vars=["已付金额", "应付金额"], 
                    var_name="类型", 
                    value_name="金额"
                )
                top_lives_melt["金额_展示"] = top_lives_melt["金额"].apply(fmt_money)
                
                fig_live_bar = px.bar(
                    top_lives_melt, x="金额", y="直播间", color="类型", orientation="h",
                    barmode="group", text="金额_展示",
                    color_discrete_map={"应付金额": "#93c5fd", "已付金额": "#2563eb"},
                    category_orders={"类型": ["已付金额", "应付金额"]}
                )
                fig_live_bar.update_traces(
                    texttemplate="%{text}", textposition="outside", cliponaxis=False,
                    hovertemplate="%{y}<br>%{color}: %{text}<extra></extra>"
                )
                fig_live_bar.update_layout(
                    height=420, margin=dict(l=8, r=80, t=8, b=8),
                    xaxis=dict(title="金额 (元)", tickformat=","),
                    yaxis=dict(title="", categoryorder="total ascending"),
                    legend=dict(orientation="h", y=-0.1, x=0)
                )
                show_fig(fig_live_bar)

            with c2:
                st.markdown('<div class="sec-title">直播间销售额占比</div>', unsafe_allow_html=True)
                live_pie = core_lives[core_lives["应付金额"] > 0].set_index("直播间")["应付金额"]
                show_fig(fig_donut(live_pie, height=420, is_money=True))

            c3, c4 = st.columns(2, gap="medium")
            with c3:
                st.markdown('<div class="sec-title">直播间订单状态构成 (%)</div>', unsafe_allow_html=True)
                sub_fdf = fdf[["直播间", "内部订单号", "状态"]].copy()
                status_str = sub_fdf["状态"].astype(str)
                is_cancel = status_str.str.contains("取消|关闭|作废", na=False)
                is_shipped = status_str.str.contains("已发货|已签收|已完成|交易成功|运输中|派送中|已收货|已退", na=False)
                sub_fdf["状态大类"] = np.select([is_cancel, is_shipped], ["取消", "已发货"], default="待发货")
                
                g = sub_fdf.drop_duplicates(subset=["直播间", "内部订单号"])
                g = g.groupby(["直播间", "状态大类"], as_index=False, observed=True)["内部订单号"].nunique().rename(columns={"内部订单号": "订单数"})
                
                top_lives_names = core_lives.head(10)["直播间"].tolist()
                g = g[g["直播间"].isin(top_lives_names)].copy()
                g["状态大类"] = pd.Categorical(g["状态大类"], categories=["已发货", "待发货", "取消"], ordered=True)
                
                if g.empty:
                    show_fig(_empty_fig(height=420))
                else:
                    g_totals = g.groupby("直播间", observed=True)["订单数"].transform("sum")
                    g["占比"] = g["订单数"] / g_totals
                    g["占比_展示"] = (g["占比"] * 100).round(1).astype(str) + "%"

                    fig = px.bar(
                        g, x="占比", y="直播间", color="状态大类", orientation="h",
                        barmode="stack", color_discrete_sequence=px.colors.qualitative.Set2,
                        text="占比_展示", custom_data=["订单数", "占比_展示"]
                    )
                    fig.update_traces(
                        textposition="inside", insidetextanchor="middle",
                        hovertemplate="%{y}<br>状态: %{data.name}<br>占比: %{customdata[1]} (%{customdata[0]:,} 单)<extra></extra>"
                    )
                    fig.update_layout(
                        height=420, margin=dict(l=80, r=8, t=8, b=8),
                        xaxis=dict(title="占比", tickformat=".0%", range=[0, 1]),
                        yaxis=dict(title="", automargin=True, categoryorder="total ascending"),
                        legend=dict(orientation="h", y=-0.12, x=0)
                    )
                    show_fig(fig)
            with c4:
                st.markdown('<div class="sec-title">各直播间毛利率排行</div>', unsafe_allow_html=True)
                live_m = core_lives[~core_lives["直播间"].isin(["未命中", "其他"])].copy()
                live_m = live_m[(live_m["有效成本"] > 0) & (live_m["有效实收"] > 1000) & (live_m["毛利率"] >= 0)]

                if live_m.empty:
                    show_fig(_empty_fig(height=420))
                else:
                    live_m["实收展示"] = live_m["有效实收"].apply(fmt_money)
                    live_m["成本展示"] = live_m["有效成本"].apply(fmt_money)
                    live_m["毛利率_展示"] = (live_m["毛利率"] * 100).round(2).astype(str) + "%"
                    
                    fig = px.bar(
                        live_m, x="毛利率", y="直播间", orientation="h", text="毛利率_展示", 
                        color="毛利率", color_continuous_scale="Greens",
                        custom_data=["实收展示", "成本展示"]
                    )
                    fig.update_traces(
                        textposition="outside", cliponaxis=False, 
                        hovertemplate="直播间: %{y}<br>有效实收: %{customdata[0]}<br>有效成本: %{customdata[1]}<br>毛利率: %{text}<extra></extra>"
                    )
                    fig.update_layout(
                        height=420, 
                        margin=dict(l=8, r=80, t=8, b=8), 
                        xaxis=dict(title="毛利率", tickformat=".2%", range=[0, 1.0]),
                        yaxis=dict(title="", categoryorder="total ascending"), 
                        coloraxis_showscale=False
                    )
                    show_fig(fig)

            st.markdown('<div class="sec-title">直播间 完整明细汇总</div>', unsafe_allow_html=True)
            disp = live_agg.copy()
            
            def fmt_margin(x):
                if pd.isna(x) or x <= -1.0 or x > 5.0:
                    return "--"
                return f"{x*100:.1f}%"
            
            disp["毛利率"] = disp["毛利率"].apply(fmt_margin)
            disp["应付金额"] = disp["应付金额"].map(fmt_money)
            disp["已付金额"] = disp["已付金额"].map(fmt_money)
            disp["件数"] = disp["件数"].map(fmt_int)
            disp["订单数"] = disp["订单数"].map(fmt_int)
            disp["客单价"] = disp["客单价"].map(fmt_money)

            disp = disp[["直播间", "订单数", "件数", "应付金额", "已付金额", "客单价", "毛利率"]]
            st.dataframe(disp, use_container_width=True, hide_index=True, height=350)

    # ============ Tab3 商品分析 ============
    with tab3:
        c1, c2 = st.columns(2, gap="medium")
        with c1:
            st.markdown('<div class="sec-title">商品销售额 Top15</div>', unsafe_allow_html=True)
            if "主商品编码" in fdf.columns:
                name_map = fdf.groupby("主商品编码", observed=True)["商品名称"].first()
                goods = fdf.groupby("主商品编码", as_index=False, observed=True).agg(
                    应付金额=("行级应付金额", "sum"), 
                    已付金额=("行级已付金额", "sum"),
                    件数=("数量", "sum")
                ).nlargest(15, "应付金额")
                goods["商品名称"] = goods["主商品编码"].map(name_map).astype(str).str.slice(0, 22)
                
                goods_melt = goods.melt(
                    id_vars=["主商品编码", "商品名称"], value_vars=["已付金额", "应付金额"],
                    var_name="类型", value_name="金额"
                )
                goods_melt["金额_展示"] = goods_melt["金额"].apply(fmt_money)
                
                fig_goods = px.bar(
                    goods_melt, x="金额", y="商品名称", color="类型", orientation="h",
                    barmode="group", text="金额_展示",
                    color_discrete_map={"应付金额": "#93c5fd", "已付金额": "#2563eb"},
                    category_orders={"类型": ["已付金额", "应付金额"]},
                    custom_data=["主商品编码"]
                )
                fig_goods.update_traces(
                    texttemplate="%{text}", textposition="outside", cliponaxis=False,
                    hovertemplate="商品名称: %{y}<br>商品编码: %{customdata[0]}<br>%{color}: %{text}<extra></extra>"
                )
                fig_goods.update_layout(
                    height=460, margin=dict(l=8, r=80, t=8, b=8),
                    xaxis=dict(title="金额 (元)", tickformat=","),
                    yaxis=dict(title="", categoryorder="total ascending"),
                    legend=dict(orientation="h", y=-0.1, x=0)
                )
                show_fig(fig_goods)
            else:
                show_fig(_empty_fig(height=460))

        with c2:
            st.markdown('<div class="sec-title">商品品类销售额</div>', unsafe_allow_html=True)
            if "商品品类" in fdf.columns:
                cat = fdf.groupby("商品品类", as_index=False, observed=True)["行级应付金额"].sum()
                mask_chinese = cat["商品品类"].astype(str).apply(lambda x: bool(re.fullmatch(r'[\u4e00-\u9fa5]+', x)))
                cat = cat[mask_chinese]
                
                cat = cat.nlargest(12, "行级应付金额")
                cat = cat[cat["行级应付金额"] > 0]
                cat["应付金额_展示"] = cat["行级应付金额"].apply(fmt_money)

                fig = px.bar(cat, x="行级应付金额", y="商品品类", orientation="h", color="行级应付金额", color_continuous_scale="Blues", text="应付金额_展示", log_x=True)
                fig.update_traces(texttemplate="%{text}", textposition="outside", cliponaxis=False, hovertemplate="%{y}<br>应付金额: %{text}<extra></extra>")
                fig.update_layout(
                    height=460, margin=dict(l=8, r=44, t=8, b=8),
                    yaxis=dict(categoryorder="total ascending"),
                    xaxis=dict(title="应付金额 (对数轴, 元)", tickformat=","),
                    yaxis_title="", coloraxis_showscale=False
                )
                show_fig(fig)
            else:
                show_fig(_empty_fig(height=460))

        c3, c4 = st.columns(2, gap="medium")
        with c3:
            st.markdown('<div class="sec-title">商品盈利分析 Top15</div>', unsafe_allow_html=True)
            sort_mode = st.radio("排序维度", ["毛利率", "毛利额", "销售额"], horizontal=True, label_visibility="collapsed", key="goods_sort")

            if "主商品编码" in fdf.columns:
                goods_df = fdf[~fdf["商品名称"].astype(str).str.contains("赠品", na=False) & fdf["参与毛利计算"]]
            else:
                goods_df = fdf.iloc[0:0]

            goods_m = goods_df.groupby("主商品编码", as_index=False, observed=True).agg(
                有效实收=("有效实收", "sum"),
                有效成本=("有效成本", "sum"),
                毛利额=("毛利额", "sum"),
            ) if "主商品编码" in goods_df.columns else pd.DataFrame()

            if not goods_m.empty:
                goods_m = goods_m[(goods_m["有效实收"] > 0) & (goods_m["有效成本"] > 0)].copy()
                goods_m["毛利率"] = goods_m["毛利额"] / goods_m["有效实收"]
                goods_m["商品名称"] = goods_m["主商品编码"].map(name_map)

            if goods_m.empty:
                show_fig(_empty_fig(height=420))
            else:
                if sort_mode == "毛利率":
                    goods_filtered = goods_m[goods_m["毛利率"] < 0.99].copy()
                    if len(goods_filtered) < 5:
                        goods_filtered = goods_m.copy()
                    goods_plot = goods_filtered.nlargest(15, "毛利率").copy()

                    goods_plot["Y轴"] = goods_plot["商品名称"].astype(str).str.slice(0, 20)
                    goods_plot["标签"] = (goods_plot["毛利率"] * 100).round(2).astype(str) + "%"
                    x_col = "毛利率"
                    x_title = "毛利率"
                    x_format = ".2%"
                elif sort_mode == "毛利额":
                    goods_plot = goods_m.nlargest(15, "毛利额").copy()
                    goods_plot["Y轴"] = goods_plot["商品名称"].astype(str).str.slice(0, 20) + " (" + (goods_plot["毛利率"]*100).round(2).astype(str) + "%)"
                    goods_plot["标签"] = (goods_plot["毛利额"] / 10000).round(2).astype(str) + " 万"
                    x_col = "毛利额"
                    x_title = "毛利额 (元)"
                    x_format = ","
                else:
                    goods_plot = goods_m.nlargest(15, "有效实收").copy()
                    goods_plot["Y轴"] = goods_plot["商品名称"].astype(str).str.slice(0, 20) + " (" + (goods_plot["毛利率"]*100).round(2).astype(str) + "%)"
                    goods_plot["标签"] = (goods_plot["有效实收"] / 10000).round(2).astype(str) + " 万"
                    x_col = "有效实收"
                    x_title = "销售额 (元)"
                    x_format = ","

                goods_plot["实收_展示"] = goods_plot["有效实收"].apply(fmt_money)
                goods_plot["毛利_展示"] = goods_plot["毛利额"].apply(fmt_money)
                goods_plot["毛利率_展示"] = (goods_plot["毛利率"] * 100).round(2).astype(str) + "%"
                goods_plot["商品编码"] = goods_plot["主商品编码"]

                fig = px.bar(
                    goods_plot, x=x_col, y="Y轴", orientation="h", text="标签", color="毛利率",
                    color_continuous_scale="Greens",
                    custom_data=["商品编码", "商品名称", "实收_展示", "毛利_展示", "毛利率_展示"]
                )

                fig.update_traces(
                    textposition="outside", cliponaxis=False,
                    hovertemplate="商品编码: %{customdata[0]}<br>商品名称: %{customdata[1]}<br>有效实收: %{customdata[2]}<br>毛利额: %{customdata[3]}<br>毛利率: %{customdata[4]}<extra></extra>"
                )

                fig.update_layout(
                    xaxis=dict(title=x_title, tickformat=x_format),
                    height=420, margin=dict(l=8, r=80, t=8, b=8),
                    yaxis=dict(title="", categoryorder="total ascending", automargin=True),
                    coloraxis_colorbar=dict(title="毛利率", tickformat=".2%", thickness=10)
                )
                show_fig(fig)

        with c4:
            st.markdown('<div class="sec-title">退款状态分布 (单)</div>', unsafe_allow_html=True)
            if "退款状态" in fdf.columns:
                refund = fdf.groupby("退款状态", observed=True)["内部订单号"].nunique().sort_values(ascending=False)
                show_fig(fig_donut(refund, height=420))
            else:
                show_fig(_empty_fig(height=420))

    # ============ Tab4 商品履约分析 ============
    with tab4:
        st.markdown('<div class="sec-title">商品履约漏斗分析 (按主编码合并)</div>', unsafe_allow_html=True)
        
        plat_choice = st.radio("选择平台：", ["全部", "抖音", "视频号"], horizontal=True, label_visibility="collapsed")
        pf_fdf = fdf.copy()
        if plat_choice != "全部":
            pf_fdf = pf_fdf[pf_fdf["平台"] == plat_choice]
            
        if pf_fdf.empty:
            st.info(f"当前筛选条件下，平台【{plat_choice}】暂无数据。")
        else:
            tot_down_qty = pf_fdf["数量"].sum()
            tot_down_amt = pf_fdf["行级应付金额"].sum()
            
            signed_qty = pf_fdf[pf_fdf["是否签收"]]["数量"].sum()
            signed_amt = pf_fdf[pf_fdf["是否签收"]]["行级应付金额"].sum()
            signed_cost = pf_fdf[pf_fdf["是否签收"]]["总成本"].sum()
            signed_profit = signed_amt - signed_cost
            
            shipped_qty = pf_fdf[pf_fdf["是否发货"]]["数量"].sum()
            
            st.markdown('<div class="sec-title" style="font-size:1.1rem; color:#d97706;">全链路大盘指标</div>', unsafe_allow_html=True)
            k1, k2, k3, k4 = st.columns(4, gap="small")
            with k1:
                kpi_card("商品签收率", f"{(signed_qty/tot_down_qty*100) if tot_down_qty else 0:.2f}%", f"签收 {fmt_int(signed_qty)} / 下单 {fmt_int(tot_down_qty)} 件", is_warn=True, 
                         full_value=f"签收 {signed_qty:,.0f} 件 / 下单 {tot_down_qty:,.0f} 件")
            with k2:
                kpi_card("发后签收率", f"{(signed_qty/shipped_qty*100) if shipped_qty else 0:.2f}%", f"签收 {fmt_int(signed_qty)} / 发出 {fmt_int(shipped_qty)} 件", 
                         full_value=f"签收 {signed_qty:,.0f} 件 / 发出 {shipped_qty:,.0f} 件")
            with k3:
                kpi_card("金额签收率", f"{(signed_amt/tot_down_amt*100) if tot_down_amt else 0:.2f}%", f"签收额 {fmt_money(signed_amt)}", is_warn=True, 
                         full_value=f"签收额: {get_full_money_str(signed_amt)} / 下单额: {get_full_money_str(tot_down_amt)}")
            with k4:
                kpi_card("签收应付毛利 (元)", fmt_money(signed_profit), f"签收成本 {fmt_money(signed_cost)}", 
                         full_value=f"公式：签收应付金额 - 签收总成本。毛利: {get_full_money_str(signed_profit)} | 成本: {get_full_money_str(signed_cost)}")

            st.markdown("<br>", unsafe_allow_html=True)
            st.markdown('<div class="sec-title">商品维度明细</div>', unsafe_allow_html=True)
            
            with st.spinner("极速计算中..."):
                prod_detail = calculate_full_funnel(pf_fdf)
                
            if not prod_detail.empty:
                prod_detail = prod_detail.sort_values("下单金额", ascending=False)
                
                pct_cols = ["付款率", "卡单率", "发前退货率", "发出率", "发后退货率", "签收率", "发后签收率"]
                for c in pct_cols:
                    prod_detail[c] = (prod_detail[c] * 100).round(2).astype(str) + "%"
                    
                money_cols = ["下单金额", "付款金额", "卡单金额", "发前退金额", "发出金额", "发后退金额", "签收金额", "签收单品成本", "签收成本总金额"]
                for c in money_cols:
                    prod_detail[c] = prod_detail[c].map(fmt_money)

                qty_cols = ["下单数", "付款数", "卡单数量", "发前退数量", "发出数量", "发后退数量", "签收数量"]
                for c in qty_cols:
                    prod_detail[c] = prod_detail[c].map(fmt_int)

                st.dataframe(prod_detail, use_container_width=True, hide_index=True, height=600)
            else:
                st.info("暂无商品统计数据。")

    # ============ Tab5 地域分布 ============
    with tab5:
        st.markdown('<div class="sec-title">全国订单地域分布地图</div>', unsafe_allow_html=True)

        prov_map = (
            fdf_orders[fdf_orders["省份"].astype(str).str.strip() != "未知"]
            .groupby("省份", as_index=False, observed=True)
            .agg(订单数=("内部订单号", "nunique"), 应付金额=("订单应付金额", "sum"), 已付金额=("订单已付金额", "sum"))
        )
        prov_map = prov_map.dropna(subset=["应付金额", "订单数"])

        if prov_map.empty:
            show_fig(_empty_fig("暂无省份数据", height=750))
        else:
            prov_map["省份全称"] = prov_map["省份"].apply(normalize_province_name)
            prov_map = prov_map[prov_map["省份全称"] != ""]

            if not PYECHARTS_AVAILABLE:
                st.warning("未检测到 `pyecharts` 库，请先在终端运行 `pip install pyecharts` 才能显示地图。")
            else:
                def generate_pieces_6_int(v_max: float) -> list:
                    if v_max <= 0 or pd.isna(v_max):
                        return [{"min": 0, "max": 0, "label": "0"}]
                    target_segments = 6
                    v_max_ceil = max(math.ceil(v_max), 1)
                    raw_step = v_max_ceil / (target_segments - 1)

                    if raw_step <= 10:
                        step = math.ceil(raw_step)
                    elif raw_step <= 100:
                        step = math.ceil(raw_step / 10) * 10
                    elif raw_step <= 1000:
                        step = math.ceil(raw_step / 100) * 100
                    elif raw_step <= 10000:
                        step = math.ceil(raw_step / 1000) * 1000
                    else:
                        step = math.ceil(raw_step / 10000) * 10000

                    fmt = lambda x: fmt_num(x)
                    min_offset = 1

                    pieces = [{"min": 0, "max": 0, "label": "0"}]
                    curr = min_offset
                    count = 1
                    while count < target_segments:
                        nxt = curr + step - min_offset
                        if count == target_segments - 1 or nxt >= v_max_ceil:
                            pieces.append({"min": curr, "label": f"≥ {fmt(curr)}"})
                            break
                        else:
                            pieces.append({"min": curr, "max": nxt, "label": f"{fmt(curr)} - {fmt(nxt)}"})
                            curr = nxt + min_offset
                            count += 1
                    return pieces

                c_map_l, c_map_r = st.columns(2, gap="medium")

                with c_map_l:
                    st.markdown('<div style="text-align:center; font-weight:bold; margin-bottom:10px;">应付金额分布 (元)</div>', unsafe_allow_html=True)
                    map_data_amt = [(str(row["省份全称"]), round(float(row["应付金额"]), 2)) for _, row in prov_map.iterrows() if not pd.isna(row["应付金额"])]
                    v_max_amt = float(prov_map["应付金额"].max())
                    pieces_amt = generate_pieces_6_int(v_max_amt)

                    tooltip_fmt_amt = JsCode("""
                        function(params) {
                            let val = params.value;
                            if (val === undefined || val === null || isNaN(val)) return params.name;
                            return params.name + '<br/>金额: ' + Number(val).toFixed(2) + ' 元';
                        }
                    """)

                    map_amt = (
                        Map(init_opts=opts.InitOpts(width="100%", height="700px", bg_color="transparent"))
                        .add(
                            series_name="金额", data_pair=map_data_amt, maptype="china", is_map_symbol_show=False,
                            label_opts=opts.LabelOpts(is_show=True, font_size=11, color="#333333", formatter="{b}"),
                            itemstyle_opts=opts.ItemStyleOpts(border_color="#ffffff", border_width=1)
                        )
                        .set_global_opts(
                            title_opts=opts.TitleOpts(title=""),
                            tooltip_opts=opts.TooltipOpts(formatter=tooltip_fmt_amt),
                            visualmap_opts=opts.VisualMapOpts(
                                is_piecewise=True, pieces=pieces_amt,
                                range_color=["#FDF6E3", "#E2C08D", "#C08A47", "#7B3A10"],
                                range_text=["高", "低"], pos_right="5%", pos_top="15%", is_show=True,
                                item_width=15, item_height=10, textstyle_opts=opts.TextStyleOpts(font_size=12)
                            ),
                            legend_opts=opts.LegendOpts(is_show=False),
                        )
                    )
                    html_amt = map_amt.render_embed().replace("<body>", "<body style='margin:0; padding:0; overflow:hidden;'>")
                    html_amt = html_amt.replace('height: 700px;', 'height: 100%;')
                    components.html(html_amt, height=700)

                with c_map_r:
                    st.markdown('<div style="text-align:center; font-weight:bold; margin-bottom:10px;">订单数分布 (单)</div>', unsafe_allow_html=True)
                    map_data_cnt = [(str(row["省份全称"]), int(row["订单数"])) for _, row in prov_map.iterrows() if not pd.isna(row["订单数"])]
                    v_max_cnt = float(prov_map["订单数"].max())
                    pieces_cnt = generate_pieces_6_int(v_max_cnt)

                    map_cnt = (
                        Map(init_opts=opts.InitOpts(width="100%", height="700px", bg_color="transparent"))
                        .add(
                            series_name="订单数", data_pair=map_data_cnt, maptype="china", is_map_symbol_show=False,
                            label_opts=opts.LabelOpts(is_show=True, font_size=11, color="#333333", formatter="{b}"),
                            itemstyle_opts=opts.ItemStyleOpts(border_color="#ffffff", border_width=1)
                        )
                        .set_global_opts(
                            title_opts=opts.TitleOpts(title=""),
                            tooltip_opts=opts.TooltipOpts(formatter="{b}<br/>订单数: {c} 单"),
                            visualmap_opts=opts.VisualMapOpts(
                                is_piecewise=True, pieces=pieces_cnt,
                                range_color=["#FDF6E3", "#E2C08D", "#C08A47", "#7B3A10"],
                                range_text=["高", "低"], pos_right="5%", pos_top="15%", is_show=True,
                                item_width=15, item_height=10, textstyle_opts=opts.TextStyleOpts(font_size=12)
                            ),
                            legend_opts=opts.LegendOpts(is_show=False),
                        )
                    )
                    html_cnt = map_cnt.render_embed().replace("<body>", "<body style='margin:0; padding:0; overflow:hidden;'>")
                    html_cnt = html_cnt.replace('height: 700px;', 'height: 100%;')
                    components.html(html_cnt, height=700)

        st.markdown("<br>", unsafe_allow_html=True)

        c1, c2 = st.columns(2, gap="medium")
        with c1:
            st.markdown('<div class="sec-title">省份金额 Top15</div>', unsafe_allow_html=True)
            prov_amt = (
                fdf_orders[fdf_orders["省份"].astype(str).str.strip() != "未知"]
                .groupby("省份", as_index=False, observed=True)
                .agg(应付金额=("订单应付金额", "sum"), 已付金额=("订单已付金额", "sum"), 订单数=("内部订单号", "nunique"))
                .nlargest(15, "应付金额")
            )
            prov_amt_melt = prov_amt.melt(
                id_vars=["省份"], value_vars=["已付金额", "应付金额"],
                var_name="类型", value_name="金额"
            )
            prov_amt_melt["金额_展示"] = prov_amt_melt["金额"].apply(fmt_money)
            
            fig_prov = px.bar(
                prov_amt_melt, x="金额", y="省份", color="类型", orientation="h",
                barmode="group", text="金额_展示",
                color_discrete_map={"应付金额": "#93c5fd", "已付金额": "#2563eb"},
                category_orders={"类型": ["已付金额", "应付金额"]}
            )
            fig_prov.update_traces(
                texttemplate="%{text}", textposition="outside", cliponaxis=False,
                hovertemplate="%{y}<br>%{color}: %{text}<extra></extra>"
            )
            fig_prov.update_layout(
                height=460, margin=dict(l=8, r=80, t=8, b=8),
                xaxis=dict(title="金额 (元)", tickformat=","),
                yaxis=dict(title="", categoryorder="total ascending"),
                legend=dict(orientation="h", y=-0.1, x=0)
            )
            show_fig(fig_prov)

        with c2:
            st.markdown('<div class="sec-title">省份签收率 Top15 (过滤10单以上)</div>', unsafe_allow_html=True)
            temp_order = fdf.groupby(["省份", "内部订单号"], observed=True)["是否签收"].max().reset_index()
            prov_sig = temp_order.groupby("省份", as_index=False, observed=True).agg(
                订单数=("内部订单号", "nunique"),
                签收单数=("是否签收", "sum")
            )
            prov_sig["签收率"] = prov_sig["签收单数"] / prov_sig["订单数"]
            prov_sig = prov_sig[(prov_sig["订单数"] >= 10) & (prov_sig["省份"].astype(str).str.strip() != "未知")]

            if prov_sig.empty:
                show_fig(_empty_fig(height=460))
            else:
                prov_sig = prov_sig.nlargest(15, "签收率").copy()
                prov_sig["签收率_展示"] = (prov_sig["签收率"] * 100).round(2).astype(str) + "%"
                fig = px.bar(prov_sig, x="签收率", y="省份", orientation="h", text="签收率_展示", color="签收率", color_continuous_scale="Greens")
                fig.update_traces(textposition="outside", cliponaxis=False, hovertemplate="%{y}<br>签收率: %{text}<extra></extra>")
                fig.update_layout(
                    height=460, margin=dict(l=8, r=60, t=8, b=8), 
                    xaxis=dict(title="签收率", tickformat=".0%", range=[0, 1.0]), 
                    yaxis=dict(title="", categoryorder="total ascending"), coloraxis_showscale=False
                )
                show_fig(fig)

        st.markdown('<div class="sec-title">省份维度汇总</div>', unsafe_allow_html=True)
        prov_all = (
            fdf_orders.groupby("省份", as_index=False, observed=True)
            .agg(订单数=("内部订单号", "nunique"), 应付金额=("订单应付金额", "sum"), 已付金额=("订单已付金额", "sum"))
            .sort_values("应付金额", ascending=False)
        )
        prov_items = fdf.groupby("省份", as_index=False, observed=True).agg(件数=("数量", "sum"))
        prov_all = prov_all.merge(prov_items, on="省份", how="left")

        temp_prov = fdf.groupby(["省份", "内部订单号"], observed=True)["是否签收"].max().reset_index()
        prov_sig_total = temp_prov.groupby("省份", as_index=False, observed=True).agg(签收数=("是否签收", "sum"))
        prov_all = prov_all.merge(prov_sig_total, on="省份", how="left")
        prov_all["签收率"] = (prov_all["签收数"] / prov_all["订单数"] * 100).round(1).astype(str) + "%"
        prov_all = prov_all.drop(columns=["签收数"])

        prov_all["应付金额"] = prov_all["应付金额"].map(fmt_money)
        prov_all["已付金额"] = prov_all["已付金额"].map(fmt_money)
        prov_all["订单数"] = prov_all["订单数"].map(fmt_int)
        prov_all["件数"] = prov_all["件数"].map(fmt_int)
        st.dataframe(prov_all, use_container_width=True, hide_index=True, height=300)

    # ============ Tab6 客户退货分析 ============
    with tab6:
        st.markdown('<div class="sec-title">客户退货分析（按买家汇总）</div>', unsafe_allow_html=True)

        c_filter, _ = st.columns([1, 3])
        with c_filter:
            exclude_internal = st.checkbox("剔除公司下单账号", value=True)

        buyer_stats, order_level = get_buyer_stats(fdf, exclude_internal)

        total_buyers = len(buyer_stats)
        total_orders = order_level["内部订单号"].nunique()
        total_refund_orders = int(order_level["是否退款"].sum())
        total_cancel_orders = int(order_level["是否取消"].sum())
        total_combined_orders = int(order_level["是否退货取消"].sum())
        
        total_pre_ref_amount = float(order_level["发前退款金额"].sum())
        total_post_ref_amount = float(order_level["发后退款金额"].sum())
        total_pre_ref_orders = int(order_level["是否发前退款"].sum())
        total_post_ref_orders = int(order_level["是否发后退款"].sum())

        overall_refund_rate = total_refund_orders / total_orders if total_orders else 0
        overall_cancel_rate = total_cancel_orders / total_orders if total_orders else 0
        overall_total_rate = total_combined_orders / total_orders if total_orders else 0

        c1, c2, c3, c4, c5, c6 = st.columns(6, gap="small")
        with c1:
            kpi_card("买家总数", fmt_int(total_buyers), full_value=f"精确值: {total_buyers:,} 人")
        with c2:
            kpi_card("退款率", f"{overall_refund_rate*100:.1f}%", f"{fmt_int(total_refund_orders)} / {fmt_int(total_orders)} 单", 
                     full_value=f"退款率精确值: {overall_refund_rate*100:.2f}% | {total_refund_orders:,} / {total_orders:,} 单")
        with c3:
            kpi_card("取消率", f"{overall_cancel_rate*100:.1f}%", f"{fmt_int(total_cancel_orders)} / {fmt_int(total_orders)} 单", 
                     full_value=f"取消率精确值: {overall_cancel_rate*100:.2f}% | {total_cancel_orders:,} / {total_orders:,} 单")
        with c4:
            kpi_card("综合退货率", f"{overall_total_rate*100:.1f}%", 
                     full_value=f"综合退货率精确值: {overall_total_rate*100:.2f}%")
        with c5:
            kpi_card("发前退款总额 (元)", fmt_money(total_pre_ref_amount), f"{fmt_int(total_pre_ref_orders)} 单", 
                     full_value=f"总额: {get_full_money_str(total_pre_ref_amount)} | {total_pre_ref_orders:,} 单")
        with c6:
            kpi_card("发后退款总额 (元)", fmt_money(total_post_ref_amount), f"{fmt_int(total_post_ref_orders)} 单", 
                     full_value=f"总额: {get_full_money_str(total_post_ref_amount)} | {total_post_ref_orders:,} 单")

        st.markdown("<div style='height:12px'></div>", unsafe_allow_html=True)

        # 仅保留表格数据，去掉所有图表
        st.markdown('<div class="sec-title">买家退货率明细数据</div>', unsafe_allow_html=True)

        display_limit = 500
        if len(buyer_stats) > display_limit:
            st.caption(f"注：共 {len(buyer_stats):,} 位买家，为保证浏览器流畅，仅展示订单数最多的前 {display_limit} 位。")

        buyer_stats_disp = buyer_stats.head(display_limit).copy()

        buyer_stats_disp["退货率"] = (buyer_stats_disp["退货率"] * 100).round(1).astype(str) + "%"
        buyer_stats_disp["取消率"] = (buyer_stats_disp["取消率"] * 100).round(1).astype(str) + "%"
        buyer_stats_disp["综合退货率"] = (buyer_stats_disp["综合退货率"] * 100).round(1).astype(str) + "%"
        buyer_stats_disp["发前退款率"] = (buyer_stats_disp["发前退款率"] * 100).round(1).astype(str) + "%"
        buyer_stats_disp["发后退款率"] = (buyer_stats_disp["发后退款率"] * 100).round(1).astype(str) + "%"
        
        buyer_stats_disp["应付总金额"] = buyer_stats_disp["应付总金额"].map(fmt_money)
        buyer_stats_disp["已付总金额"] = buyer_stats_disp["已付总金额"].map(fmt_money)
        buyer_stats_disp["发前退款金额"] = buyer_stats_disp["发前退款金额"].map(fmt_money)
        buyer_stats_disp["发后退款金额"] = buyer_stats_disp["发后退款金额"].map(fmt_money)
        
        buyer_stats_disp["订单总数"] = buyer_stats_disp["订单总数"].map(fmt_int)
        buyer_stats_disp["成功退款订单数"] = buyer_stats_disp["成功退款订单数"].map(fmt_int)
        buyer_stats_disp["取消订单数"] = buyer_stats_disp["取消订单数"].map(fmt_int)
        buyer_stats_disp["发前退款订单数"] = buyer_stats_disp["发前退款订单数"].map(fmt_int)
        buyer_stats_disp["发后退款订单数"] = buyer_stats_disp["发后退款订单数"].map(fmt_int)

        disp_cols = [
            "账号类型", "买家标识", "订单总数", "成功退款订单数", "取消订单数", 
            "退货率", "取消率", "综合退货率", 
            "发前退款订单数", "发前退款率", "发前退款金额",
            "发后退款订单数", "发后退款率", "发后退款金额",
            "应付总金额", "已付总金额"
        ]
        final_disp = buyer_stats_disp[disp_cols]

        def highlight_internal(row):
            if row.get('账号类型') == '公司账号':
                return ['background-color: rgba(239, 68, 68, 0.1); color: #ef4444; font-weight: bold'] * len(row)
            return [''] * len(row)

        styled_disp = final_disp.style.apply(highlight_internal, axis=1)

        # 移除勾选框，恢复可以直接双击复制的功能
        st.dataframe(styled_disp, use_container_width=True, hide_index=True, height=450)
        
        # 新增的下钻输入框（支持复制粘贴）
        st.markdown("##### 查看买家订单历史")
        c_input, c_btn, _ = st.columns([2, 1, 3])
        with c_input:
            selected_buyer = st.text_input("输入或粘贴买家账号进行查询", placeholder="请输入完整买家账号...", label_visibility="collapsed")
        with c_btn:
            # 增加一点顶部边距对齐按钮
            st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
            if st.button("查看记录", use_container_width=True):
                if selected_buyer.strip():
                    # 验证账号是否存在
                    if selected_buyer.strip() in final_disp["买家标识"].values or selected_buyer.strip() in fdf["买家标识"].values:
                        show_buyer_dialog(selected_buyer.strip(), fdf)
                    else:
                        st.error(f"未找到买家账号：{selected_buyer.strip()}")
                else:
                    st.warning("请先输入买家账号！")

    # ---------- 页脚 ----------
    st.markdown("---")
    
    # 数据下载按钮
    st.download_button(
        label="导出当前筛选数据（CSV）",
        data=fdf.to_csv(index=False).encode("utf-8-sig"),
        file_name=f"订单明细_{pd.Timestamp.now().strftime('%Y%m%d_%H%M%S')}.csv",
        mime="text/csv",
    )
    
    st.caption(
        f"数据文件：`{filename}` ｜ 全量 {len(df):,} 行 ｜ "
        f"筛选后 {len(fdf):,} 行 ｜ "
        f"更新时间：{pd.Timestamp.now():%Y-%m-%d %H:%M:%S}"
    )


if __name__ == "__main__":
    main()