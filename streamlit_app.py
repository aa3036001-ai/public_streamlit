"""
公開資訊觀測站 精華版查詢 — Streamlit 版
執行方式：streamlit run mops_streamlit.py
"""

# ── 安裝需求（可另存為 requirements.txt）──────────────────────
# streamlit>=1.35.0
# requests
# beautifulsoup4
# pandas
# openpyxl
# urllib3

import io
import warnings
import requests
import pandas as pd
import streamlit as st
from bs4 import BeautifulSoup

warnings.filterwarnings("ignore")

# ── 常數 ──────────────────────────────────────────────────────
BASE_URL  = "https://mopsov.twse.com.tw"
QUERY_URL = f"{BASE_URL}/mops/web/ajax_t146sb05"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Referer":      f"{BASE_URL}/mops/web/t146sb05",
    "Content-Type": "application/x-www-form-urlencoded",
    "Origin":       BASE_URL,
}

FORM_BASE = {
    "step":      "1",
    "firstin":   "true",
    "off":       "1",
    "keyword4":  "",
    "code1":     "",
    "TYPEK2":    "",
    "checkbtn":  "",
    "queryName": "co_id",
    "inpuType":  "co_id",
    "TYPEK":     "all",
}

# ── 查詢函式 ──────────────────────────────────────────────────
def fetch_mops(co_id: str) -> list[pd.DataFrame]:
    """POST 至 MOPS，解析所有 HTML 表格，回傳 list[DataFrame]。"""
    payload = {**FORM_BASE, "co_id": co_id.strip()}
    session = requests.Session()
    # 先取 cookies
    session.get(
        f"{BASE_URL}/mops/web/t146sb05",
        headers=HEADERS, timeout=15, verify=False
    )
    resp = session.post(
        QUERY_URL, data=payload,
        headers=HEADERS, timeout=20, verify=False
    )
    resp.raise_for_status()
    resp.encoding = "utf-8"

    soup = BeautifulSoup(resp.text, "html.parser")
    dfs = []
    for tbl in soup.find_all("table"):
        rows = tbl.find_all("tr")
        if len(rows) < 2:
            continue
        data = [
            [c.get_text(strip=True) for c in r.find_all(["th", "td"])]
            for r in rows
        ]
        max_col = max(len(r) for r in data)
        data = [r + [""] * (max_col - len(r)) for r in data]
        header, *body = data
        if not any(header):
            continue
        df = pd.DataFrame(body, columns=header)
        df = (
            df.loc[:, df.columns != ""]
              .dropna(how="all")
              .reset_index(drop=True)
        )
        if not df.empty:
            dfs.append(df)
    return dfs


def dfs_to_excel_bytes(dfs: list[pd.DataFrame], co_id: str) -> bytes:
    """將多個 DataFrame 寫入 Excel（多 Sheet），回傳 bytes。"""
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for i, df in enumerate(dfs):
            df.to_excel(writer, sheet_name=f"表格{i+1}", index=False)
    return buf.getvalue()


# ── 頁面設定 ──────────────────────────────────────────────────
st.set_page_config(
    page_title="公開資訊觀測站查詢",
    page_icon="📊",
    layout="wide",
)

# ── 自訂 CSS ──────────────────────────────────────────────────
st.markdown(
    """
    <style>
    /* 全頁背景 */
    .stApp { background-color: #F0F4F8; }

    /* 頂部 Banner */
    .banner {
        background: linear-gradient(135deg, #1565C0, #0D47A1);
        padding: 24px 32px;
        border-radius: 14px;
        margin-bottom: 24px;
        font-family: 'Noto Sans TC', sans-serif;
    }
    .banner h1 { color: white; margin: 0; font-size: 1.8rem; }
    .banner p  { color: #BBDEFB; margin: 6px 0 0; font-size: 0.95rem; }

    /* 卡片容器 */
    .card {
        background: white;
        border-radius: 12px;
        padding: 20px 24px;
        box-shadow: 0 2px 8px rgba(0,0,0,0.08);
        margin-bottom: 20px;
    }

    /* 表格標題 */
    .table-title {
        color: #1565C0;
        font-weight: 600;
        font-size: 1rem;
        margin-bottom: 8px;
    }

    /* Streamlit dataframe 欄位標頭顏色 */
    div[data-testid="stDataFrame"] th {
        background-color: #1565C0 !important;
        color: white !important;
    }

    /* 隱藏 Streamlit 預設 footer */
    footer { visibility: hidden; }
    </style>
    """,
    unsafe_allow_html=True,
)

# ── Banner ────────────────────────────────────────────────────
st.markdown(
    """
    <div class="banner">
      <h1>📊 公開資訊觀測站 精華版查詢</h1>
      <p>Taiwan Stock Exchange MOPS — Company Information Query</p>
    </div>
    """,
    unsafe_allow_html=True,
)

# ── 輸入區 ────────────────────────────────────────────────────
with st.container():
    col_input, col_btn, col_export = st.columns([3, 1, 1.5], gap="small")

    with col_input:
        co_id = st.text_input(
            "股票代號 / 公司簡稱",
            value="2330",
            placeholder="例如：2330 或 台積電",
            label_visibility="collapsed",
        )

    with col_btn:
        query_clicked = st.button("🔍  查詢", use_container_width=True, type="primary")

    with col_export:
        export_placeholder = st.empty()   # 留位給匯出按鈕

st.markdown("---")

# ── 查詢邏輯 ──────────────────────────────────────────────────
# 用 session_state 儲存上一次結果
if "last_dfs" not in st.session_state:
    st.session_state.last_dfs = []
if "last_co_id" not in st.session_state:
    st.session_state.last_co_id = ""

if query_clicked:
    if not co_id.strip():
        st.warning("⚠️ 請輸入股票代號或公司簡稱")
    else:
        with st.spinner(f"🔍 正在查詢「{co_id}」，請稍候…"):
            try:
                dfs = fetch_mops(co_id)
                st.session_state.last_dfs    = dfs
                st.session_state.last_co_id  = co_id.strip()
            except Exception as e:
                st.error(f"❌ 查詢失敗：{e}")
                st.session_state.last_dfs = []

# ── 顯示結果 ──────────────────────────────────────────────────
dfs    = st.session_state.last_dfs
result_co_id = st.session_state.last_co_id

if dfs:
    st.success(f"✅「{result_co_id}」查詢完成，共取得 **{len(dfs)}** 張表格")

    # 匯出按鈕（有資料才顯示）
    excel_bytes = dfs_to_excel_bytes(dfs, result_co_id)
    export_placeholder.download_button(
        label="📥  匯出 Excel",
        data=excel_bytes,
        file_name=f"mops_{result_co_id}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

    # 各表格以 expander 展開，預設全部展開
    for i, df in enumerate(dfs):
        with st.expander(f"📋 表格 {i + 1}（{len(df)} 筆）", expanded=True):
            st.dataframe(
                df,
                use_container_width=True,
                hide_index=True,
            )

elif result_co_id:
    # 查詢過但無結果
    st.warning(f"⚠️「{result_co_id}」查無資料，請確認代號是否正確")

else:
    # 初始畫面提示
    st.info("💡 請在上方輸入股票代號後按「查詢」")
