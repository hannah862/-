
import io
import os
import pandas as pd
import streamlit as st
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.worksheet.datavalidation import DataValidation

# ---------- 密碼保護（支援 st.secrets 與環境變數） ----------
def check_auth():
    app_pwd = None
    try:
        # 優先使用 st.secrets（Streamlit Cloud 推薦）
        app_pwd = st.secrets.get("APP_PASSWORD", None)
    except Exception:
        pass
    if not app_pwd:
        app_pwd = os.environ.get("APP_PASSWORD")
    if app_pwd:
        with st.sidebar:
            pwd = st.text_input("請輸入密碼", type="password")
        if pwd != app_pwd:
            st.warning("請輸入正確密碼以使用本系統")
            st.stop()

st.set_page_config(page_title="游泳課參加意願與級數管理", page_icon="🏊", layout="wide")
check_auth()

st.title("🏊 游泳課參加意願與級數管理")
st.caption("上傳名單（班級、座號、姓名、參加意願、級數）。預設參加；匯出時『參加意願』= 1/0（參加=1、不參加=0），最下方自動加入合計與各級數人數，並加上下拉選單。")

REQUIRED_COLS = ["班級", "座號", "姓名", "參加意願", "級數"]
JOIN_OPTIONS = ["參加", "不參加"]
LEVELS = [str(i) for i in range(0,6)]
LEVEL_OPTIONS = [""] + LEVELS

with st.expander("📄 名單格式說明", expanded=False):
    st.markdown('''
    - 必要欄位：**班級、座號、姓名、參加意願、級數**
    - 預設「參加意願」為 **參加**；可改為 **不參加**。
    - 「級數」僅在「參加」時填 0–5，否則留空白。
    - 匯出時：「參加意願」以 **1/0** 表示，最後加入 **合計** 與 **各級數（0–5）人數**。
    - 下載的 Excel 會在「參加意願」「級數」兩欄加上**下拉式選單**。
    ''')

uploaded = st.file_uploader("上傳 Excel（.xlsx）", type=["xlsx"])

if uploaded:
    try:
        df = pd.read_excel(uploaded)
    except Exception as e:
        st.error(f"讀取 Excel 失敗：{e}")
        st.stop()

    # 兼容舊稱
    if "是否參加" in df.columns and "參加意願" not in df.columns:
        df = df.rename(columns={"是否參加": "參加意願"})

    # 確保必要欄位存在
    for col in REQUIRED_COLS:
        if col not in df.columns:
            df[col] = ""

    df = df.fillna("")

    # "是/否" → "參加/不參加"；空白 → 預設「參加」
    df["參加意願"] = df["參加意願"].replace({"是": "參加", "否": "不參加"})
    df.loc[df["參加意願"].astype(str).str.strip() == "", "參加意願"] = "參加"

    # 欄位排序：必要欄位先，其餘後
    other_cols = [c for c in df.columns if c not in REQUIRED_COLS]
    df = df[REQUIRED_COLS + other_cols]

    st.subheader("名單編輯")
    st.write("提示：預設為「參加」。僅『參加』時需設定級數（0–5）。")

    edited_rows = []

    # 表頭
    cols_to_show = [c for c in df.columns if c not in ("參加意願", "級數")]
    header_cols = st.columns([1.5]*len(cols_to_show) + [1,1])
    for i, c in enumerate(cols_to_show):
        header_cols[i].markdown(f"**{c}**")
    header_cols[-2].markdown("**參加意願**")
    header_cols[-1].markdown("**級數**")

    # 每列控制
    for idx, row in df.iterrows():
        row_cols = st.columns([1.5]*len(cols_to_show) + [1,1])
        for i, c in enumerate(cols_to_show):
            row_cols[i].text(str(row.get(c, "")))

        join_val = str(row.get("參加意願", "參加"))
        if join_val not in JOIN_OPTIONS:
            join_val = "參加"
        join_sel = row_cols[-2].selectbox(
            label=f"參加意願_{idx}",
            options=JOIN_OPTIONS,
            index=JOIN_OPTIONS.index(join_val),
            key=f"join_{idx}"
        )

        level_val = str(row.get("級數", ""))
        if join_sel == "參加":
            if level_val not in LEVEL_OPTIONS:
                level_val = ""
            level_sel = row_cols[-1].selectbox(
                label=f"級數_{idx}",
                options=LEVEL_OPTIONS,
                index=LEVEL_OPTIONS.index(level_val) if level_val in LEVEL_OPTIONS else 0,
                key=f"level_{idx}"
            )
        else:
            level_sel = ""
            row_cols[-1].text("")

        edited = row.copy()
        edited["參加意願"] = join_sel
        edited["級數"] = level_sel
        edited_rows.append(edited)

    edited_df = pd.DataFrame(edited_rows)

    # --- 即時統計 ---
    st.divider()
    st.subheader("即時統計")
    total = len(edited_df)
    joined = (edited_df["參加意願"] == "參加").sum()
    not_joined = (edited_df["參加意願"] == "不參加").sum()
    waiting = total - joined - not_joined
    col_a, col_b, col_c, col_d = st.columns(4)
    col_a.metric("總人數", total)
    col_b.metric("參加", joined)
    col_c.metric("不參加", not_joined)
    col_d.metric("未填", waiting)

    level_count = (
        edited_df.query("`參加意願` == '參加' and `級數` != ''")
        .groupby("級數")
        .size()
        .reindex([str(i) for i in range(0,6)], fill_value=0)
    )
    st.bar_chart(level_count)

    # --- 匯出 ---
    st.divider()
    st.subheader("下載結果")

    # 1) 排序：依 班級 / 座號（座號以數值排序）
    export_df = edited_df.copy()

    def to_num(x):
        try:
            return float(x)
        except:
            return float('inf')
    export_df = export_df.sort_values(
        by=["班級", "座號"],
        key=lambda col: col.map(to_num) if col.name == "座號" else col
    )

    # 2) 參加意願 -> 1/0
    export_df["參加意願"] = export_df["參加意願"].map({"參加": 1, "不參加": 0}).fillna(1).astype(int)

    # 3) 合計列（參加人數總和）
    sum_row = {col: "" for col in export_df.columns}
    sum_row["姓名"] = "合計"
    sum_row["參加意願"] = int(export_df["參加意願"].sum())
    export_df = pd.concat([export_df, pd.DataFrame([sum_row])], ignore_index=True)

    # 4) 各級數人數列（只計算 參加=1 且級數為 0–5）
    level_counts = (
        edited_df.loc[(edited_df["參加意願"] == "參加") & (edited_df["級數"].isin([str(i) for i in range(0,6)])), "級數"]
        .value_counts()
        .reindex([str(i) for i in range(0,6)], fill_value=0)
    )
    level_rows = []
    for lv in [str(i) for i in range(0,6)]:
        r = {col: "" for col in export_df.columns}
        r["姓名"] = f"級數{lv}人數"
        r["級數"] = lv
        r["參加意願"] = int(level_counts[lv])
        level_rows.append(r)
    export_df = pd.concat([export_df, pd.DataFrame(level_rows)], ignore_index=True)

    # 5) 先用 pandas 輸出到 BytesIO
    raw = io.BytesIO()
    with pd.ExcelWriter(raw, engine="openpyxl") as writer:
        export_df.to_excel(writer, index=False, sheet_name="游泳課名單")
    raw.seek(0)

    # 6) 再用 openpyxl 加入下拉式選單（僅限資料列，不包含合計與統計列）
    wb = load_workbook(raw)
    ws = wb["游泳課名單"]

    # 找到欄位位置
    header = {cell.value: cell.column for cell in ws[1] if cell.value}
    col_join = header.get("參加意願")
    col_level = header.get("級數")
    name_col = header.get("姓名")

    # 資料列範圍：第2列到「合計」列前一列
    max_row = ws.max_row
    sum_row_index = None
    for r in range(2, max_row+1):
        if str(ws.cell(row=r, column=name_col).value) == "合計":
            sum_row_index = r
            break
    data_last_row = (sum_row_index - 1) if sum_row_index else max_row

    if col_join and data_last_row >= 2:
        dv_join = DataValidation(type="list", formula1='"1,0"', allow_blank=True, showErrorMessage=True)
        dv_join.error = "請從下拉選擇（1=參加，0=不參加）"
        ws.add_data_validation(dv_join)
        dv_join.add(f"{ws.cell(row=2, column=col_join).coordinate}:{ws.cell(row=data_last_row, column=col_join).coordinate}")

    if col_level and data_last_row >= 2:
        dv_level = DataValidation(type="list", formula1='"0,1,2,3,4,5"', allow_blank=True, showErrorMessage=True)
        dv_level.error = "請從 0–5 中選擇（可留白）"
        ws.add_data_validation(dv_level)
        dv_level.add(f"{ws.cell(row=2, column=col_level).coordinate}:{ws.cell(row=data_last_row, column=col_level).coordinate}")

    # 7) 重新輸出成檔案位元組
    out = io.BytesIO()
    wb.save(out)
    st.download_button(
        label="⬇️ 下載更新後的 Excel（含 1/0、合計、級數統計、下拉選單、排序）",
        data=out.getvalue(),
        file_name="游泳課名單_已更新.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

else:
    st.info("請先上傳 Excel 檔（可先下載下方樣板）。")

st.divider()
st.subheader("需要範本？")
st.markdown("下載符合指定欄位的樣板（含下拉）：")

# 嘗試從同目錄提供範本（部署平台允許時會直接下載）
tpl_path = Path("學生名單_樣板_依指定欄位.xlsx")
if tpl_path.exists():
    with open(tpl_path, "rb") as f:
        st.download_button("下載學生名單樣板（班級、座號、姓名、參加意願、級數）.xlsx", f, file_name="學生名單_樣板_依指定欄位.xlsx")
else:
    st.info("若此平台無法直接提供檔案，請改用上方匯出功能產生你的名單格式。")
