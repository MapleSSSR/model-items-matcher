
import io
import re
import pandas as pd
import streamlit as st
from io import BytesIO
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

st.set_page_config(page_title="Model Number → Items 匹配工具", layout="wide")
st.title("🔗 Model Number → Items 匹配工具（上传A与B，一键生成）")

st.markdown("""
**使用说明（新版规则）**  
1. 上传 **A 文件**（需要被匹配的 Excel，多个 Sheet）。  
2. 上传 **B 文件**（对照数据源，只有两列：第一列 *Model Number*、第二列 *Items*）。  
3. 点击“开始匹配”，下载结果。  

**匹配与清洗规则（已按你的新要求修改）**  
- 在 A 的每个 Sheet 中找到列名为 **Model Number**（不区分大小写）的列；若存在，则**在其后插入一列 `Items`** 并填充结果（若已存在同名列，将覆盖其内容）。  
- 预处理 A 的 `Model Number`：  
  - 永远忽略**开头的数量**（如 `49 x ...`、`289*...` 等）  
  - 若单元格包含多个型号（支持英文`,`与中文`，`分隔），逐个处理  
- **匹配方式：包含匹配 + 取最长**  
  - 将每个 A 的型号片段（去掉开头数量后）与 B 的 `Model Number` 做**包含匹配**：寻找**被完全包含在 A 片段中的 B 型号**。  
  - 若有多个候选，选择**长度最长**的那个（“最大匹配”）。  
  - 若没有任何匹配 → 记为 `N/A`。  
- 多个型号一一对应，结果用逗号`,`拼接。  
- **高亮规则**：若某行 `Items` 中存在 `N/A`，则**整行标红**。
""")

# --- 上传区 ---
with st.sidebar:
    st.header("上传文件")
    file_a = st.file_uploader("上传 A（待匹配 Excel）", type=["xlsx", "xls"])
    file_b = st.file_uploader("上传 B（对照表：两列）", type=["xlsx", "xls"])
    run = st.button("🚀 开始匹配", use_container_width=True)

# --- 工具函数 ---
def _clean_leading_qty(txt: str) -> str:
    # 去掉开头的 "数字 x" 或 "数字*"
    return re.sub(r"^\s*\d+\s*[x\*]\s*", "", txt, flags=re.IGNORECASE)

def _split_models(cell: str):
    # 支持英文逗号和中文逗号
    parts = re.split(r"[,\，]", cell)
    return [p.strip() for p in parts if p.strip()]

def _norm_colnames(cols):
    return [str(c).strip() for c in cols]

def build_mapping_from_b(b_df: pd.DataFrame):
    b_df = b_df.copy()
    b_df.columns = _norm_colnames(b_df.columns)
    if len(b_df.columns) < 2:
        raise ValueError("B 文件需要至少两列：第一列 Model Number，第二列 Items")
    # 自动识别列
    col1 = None
    col2 = None
    for c in b_df.columns:
        if c.lower() == "model number" and col1 is None:
            col1 = c
        if c.lower() == "items" and col2 is None:
            col2 = c
    if col1 is None or col2 is None:
        col1, col2 = b_df.columns[:2]
    tmp = b_df[[col1, col2]].copy()
    tmp[col1] = tmp[col1].astype(str).str.strip()
    tmp[col2] = tmp[col2].astype(str).str.strip()
    tmp = tmp[tmp[col1] != ""]
    # 构建映射和用于包含匹配的有序键列表（按长度从大到小排序以利于最长匹配）
    mapping = dict(zip(tmp[col1], tmp[col2]))
    keys_sorted = sorted(mapping.keys(), key=lambda x: len(str(x)), reverse=True)
    keys_sorted_lower = [str(k).lower() for k in keys_sorted]
    return mapping, keys_sorted, keys_sorted_lower, col1, col2

def longest_substring_match(token: str, keys_sorted, keys_sorted_lower):
    """在 token 中查找包含的 B 型号，返回长度最长的那个；若无则返回 None。大小写不敏感。"""
    t = token.lower()
    for k_lower, k in zip(keys_sorted_lower, keys_sorted):
        if k_lower in t:
            return k
    return None

def process_sheet(df: pd.DataFrame, mapping: dict, keys_sorted, keys_sorted_lower):
    df = df.copy()
    df.columns = _norm_colnames(df.columns)
    # 找到 Model Number 列
    model_col = None
    for c in df.columns:
        if c.lower() == "model number":
            model_col = c
            break
    if model_col is None:
        return df, None, None
    # 插入 Items 列
    items_col_name = "Items"
    if items_col_name not in df.columns:
        insert_pos = list(df.columns).index(model_col) + 1
        left = df.iloc[:, :insert_pos]
        right = df.iloc[:, insert_pos:]
        df = pd.concat([left, pd.DataFrame({items_col_name: [""] * len(df)}), right], axis=1)

    def fill_items(cell):
        if pd.isna(cell):
            return ""
        raw = str(cell).strip()
        if not raw:
            return ""
        # 去掉开头数量
        cleaned = _clean_leading_qty(raw)
        # 拆分多个型号
        parts = _split_models(cleaned)
        out = []
        for p in parts:
            match_key = longest_substring_match(p, keys_sorted, keys_sorted_lower)
            if match_key is None:
                out.append("N/A")
            else:
                out.append(mapping.get(match_key, "N/A"))
        return ",".join(out)

    df[items_col_name] = df[model_col].apply(fill_items)
    return df, model_col, items_col_name

def highlight_na_entire_row(workbook_bytes: bytes) -> bytes:
    """若 Items 含 N/A，则整行标红。"""
    bio = BytesIO(workbook_bytes)
    wb = load_workbook(bio)
    red_fill = PatternFill(start_color="FFFF9999", end_color="FFFF9999", fill_type="solid")

    for ws in wb.worksheets:
        # 定位 Items 列
        header_row = 1
        headers = {cell.value: cell.column for cell in ws[header_row] if cell.value}
        if "Items" not in headers:
            continue
        col_idx = headers["Items"]
        for r in range(2, ws.max_row + 1):
            cell = ws.cell(row=r, column=col_idx)
            val = str(cell.value) if cell.value is not None else ""
            if any(part.strip() == "N/A" for part in val.split(",")):
                # 整行标红（从 1 到最大列）
                for c in range(1, ws.max_column + 1):
                    ws.cell(row=r, column=c).fill = red_fill

    bio_out = BytesIO()
    wb.save(bio_out)
    return bio_out.getvalue()

# --- 主逻辑 ---
if run:
    if not file_a or not file_b:
        st.error("请同时上传 A 与 B 两个文件。")
        st.stop()

    try:
        # B：映射与有序键
        b_df = pd.read_excel(file_b)
        mapping, keys_sorted, keys_sorted_lower, b_col_model, b_col_items = build_mapping_from_b(b_df)

        # A：遍历并处理所有 sheet
        xls = pd.ExcelFile(file_a)
        out_sheets = {}
        stats = []
        for sheet in xls.sheet_names:
            df = pd.read_excel(file_a, sheet_name=sheet)
            new_df, model_col, items_col = process_sheet(df, mapping, keys_sorted, keys_sorted_lower)
            out_sheets[sheet] = new_df
            if model_col and items_col:
                total_rows = len(new_df)
                na_rows = (new_df[items_col].astype(str).str.contains(r"\bN/A\b")).sum()
                stats.append((sheet, total_rows, na_rows))

        # 导出并整行标红
        buffer = BytesIO()
        with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
            for sheet, df in out_sheets.items():
                df.to_excel(writer, sheet_name=sheet, index=False)
        processed_bytes = buffer.getvalue()
        processed_bytes = highlight_na_entire_row(processed_bytes)

        st.success("处理完成！下面可以下载结果。")
        if stats:
            st.subheader("处理统计")
            stat_df = pd.DataFrame(stats, columns=["Sheet", "总行数", "含 N/A 行数（Items）"])
            st.dataframe(stat_df, use_container_width=True)

        st.download_button(
            label="⬇️ 下载处理后的 A 文件",
            data=processed_bytes,
            file_name="A_matched.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as e:
        st.exception(e)
else:
    st.info("请在左侧上传文件并点击“开始匹配”。")
