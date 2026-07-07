"""
Excel 重复检测工具
------------------
以"新 Excel"为基准，对比"旧 Excel"的历史数据，在"法律诉讼""行政处罚"两个
sheet 中新增一列"该案件是否重复"（只填 Y / N），其余内容、格式、sheet 顺序、
行顺序、列顺序全部保留自"新 Excel"。
"""

import re
import unicodedata
from io import BytesIO

import streamlit as st
from openpyxl import load_workbook

# ============================================================
# 六、sheet 配置区 + 七、字段配置区
# ============================================================
# key_column          : 用于判断是否重复的关键字段（同 sheet 内对比）
# insert_after_column : "该案件是否重复"列要插入到哪一列的后面
#                        如果这一列不存在，则把新列追加到该 sheet 最后
RESULT_COLUMN = "该案件是否重复"

SHEET_CONFIG = {
    "法律诉讼": {
        "key_column": "案号",
        "insert_after_column": "法律诉讼案情总结",
    },
    "行政处罚": {
        "key_column": "行政处罚决定书文号",
        "insert_after_column": "行政处罚案情总结",
    },
    # ------------------------------------------------------------------
    # 十三、后续扩展位：新闻舆情
    # 当前版本不启用，未来若要支持，只需在此处取消注释并加上对应配置，
    # 再在下方"检测函数分发"处新增一个 detect_xxx 函数即可，其余流程无需改动。
    #
    # "新闻舆情": {
    #     "key_column": "链接",
    #     "insert_after_column": "新闻舆情案情总结",
    # },
    # ------------------------------------------------------------------
}


# ============================================================
# 八、文本标准化函数
# ============================================================
def _normalize_base(value):
    """公共标准化：空值转空字符串、全角转半角、去空格/换行、转大写。"""
    if value is None:
        return ""
    text = str(value)
    text = unicodedata.normalize("NFKC", text)  # 全角转半角（含全角括号、全角字母数字）
    text = text.replace("\n", "").replace("\r", "")
    text = re.sub(r"\s+", "", text)  # 去除所有空白字符（含中间空格）
    text = text.strip()
    text = text.upper()
    return text


def normalize_case_number(value):
    """案号标准化：公共标准化 + 统一中文/英文圆括号。"""
    text = _normalize_base(value)
    trans = str.maketrans({"（": "(", "）": ")"})
    return text.translate(trans)


def normalize_penalty_number(value):
    """行政处罚决定书文号标准化：公共标准化 + 统一圆括号/方括号/六角括号/书名号类符号。"""
    text = _normalize_base(value)
    trans = str.maketrans(
        {
            "（": "(", "）": ")",
            "〔": "[", "﹝": "[", "［": "[", "【": "[", "《": "[", "〈": "[",
            "〕": "]", "﹞": "]", "］": "]", "】": "]", "》": "]", "〉": "]",
        }
    )
    return text.translate(trans)


# ============================================================
# 五、Excel 读取逻辑
# ============================================================
def load_workbook_safe(uploaded_file, data_only):
    """读取上传的 Excel，读取失败时抛出带清晰提示的异常。"""
    try:
        return load_workbook(BytesIO(uploaded_file.getvalue()), data_only=data_only)
    except Exception as exc:
        raise RuntimeError(
            f"无法读取文件「{uploaded_file.name}」，请确认它是合法的 .xlsx 文件：{exc}"
        )


def read_header_map(ws):
    """读取表头（第一行），返回 {列名: 列号(1-indexed)}。"""
    header_map = {}
    for cell in ws[1]:
        if cell.value is not None:
            name = str(cell.value).strip()
            if name:
                header_map[name] = cell.column
    return header_map


def _row_has_any_value(ws, row_idx):
    """判断该行在原有列范围内是否存在任意非空值。"""
    for cell in ws[row_idx]:
        if cell.value not in (None, ""):
            return True
    return False


def find_data_rows(ws, max_row):
    """
    找出真正有数据的行号列表（从第 2 行开始）。
    Excel 导出文件常常在末尾残留大量"看起来是空的、但被 Excel 记为已使用区域"
    的空白行（ws.max_row 会把这些也算进去）。如果不做这个过滤，会把 Y/N
    也写进这些空白行，导致下载结果看起来跟原新 Excel 内容对不上。
    这里只对真正含有数据的行填写"该案件是否重复"，空白行保持原样、不写入任何值。
    """
    return [row_idx for row_idx in range(2, max_row + 1) if _row_has_any_value(ws, row_idx)]


# ============================================================
# 十一、新增列插入函数
# ============================================================
def insert_dup_column(ws, insert_after_column):
    """
    在指定列后面插入"该案件是否重复"列：
    - 如果该列已存在，先删除，避免重复插入。
    - 如果 insert_after_column 不存在，则追加到该 sheet 最后一列。
    返回新增列的列号（1-indexed）。
    """
    header = read_header_map(ws)

    if RESULT_COLUMN in header:
        ws.delete_cols(header[RESULT_COLUMN], 1)
        header = read_header_map(ws)

    after_idx = header.get(insert_after_column)
    if after_idx is not None:
        new_idx = after_idx + 1
        ws.insert_cols(new_idx)
    else:
        new_idx = ws.max_column + 1

    ws.cell(row=1, column=new_idx, value=RESULT_COLUMN)
    return new_idx


# ============================================================
# 重复判断通用引擎（被"法律诉讼""行政处罚"两个检测函数共用）
# ============================================================
def _collect_old_keys(ws_old, key_column, normalize_func):
    """从旧 Excel 对应 sheet 提取标准化后的历史 key 集合。"""
    if ws_old is None:
        return set()
    header_old = read_header_map(ws_old)
    old_key_idx = header_old.get(key_column)
    if old_key_idx is None:
        return set()

    keys = set()
    for row in ws_old.iter_rows(min_row=2, max_row=ws_old.max_row, values_only=True):
        raw = row[old_key_idx - 1] if old_key_idx - 1 < len(row) else None
        norm = normalize_func(raw)
        if norm:
            keys.add(norm)
    return keys


def _run_duplicate_check(ws_new, ws_old, key_column, insert_after_column, normalize_func):
    """
    对单个 sheet 执行重复检测：
    1. 提取旧 Excel 历史 key 集合
    2. 在新 Excel 中插入"该案件是否重复"列
    3. 按行标准化 key 并与历史集合比对，填 Y / N
    返回该 sheet 的统计结果 {"total", "duplicate", "not_duplicate"}
    """
    original_max_row = ws_new.max_row
    data_rows = find_data_rows(ws_new, original_max_row)  # 只处理真正有数据的行
    old_keys = _collect_old_keys(ws_old, key_column, normalize_func)

    new_col_idx = insert_dup_column(ws_new, insert_after_column)

    # 插入列可能导致原有列整体右移，需要重新定位 key 列
    key_idx = read_header_map(ws_new)[key_column]

    total = 0
    dup_count = 0
    for row_idx in data_rows:
        raw_value = ws_new.cell(row=row_idx, column=key_idx).value
        norm_value = normalize_func(raw_value)

        total += 1
        if norm_value and norm_value in old_keys:
            result = "Y"
            dup_count += 1
        else:
            result = "N"
        ws_new.cell(row=row_idx, column=new_col_idx, value=result)

    return {"total": total, "duplicate": dup_count, "not_duplicate": total - dup_count}


# ============================================================
# 九、法律诉讼重复检测函数
# ============================================================
def detect_legal_case_duplicates(ws_new, ws_old):
    cfg = SHEET_CONFIG["法律诉讼"]
    return _run_duplicate_check(
        ws_new, ws_old, cfg["key_column"], cfg["insert_after_column"], normalize_case_number
    )


# ============================================================
# 十、行政处罚重复检测函数
# ============================================================
def detect_administrative_penalty_duplicates(ws_new, ws_old):
    cfg = SHEET_CONFIG["行政处罚"]
    return _run_duplicate_check(
        ws_new, ws_old, cfg["key_column"], cfg["insert_after_column"], normalize_penalty_number
    )


# sheet 名 -> 对应检测函数 的分发表（新增"新闻舆情"时，在此加一行即可）
DETECTORS = {
    "法律诉讼": detect_legal_case_duplicates,
    "行政处罚": detect_administrative_penalty_duplicates,
}


# ============================================================
# 十二、输出 Excel 文件生成逻辑（按 sheet 逐一处理，含异常提示）
# ============================================================
def process_workbooks(wb_new, wb_old):
    """
    以 wb_new 为基准，逐个处理 SHEET_CONFIG 中配置的 sheet：
    - 未配置处理规则的 sheet 原样保留（本函数不会触碰它们）
    - 每个 sheet 的问题（缺 sheet / 缺关键字段）互不影响，只跳过该 sheet
    返回 (stats, messages)，messages 是 (级别, 文本) 的列表，用于页面展示。
    """
    stats = {}
    messages = []  # ("info" | "warning" | "error", text)

    for sheet_name, cfg in SHEET_CONFIG.items():
        key_column = cfg["key_column"]

        if sheet_name not in wb_new.sheetnames:
            messages.append(("info", f"新 Excel 中不存在【{sheet_name}】sheet，已跳过该 sheet 的重复检测。"))
            continue

        ws_new = wb_new[sheet_name]
        header_new = read_header_map(ws_new)
        if key_column not in header_new:
            messages.append((
                "error",
                f"新 Excel 的【{sheet_name}】sheet 缺少关键字段【{key_column}】，"
                f"无法进行重复判断，该 sheet 将原样保留、不新增判断列。",
            ))
            continue

        ws_old = None
        if sheet_name not in wb_old.sheetnames:
            messages.append((
                "warning",
                f"旧 Excel 中不存在【{sheet_name}】sheet，历史数据按空集合处理，"
                f"【{sheet_name}】中所有记录都将标记为 N。",
            ))
        else:
            ws_old = wb_old[sheet_name]
            header_old = read_header_map(ws_old)
            if key_column not in header_old:
                messages.append((
                    "warning",
                    f"旧 Excel 的【{sheet_name}】sheet 缺少关键字段【{key_column}】，历史数据按空集合处理，"
                    f"【{sheet_name}】中所有记录都将标记为 N。",
                ))
                ws_old = None

        stats[sheet_name] = DETECTORS[sheet_name](ws_new, ws_old)

    return stats, messages


# ============================================================
# 一 ~ 四、Streamlit 页面：标题 / 上传组件 / 检测按钮 / 下载按钮
# ============================================================
def main():
    st.set_page_config(page_title="Excel 重复检测工具", layout="wide")

    # 一、Streamlit 页面标题
    st.title("Excel 重复检测工具")
    st.caption(
        "以「新 Excel」为基准生成结果文件，仅新增「该案件是否重复」列（Y/N），"
        "不改变新 Excel 原有的内容、格式与顺序。"
    )

    col_old, col_new = st.columns(2)

    # 二、旧 Excel 上传组件
    with col_old:
        st.subheader("上传旧 Excel / 历史 Excel")
        st.write("请在这里上传历史已有数据，用于作为对比基准。")
        old_file = st.file_uploader("旧 Excel", type=["xlsx"], key="old_file")

    # 三、新 Excel 上传组件
    with col_new:
        st.subheader("上传新 Excel / 本次新增 Excel")
        st.write("请在这里上传本次新增数据，程序会以这个 Excel 为基准生成结果文件。")
        new_file = st.file_uploader("新 Excel", type=["xlsx"], key="new_file")

    st.divider()

    # 四、开始检测按钮
    if st.button("开始检测是否重复", type="primary"):
        if old_file is None or new_file is None:
            st.warning("请先上传旧 Excel 和新 Excel 两个文件，再点击「开始检测是否重复」。")
        else:
            try:
                wb_old = load_workbook_safe(old_file, data_only=True)
                wb_new = load_workbook_safe(new_file, data_only=False)

                stats, messages = process_workbooks(wb_new, wb_old)

                output_buffer = BytesIO()
                wb_new.save(output_buffer)
                output_buffer.seek(0)

                st.session_state["stats"] = stats
                st.session_state["messages"] = messages
                st.session_state["output_bytes"] = output_buffer.getvalue()
                st.success("检测完成")
            except RuntimeError as exc:
                st.error(str(exc))
            except Exception as exc:  # noqa: BLE001
                st.error(f"处理过程中发生错误：{exc}")

    # 展示提示信息、统计结果与下载按钮（跨页面刷新保持可见）
    if "messages" in st.session_state:
        for level, text in st.session_state["messages"]:
            getattr(st, level)(text)

    if "stats" in st.session_state and st.session_state["stats"]:
        st.subheader("检测结果统计")
        stats = st.session_state["stats"]
        stat_cols = st.columns(len(stats))
        for stat_col, (sheet_name, s) in zip(stat_cols, stats.items()):
            with stat_col:
                st.markdown(f"**{sheet_name}**")
                st.metric("总记录数", s["total"])
                st.metric("重复记录数", s["duplicate"])
                st.metric("非重复记录数", s["not_duplicate"])

    if "output_bytes" in st.session_state:
        st.divider()
        # 十三、下载按钮
        st.download_button(
            label="下载检测结果 Excel",
            data=st.session_state["output_bytes"],
            file_name="new_checked.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )


if __name__ == "__main__":
    main()
