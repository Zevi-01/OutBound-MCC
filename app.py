# -*- coding: utf-8 -*-
"""
出仓指令汇总工具 —— Streamlit 在线版
--------------------------------------------------------------------
功能：
1. 上传一个 .xlsx 文件（浏览器内处理，不写回原文件）
2. 自动新建子表 "sheet"，以第一个子表第 9 行为表头
   S1=装箱单号、T1=总毛重、U1=总净重
3. 逐个子表追加数据行：
     S 列每行 = 该子表 B3
     T 列只在该子表第一行 = 该子表 D5
     U 列只在该子表第一行 = 该子表 F5
4. 处理完成后提供下载按钮，下载处理后的 .xlsx
"""

import io
import copy
import traceback

import streamlit as st
import openpyxl

# ---------------- 可调参数 ----------------
TARGET_SHEET_NAME = "sheet"
HEADER_ROW = 9
DATA_START_ROW = HEADER_ROW + 1
SRC_CELL_DOCNO = "B3"
SRC_CELL_GROSS = "D5"
SRC_CELL_NET = "F5"
COL_DOCNO = 19
COL_GROSS = 20
COL_NET = 21
# ------------------------------------------


def copy_cell_style(src_cell, dst_cell):
    if src_cell.has_style:
        dst_cell._style = copy.copy(src_cell._style)


def process_workbook(data: bytes) -> tuple[bytes, str]:
    """
    处理上传的 xlsx 字节，返回 (处理后的字节, 结果消息)。
    出错时抛出异常，由调用方捕获。
    """
    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)

    # 新建目标子表
    if TARGET_SHEET_NAME in wb.sheetnames:
        del wb[TARGET_SHEET_NAME]
    ws_out = wb.create_sheet(TARGET_SHEET_NAME)
    sources = [wb[s] for s in wb.sheetnames if s != TARGET_SHEET_NAME]
    if not sources:
        raise ValueError("工作簿里除 [sheet] 外没有可汇总的子表。")

    first = sources[0]
    ncol = max(max(ws.max_column for ws in sources), COL_NET)

    # 复制表头
    for c in range(1, ncol + 1):
        src_cell = first.cell(row=HEADER_ROW, column=c)
        dst_cell = ws_out.cell(row=1, column=c)
        copy_cell_style(src_cell, dst_cell)
        dst_cell.value = src_cell.value

    # 列宽取各子表最大值
    width_map = {}
    for ws in sources:
        for letter, dim in ws.column_dimensions.items():
            if dim.width:
                width_map[letter] = max(width_map.get(letter, 0), dim.width)
    for letter, w in width_map.items():
        ws_out.column_dimensions[letter].width = w

    # S/T/U 表头
    head_style_cell = ws_out.cell(row=1, column=1)
    for col, title in ((COL_DOCNO, "装箱单号"), (COL_GROSS, "总毛重"), (COL_NET, "总净重")):
        c = ws_out.cell(row=1, column=col, value=title)
        copy_cell_style(head_style_cell, c)

    # 逐子表追加数据行
    out_row = 2
    total_rows = 0
    empty_sheets = []

    for ws in sources:
        docno = ws[SRC_CELL_DOCNO].value
        gross = ws[SRC_CELL_GROSS].value
        net = ws[SRC_CELL_NET].value

        sheet_rows = 0
        for r in range(DATA_START_ROW, ws.max_row + 1):
            row_values = [ws.cell(row=r, column=c).value for c in range(1, ws.max_column + 1)]
            if all(v is None for v in row_values):
                continue

            for c in range(1, ncol + 1):
                src_cell = ws.cell(row=r, column=c)
                dst_cell = ws_out.cell(row=out_row, column=c)
                copy_cell_style(src_cell, dst_cell)
                dst_cell.value = src_cell.value

            if ws.row_dimensions[r].height:
                ws_out.row_dimensions[out_row].height = ws.row_dimensions[r].height

            style_ref = ws_out.cell(row=out_row, column=max(1, ncol - 3))

            cell = ws_out.cell(row=out_row, column=COL_DOCNO, value=docno)
            copy_cell_style(style_ref, cell)

            if sheet_rows == 0:
                cell = ws_out.cell(row=out_row, column=COL_GROSS, value=gross)
                copy_cell_style(style_ref, cell)
                cell = ws_out.cell(row=out_row, column=COL_NET, value=net)
                copy_cell_style(style_ref, cell)

            out_row += 1
            sheet_rows += 1

        if sheet_rows == 0:
            empty_sheets.append(ws.title)
        total_rows += sheet_rows

    ws_out.freeze_panes = "A2"

    # 输出到内存
    out_buf = io.BytesIO()
    wb.save(out_buf)
    out_buf.seek(0)

    if empty_sheets:
        msg = "处理完成，但以下子表没有数据行被跳过：%s" % "、".join(empty_sheets)
    else:
        msg = "处理完成：共合并 %d 个子表，追加 %d 行数据" % (len(sources), total_rows)

    return out_buf.getvalue(), msg


# ==================== Streamlit UI ====================
st.set_page_config(page_title="出仓指令汇总工具", page_icon="📦", layout="centered")
st.title("📦 出仓指令汇总工具")
st.caption("上传出仓指令 Excel，自动汇总所有子表到新表 `sheet`")

uploaded = st.file_uploader(
    "选择 .xlsx 文件",
    type=["xlsx", "xlsm"],
    help="支持 .xlsx / .xlsm；.xls 旧格式请先另存为 .xlsx",
)

if uploaded is not None:
    file_name = uploaded.name
    st.write("已选择：%s（%.1f KB）" % (file_name, uploaded.size / 1024))

    if st.button("🚀 开始处理", type="primary"):
        try:
            with st.spinner("正在处理..."):
                data = uploaded.getvalue()
                out_bytes, msg = process_workbook(data)
            st.success(msg)

            base = file_name.rsplit(".", 1)[0]
            st.download_button(
                label="⬇️ 下载处理后的 Excel",
                data=out_bytes,
                file_name="%s_已处理.xlsx" % base,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        except Exception as e:
            st.error("处理失败：%s" % e)
            with st.expander("查看详细错误"):
                st.code(traceback.format_exc())
else:
    st.info("👆 请先上传文件")

st.divider()
with st.expander("处理规则说明"):
    st.markdown("""
- 新子表名：`sheet`（已存在则先删除重建）
- 表头：取第一个子表的 **第 9 行**
- 数据：从每个子表的 **第 10 行** 起整行追加
- **S 列（装箱单号）** = 每个子表的 `B3`，每行都填
- **T 列（总毛重）** = 每个子表的 `D5`，只填该子表第一行
- **U 列（总净重）** = 每个子表的 `F5`，只填该子表第一行
- 格式（字体/边框/列宽/行高）跟随原表
""")
