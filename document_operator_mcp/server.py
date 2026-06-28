"""
Document Operator MCP Server
=============================
通过自然语言操作 Word(.docx) 和 Excel(.xlsx) 文档的 MCP Server。

提供 14 个 Tool：
  Word: read_docx, read_docx_tables, write_docx, replace_docx_text, get_docx_info
  Excel: read_xlsx, write_xlsx, list_xlsx_sheets, create_xlsx, manage_xlsx_sheet
  Temp Tables: query_xlsx, save_temp_table, list_temp_tables, get_temp_table

启动方式:
  uvx document-operator-mcp              # pip install 后
  mcp dev server.py                       # MCP Inspector 调试
  mcp install server.py                   # 安装到 Claude Desktop
  python -m document_operator_mcp.server  # 直接启动
"""

import os
import sys
from mcp.server.fastmcp import FastMCP

mcp = FastMCP(
    "document-operator",
    dependencies=["python-docx", "openpyxl"],
)

# ============================================================
#  Word (.docx) Tools
# ============================================================

@mcp.tool()
def read_docx(file_path: str, paragraph_index: int = -1) -> str:
    """读取 Word 文档内容。用于查看文档写了什么。

    参数:
      file_path: 文档的绝对路径（例如 d:/report.docx）
      paragraph_index: 要读取的段落索引（0-based），-1 表示读取全文
    返回: 文档内容文本
    """
    from docx import Document
    if not os.path.exists(file_path):
        return f"错误: 文件不存在: {file_path}"
    doc = Document(file_path)
    if paragraph_index >= 0:
        if paragraph_index >= len(doc.paragraphs):
            return f"错误: 段落索引 {paragraph_index} 超出范围 (共 {len(doc.paragraphs)} 段)"
        return f"[P{paragraph_index}] {doc.paragraphs[paragraph_index].text}"
    lines = [f"文件: {file_path} | 段落数: {len(doc.paragraphs)} | 表格数: {len(doc.tables)}"]
    for i, p in enumerate(doc.paragraphs):
        style_tag = f" ({p.style.name})" if p.style and p.style.name.startswith("Heading") else ""
        lines.append(f"[P{i}]{style_tag} {p.text}")
    return "\n".join(lines)


@mcp.tool()
def read_docx_tables(file_path: str) -> str:
    """提取 Word 文档中所有表格数据。当用户想看文档里的表格时使用。

    参数:
      file_path: 文档的绝对路径
    返回: 表格内容，格式为 "表格N (M行 x K列)" 加上每行数据
    """
    from docx import Document
    if not os.path.exists(file_path):
        return f"错误: 文件不存在: {file_path}"
    doc = Document(file_path)
    if not doc.tables:
        return "文档中没有表格"
    result = []
    for i, table in enumerate(doc.tables):
        result.append(f"\n=== 表格 {i} ({len(table.rows)}行 x {len(table.columns)}列) ===")
        for ri, row in enumerate(table.rows):
            cells = [cell.text.replace("\n", "\\n") for cell in row.cells]
            result.append(f"  [行{ri}] {' | '.join(cells)}")
    return "\n".join(result)


@mcp.tool()
def write_docx(file_path: str, text: str, paragraph_index: int = -1, insert_after: int = -1) -> str:
    """修改或插入 Word 文档段落。支持修改指定段落、追加到末尾、或在某段落后插入。

    参数:
      file_path: 文档的绝对路径
      text: 要写入的文本内容
      paragraph_index: 要修改的段落索引（0-based），-1 表示追加到文档末尾
      insert_after: 在指定段落后插入新段落，-1 表示不使用插入模式
    返回: 操作结果，包含修改前后的内容对比
    """
    from docx import Document
    if not os.path.exists(file_path):
        return f"错误: 文件不存在: {file_path}"
    doc = Document(file_path)

    if insert_after >= 0:
        if insert_after >= len(doc.paragraphs):
            return f"错误: 段落索引 {insert_after} 超出范围 (共 {len(doc.paragraphs)} 段)"
        doc.paragraphs[insert_after].insert_paragraph_before(text)
        doc.save(file_path)
        return f"已在 P{insert_after} 后插入段落，已保存: {file_path}"

    if paragraph_index >= 0:
        if paragraph_index >= len(doc.paragraphs):
            return f"错误: 段落索引 {paragraph_index} 超出范围 (共 {len(doc.paragraphs)} 段)"
        old_text = doc.paragraphs[paragraph_index].text
        doc.paragraphs[paragraph_index].text = text
        doc.save(file_path)
        return f"已修改 P{paragraph_index}:\n  旧: {old_text}\n  新: {text}\n  已保存: {file_path}"

    doc.add_paragraph(text)
    doc.save(file_path)
    return f"已追加段落到末尾，已保存: {file_path}"


@mcp.tool()
def replace_docx_text(file_path: str, old_text: str, new_text: str) -> str:
    """在 Word 文档中搜索并替换文本。支持全文批量替换。

    参数:
      file_path: 文档的绝对路径
      old_text: 要搜索的旧文本
      new_text: 替换后的新文本
    返回: 替换结果，显示替换了多少处
    """
    from docx import Document
    if not os.path.exists(file_path):
        return f"错误: 文件不存在: {file_path}"
    doc = Document(file_path)
    count = 0
    details = []
    for i, p in enumerate(doc.paragraphs):
        if old_text in p.text:
            p.text = p.text.replace(old_text, new_text)
            count += 1
            details.append(f"  [P{i}] 已替换")
    doc.save(file_path)
    details.insert(0, f"共替换 {count} 处，已保存: {file_path}")
    return "\n".join(details)


@mcp.tool()
def get_docx_info(file_path: str) -> str:
    """查看 Word 文档结构信息。显示段落数、表格数、各段落预览。

    参数:
      file_path: 文档的绝对路径
    返回: 文档结构摘要，包含段落列表（带样式）和表格列表
    """
    from docx import Document
    if not os.path.exists(file_path):
        return f"错误: 文件不存在: {file_path}"
    doc = Document(file_path)
    lines = [
        f"文件: {file_path}",
        f"段落数: {len(doc.paragraphs)}",
        f"表格数: {len(doc.tables)}",
        f"节数: {len(doc.sections)}",
        "",
        "=== 段落列表 ===",
    ]
    for i, p in enumerate(doc.paragraphs):
        preview = p.text[:80].replace("\n", "\\n")
        style = p.style.name if p.style else "Normal"
        suffix = "..." if len(p.text) > 80 else ""
        lines.append(f"  [P{i}] ({style}) {preview}{suffix}")
    if doc.tables:
        lines.append("\n=== 表格列表 ===")
        for i, table in enumerate(doc.tables):
            lines.append(f"  表格{i}: {len(table.rows)}行 x {len(table.columns)}列")
    return "\n".join(lines)


# ============================================================
#  Excel (.xlsx) Tools
# ============================================================

@mcp.tool()
def read_xlsx(file_path: str, sheet_name: str = "", cell: str = "", range_spec: str = "") -> str:
    """读取 Excel 工作簿内容。可读取所有 Sheet、指定 Sheet、指定单元格或指定区域。

    参数:
      file_path: 文件绝对路径（如 d:/data.xlsx）
      sheet_name: 要读取的 Sheet 名称（为空则读取所有 Sheet）
      cell: 指定单元格如 "A1"
      range_spec: 指定区域如 "A1:C10"
    返回: 表格内容，格式为管道分隔的文本
    """
    from openpyxl import load_workbook
    if not os.path.exists(file_path):
        return f"错误: 文件不存在: {file_path}"
    wb = load_workbook(file_path)
    sheets = [sheet_name] if sheet_name and sheet_name in wb.sheetnames else wb.sheetnames

    if cell:
        ws = wb[sheets[0]]
        val = ws[cell].value
        return f"{cell} = {val}"
    if range_spec:
        ws = wb[sheets[0]]
        try:
            cells = ws[range_spec]
            lines = []
            for row in cells:
                vals = [str(c.value) if c.value is not None else "" for c in row]
                lines.append(" | ".join(vals))
            return "\n".join(lines)
        except ValueError:
            return f"错误: 无法解析范围: {range_spec}"

    result = []
    for name in sheets:
        ws = wb[name]
        result.append(f"\n=== Sheet: {name} ({ws.max_row}行 x {ws.max_column}列) ===")
        for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 200), values_only=True):
            vals = [str(v) if v is not None else "" for v in row]
            result.append(" | ".join(vals))
    return "\n".join(result)


@mcp.tool()
def write_xlsx(file_path: str, value: str, sheet_name: str = "", cell: str = "", row: int = 0, col: int = 0) -> str:
    """写入 Excel 单元格。可指定单元格地址或行列号。文件不存在时会自动创建。

    参数:
      file_path: 文件绝对路径（不存在则创建新文件）
      value: 要写入的值
      sheet_name: Sheet 名称（为空则使用活动 Sheet）
      cell: 单元格如 "B2"（与 row/col 二选一）
      row: 行号（与 col 配合使用）
      col: 列号（与 row 配合使用）
    返回: 操作结果
    """
    from openpyxl import load_workbook, Workbook
    if os.path.exists(file_path):
        wb = load_workbook(file_path)
    else:
        wb = Workbook()

    ws = wb[sheet_name] if sheet_name and sheet_name in wb.sheetnames else wb.active

    if cell:
        ws[cell] = value
        target = cell
    elif row > 0 and col > 0:
        ws.cell(row=row, column=col, value=value)
        target = f"({row},{col})"
    else:
        return "错误: 请指定 cell（如 B2）或 row+col（如 row=2, col=3）"

    wb.save(file_path)
    return f"{target} = {value}，已保存: {file_path}"


@mcp.tool()
def list_xlsx_sheets(file_path: str) -> str:
    """列出 Excel 工作簿的所有 Sheet。查看有哪些工作表及其行列数。

    参数:
      file_path: 文件绝对路径
    返回: Sheet 列表，含每个 Sheet 的行列数
    """
    from openpyxl import load_workbook
    if not os.path.exists(file_path):
        return f"错误: 文件不存在: {file_path}"
    wb = load_workbook(file_path)
    lines = [f"文件: {file_path}", f"Sheet 数量: {len(wb.sheetnames)}"]
    for name in wb.sheetnames:
        ws = wb[name]
        lines.append(f"  - {name} ({ws.max_row}行 x {ws.max_column}列)")
    return "\n".join(lines)


@mcp.tool()
def create_xlsx(file_path: str, sheet_name: str = "Sheet") -> str:
    """创建新的 Excel 工作簿。

    参数:
      file_path: 新文件路径（如 d:/new_report.xlsx）
      sheet_name: Sheet 名称（默认 "Sheet"）
    返回: 操作结果
    """
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    wb.save(file_path)
    return f"已创建: {file_path} (Sheet: {sheet_name})"


@mcp.tool()
def manage_xlsx_sheet(file_path: str, action: str, sheet_name: str) -> str:
    """管理 Excel 工作簿的 Sheet：添加或删除。

    参数:
      file_path: 文件绝对路径
      action: "add" 添加 Sheet 或 "delete" 删除 Sheet
      sheet_name: Sheet 名称
    返回: 操作结果
    """
    from openpyxl import load_workbook
    if not os.path.exists(file_path):
        return f"错误: 文件不存在: {file_path}"
    wb = load_workbook(file_path)

    if action == "add":
        wb.create_sheet(sheet_name)
        wb.save(file_path)
        return f"已添加 Sheet: {sheet_name} → {file_path}"
    elif action == "delete":
        if sheet_name not in wb.sheetnames:
            return f"错误: Sheet 不存在: {sheet_name}，可用 Sheet: {', '.join(wb.sheetnames)}"
        del wb[sheet_name]
        wb.save(file_path)
        return f"已删除 Sheet: {sheet_name} → {file_path}"
    else:
        return f"错误: 未知操作 '{action}'，请使用 'add' 或 'delete'"


# ============================================================
#  In-Memory 临时表存储 + 批量查询
# ============================================================

_temp_tables: dict[str, list] = {}
"""内存中的临时表，key 为表名，value 为二维列表 [[row1_col1, row1_col2, ...], ...]"""


@mcp.tool()
def query_xlsx(
    file_path: str,
    sheet_name: str = "",
    start_row: int = 1,
    end_row: int = 0,
    columns: str = "",
    output_table_name: str = ""
) -> str:
    """从 Excel 文件批量读取指定 Sheet、指定行、指定列的数据。可选择存入内存临时表供后续操作。

    典型工作流：
      1. query_xlsx("data.xlsx", sheet_name="Sheet1", start_row=1, end_row=50, columns="A,B,D", output_table_name="mydata")
         将 Sheet1 的 A,B,D 三列第1-50行存入临时表 "mydata"
      2. get_temp_table("mydata") 查看数据
      3. save_temp_table("mydata", "output.xlsx") 保存到新文件

    参数:
      file_path: 文件绝对路径（如 d:/data.xlsx）
      sheet_name: Sheet 名称（为空则用活动 Sheet）
      start_row: 起始行号（1-based，默认 1）
      end_row: 结束行号（0 表示到末尾，默认 0）
      columns: 要读取的列，逗号分隔，如 "A,B,D" 或 "A:C"（为空则读取所有列）
      output_table_name: 如果指定，将数据存入该名称的临时表（在本次会话内可用）
    返回: 读取结果摘要 + 数据预览（最多 20 行）
    """
    from openpyxl import load_workbook
    from openpyxl.utils import column_index_from_string, get_column_letter

    if not os.path.exists(file_path):
        return f"错误: 文件不存在: {file_path}"

    wb = load_workbook(file_path)
    ws = wb[sheet_name] if sheet_name and sheet_name in wb.sheetnames else wb.active
    source_sheet = ws.title

    # 解析列
    if columns:
        col_indices = []
        for part in columns.split(","):
            part = part.strip()
            if ":" in part:
                start_col, end_col = part.split(":")
                c1 = column_index_from_string(start_col.strip())
                c2 = column_index_from_string(end_col.strip())
                col_indices.extend(range(c1, c2 + 1))
            else:
                col_indices.append(column_index_from_string(part))
    else:
        col_indices = list(range(1, ws.max_column + 1))

    # 解析行范围
    actual_start = max(1, start_row)
    actual_end = end_row if end_row > 0 else ws.max_row
    actual_end = min(actual_end, ws.max_row)

    # 读取数据
    header_row = []
    extracted = []
    for r in range(actual_start, actual_end + 1):
        row_data = []
        for c in col_indices:
            val = ws.cell(row=r, column=c).value
            row_data.append(str(val) if val is not None else "")
        extracted.append(row_data)

    # 存入临时表
    stored_msg = ""
    if output_table_name:
        _temp_tables[output_table_name] = extracted
        stored_msg = f"\n已存入临时表: \"{output_table_name}\" ({len(extracted)}行 x {len(col_indices)}列)"
        stored_msg += f"\n可用的后续操作: get_temp_table(\"{output_table_name}\") 查看, save_temp_table(\"{output_table_name}\", \"path.xlsx\") 保存"

    # 构建返回
    col_letters = [get_column_letter(c) for c in col_indices]
    lines = [
        f"文件: {file_path} | Sheet: {source_sheet}",
        f"读取范围: 第{actual_start}-{actual_end}行, 列: {', '.join(col_letters)}",
        f"数据量: {len(extracted)}行 x {len(col_indices)}列",
        "---",
    ]
    preview = extracted[:20]
    for i, row in enumerate(preview):
        lines.append(f"  [行{actual_start + i}] {' | '.join(row)}")
    if len(extracted) > 20:
        lines.append(f"  ... (省略 {len(extracted) - 20} 行)")
    if stored_msg:
        lines.append(stored_msg)
    return "\n".join(lines)


@mcp.tool()
def save_temp_table(table_name: str, file_path: str, sheet_name: str = "Sheet1") -> str:
    """将内存中的临时表保存为 .xlsx 文件。

    参数:
      table_name: 临时表名称（由 query_xlsx 创建时指定的 output_table_name）
      file_path: 输出文件路径（如 d:/output.xlsx）
      sheet_name: 目标 Sheet 名称（默认 "Sheet1"）
    返回: 保存结果
    """
    from openpyxl import Workbook

    if table_name not in _temp_tables:
        names = ', '.join(f'"{k}"' for k in _temp_tables.keys()) if _temp_tables else "(无)"
        return f"错误: 临时表 \"{table_name}\" 不存在。当前可用: {names}"

    data = _temp_tables[table_name]
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name

    for ri, row in enumerate(data, start=1):
        for ci, val in enumerate(row, start=1):
            ws.cell(row=ri, column=ci, value=val)

    wb.save(file_path)
    return f"已保存临时表 \"{table_name}\" ({len(data)}行 x {len(data[0]) if data else 0}列) → {file_path}"


@mcp.tool()
def list_temp_tables() -> str:
    """列出当前会话中所有内存临时表及其信息。

    返回: 临时表列表，含名称和行列数
    """
    if not _temp_tables:
        return "当前没有临时表。使用 query_xlsx 并指定 output_table_name 来创建。"
    lines = [f"临时表数量: {len(_temp_tables)}"]
    for name, data in _temp_tables.items():
        cols = len(data[0]) if data else 0
        lines.append(f"  - \"{name}\": {len(data)}行 x {cols}列")
    return "\n".join(lines)


@mcp.tool()
def get_temp_table(table_name: str) -> str:
    """读取内存临时表的全部数据。

    参数:
      table_name: 临时表名称
    返回: 表格数据文本
    """
    if table_name not in _temp_tables:
        names = ', '.join(f'"{k}"' for k in _temp_tables.keys()) if _temp_tables else "(无)"
        return f"错误: 临时表 \"{table_name}\" 不存在。当前可用: {names}"

    data = _temp_tables[table_name]
    lines = [f"临时表: \"{table_name}\" ({len(data)}行 x {len(data[0]) if data else 0}列)", "---"]
    for i, row in enumerate(data):
        lines.append(f"  [行{i + 1}] {' | '.join(row)}")
    return "\n".join(lines)


def main():
    """CLI 入口"""
    mcp.run()


if __name__ == "__main__":
    main()
