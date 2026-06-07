import openpyxl


def excel_to_cell_list(file_path, sheet_name=None):
    wb = openpyxl.load_workbook(file_path, data_only=True)
    # 默认读取激活的 Sheet
    ws = wb.active if not sheet_name else wb[sheet_name]

    markdown_lines = [f"### Sheet: {ws.title} 非空单元格明细\n"]

    # 遍历所有单元格
    for row in ws.iter_rows():
        for cell in row:
            # 过滤掉空单元格 (None 或 去除空格后为空)
            if cell.value is not None and str(cell.value).strip() != "":
                # cell.coordinate 自带 "A1", "B2" 这样的坐标
                # cell.row 是行号，cell.column_letter 是列名
                line = (
                    f"- **{cell.coordinate}** (第{cell.row}行, {cell.column}列): "
                    f"`{cell.value}`"
                )
                markdown_lines.append(line)

    return "\n".join(markdown_lines)


# 使用示例
md_sparse = excel_to_cell_list("你的文件.xlsx")
print(md_sparse)