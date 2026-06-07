"""后处理模块 — 根据日期条件替换负责人和分包单位"""
import os
import re
from datetime import datetime

import openpyxl
from src.config import Config
from src.ooxml_writer import OoxmlWriter, fix_openpyxl_styles


# 各检验批类型的处理配置: {文件名: (区段单元格, 负责人单元格, 分包单位单元格)}
_PROCESS_CONFIG = {
    "洞身开挖检查质量验收记录":      ("P11", "P9",  "AR8"),
    "钢筋原材料检验批质量验收记录":   ("F12", "F10", "R9"),
    "格栅钢架制安、钢筋网检查质量验收记录": ("P11", "P9", "AR8"),
    "锚杆检验批质量验收记录":         ("P11", "P9",  "AR8"),
    "喷锚支护（结构防水）检验批质量验收记录": ("P11", "P9", "AR8"),
    "小导管安装质量验收记录":         ("O11", "O9",  "AQ8"),
    "超前大管棚安装质量验收记录":     ("O11", "O9",  "AQ8"),
    "土层锚杆钻孔施工记录":           ("F8",  "",    "Z7"),
    "喷射混凝土检查质量验收记录":     ("G12", "G10", "S9"),
}

# 简单类型集合 — 后处理必须用 OoxmlWriter 以保留边框
_OOXML_POST_TYPES = {
    "洞身开挖检查质量验收记录",
    "钢筋原材料检验批质量验收记录",
    "格栅钢架制安、钢筋网检查质量验收记录",
    "锚杆检验批质量验收记录",
    "喷锚支护（结构防水）检验批质量验收记录",
    "小导管安装质量验收记录",
    "超前大管棚安装质量验收记录",
    "喷射混凝土检查质量验收记录",
}


def run_post_process(config: Config):
    """执行后处理：替换负责人和分包单位"""
    if not config.post_process_enabled:
        print("后处理已禁用，跳过。")
        return

    output_dir = config.output_dir
    if not os.path.exists(output_dir):
        print(f"输出目录不存在: {output_dir}")
        return

    threshold = config.pp_date_threshold
    new_person = config.pp_new_person
    old_company = config.pp_old_subcontractor
    new_company = config.pp_new_subcontractor
    ref_file = config.pp_reference_file

    # 遍历所有通道和台阶文件夹
    for channel_name in os.listdir(output_dir):
        channel_path = os.path.join(output_dir, channel_name)
        if not os.path.isdir(channel_path):
            continue

        for step_name in os.listdir(channel_path):
            step_path = os.path.join(channel_path, step_name)
            if not os.path.isdir(step_path):
                continue

            # 第一步：扫描参考文件（喷射混凝土施工记录），建立日期字典
            date_dict = _build_date_dict(step_path, ref_file, threshold)

            # 第二步：处理所有检验批文件
            for file_name, (section_cell, person_cell, company_cell) in _PROCESS_CONFIG.items():
                use_ooxml = file_name in _OOXML_POST_TYPES
                template_path = config.get_template_path(file_name) if not use_ooxml else ""
                _process_files_in_folder(step_path, file_name, date_dict,
                                         section_cell, person_cell, company_cell,
                                         old_company, new_company, new_person,
                                         use_ooxml=use_ooxml,
                                         template_path=template_path)

    print("后处理完成。")


def _build_date_dict(step_path: str, ref_file: str, threshold: datetime) -> dict:
    """扫描参考文件，建立{区段名: True}字典（日期 >= threshold 的区段）"""
    date_dict = {}
    pattern = re.compile(re.escape(ref_file), re.IGNORECASE)

    for file_name in os.listdir(step_path):
        if pattern.search(file_name) and file_name.endswith(".xlsx"):
            file_path = os.path.join(step_path, file_name)
            try:
                wb = openpyxl.load_workbook(file_path)
                for ws in wb.worksheets:
                    b7_val = ws["B7"].value
                    if isinstance(b7_val, datetime) and b7_val >= threshold:
                        b8_val = str(ws["B8"].value or "")
                        cleaned = _clean_string(b8_val)
                        if cleaned:
                            date_dict[cleaned] = True
                wb.close()
            except Exception as e:
                print(f"  警告：读取 {file_path} 失败: {e}")

    return date_dict


def _process_files_in_folder(step_path: str, file_name: str, date_dict: dict,
                              section_cell: str, person_cell: str,
                              company_cell: str, old_company: str,
                              new_company: str, new_person: str,
                              use_ooxml: bool = False,
                              template_path: str = ""):
    """处理指定类型的文件。use_ooxml=True 时用 OoxmlWriter 直接写 XML 以保留边框。"""
    pattern = re.compile(re.escape(file_name), re.IGNORECASE)

    for fname in os.listdir(step_path):
        if not pattern.search(fname) or not fname.endswith(".xlsx"):
            continue

        file_path = os.path.join(step_path, fname)
        try:
            if use_ooxml:
                _process_file_ooxml(file_path, date_dict, section_cell,
                                    person_cell, company_cell,
                                    old_company, new_company, new_person)
            else:
                _process_file_openpyxl(file_path, date_dict, section_cell,
                                       person_cell, company_cell,
                                       old_company, new_company, new_person,
                                       template_path=template_path)
        except Exception as e:
            print(f"  警告：处理 {file_path} 失败: {e}")


def _process_file_ooxml(file_path: str, date_dict: dict,
                         section_cell: str, person_cell: str,
                         company_cell: str, old_company: str,
                         new_company: str, new_person: str):
    """用 OoxmlWriter 修改单元格，保留所有格式和边框。"""
    # 用 openpyxl read_only 读取区段值（不修改文件）
    wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
    sheet_sections = []
    for ws in wb.worksheets:
        val = _clean_string(str(ws[section_cell].value or ""))
        sheet_sections.append(val)
    wb.close()

    # 用 OoxmlWriter 写入修改
    writer = OoxmlWriter(file_path)
    for sheet_idx, section_val in enumerate(sheet_sections):
        cell_values = {}
        if section_val in date_dict:
            if person_cell:
                cell_values[person_cell] = new_person
            if company_cell:
                cell_values[company_cell] = new_company
        else:
            if company_cell:
                cell_values[company_cell] = old_company
        if cell_values:
            writer.write_cells(sheet_idx, cell_values)
    writer.save(file_path)
    writer.close()


def _process_file_openpyxl(file_path: str, date_dict: dict,
                            section_cell: str, person_cell: str,
                            company_cell: str, old_company: str,
                            new_company: str, new_person: str,
                            template_path: str = ""):
    """用 openpyxl 修改单元格（仅用于复杂类型，这些类型本来就用 openpyxl 生成）。"""
    wb = openpyxl.load_workbook(file_path)
    modified = False

    for ws in wb.worksheets:
        section_val = _clean_string(str(ws[section_cell].value or ""))

        if section_val in date_dict:
            if person_cell:
                _safe_write(ws, person_cell, new_person)
            if company_cell:
                _safe_write(ws, company_cell, new_company)
        else:
            if company_cell:
                _safe_write(ws, company_cell, old_company)
        modified = True

    if modified:
        wb.save(file_path)
    wb.close()

    if modified and template_path and os.path.exists(template_path):
        fix_openpyxl_styles(file_path, template_path)


def _safe_write(ws, coord, value):
    """安全写入单元格值，处理合并单元格"""
    cell = ws[coord]
    try:
        cell.value = value
    except AttributeError:
        for merged_range in ws.merged_cells.ranges:
            if cell.coordinate in merged_range:
                top_left = ws.cell(row=merged_range.min_row, column=merged_range.min_col)
                top_left.value = value
                break


def _clean_string(s: str) -> str:
    """清理字符串（去除换行等）"""
    return s.replace("\n", "").replace("\r", "").strip()
