"""后处理模块 — 根据日期条件替换负责人和分包单位"""
import os
import re
from datetime import datetime

import openpyxl
from src.config import Config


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
                _process_files_in_folder(step_path, file_name, date_dict,
                                         section_cell, person_cell, company_cell,
                                         old_company, new_company, new_person)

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
                              new_company: str, new_person: str):
    """处理指定类型的文件"""
    pattern = re.compile(re.escape(file_name), re.IGNORECASE)

    for fname in os.listdir(step_path):
        if not pattern.search(fname) or not fname.endswith(".xlsx"):
            continue

        file_path = os.path.join(step_path, fname)
        try:
            wb = openpyxl.load_workbook(file_path)
            modified = False

            for ws in wb.worksheets:
                section_val = _clean_string(str(ws[section_cell].value or ""))

                if section_val in date_dict:
                    # 符合日期条件 → 更新负责人和分包单位
                    if person_cell:
                        _safe_write(ws, person_cell, new_person)
                    if company_cell:
                        _safe_write(ws, company_cell, new_company)
                else:
                    # 不符合 → 仅还原旧分包单位
                    if company_cell:
                        _safe_write(ws, company_cell, old_company)
                modified = True

            if modified:
                wb.save(file_path)
            wb.close()
        except Exception as e:
            print(f"  警告：处理 {file_path} 失败: {e}")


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
