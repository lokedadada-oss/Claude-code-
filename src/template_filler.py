"""模板填充模块 — 各检验批类型的单元格填充逻辑"""
import os
import random
from datetime import datetime, timedelta
from typing import List

import openpyxl
from openpyxl.utils import get_column_letter

from src.config import Config
from src.segment import Segment, get_step_display


def _safe_cell(ws, coord_or_row, col=None, value=None):
    """安全设置单元格值，处理合并单元格"""
    if isinstance(coord_or_row, str):
        cell = ws[coord_or_row]
    else:
        cell = ws.cell(row=coord_or_row, column=col)

    if value is not None:
        try:
            cell.value = value
        except AttributeError:
            # MergedCell: 找到合并区域的左上角单元格写入
            for merged_range in ws.merged_cells.ranges:
                if cell.coordinate in merged_range:
                    top_left = ws.cell(row=merged_range.min_row, column=merged_range.min_col)
                    top_left.value = value
                    break
    return cell


def _safe_get(ws, coord):
    """安全读取单元格值"""
    cell = ws[coord]
    try:
        return cell.value
    except AttributeError:
        for merged_range in ws.merged_cells.ranges:
            if coord in merged_range:
                return ws.cell(row=merged_range.min_row, column=merged_range.min_col).value
        return None


def round_value(value: float, mode: str) -> float:
    if mode == "int":
        return int(value)
    elif mode.startswith("round_"):
        ndigits = int(mode.split("_")[1])
        return round(value, ndigits)
    return value


def _fmt_dk_one(v: float, prefix: str) -> str:
    km = int(v) // 1000
    meter = v - km * 1000
    return f"{prefix}{km}+{meter:07.3f}"


def _make_mileage_str(channel: str, step: str, seg_start: float, seg_end: float,
                       dk_type: str, with_newline: bool = True, with_unit: bool = True) -> str:
    """生成里程显示字符串"""
    first_dk = dk_type.split("-")[0] if dk_type else ""
    step_disp = get_step_display(step)
    sep = "\n" if with_newline else ""

    if first_dk in ("ZDK", "YDK"):
        s1 = _fmt_dk_one(seg_start, first_dk)
        s2 = _fmt_dk_one(seg_end, first_dk)
        suffix = "m" if with_unit else ""
        return f"{channel}{step_disp}{sep}{s1}-{s2}{suffix}"
    else:
        suffix = "m" if with_unit else ""
        return f"{channel}{step_disp}{sep}{seg_start}-{seg_end}{suffix}"


# =============================================================================
# 主填充入口 — 处理一个检验批类型的所有段
# =============================================================================

def fill_template(
    wb: openpyxl.Workbook,
    segments: List[Segment],
    type_name: str,
    config: Config,
    row_data: dict,
    all_row_data: List[dict] = None,
    geological_sheet=None,
    images_dir: str = ""
) -> openpyxl.Workbook:
    """填充模板工作簿的所有分段Sheet。

    段1用模板的第一Sheet，段2+自动复制Sheet。
    """
    type_cfg = config.inspection_types.get(type_name, {})
    round_mode = type_cfg.get("round_mode", "none")
    channel = row_data.get("channel", "")
    step = row_data.get("step", "")
    dk_type = row_data.get("dk_type", "")
    first_dk = dk_type.split("-")[0] if dk_type else ""
    use_dk = first_dk in ("ZDK", "YDK")

    # 确保有足够多的Sheet（段1用Sheet1，段2+复制前面的Sheet）
    while len(wb.worksheets) < len(segments):
        src_ws = wb.worksheets[-1]
        wb.copy_worksheet(src_ws)

    # 将所有Sheet重命名为简短的合法名称（避免超过31字符导致Excel报错）
    for i, s in enumerate(wb.worksheets):
        s.title = f"S{i + 1}"

    for seg_idx, seg in enumerate(segments):
        ws = wb.worksheets[seg_idx]
        capacity = round_value(seg.capacity, round_mode)
        mileage_display = _make_mileage_str(channel, step, seg.seg_start, seg.seg_end, dk_type)

        # 分发到具体类型的填充函数
        if type_name == "工程报验申请表":
            _fill_application(ws, seg_idx + 1, row_data, all_row_data,
                              seg, channel, step, dk_type, use_dk)
        elif type_name == "开挖断面及地质检查记录":
            _fill_excavation(ws, wb, row_data, seg, geological_sheet,
                             images_dir, channel, step, dk_type)
        elif type_name == "喷射混凝土施工记录":
            _fill_shotcrete(ws, row_data, seg, channel, step, dk_type)
        elif type_name == "锁脚锚管施工记录":
            _fill_lock_anchor(ws, wb, row_data, seg, channel, step, dk_type)
        elif type_name == "土层锚杆钻孔施工记录":
            _fill_soil_anchor(ws, wb, row_data, seg, channel, step, dk_type)
        else:
            # 通用类型
            _fill_basic(ws, type_name, row_data, mileage_display, capacity, seg,
                        channel, step, dk_type, use_dk)

    # 删除多余的Sheet（如果有的话）
    while len(wb.worksheets) > len(segments):
        wb.remove(wb.worksheets[-1])

    return wb


# =============================================================================
# 通用类型填充
# =============================================================================

_COMMON_CELLS = {
    "洞身开挖检查质量验收记录": {
        "P6": "{工程名称}", "P7": "{工程名称}{站点}", "AR8": "{分包单位}",
        "P11": "{里程}",
    },
    "钢筋原材料检验批质量验收记录": {
        "F7": "{工程名称}", "F8": "{工程名称}{站点}", "R9": "{分包单位}",
        "F12": "{里程}",
    },
    "格栅钢架制安、钢筋网检查质量验收记录": {
        "P6": "{工程名称}", "P7": "{工程名称}{站点}", "AR8": "{分包单位}",
        "P11": "{里程}",
    },
    "锚杆检验批质量验收记录": {
        "P6": "{工程名称}", "P7": "{工程名称}{站点}", "AR8": "{分包单位}",
        "P11": "{里程}",
    },
    "喷锚支护（结构防水）检验批质量验收记录": {
        "P6": "{工程名称}", "P7": "{工程名称}{站点}", "AR8": "{分包单位}",
        "P11": "{里程}",
    },
    "小导管安装质量验收记录": {
        "O6": "{工程名称}", "O7": "{工程名称}{站点}", "AQ8": "{分包单位}",
        "O11": "{里程}",
    },
    "超前大管棚安装质量验收记录": {
        "O6": "{工程名称}", "O7": "{工程名称}{站点}", "AQ8": "{分包单位}",
        "O11": "{里程}",
    },
    "截水帷幕（高压喷射注浆）检验批质量验收记录": {
        "E5": "{工程名称}", "E6": "{工程名称}{站点}", "K7": "{分包单位}",
        "E10": "{里程}",
    },
    "喷射混凝土检查质量验收记录": {
        "G7": "{工程名称}", "G8": "{工程名称}{站点}", "S9": "{分包单位}",
        "G12": "{里程}",
    },
}

_CAP_CELLS = {
    "洞身开挖检查质量验收记录": "AR11",
    "钢筋原材料检验批质量验收记录": "R12",
    "格栅钢架制安、钢筋网检查质量验收记录": "AR11",
    "锚杆检验批质量验收记录": "AR11",
    "喷锚支护（结构防水）检验批质量验收记录": "AR11",
    "小导管安装质量验收记录": "AQ11",
    "超前大管棚安装质量验收记录": "AQ11",
    "截水帷幕（高压喷射注浆）检验批质量验收记录": "K10",
}


def compute_basic_cell_values(type_name: str, row_data: dict, mileage_display: str,
                                capacity, template_path: str = None) -> dict:
    """Compute cell values for simple types. Returns {cell_ref: value} dict.
    Does NOT require an openpyxl workbook — reads unit from template if needed.
    """
    cells = _COMMON_CELLS.get(type_name, {})
    cap_cell = _CAP_CELLS.get(type_name, "")
    project = row_data.get("project_name", "")
    station = row_data.get("station", "")
    subcontractor = row_data.get("subcontractor", "")

    vals = {"工程名称": project, "站点": station, "分包单位": subcontractor,
            "里程": mileage_display}

    result = {}
    for addr, tmpl in cells.items():
        result[addr] = tmpl.format(**vals)

    if cap_cell:
        unit = _read_template_unit(template_path, cap_cell) if template_path else ""
        result[cap_cell] = f"{capacity}{unit}"

    return result


def _read_template_unit(template_path: str, cell_ref: str) -> str:
    """Read the unit/text from a template cell using openpyxl read-only."""
    if not template_path or not os.path.exists(template_path):
        return ""
    try:
        wb = openpyxl.load_workbook(template_path, read_only=True, data_only=True)
        ws = wb.active
        val = ws[cell_ref].value
        wb.close()
        return str(val) if val else ""
    except Exception:
        return ""


# =============================================================================
# OoxmlWriter-path compute functions — no openpyxl, no border corruption
# =============================================================================

def compute_application_cell_values(type_name: str, row_data: dict, seg,
                                     seg_idx: int, all_row_data: list,
                                     channel: str, step: str, dk_type: str) -> dict:
    """工程报验申请表 — computes {cell_ref: value} for OoxmlWriter."""
    project = row_data.get("project_name", "")
    station = row_data.get("station", "")

    result = {}
    result["H6"] = f"{project}{station}"

    mile_str = _make_mileage_str(channel, step, seg.seg_start, seg.seg_end, dk_type,
                                  with_newline=False, with_unit=True)
    result["H7"] = mile_str
    result["G10"] = mile_str

    # Build applicable-type table dict
    table_dict = {}
    if all_row_data:
        for r in all_row_data:
            tn = r.get("type_name", "")
            if tn and tn != "工程报验申请表":
                table_dict[tn] = True

    if seg_idx == 1:
        text = ""
        seq = 1
        for t in _STANDARD_TABLES:
            if t in table_dict:
                text += f"{seq}. {t}\n"
                seq += 1
    else:
        text = ""
        seq = 1
        for i, t in enumerate(_STANDARD_TABLES):
            if i in (10, 11):
                continue
            if t in table_dict:
                text += f"{seq}. {t}\n"
                seq += 1

    result["B13"] = text
    return result


def compute_shotcrete_cell_values(type_name: str, row_data: dict, seg,
                                   channel: str, step: str, dk_type: str) -> dict:
    """喷射混凝土施工记录 — computes {cell_ref: value} for OoxmlWriter."""
    project = row_data.get("project_name", "")
    station = row_data.get("station", "")

    result = {}
    result["C4"] = f"{project}{station}"
    result["B16"] = round_value(seg.capacity, "round_2")

    mile_str = _make_mileage_str(channel, step, seg.seg_start, seg.seg_end, dk_type,
                                  with_newline=False, with_unit=True)
    result["B8"] = mile_str

    if isinstance(seg.date, datetime):
        result["B7"] = seg.date
        result["I7"] = seg.date
    else:
        result["B7"] = seg.date
        result["I7"] = seg.date

    result["B13"] = random.randint(120, 181)
    result["B15"] = round(random.randint(5, 9) * 0.1, 1)

    return result


def _fill_basic(ws, type_name: str, row_data: dict, mileage_display: str,
                capacity: float, seg: Segment, channel: str, step: str,
                dk_type: str, use_dk: bool):
    """通用填充"""
    cells = _COMMON_CELLS.get(type_name, {})
    cap_cell = _CAP_CELLS.get(type_name, "")
    project = row_data.get("project_name", "")
    station = row_data.get("station", "")
    subcontractor = row_data.get("subcontractor", "")

    vals = {"工程名称": project, "站点": station, "分包单位": subcontractor, "里程": mileage_display}

    for addr, tmpl in cells.items():
        _safe_cell(ws, addr, value=tmpl.format(**vals))

    if cap_cell:
        unit = str(_safe_get(ws, cap_cell) or "")
        _safe_cell(ws, cap_cell, value=f"{capacity}{unit}")


# =============================================================================
# 工程报验申请表
# =============================================================================

_STANDARD_TABLES = [
    "开挖断面及地质检查记录", "洞身开挖检查质量验收记录",
    "钢筋原材料检验批质量验收记录", "格栅钢架制安、钢筋网检查质量验收记录",
    "锁脚锚管施工记录", "土层锚杆钻孔施工记录", "锚杆检验批质量验收记录",
    "喷射混凝土施工记录", "喷射混凝土检查质量验收记录",
    "喷锚支护（结构防水）检验批质量验收记录",
    "小导管安装质量验收记录", "超前大管棚安装质量验收记录",
]


def _fill_application(ws, sheet_index: int, row_data: dict,
                       all_row_data: List[dict], seg: Segment,
                       channel: str, step: str, dk_type: str, use_dk: bool):
    project = row_data.get("project_name", "")
    station = row_data.get("station", "")
    _safe_cell(ws, "H6", value=f"{project}{station}")

    # 建立同区段的表目录（all_row_data 已在主循环中按通道+台阶过滤）
    table_dict = {}
    if all_row_data:
        for r in all_row_data:
            tn = r.get("type_name", "")
            if tn and tn != "工程报验申请表":
                table_dict[tn] = True

    if sheet_index == 1:
        text = ""
        seq = 1
        for t in _STANDARD_TABLES:
            if t in table_dict:
                text += f"{seq}. {t}\n"
                seq += 1
    else:
        text = ""
        seq = 1
        for i, t in enumerate(_STANDARD_TABLES):
            if i in (10, 11):
                continue
            if t in table_dict:
                text += f"{seq}. {t}\n"
                seq += 1

    _safe_cell(ws, "B13", value=text)

    mile_str = _make_mileage_str(channel, step, seg.seg_start, seg.seg_end, dk_type,
                                  with_newline=False, with_unit=True)
    _safe_cell(ws, "H7", value=mile_str)
    _safe_cell(ws, "G10", value=mile_str)


# =============================================================================
# 开挖断面及地质检查记录
# =============================================================================

def _fill_excavation(ws, wb, row_data: dict, seg: Segment,
                      geological_sheet, images_dir: str,
                      channel: str, step: str, dk_type: str):
    project = row_data.get("project_name", "")
    station = row_data.get("station", "")
    rock_type = row_data.get("rock", "")

    _safe_cell(ws, "C5", value=f"{project}{station}")
    _safe_cell(ws, "H8", value=seg.date if isinstance(seg.date, datetime) else seg.date)

    mile_str = _make_mileage_str(channel, step, seg.seg_start, seg.seg_end, dk_type)
    _safe_cell(ws, "C8", value=mile_str)

    # 图片插入 — 嵌入C10合并区域，尺寸匹配VBA逻辑
    import openpyxl
    from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
    img_path = os.path.join(images_dir, f"{channel}{step}.png")
    if os.path.exists(img_path):
        for img in list(ws._images):
            ws._images.remove(img)
        try:
            # 找到C10的合并单元格范围
            merge_range = None
            for mc in ws.merged_cells.ranges:
                if "C10" in str(mc):
                    merge_range = mc
                    break

            img = openpyxl.drawing.image.Image(img_path)

            if merge_range:
                # 内边距：VBA padding=1.5pt ≈ 2px → 19050 EMU (1pt=12700 EMU)
                pad_emu = int(1.5 * 12700)

                # TwoCellAnchor: 图片尺寸由两个锚点间距决定
                # _from: 合并区域左上角 + 内边距
                marker_from = AnchorMarker(
                    col=merge_range.min_col - 1, colOff=pad_emu,
                    row=merge_range.min_row - 1, rowOff=pad_emu
                )
                # to: 合并区域右下角外侧单元格 - 内边距
                marker_to = AnchorMarker(
                    col=merge_range.max_col, colOff=-pad_emu,
                    row=merge_range.max_row, rowOff=-pad_emu
                )
                img.anchor = TwoCellAnchor(
                    _from=marker_from, to=marker_to, editAs="twoCell"
                )
            else:
                img.anchor = "C10"

            ws.add_image(img)
        except Exception as e:
            import traceback
            print(f"    警告：图片插入失败 — {e}")
            traceback.print_exc()

    # 随机断面点数
    cap = int(seg.capacity) if seg.capacity > 0 else 1
    for j in range(4, 4 + cap):
        _safe_cell(ws, 14, j, value=random.randint(6, 13))
        _safe_cell(ws, 10, j, value=j - 3)

    # 岩层性质
    if rock_type:
        # 清理原始表岩层值（去掉换行、多余空格）
        rock_type_clean = rock_type.replace("\n", "").replace("\r", "").strip()
        _replace_text_in_sheet(ws, "<9-3>微风化泥质粉砂岩", rock_type_clean)
        if geological_sheet is not None:
            import pandas as pd
            geo_df = geological_sheet
            matched_row = None
            for idx, row in geo_df.iterrows():
                ref_val = str(row.iloc[0]).strip()
                # 精确匹配或包含匹配（原始表值可能是参考表值的子串）
                if ref_val == rock_type_clean or rock_type_clean in ref_val or ref_val in rock_type_clean:
                    matched_row = row
                    break
            if matched_row is not None:
                try:
                    if pd.notna(matched_row.iloc[1]):
                        _safe_cell(ws, "D15", value=str(matched_row.iloc[1]))
                except Exception:
                    pass
                # D16: 参考表A列的岩层全名
                _safe_cell(ws, "D16", value=str(matched_row.iloc[0]).strip())
                # D18: 取 ">" 后面的部分
                rock_disp = rock_type_clean
                if ">" in rock_disp:
                    rock_disp = rock_disp[rock_disp.index(">") + 1:]
                _safe_cell(ws, "D18", value=rock_disp)
                try:
                    if pd.notna(matched_row.iloc[2]):
                        _safe_cell(ws, "D19", value=str(matched_row.iloc[2]))
                except Exception:
                    pass


# =============================================================================
# 喷射混凝土施工记录
# =============================================================================

def _fill_shotcrete(ws, row_data: dict, seg: Segment,
                     channel: str, step: str, dk_type: str):
    project = row_data.get("project_name", "")
    station = row_data.get("station", "")

    _safe_cell(ws, "C4", value=f"{project}{station}")
    _safe_cell(ws, "B16", value=round_value(seg.capacity, "round_2"))
    mile_str = _make_mileage_str(channel, step, seg.seg_start, seg.seg_end, dk_type,
                                  with_newline=False, with_unit=True)
    _safe_cell(ws, "B8", value=mile_str)
    _safe_cell(ws, "B7", value=seg.date if isinstance(seg.date, datetime) else seg.date)
    _safe_cell(ws, "I7", value=seg.date if isinstance(seg.date, datetime) else seg.date)
    # 设置日期格式为中文年月日
    ws["B7"].number_format = 'yyyy"年"m"月"d"日"'
    ws["I7"].number_format = 'yyyy"年"m"月"d"日"'
    _safe_cell(ws, "B13", value=random.randint(120, 181))
    _safe_cell(ws, "B15", value=round(random.randint(5, 9) * 0.1, 1))


# =============================================================================
# 锁脚锚管施工记录
# =============================================================================

def _fill_lock_anchor(ws, wb, row_data: dict, seg: Segment,
                       channel: str, step: str, dk_type: str):
    project = row_data.get("project_name", "")
    station = row_data.get("station", "")
    lock_length = row_data.get("lock_length", 3.0)

    _safe_cell(ws, "E5", value=f"{project}{station}")
    mile_str = _make_mileage_str(channel, step, seg.seg_start, seg.seg_end, dk_type)
    _safe_cell(ws, "E8", value=mile_str)
    _safe_cell(ws, "L8", value=seg.date if isinstance(seg.date, datetime) else seg.date)

    d11_val = _safe_get(ws, "D11")

    # 清理11-22行
    for r in range(11, 23):
        for c in range(1, 13):
            _safe_cell(ws, r, c, value=None)
    _safe_cell(ws, "D11", value=d11_val)

    cap = min(int(seg.capacity), 12) if seg.capacity > 0 else 1
    for k in range(11, 11 + cap):
        _safe_cell(ws, k, 1, value=k - 10)
        _safe_cell(ws, k, 2, value=lock_length)
        _safe_cell(ws, k, 4, value=d11_val)
        _safe_cell(ws, k, 5, value=random.randint(30, 46))
        _safe_cell(ws, k, 7, value="/")
        _safe_cell(ws, k, 8, value="/")
        _safe_cell(ws, k, 10, value="/")
        _safe_cell(ws, k, 12, value="/")

    _replace_text_in_sheet(ws, "导管长度：3m", f"导管长度：{lock_length}m")


# =============================================================================
# 土层锚杆钻孔施工记录
# =============================================================================

def _fill_soil_anchor(ws, wb, row_data: dict, seg: Segment,
                       channel: str, step: str, dk_type: str):
    project = row_data.get("project_name", "")
    station = row_data.get("station", "")
    subcontractor = row_data.get("subcontractor", "")
    anchor_length = row_data.get("anchor_length", 3.0)
    rock_type = row_data.get("rock", "")

    _safe_cell(ws, "F6", value=project)
    _safe_cell(ws, "F7", value=f"{project}{station}")
    _safe_cell(ws, "Z7", value=subcontractor)

    mile_str = _make_mileage_str(channel, step, seg.seg_start, seg.seg_end, dk_type)
    _safe_cell(ws, "F8", value=mile_str)
    _safe_cell(ws, "T9", value=anchor_length)

    # 保存模板行数据
    tmpl_ft = [_safe_get(ws, f"{get_column_letter(c)}11") for c in range(6, 21)]
    tmpl_zai = [_safe_get(ws, f"{get_column_letter(c)}11") for c in range(26, 36)]

    _fill_anchor_rows(ws, wb, int(seg.capacity) if seg.capacity > 0 else 1,
                      anchor_length, rock_type, tmpl_ft, tmpl_zai)


def _fill_anchor_rows(base_ws, wb, cap: int, anchor_length: float,
                       rock_type: str, tmpl_ft, tmpl_zai):
    current_ws = base_ws
    # 先清理当前表 11-32行
    for r in range(11, 33):
        for c in range(1, 36):
            _safe_cell(current_ws, r, c, value=None)

    inner_m = 1
    n = 1
    time_counter = datetime(2000, 1, 1, 8, 0, 0) + timedelta(minutes=random.randint(-11, 12))

    for item_idx in range(1, cap + 1):
        current_row = 11 + ((item_idx - 1) % 22)

        if current_row == 11 and item_idx > 1:
            new_ws = wb.copy_worksheet(current_ws)
            new_ws.title = f"C{len(wb.worksheets)}"
            current_ws = new_ws
            for r in range(11, 33):
                for c in range(1, 36):
                    _safe_cell(current_ws, r, c, value=None)

        if n > 5:
            inner_m += 1
            n = 1

        _safe_cell(current_ws, current_row, 2, value=item_idx)
        _safe_cell(current_ws, current_row, 4, value=f"{inner_m}-{n}")

        if tmpl_ft:
            for i, val in enumerate(tmpl_ft):
                _safe_cell(current_ws, current_row, 6 + i, value=val)
        _safe_cell(current_ws, current_row, 6, value=rock_type)

        if tmpl_zai:
            for i, val in enumerate(tmpl_zai):
                _safe_cell(current_ws, current_row, 26 + i, value=val)
        _safe_cell(current_ws, current_row, 26, value=anchor_length)

        _safe_cell(current_ws, current_row, 23, value=time_counter)
        _safe_cell(current_ws, current_row, 24, value="~")
        time_counter += timedelta(minutes=random.randint(10, 15))
        _safe_cell(current_ws, current_row, 25, value=time_counter)
        time_counter += timedelta(minutes=random.randint(10, 15))

        n += 1


# =============================================================================
# 工具函数
# =============================================================================

def _replace_text_in_sheet(ws, search: str, replace: str):
    """在单个Sheet中替换文本"""
    for row in ws.iter_rows():
        for cell in row:
            try:
                if cell.value and isinstance(cell.value, str) and search in cell.value:
                    cell.value = cell.value.replace(search, replace)
            except AttributeError:
                pass
