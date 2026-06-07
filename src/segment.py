"""分段逻辑 — 按第一表长度、第二表长度依次步进生成"""
from dataclasses import dataclass
from typing import List
from datetime import datetime, timedelta


@dataclass
class Segment:
    """一个检验批分段"""
    sheet_index: int          # 第几张表（从1开始）
    seg_start: float          # 段起点
    seg_end: float            # 段终点
    capacity: float           # 本段检验批容量
    date: datetime            # 本段日期
    is_last: bool = False     # 是否是最后一段（强制对齐结束日期）


def calc_segments(
    start: float, end: float,
    first_len: float, second_len: float,
    first_cap: float, second_cap: float,
    start_date: datetime, end_date: datetime
) -> List[Segment]:
    """计算检验批分段列表。

    规则：
    - 第一段用 first_len
    - 之后每段用 second_len 步进
    - 最后一段自动截断到 end
    - end < start 时方向自动反转
    """
    # 确定方向和实际长度
    direction = 1 if end >= start else -1
    a_first = abs(first_len) * direction if first_len != 0 else abs(second_len) * direction
    a_second = abs(second_len) * direction if second_len != 0 else a_first

    segments_raw = []
    pos = start

    # 第一段
    seg_end = pos + a_first
    if direction * (seg_end - end) >= 0:
        seg_end = end
    segments_raw.append((pos, seg_end))
    pos = seg_end

    # 后续段：按第二表长度步进
    while direction * (pos - end) < 0:
        seg_end = pos + a_second
        if direction * (seg_end - end) >= 0:
            seg_end = end
        segments_raw.append((pos, seg_end))
        pos = seg_end
        if pos == end:
            break

    # 计算总表数，反推日期间隔
    total_sheets = len(segments_raw)
    if end_date > start_date and total_sheets > 1:
        day_interval = (end_date - start_date) / (total_sheets - 1)
    else:
        day_interval = timedelta(0)

    # 装配Segment（含容量和日期）
    segments = []
    for idx, (seg_start, seg_end) in enumerate(segments_raw):
        # 容量：第一段用 first_cap，其余用 second_cap
        base_cap = first_cap if idx == 0 else second_cap

        is_last = (idx == total_sheets - 1)
        if is_last and total_sheets > 1:
            # 末段容量按实际长度比例调整
            standard_len = abs(a_first) if idx == 0 else abs(a_second)
            actual_len = abs(seg_end - seg_start)
            cap = base_cap * actual_len / standard_len if standard_len > 0 else base_cap
        else:
            cap = base_cap

        if total_sheets > 1:
            seg_date = start_date + day_interval * idx
            if is_last and end_date > start_date:
                seg_date = end_date
        else:
            seg_date = start_date

        segments.append(Segment(
            sheet_index=idx + 1,
            seg_start=seg_start,
            seg_end=seg_end,
            capacity=cap,
            date=seg_date,
            is_last=is_last
        ))

    return segments


def get_step_display(step: str) -> str:
    """处理台阶显示文本：含"空"的台阶输出空字符串"""
    if "空" in step:
        return ""
    return step
