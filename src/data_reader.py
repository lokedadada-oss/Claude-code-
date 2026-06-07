"""原始表读取与解析模块"""
import pandas as pd
from datetime import datetime
from dataclasses import dataclass, field
from typing import List, Optional

from src.mileage import parse_mileage, Mileage


@dataclass
class RawRow:
    """原始表中的一行数据（一个通道+台阶的工程段）"""
    channel: str           # 通道名
    step: str              # 台阶（原始值）
    start_mile: float      # 起点里程（数字）
    end_mile: float        # 终点里程（数字）
    dk_type: str           # DK类型（如 "XDK-XDK"）
    start_date: datetime
    end_date: datetime
    cycle_length: float    # 每循环长度
    project_name: str
    station: str
    # 各列原始值（按字母键访问）
    raw_values: dict = field(default_factory=dict)
    # 解析后的里程对象
    mileage: Optional[Mileage] = None


def read_raw_data(config) -> List[RawRow]:
    """读取原始表，返回解析后的行列表"""
    df = pd.read_excel(config.raw_data_path)

    # 跳过空的列名（Unnamed列），使用列号定位
    rows = []

    for _, row in df.iterrows():
        if pd.isna(row.iloc[3]):  # D列（通道名）为空则跳过
            continue

        # 按列号读取（0-indexed: B=1, C=2, D=3, ...）
        raw_vals = {
            "B": _safe_str(row.iloc[1]),
            "C": _safe_str(row.iloc[2]),
            "D": _safe_str(row.iloc[3]),
            "E": _safe_str(row.iloc[4]),
            "F": _safe_str(row.iloc[5]),
            "G": _safe_date(row.iloc[6]),
            "H": _safe_date(row.iloc[7]),
            "I": _safe_float(row.iloc[8]),
            "J": _safe_float(row.iloc[9]),
            "K": _safe_float(row.iloc[10]),
            "L": _safe_float(row.iloc[11]),
            "M": _safe_float(row.iloc[12]),
            "N": _safe_float(row.iloc[13]),
            "O": _safe_float(row.iloc[14]),
            "P": _safe_float(row.iloc[15]),
            "Q": _safe_str(row.iloc[16]),
            "R": _safe_float(row.iloc[17]),
            "S": _safe_float(row.iloc[18]),
            "T": _safe_float(row.iloc[19]),
            "U": _safe_float(row.iloc[20]),
            "V": _safe_float(row.iloc[21]),
            "W": _safe_str(row.iloc[22]),
        }

        mileage_raw = raw_vals["E"]
        if not mileage_raw:
            continue

        mileage = parse_mileage(mileage_raw)

        rows.append(RawRow(
            channel=raw_vals["D"],
            step=raw_vals["F"],
            start_mile=mileage.start,
            end_mile=mileage.end,
            dk_type=mileage.dk_type,
            start_date=raw_vals["G"] if isinstance(raw_vals["G"], datetime) else datetime(2000, 1, 1),
            end_date=raw_vals["H"] if isinstance(raw_vals["H"], datetime) else datetime(2000, 1, 1),
            cycle_length=raw_vals["I"],
            project_name=raw_vals["B"],
            station=raw_vals["C"],
            raw_values=raw_vals,
            mileage=mileage,
        ))

    return rows


def filter_applicable_types(raw_row: RawRow, config) -> List[str]:
    """根据原始表数据，过滤出适用的检验批类型（跳过对应列为"/"或0的类型）"""
    applicable = []
    raw = raw_row.raw_values

    for type_name, type_cfg in config.inspection_types.items():
        capacity_col = type_cfg.get("capacity_col")
        if capacity_col is None:
            # 工程报验申请表：固定值0，始终包含
            applicable.append(type_name)
            continue

        value = raw.get(capacity_col, 0)
        if value == 0 or value == "/" or value == "\\":
            continue

        applicable.append(type_name)

    return applicable


def _safe_str(val) -> str:
    if pd.isna(val):
        return ""
    return str(val).strip()


def _safe_float(val) -> float:
    if pd.isna(val):
        return 0.0
    try:
        return float(val)
    except (ValueError, TypeError):
        return 0.0


def _safe_date(val):
    if pd.isna(val):
        return 0
    if isinstance(val, datetime):
        return val
    try:
        return pd.to_datetime(val).to_pydatetime()
    except Exception:
        return 0
