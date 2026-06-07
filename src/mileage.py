"""里程解析模块 — 自动识别简单数字和DK里程两种格式"""
import re
from dataclasses import dataclass


@dataclass
class Mileage:
    """解析后的里程信息"""
    start: float
    end: float
    dk_type: str = ""        # DK前缀类型，如 "XDK", "YDK", "ZDK"，简单格式为空
    raw_string: str = ""     # 原始字符串


def parse_mileage(raw: str) -> Mileage:
    """解析里程字符串，自动识别格式。

    简单格式: "0-11.25" → Mileage(start=0, end=11.25)
    DK格式:   "YDK23+159-YDK24+385.199" → 拼接为 230159-240385.199
    """
    raw = str(raw).strip()

    # 检测DK格式
    if "DK" in raw.upper():
        return _parse_dk_format(raw)

    # 简单数字格式
    return _parse_simple_format(raw)


def _parse_dk_format(raw: str) -> Mileage:
    """解析DK里程格式，如 'XDK25+041.276-XDK25+104.376'"""
    pattern = r"([A-Z]*DK)(\d+)\+(\d+\.?\d*)"
    parts = raw.split("-")
    if len(parts) < 2:
        return Mileage(start=0, end=0, raw_string=raw)

    def convert_dk(s):
        m = re.match(pattern, s.strip(), re.IGNORECASE)
        if not m:
            return None, None
        dk_prefix = m.group(1).upper()
        km = m.group(2)
        meter = m.group(3)
        # 拼接: km + meter → "25" + "041.276" = 25041.276
        value = float(km + meter.split(".")[0] + "." + (meter.split(".")[1] if "." in meter else "0"))
        return dk_prefix, value

    dk1, v1 = convert_dk(parts[0])
    dk2, v2 = convert_dk(parts[1])

    if dk1 is None or dk2 is None:
        return Mileage(start=0, end=0, raw_string=raw)

    return Mileage(
        start=v1,
        end=v2,
        dk_type=f"{dk1}-{dk2}",
        raw_string=raw
    )


def _parse_simple_format(raw: str) -> Mileage:
    """解析简单数字格式，如 '0-11.25'"""
    parts = raw.replace("～", "-").replace("~", "-").split("-")
    if len(parts) < 2:
        try:
            return Mileage(start=float(parts[0]), end=float(parts[0]), raw_string=raw)
        except ValueError:
            return Mileage(start=0, end=0, raw_string=raw)

    try:
        start = float(parts[0].strip())
        end = float(parts[1].strip())
        return Mileage(start=start, end=end, raw_string=raw)
    except ValueError:
        return Mileage(start=0, end=0, raw_string=raw)


def convert_to_display(mileage: Mileage, channel: str = "", step: str = "",
                       include_unit: bool = True) -> str:
    """将数字里程转换为显示格式。

    反向转换: 25041.276 → "YDK25+041.276"

    如果 dk_type 为 ZDK 或 YDK，使用 DK 前缀拼接格式。
    否则直接显示数字格式。
    """
    dk_type = mileage.dk_type

    # 判断DK前缀类型（取第一个前缀，如 "YDK-ZDK" → "YDK"）
    first_dk = dk_type.split("-")[0] if dk_type else ""

    if first_dk in ("ZDK", "YDK"):
        def num_to_dk(v: float) -> str:
            km = int(v) // 1000
            meter = v - km * 1000
            return f"{first_dk}{km}+{meter:07.3f}"

        start_str = num_to_dk(mileage.start)
        end_str = num_to_dk(mileage.end)
        result = f"{channel}{step}\n{start_str}-{end_str}" if channel else f"{start_str}-{end_str}"
        return result

    # 简单数字格式
    result = f"{mileage.start}-{mileage.end}"
    if include_unit:
        result += "m"
    if channel:
        result = f"{channel}{step}\n{result}"
    return result
