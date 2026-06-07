"""检验批自动化生成 — 主入口脚本

用法:
    python generate.py                  # 使用默认 config.yaml
    python generate.py -c myconfig.yaml # 使用指定配置文件
"""
import os
import sys
import argparse
import shutil
from datetime import datetime

import openpyxl
import pandas as pd

from src.ooxml_writer import OoxmlWriter, fix_openpyxl_styles
from src.template_filler import _COMMON_CELLS, _CAP_CELLS

# Types that can use direct OOXML writing (simple: just write text/numbers)
_SIMPLE_OOXML_TYPES = {
    "洞身开挖检查质量验收记录",
    "钢筋原材料检验批质量验收记录",
    "格栅钢架制安、钢筋网检查质量验收记录",
    "锚杆检验批质量验收记录",
    "喷锚支护（结构防水）检验批质量验收记录",
    "小导管安装质量验收记录",
    "超前大管棚安装质量验收记录",
    "工程报验申请表",
    "喷射混凝土施工记录",
    "截水帷幕（高压喷射注浆）检验批质量验收记录",
    "喷射混凝土检查质量验收记录",
}

from src.config import Config
from src.data_reader import read_raw_data, filter_applicable_types
from src.segment import calc_segments, get_step_display
from src.template_filler import fill_template, compute_basic_cell_values, compute_application_cell_values, compute_shotcrete_cell_values, _make_mileage_str, round_value
from src.post_process import run_post_process


def _save_output(wb, channel, step, type_name):
    """Save an openpyxl workbook to the correct output path. Returns the save path."""
    import os as _os
    output_path = _os.path.join(
        "检验批", channel, step, f"{type_name}.xlsx"
    )
    _os.makedirs(_os.path.dirname(output_path), exist_ok=True)
    save_path = output_path
    counter = 1
    while _os.path.exists(save_path):
        base = output_path.replace(".xlsx", "")
        save_path = f"{base}({counter}).xlsx"
        counter += 1
    wb.save(save_path)
    print(f"    保存: {_os.path.basename(_os.path.dirname(_os.path.dirname(save_path)))}/{_os.path.basename(_os.path.dirname(save_path))}/{_os.path.basename(save_path)}")
    return save_path


def _fill_with_ooxml(template_path, type_name, row_data, segments,
                     round_mode, config, channel, step, dk_type,
                     all_row_data=None):
    """Fill using OoxmlWriter (preserves ALL formatting).
    Returns True on success, False on failure."""
    try:
        writer = OoxmlWriter(template_path)

        # Ensure enough sheets
        for _ in range(len(segments) - 1):
            writer.add_sheet_copy(source_sheet_index=0)

        # Rename sheets to short, valid names
        for i in range(len(segments)):
            writer.rename_sheet(i, f"S{i + 1}")

        # Fill each segment
        for seg_idx, seg in enumerate(segments):
            # Dispatch to the right compute function based on type
            if type_name == "工程报验申请表":
                cell_values = compute_application_cell_values(
                    type_name, row_data, seg, seg_idx + 1,
                    all_row_data, channel, step, dk_type
                )
            elif type_name == "喷射混凝土施工记录":
                cell_values = compute_shotcrete_cell_values(
                    type_name, row_data, seg, channel, step, dk_type
                )
            else:
                capacity = round_value(seg.capacity, round_mode)
                mileage_display = _make_mileage_str(
                    channel, step, seg.seg_start, seg.seg_end, dk_type
                )
                cell_values = compute_basic_cell_values(
                    type_name, row_data, mileage_display, capacity, template_path
                )

            if cell_values:
                writer.write_cells(seg_idx, cell_values)

        # Save
        output_path = os.path.join(
            config.output_dir, channel, step, f"{type_name}.xlsx"
        )
        os.makedirs(os.path.dirname(output_path), exist_ok=True)
        save_path = output_path
        counter = 1
        while os.path.exists(save_path):
            base = output_path.replace(".xlsx", "")
            save_path = f"{base}({counter}).xlsx"
            counter += 1

        writer.save(save_path)
        writer.close()

        print(f"    保存: {os.path.basename(os.path.dirname(os.path.dirname(save_path)))}/{os.path.basename(os.path.dirname(save_path))}/{os.path.basename(save_path)}")
        return True
    except Exception as e:
        print(f"    错误: {e}")
        import traceback
        traceback.print_exc()
        return False


def main(config_path="config.yaml"):
    config = Config(config_path)

    # 确保输出目录存在
    os.makedirs(config.output_dir, exist_ok=True)

    # 读取原始表
    print("读取原始表...")
    rows = read_raw_data(config)
    print(f"  共读取 {len(rows)} 行数据（通道+台阶组合）")

    # 读取岩层性质参考表
    geological_df = None
    if os.path.exists(config.geological_ref_path):
        geological_df = pd.read_excel(config.geological_ref_path)
        print("  读取岩层性质参考表完成")

    stats = {"generated": 0, "skipped": 0, "errors": 0}

    # 遍历每行（每个通道+台阶组合）
    for row_idx, raw_row in enumerate(rows):
        channel = raw_row.channel
        step = raw_row.step
        print(f"\n处理 [{channel}][{step}] ...")

        # 过滤适用的检验批类型
        applicable_types = filter_applicable_types(raw_row, config)
        print(f"  适用检验批类型: {len(applicable_types)} 种")

        step_display = get_step_display(step)

        # 准备 all_row_data（用于工程报验申请表扫描）
        all_row_data = []
        for t in applicable_types:
            all_row_data.append({
                "channel": channel,
                "step": step,
                "dk_type": raw_row.dk_type,
                "start_mile": raw_row.start_mile,
                "end_mile": raw_row.end_mile,
                "type_name": t,
            })

        # 对每种检验批类型
        for type_name in applicable_types:
            type_cfg = config.inspection_types.get(type_name, {})
            round_mode = type_cfg.get("round_mode", "none")
            capacity_col = type_cfg.get("capacity_col")

            # 获取容量值
            if capacity_col is None:
                first_cap = 0
                second_cap = 0
            else:
                first_cap = raw_row.raw_values.get(capacity_col, 0)
                second_cap = first_cap

            # 额外字段
            extra_cols = type_cfg.get("extra_cols", {})
            extra_values = {}
            for target_col, src_col in extra_cols.items():
                extra_values[target_col] = raw_row.raw_values.get(src_col, 0)

            # 三档分段计算 — 检查是否有分段规则覆盖
            seg_rules = config.segment_rules.get(type_name, {})
            seg_mode = seg_rules.get("mode", "")
            if seg_mode == "fixed_20m":
                seg_first_len = 20.0
                seg_second_len = 20.0
            elif seg_mode == "reinforce_segment":
                length_col = seg_rules.get("length_col", "")
                reinforce_len = raw_row.raw_values.get(length_col, raw_row.cycle_length)
                seg_first_len = reinforce_len if reinforce_len != 0 else raw_row.cycle_length
                seg_second_len = seg_first_len
            else:
                seg_first_len = raw_row.cycle_length
                seg_second_len = raw_row.cycle_length

            segments = calc_segments(
                start=raw_row.start_mile,
                end=raw_row.end_mile,
                first_len=seg_first_len,
                second_len=seg_second_len,
                first_cap=first_cap,
                second_cap=second_cap,
                start_date=raw_row.start_date,
                end_date=raw_row.end_date,
            )

            # 锚杆检验批容量换算：100根一组，每组3根，不足100按1组
            if type_name == "锚杆检验批质量验收记录":
                orig_cycle = abs(raw_row.cycle_length) if raw_row.cycle_length != 0 else 0.5
                anchors_per_cycle = first_cap
                for seg in segments:
                    seg_len = abs(seg.seg_end - seg.seg_start)
                    if anchors_per_cycle > 0 and orig_cycle > 0:
                        total_anchors = anchors_per_cycle * (seg_len / orig_cycle)
                        groups = int((total_anchors + 99) / 100)  # ceil division
                        if groups < 1:
                            groups = 1
                        seg.capacity = groups * 3
                    else:
                        seg.capacity = 0

            if not segments:
                print(f"  [{type_name}] 无分段，跳过")
                stats["skipped"] += 1
                continue

            print(f"  [{type_name}] 生成 {len(segments)} 张表")

            # 加载模板
            template_path = config.get_template_path(type_name)
            if not os.path.exists(template_path):
                print(f"    警告：模板不存在 {template_path}，跳过")
                stats["skipped"] += 1
                continue

            try:
                # 构建行数据
                row_data = {
                    "channel": channel,
                    "step": step,
                    "step_display": step_display,
                    "dk_type": raw_row.dk_type,
                    "start_mile": raw_row.start_mile,
                    "end_mile": raw_row.end_mile,
                    "project_name": raw_row.project_name,
                    "station": raw_row.station,
                    "subcontractor": raw_row.raw_values.get("W", ""),
                    "rock": raw_row.raw_values.get("Q", ""),
                    "lock_length": raw_row.raw_values.get("P", 0),
                    "anchor_length": raw_row.raw_values.get("N", 0),
                    "start_date": raw_row.start_date,
                    "end_date": raw_row.end_date,
                }

                # 打开模板一次，在一个workbook内处理所有分段
                if type_name in _SIMPLE_OOXML_TYPES:
                    # ---- OoxmlWriter path (preserves all formatting) ----
                    if _fill_with_ooxml(
                        template_path, type_name, row_data, segments,
                        round_mode, config, channel, step, row_data["dk_type"],
                        all_row_data=all_row_data
                    ):
                        stats["generated"] += 1
                    else:
                        stats["errors"] += 1
                else:
                    # ---- Openpyxl path (for complex types) ----
                    template_wb = openpyxl.load_workbook(template_path)

                    # 处理每个分段（共享同一workbook，通过复制Sheet扩充分段）
                    template_wb = fill_template(
                        template_wb,
                        segments=segments,
                        type_name=type_name,
                        config=config,
                        row_data=row_data,
                        all_row_data=all_row_data,
                        geological_sheet=geological_df,
                        images_dir=config.images_dir,
                    )

                    save_path = _save_output(template_wb, channel, step, type_name)
                    template_wb.close()
                    fix_openpyxl_styles(save_path, template_path)
                    stats["generated"] += 1

            except Exception as e:
                print(f"    错误: {e}")
                stats["errors"] += 1
                import traceback
                traceback.print_exc()

    # 后处理
    print(f"\n{'='*60}")
    print(f"生成完成！统计：成功 {stats['generated']}，跳过 {stats['skipped']}，错误 {stats['errors']}")
    print("执行后处理...")
    run_post_process(config)
    print("全部完成！")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="检验批自动化生成工具")
    parser.add_argument("-c", "--config", default="config.yaml",
                        help="配置文件路径 (默认: config.yaml)")
    args = parser.parse_args()

    # 确保在正确的目录运行
    script_dir = os.path.dirname(os.path.abspath(__file__))
    os.chdir(script_dir)

    main(args.config)
