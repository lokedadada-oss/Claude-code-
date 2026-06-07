"""配置读取模块"""
import os
import yaml
from datetime import datetime


class Config:
    def __init__(self, config_path="config.yaml"):
        base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        config_path = os.path.join(base_dir, config_path)

        with open(config_path, "r", encoding="utf-8") as f:
            data = yaml.safe_load(f)

        # 解析路径（相对于项目根目录）
        paths = data["paths"]
        self.base_dir = base_dir
        self.raw_data_path = os.path.join(base_dir, paths["raw_data"])
        self.templates_dir = os.path.join(base_dir, paths["templates_dir"])
        self.geological_ref_path = os.path.join(base_dir, paths["geological_ref"])
        self.images_dir = os.path.join(base_dir, paths["images_dir"])
        self.output_dir = os.path.join(base_dir, paths["output_dir"])

        # 原始表列映射: {列字母: 字段名}
        self.raw_columns = data["raw_columns"]
        # 反向映射: {字段名: 列字母}
        self.field_to_col = {v: k for k, v in self.raw_columns.items()}

        # 检验批类型配置
        self.inspection_types = data["inspection_types"]

        # 分段规则配置
        self.segment_rules = data.get("segment_rules", {})

        # 后处理配置
        pp = data.get("post_process", {})
        self.post_process_enabled = pp.get("enabled", True)
        self.pp_date_threshold = datetime.strptime(
            pp.get("date_threshold", "2021-12-23"), "%Y-%m-%d"
        )
        self.pp_new_person = pp.get("new_person", "程涛")
        self.pp_old_subcontractor = pp.get("old_subcontractor", "/")
        self.pp_new_subcontractor = pp.get("new_subcontractor", "/")
        self.pp_reference_file = pp.get("reference_file", "喷射混凝土施工记录")

    def get_template_path(self, template_name):
        return os.path.join(self.templates_dir, f"{template_name}.xlsx")
