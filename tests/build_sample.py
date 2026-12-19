# -*- coding: utf-8 -*-
"""生成可直接导入界面的示例工作簿 sample_data/示例价格表.xlsx。"""

from __future__ import annotations

import sys
from pathlib import Path

PROJECT_DIR = Path(__file__).resolve().parents[1]
if str(PROJECT_DIR) not in sys.path:
    sys.path.insert(0, str(PROJECT_DIR))

try:
    from tests.workbook_factory import build_activity_workbook, build_template_workbook
except ModuleNotFoundError:  # 直接以脚本方式运行本文件时
    from workbook_factory import build_activity_workbook, build_template_workbook  # type: ignore


SAMPLE_ROWS = [
    # SKU、当前基础价、推荐基础价、动作列原值；覆盖删除规则、Accept 补齐和异常价格
    {"sku": "SKU-001", "variation": "black/M", "i": 3.73, "j": 2.99, "l": None},
    {"sku": "SKU-002", "variation": "black/XL", "i": 4.20, "j": 3.20, "l": None},
    {"sku": "SKU-003", "variation": "black/L", "i": 3.18, "j": 3.18, "l": None},
    {"sku": "SKU-004", "variation": "white/M", "i": 11.00, "j": 3.10, "l": None},
    {"sku": "SKU-005", "variation": "white/L", "i": 11.00, "j": 3.10, "l": "Reject"},
    {"sku": "SKU-006", "variation": "black/S", "i": 11.00, "j": 3.20, "l": None},
    {"sku": "SKU-007", "variation": "black/M", "i": "N/A", "j": 3.10, "l": None},
    {"sku": "SKU-008", "variation": "black/L", "i": "11.00", "j": "3.19", "l": None},
    {"sku": "SKU-009", "variation": "grey/M", "i": 11.00, "j": 3.00, "l": None},
    {"sku": "SKU-010", "variation": "grey/L", "i": 11.00, "j": 3.19, "l": None},
    {"sku": "SKU-011", "variation": "blue/XL", "i": 3.73, "j": 5.82, "l": "Accept"},
    {"sku": "SKU-012", "variation": "blue/M", "i": "￥11.00", "j": 3.15, "l": None},
    {"sku": "SKU-013", "variation": "black/XXL", "i": 3.00, "j": 3.199999, "l": None},
    {"sku": "SKU-014", "variation": "white/S", "i": 11.005, "j": 3.15, "l": None},
    {"sku": "SKU-015", "variation": "white/M", "i": 11, "j": 3.10, "l": " "},
]


def main() -> int:
    sample_dir = PROJECT_DIR / "sample_data"
    output = sample_dir / "示例价格表.xlsx"
    build_template_workbook(output, SAMPLE_ROWS)
    print(output)
    activity_output = sample_dir / "示例活动表.xlsx"
    build_activity_workbook(activity_output)
    print(activity_output)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
