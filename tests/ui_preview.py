# -*- coding: utf-8 -*-
"""渲染核价/活动界面截图，用于开发期视觉检查。"""

import sys
from pathlib import Path

PROJECT_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT_DIR))

from PyQt5.QtWidgets import QApplication  # noqa: E402

from excel_cleaner_app import APP_VERSION, MainWindow  # noqa: E402
from excel_updater import UpdateInfo  # noqa: E402


def render(
    app: QApplication,
    mode: str,
    sample: Path,
    output: Path,
    show_update: bool = False,
) -> None:
    settings = output.parent / "_preview_config.json"
    window = MainWindow(settings_path=settings)
    window.resize(1000, 940)
    window._set_mode(mode)
    if sample.exists():
        window.load_file(sample)
    # 截图只展示界面，不暴露本机真实目录。
    if mode == "nuclear":
        window.output_edit.setText("D:\\输出\\示例价格表_cleaned.xlsx")
    else:
        window.output_edit.setText("D:\\输出")
    if show_update:
        window._on_update_checked(
            UpdateInfo(
                current_version=APP_VERSION,
                version="2.6.1",
                installer_name="ExcelCleaner-v2.6.1-Setup.exe",
                installer_url=(
                    "https://github.com/yunyanyuweiji/excel-cleaner/releases/download/"
                    "v2.6.1/ExcelCleaner-v2.6.1-Setup.exe"
                ),
                sha256="0" * 64,
                size=1,
                notes="修复问题并优化体验",
            )
        )
    window.show()
    app.processEvents()
    output.parent.mkdir(parents=True, exist_ok=True)
    window.grab().save(str(output))
    print(output)
    window.close()
    app.processEvents()
    settings.unlink(missing_ok=True)


def main() -> int:
    app = QApplication(sys.argv)
    render(
        app,
        "nuclear",
        PROJECT_DIR / "sample_data" / "示例价格表.xlsx",
        PROJECT_DIR / "docs" / "ui_preview.png",
    )
    render(
        app,
        "activity",
        PROJECT_DIR / "sample_data" / "示例活动表.xlsx",
        PROJECT_DIR / "docs" / "ui_preview_activity.png",
    )
    render(
        app,
        "nuclear",
        PROJECT_DIR / "sample_data" / "示例价格表.xlsx",
        PROJECT_DIR / "docs" / "ui_preview_update.png",
        show_update=True,
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
