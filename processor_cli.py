#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
轻量命令行入口，用于与 PyInstaller 打包后的 GUI 配套。
避免在 GUI 中直接调用 python 解释器。

提供 --check <mode> 快速环境检查路径：
  processor_cli --check documents|emails
"""

import sys
from typing import Optional

from main_processor import main, check_system_requirements


def run_check(mode: Optional[str]) -> int:
    if not mode:
        print("使用方法: processor_cli --check documents|emails")
        return 2
    ok = check_system_requirements(mode)
    return 0 if ok else 1


if __name__ == "__main__":
    # 支持快速环境检查
    if len(sys.argv) >= 2 and sys.argv[1] == "--check":
        sys.exit(run_check(sys.argv[2] if len(sys.argv) >= 3 else None))
    # 其余参数透传给 main_processor.main()
    main()


