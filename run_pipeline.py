# -*- coding: utf-8 -*-
"""ASCII 名字的入口，专治「中文文件名在 cmd / 黑框里被转码搞坏」。

用法和 流水线.py 完全一样，只是把文件名换成 ASCII：
    python run_pipeline.py demo --stage s4          # 自带示例科目，0 元
    python run_pipeline.py demo --stage all --yes   # 全流程，约 0.02 元
    python run_pipeline.py 我的科目 --stage all --yes

脚本本体只有一个：同目录的 流水线.py。这里只是把它加载进来跑一遍 main()。
"""
import importlib.util
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
CORE = os.path.join(HERE, "流水线.py")


def _load():
    spec = importlib.util.spec_from_file_location("liushuixian_core", CORE)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)          # 只执行模块级定义，不会跑 main()
    return mod


if __name__ == "__main__":
    if not os.path.exists(CORE):
        sys.exit("找不到 %s —— 这个入口必须和 流水线.py 放在同一个文件夹里" % CORE)
    sys.exit(_load().main())
