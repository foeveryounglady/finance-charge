# -*- coding: utf-8 -*-
"""测试公用：加载当前版本主程序（按版本命名的文件含小数点，不能直接 import_module）。"""
import importlib.util
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
APP_FILE = os.path.join(ROOT, '财务费用分析_0.4.py')


def load_app(path=None):
    path = path or APP_FILE
    mod_name = os.path.splitext(os.path.basename(path))[0].replace('.', '_')
    spec = importlib.util.spec_from_file_location(mod_name, path)
    mod = importlib.util.module_from_spec(spec)
    sys.modules[mod_name] = mod
    spec.loader.exec_module(mod)
    return mod
