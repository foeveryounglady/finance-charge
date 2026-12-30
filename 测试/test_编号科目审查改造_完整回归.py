# -*- coding: utf-8 -*-
"""复用既有完整回归场景（测试文件统一放在 测试/；主程序统一加载 财务费用分析_0.4.py）。"""
import os
import sys
import unittest

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

import test_generate as legacy


def load_tests(loader, tests, pattern):
    return loader.loadTestsFromModule(legacy)


if __name__ == '__main__':
    unittest.main(verbosity=2)
