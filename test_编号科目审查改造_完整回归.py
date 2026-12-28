# -*- coding: utf-8 -*-
"""复用既有完整回归场景，但将被测模块切换为编号科目审查改造副本。"""
import importlib
import unittest

import test_generate as legacy

legacy.app = importlib.import_module('财务费用分析_编号科目审查改造')


def load_tests(loader, tests, pattern):
    return loader.loadTestsFromModule(legacy)


if __name__ == '__main__':
    unittest.main(verbosity=2)
