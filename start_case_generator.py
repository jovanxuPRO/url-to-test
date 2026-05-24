"""
URL-to-Test — 网页测试用例自动生成
输入页面URL → Playwright打开分析 → 自动输出测试点和测试用例到Excel
"""
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from case_generator_core import run_generator

CONFIG = {
    'token_file': '.env',
    'test_case_file': 'test_case.xlsx',
    'file_format': 'xlsx',
    'use_cookie': False
}

if __name__ == '__main__':
    print("=" * 50)
    print("  URL-to-Test — 网页测试用例自动生成")
    print("=" * 50)
    print(f"  测试文件: {CONFIG['test_case_file']}")
    print(f"  文件格式: {CONFIG['file_format']}")
    print(f"  Token配置: {CONFIG['token_file']}")
    print("=" * 50)
    run_generator(
        token_file=CONFIG['token_file'],
        test_case_file=CONFIG['test_case_file'],
        file_format=CONFIG['file_format'],
        use_cookie=CONFIG['use_cookie']
    )
