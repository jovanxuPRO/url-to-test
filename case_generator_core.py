"""
核心引擎 — 网页分析 + 测试用例生成
"""
import os
import logging
import requests
from datetime import datetime
from typing import Dict, List, Tuple, Any
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from dotenv import load_dotenv

load_dotenv()

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('case_generator.log', encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)


def read_token() -> str:
    """从 .env 读取登录态Token"""
    token = os.getenv('B_USER_TOKEN', '')
    if not token:
        raise ValueError("B_USER_TOKEN 未配置，请复制 .env.example 为 .env 并填入Token")
    logger.info(f"Token已读取，长度: {len(token)}")
    return token


def read_test_cases(file_path: str, file_format: str = 'xlsx') -> Tuple[List[Dict], Any, Any]:
    """读取测试用例表格"""
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"测试文件不存在: {file_path}")

    wb = load_workbook(file_path)
    ws = wb.active
    logger.info(f"已打开: {file_path}, 工作表: {ws.title}, 行数: {ws.max_row}")

    rows = list(ws.iter_rows(min_row=2, values_only=True))
    cases = []
    for i, row in enumerate(rows):
        if row[1] and str(row[1]).strip().startswith('http'):
            cases.append({
                'row_num': i + 2,
                'id': row[0] if row[0] else f'TC{i + 1:03d}',
                'url': str(row[1]).strip(),
                'module': str(row[2]).strip() if row[2] else '未命名模块',
            })
    logger.info(f"有效URL: {len(cases)} 条")
    return cases, wb, ws


def validate_url(url: str) -> bool:
    """验证URL可访问性"""
    try:
        r = requests.head(url, timeout=10, allow_redirects=True)
        return r.status_code < 500
    except Exception:
        return False


def analyze_page(url: str, token: str, use_cookie: bool) -> Dict:
    """用Playwright打开页面，提取关键信息"""
    from playwright.sync_api import sync_playwright

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context()

        if use_cookie:
            context.add_cookies([{
                'name': 'b_user_token',
                'value': token,
                'domain': '.example.com',
                'path': '/'
            }])

        page = context.new_page()
        if not use_cookie:
            page.set_extra_http_headers({'b_user_token': token})

        page.goto(url, wait_until='networkidle', timeout=30000)
        page.wait_for_timeout(2000)

        result = {
            'title': page.title(),
            'url': page.url,
            'links': [],
            'buttons': [],
            'forms': [],
            'inputs': [],
            'main_sections': []
        }

        # 提取链接
        links = page.locator('a[href]').all()
        for link in links[:20]:
            try:
                text = link.inner_text().strip()
                href = link.get_attribute('href')
                if text and len(text) < 100:
                    result['links'].append({'text': text[:50], 'href': href[:200]})
            except Exception:
                pass

        # 提取按钮
        buttons = page.locator('button, input[type="submit"]').all()
        for btn in buttons[:10]:
            try:
                text = btn.inner_text().strip() or btn.get_attribute('value') or ''
                if text:
                    result['buttons'].append(text[:50])
            except Exception:
                pass

        # 提取表单
        forms = page.locator('form').all()
        for form in forms:
            try:
                inputs_in_form = form.locator('input, select, textarea').all()
                form_info = {
                    'inputs': [inp.get_attribute('name') or inp.get_attribute('placeholder') or 'unknown'
                               for inp in inputs_in_form[:5]]
                }
                result['forms'].append(form_info)
            except Exception:
                pass

        # 提取主要区域标题
        headings = page.locator('h1, h2, h3, h4').all()
        for h in headings[:10]:
            try:
                text = h.inner_text().strip()
                if text and len(text) < 80:
                    result['main_sections'].append(text)
            except Exception:
                pass

        browser.close()
        return result


def generate_test_points(analysis: Dict, module: str) -> Tuple[str, str]:
    """根据页面分析结果生成测试点和测试用例"""
    test_points = []
    test_cases = []

    # 页面加载
    test_points.append(f"页面正常加载，标题显示正确")
    test_cases.append(f"1. 访问页面\n2. 验证页面标题为 [{analysis['title'][:50]}]\n3. 确认页面无报错")

    # 链接验证
    if analysis['links']:
        top_links = analysis['links'][:3]
        links_desc = '、'.join([f'[{l["text"]}]' for l in top_links if l['text']])
        if links_desc:
            test_points.append(f"主要导航链接可正常跳转: {links_desc}")
            test_cases.append(f"1. 依次点击导航链接\n2. 验证每个链接跳转后页面正常加载\n3. 验证跳转后URL正确")

    # 按钮验证
    if analysis['buttons']:
        top_btns = analysis['buttons'][:3]
        test_points.append(f"功能按钮存在且可交互: {'、'.join(top_btns)}")
        test_cases.append(f"1. 定位页面主要操作按钮\n2. 验证按钮可点击\n3. 点击后验证响应正确")

    # 表单验证
    if analysis['forms']:
        test_points.append(f"页面表单可正常提交，共 {len(analysis['forms'])} 个表单")
        for i, form in enumerate(analysis['forms']):
            tc = f"表单{i + 1}:\n"
            for inp in form['inputs'][:3]:
                tc += f"  - 输入字段 [{inp}] 验证正常/异常/边界值\n"
            tc += f"  - 验证表单提交后的响应"
            test_cases.append(tc)

    # 兜底
    if not test_points:
        test_points.append("页面基础功能验证")
        test_cases.append("1. 访问页面\n2. 检查关键元素是否存在\n3. 验证无明显UI异常")

    return '\n'.join(test_points[:5]), '\n\n'.join(test_cases[:5])


def write_result(ws, row_num: int, test_point: str, test_case: str):
    """将结果写入Excel"""
    ws.cell(row=row_num, column=4, value=test_point)
    ws.cell(row=row_num, column=5, value=test_case)


def run_generator(token_file: str = '.env', test_case_file: str = 'test_case.xlsx',
                  file_format: str = 'xlsx', use_cookie: bool = False):
    """主流程"""
    logger.info("=" * 40)
    logger.info(f"开始执行 - {datetime.now()}")
    logger.info("=" * 40)

    token = read_token()
    cases, wb, ws = read_test_cases(test_case_file, file_format)

    total = len(cases)
    success = 0
    for i, case in enumerate(cases, 1):
        logger.info(f"[{i}/{total}] 分析: {case['module']} ({case['url'][:50]}...)")

        if not validate_url(case['url']):
            logger.warning(f"[{i}/{total}] 跳过: URL不可访问")
            continue

        try:
            analysis = analyze_page(case['url'], token, use_cookie)
            test_point, test_case = generate_test_points(analysis, case['module'])
            write_result(ws, case['row_num'], test_point, test_case)
            logger.info(f"[{i}/{total}] ✅ 完成 - 标题: {analysis['title'][:40]}")
            success += 1
        except Exception as e:
            logger.error(f"[{i}/{total}] ❌ 失败: {e}")
            ws.cell(row=case['row_num'], column=4, value=f"分析失败: {str(e)[:100]}")

    output_file = f"output_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    wb.save(output_file)
    logger.info("=" * 40)
    logger.info(f"完成 {success}/{total} | 结果: {output_file}")
    logger.info("=" * 40)
    return success, output_file
