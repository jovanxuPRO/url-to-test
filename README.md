# URL-to-Test — 网页测试用例自动生成

![Python](https://img.shields.io/badge/Python-3.10+-blue)
![Playwright](https://img.shields.io/badge/Playwright-latest-green)

输入页面 URL，Playwright 自动打开并分析页面结构，生成测试点和测试用例，写入 Excel。

## 为什么做

日常测试中，对一个新页面写测试用例需要手动浏览、记录功能点、梳理测试路径，重复且耗时。这个工具把"打开页面→分析结构→生成用例"这个流程自动化了——不是替代人工判断，而是把机械重复的部分交给工具，让人专注于真正需要思考的测试策略。

## 快速开始

```bash
# 安装依赖
pip install -r requirements.txt && playwright install chromium

# 配置Token（如目标页面需要登录态）
cp .env.example .env
# 编辑 .env 填入 B_USER_TOKEN

# 准备测试数据
# 在 test_case.xlsx 中填写要分析的URL列表（列: ID, URL, 页面模块）

# 运行
python start_case_generator.py
```

## 输入输出

输入 — `test_case.xlsx`：

| ID | URL | 页面模块 |
|----|-----|---------|
| TC001 | https://example.com/page1 | 首页 |
| TC002 | https://example.com/page2 | 设置页 |

输出 — 自动填充"测试点"和"测试用例"列：

| 测试点 | 测试用例 |
|--------|---------|
| 页面正常加载，标题显示正确 | 1. 访问页面 2. 验证标题 3. 确认无报错 |
| 主要导航链接可正常跳转 | 1. 依次点击 2. 验证跳转 3. 确认URL |

## 工作流程

```
读取 test_case.xlsx → 逐行取URL → Playwright打开页面
    → 提取链接/按钮/表单/标题
    → 根据页面结构生成测试点
    → 生成对应的测试步骤
    → 写回Excel
```

## 技术栈

Python, Playwright, openpyxl, python-dotenv

## 配置说明

| 配置 | 说明 |
|------|------|
| `B_USER_TOKEN` | 目标网站的登录Token（.env中配置） |
| `use_cookie` | True=用Cookie传递Token，False=用Header |
| `file_format` | xlsx 或 csv |

## License

MIT
