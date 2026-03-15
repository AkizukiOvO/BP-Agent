#!/usr/bin/env python3
"""
BP智能生成器 - 基于AI的商业计划书自动生成工具
根据用户输入的项目信息，自动联网调研 + AI生成完整BP文档（.docx）

使用方式：
  python bp_generator.py

配置说明：
  首次运行会引导配置API，也可直接编辑 bp_config.json
  支持任何兼容OpenAI格式的API（DeepSeek、Claude中转、GPT等）

联网调研：
  自动使用DuckDuckGo搜索（免费，无需API Key）
  可选配置Tavily/Serper等付费搜索API获得更好效果
"""

import json
import os
import sys
import re
import time
import requests
import traceback
from pathlib import Path
from datetime import datetime
from docx import Document
from docx.shared import Pt, Inches, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn

# 联网搜索依赖（DuckDuckGo免费，无需API Key）
try:
    from ddgs import DDGS
    HAS_DDGS = True
except ImportError:
    try:
        from duckduckgo_search import DDGS
        HAS_DDGS = True
    except ImportError:
        HAS_DDGS = False

# ============================================================
# 配置管理
# ============================================================
CONFIG_FILE = Path(__file__).parent / "bp_config.json"

DEFAULT_CONFIG = {
    "api_base_url": "https://api.deepseek.com/v1",
    "api_key": "",
    "model": "deepseek-chat",
    "temperature": 0.7,
    "max_tokens": 4096,
    "search_provider": "duckduckgo",  # duckduckgo / tavily / serper
    "tavily_api_key": "",
    "serper_api_key": "",
    "enable_research": True,  # 是否启用联网调研
}


def load_config():
    if CONFIG_FILE.exists():
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            cfg = json.load(f)
            # 合并默认值
            for k, v in DEFAULT_CONFIG.items():
                cfg.setdefault(k, v)
            return cfg
    return dict(DEFAULT_CONFIG)


def save_config(cfg):
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)


def setup_api():
    """交互式配置API"""
    cfg = load_config()
    print("\n" + "=" * 60)
    print("  API 配置")
    print("=" * 60)
    print("  支持以下API：")
    print("  1. Anthropic Claude（推荐，原生支持）")
    print("  2. DeepSeek    (https://api.deepseek.com/v1)")
    print("  3. OpenAI      (https://api.openai.com/v1)")
    print("  4. Claude中转/其他兼容API")
    print()

    choice = input("  选择API类型 [1/2/3/4]: ").strip()

    if choice == "1":
        cfg["api_base_url"] = "https://api.anthropic.com/v1"
        cfg["api_format"] = "anthropic"
        cfg["model"] = "claude-sonnet-4-20250514"
        print("\n  Anthropic Claude API")
        print("  获取API Key: https://console.anthropic.com/")
        print("  推荐模型: claude-sonnet-4-20250514 (性价比最优)")
        print("  其他可选: claude-opus-4-20250514 (最强)")
    elif choice == "2":
        cfg["api_base_url"] = "https://api.deepseek.com/v1"
        cfg["api_format"] = "openai"
        cfg["model"] = "deepseek-chat"
    elif choice == "3":
        cfg["api_base_url"] = "https://api.openai.com/v1"
        cfg["api_format"] = "openai"
        cfg["model"] = "gpt-4o"
    else:
        cfg["api_format"] = "openai"
        base = input(f"  API地址 [{cfg['api_base_url']}]: ").strip()
        if base:
            cfg["api_base_url"] = base.rstrip("/")
        fmt = input("  API格式 [openai/anthropic]: ").strip()
        if fmt in ("openai", "anthropic"):
            cfg["api_format"] = fmt

    key = input(f"\n  API Key [{'已配置' if cfg['api_key'] else '未配置'}]: ").strip()
    if key:
        cfg["api_key"] = key

    model = input(f"  模型名称 [{cfg['model']}]: ").strip()
    if model:
        cfg["model"] = model

    save_config(cfg)
    print("  ✓ 配置已保存到 bp_config.json\n")
    return cfg


# ============================================================
# LLM 调用
# ============================================================


def call_llm(config, system_prompt, user_prompt, temperature=None):
    """调用LLM API生成内容，支持OpenAI兼容格式和Anthropic原生格式"""
    api_format = config.get("api_format", "openai")  # openai / anthropic

    if api_format == "anthropic":
        return _call_anthropic(config, system_prompt, user_prompt, temperature)
    else:
        return _call_openai_compat(config, system_prompt, user_prompt, temperature)


def _call_anthropic(config, system_prompt, user_prompt, temperature=None):
    """Anthropic Claude API原生调用"""
    url = f"{config['api_base_url']}/messages"
    headers = {
        "Content-Type": "application/json",
        "x-api-key": config["api_key"],
        "anthropic-version": "2023-06-01",
    }
    payload = {
        "model": config["model"],
        "max_tokens": config.get("max_tokens", 4096),
        "system": system_prompt,
        "messages": [
            {"role": "user", "content": user_prompt},
        ],
    }
    if temperature is not None:
        payload["temperature"] = temperature
    elif config.get("temperature"):
        payload["temperature"] = config["temperature"]

    max_retries = 3
    for attempt in range(max_retries):
        try:
            resp = requests.post(url, headers=headers, json=payload, timeout=180)
            resp.raise_for_status()
            data = resp.json()
            # Anthropic返回格式：data.content[0].text
            return data["content"][0]["text"]
        except requests.exceptions.Timeout:
            if attempt < max_retries - 1:
                print(f"  ⏳ 请求超时，重试中 ({attempt + 2}/{max_retries})...")
                time.sleep(3)
            else:
                print("  ✗ 请求超时，跳过此部分")
                return None
        except requests.exceptions.RequestException as e:
            print(f"  ✗ API调用失败: {e}")
            if hasattr(e, "response") and e.response is not None:
                print(f"    响应: {e.response.text[:500]}")
            if attempt < max_retries - 1:
                time.sleep(2)
            else:
                return None
        except (KeyError, IndexError) as e:
            print(f"  ✗ 解析响应失败: {e}")
            return None


def _call_openai_compat(config, system_prompt, user_prompt, temperature=None):
    """OpenAI兼容格式API调用（DeepSeek、GPT、中转等）"""
    url = f"{config['api_base_url']}/chat/completions"
    headers = {
        "Content-Type": "application/json",
        "Authorization": f"Bearer {config['api_key']}",
    }
    payload = {
        "model": config["model"],
        "messages": [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt},
        ],
        "temperature": temperature or config.get("temperature", 0.7),
        "max_tokens": config.get("max_tokens", 4096),
    }

    max_retries = 3
    for attempt in range(max_retries):
        try:
            resp = requests.post(url, headers=headers, json=payload, timeout=120)
            resp.raise_for_status()
            data = resp.json()
            return data["choices"][0]["message"]["content"]
        except requests.exceptions.Timeout:
            if attempt < max_retries - 1:
                print(f"  ⏳ 请求超时，重试中 ({attempt + 2}/{max_retries})...")
                time.sleep(2)
            else:
                print("  ✗ 请求超时，跳过此部分")
                return None
        except requests.exceptions.RequestException as e:
            print(f"  ✗ API调用失败: {e}")
            if hasattr(e, "response") and e.response is not None:
                print(f"    响应: {e.response.text[:500]}")
            return None
        except (KeyError, IndexError) as e:
            print(f"  ✗ 解析响应失败: {e}")
            return None


# ============================================================
# 联网调研引擎
# ============================================================

RESEARCH_CACHE_DIR = Path(__file__).parent / "_research_cache"


def _search_duckduckgo(query, max_results=8):
    """DuckDuckGo搜索（免费，无需API Key）"""
    if not HAS_DDGS:
        return []

    all_results = []

    # 策略1: 中文搜索
    try:
        with DDGS() as ddgs:
            results = list(ddgs.text(query, max_results=max_results, region="cn-zh"))
        all_results.extend(results)
    except Exception:
        pass

    # 策略2: 如果中文结果不足，补充英文搜索
    if len(all_results) < 3:
        try:
            # 如果query含中文，构造英文版
            en_query = query
            with DDGS() as ddgs:
                results = list(ddgs.text(en_query, max_results=max_results, region="wt-wt"))
            all_results.extend(results)
        except Exception:
            pass

    # 去重（按URL）
    seen_urls = set()
    unique = []
    for r in all_results:
        url = r.get("href", r.get("url", ""))
        if url not in seen_urls:
            seen_urls.add(url)
            unique.append(r)

    return [
        {
            "title": r.get("title", ""),
            "snippet": r.get("body", r.get("snippet", "")),
            "url": r.get("href", r.get("url", "")),
        }
        for r in unique[:max_results]
    ]


def _search_tavily(query, api_key, max_results=8):
    """Tavily搜索（需API Key，质量更高）"""
    try:
        resp = requests.post(
            "https://api.tavily.com/search",
            json={
                "api_key": api_key,
                "query": query,
                "max_results": max_results,
                "include_answer": True,
            },
            timeout=30,
        )
        resp.raise_for_status()
        data = resp.json()
        results = []
        if data.get("answer"):
            results.append({"title": "AI摘要", "snippet": data["answer"], "url": ""})
        for r in data.get("results", []):
            results.append({
                "title": r.get("title", ""),
                "snippet": r.get("content", ""),
                "url": r.get("url", ""),
            })
        return results
    except Exception as e:
        print(f"    Tavily搜索出错: {e}")
        return []


def _search_serper(query, api_key, max_results=8):
    """Serper搜索（需API Key，Google结果）"""
    try:
        resp = requests.post(
            "https://google.serper.dev/search",
            headers={"X-API-KEY": api_key, "Content-Type": "application/json"},
            json={"q": query, "num": max_results},
            timeout=30,
        )
        resp.raise_for_status()
        data = resp.json()
        results = []
        if data.get("knowledgeGraph"):
            kg = data["knowledgeGraph"]
            results.append({
                "title": kg.get("title", ""),
                "snippet": kg.get("description", ""),
                "url": kg.get("website", ""),
            })
        for r in data.get("organic", []):
            results.append({
                "title": r.get("title", ""),
                "snippet": r.get("snippet", ""),
                "url": r.get("link", ""),
            })
        return results
    except Exception as e:
        print(f"    Serper搜索出错: {e}")
        return []


def web_search(config, query, max_results=8):
    """统一搜索接口，根据配置选择搜索引擎"""
    provider = config.get("search_provider", "duckduckgo")

    if provider == "tavily" and config.get("tavily_api_key"):
        return _search_tavily(query, config["tavily_api_key"], max_results)
    elif provider == "serper" and config.get("serper_api_key"):
        return _search_serper(query, config["serper_api_key"], max_results)
    else:
        return _search_duckduckgo(query, max_results)


def format_search_results(results):
    """将搜索结果格式化为文本，供LLM参考"""
    if not results:
        return "（未找到相关搜索结果）"
    lines = []
    for i, r in enumerate(results, 1):
        title = r.get("title", "无标题")
        snippet = r.get("snippet", "")
        url = r.get("url", "")
        lines.append(f"[{i}] {title}")
        if snippet:
            lines.append(f"    {snippet}")
        if url:
            lines.append(f"    来源: {url}")
        lines.append("")
    return "\n".join(lines)


# 每个BP章节的调研任务定义
# key = 章节ID, value = 搜索查询生成函数（接收project_info，返回查询列表）
RESEARCH_TASKS = {
    "problem_opportunity": lambda info: [
        f"{info.get('industry', '')} 行业发展趋势 {datetime.now().year}",
        f"{info.get('industry', '')} 市场痛点 用户需求 现状",
        f"{info.get('core_product', '')} 行业现状 竞争格局 {datetime.now().year}",
        f"{info.get('industry', '')} industry trend {datetime.now().year}",
    ],
    "market": lambda info: [
        f"{info.get('industry', '')} 市场规模 CAGR {datetime.now().year}",
        f"{info.get('target_markets', info.get('industry', ''))} market size forecast {datetime.now().year}",
        f"{info.get('industry', '')} 中国市场规模 增速 万亿 亿元",
        f"{info.get('competitors', '')} 融资 月活 MAU 营收 数据",
        f"{info.get('target_markets', info.get('industry', ''))} TAM SAM report",
    ],
    "user_persona": lambda info: [
        f"{info.get('target_users', '')} 用户画像 消费习惯 付费意愿",
        f"{info.get('industry', '')} 用户痛点 需求调研 {datetime.now().year}",
        f"{info.get('target_users', '')} 用户规模 人群特征",
    ],
    "competitive": lambda info: [
        f"{info.get('competitors', '')} 产品对比 优劣势 {datetime.now().year}",
        f"{info.get('competitors', '')} 融资 估值 用户数据 revenue",
        f"{info.get('industry', '')} 竞争格局 主要玩家 {datetime.now().year}",
        f"{info.get('industry', '')} startup competitor landscape",
    ],
    "gtm": lambda info: [
        f"{info.get('industry', '')} 获客策略 增长案例 冷启动",
        f"{info.get('industry', '')} go to market strategy startup",
        f"{info.get('target_users', '')} 获客渠道 用户增长",
    ],
    "financial": lambda info: [
        f"{info.get('industry', '')} 创业公司 单位经济模型 毛利率",
        f"{info.get('industry', '')} 付费率 ARPPU 留存率 benchmark",
        f"{info.get('industry', '')} startup unit economics revenue model",
    ],
    "risks": lambda info: [
        f"{info.get('industry', '')} 政策法规 合规要求 {datetime.now().year}",
        f"{info.get('industry', '')} 创业风险 挑战 失败案例",
        f"{info.get('industry', '')} regulation compliance {datetime.now().year}",
    ],
}


def run_research(config, project_info, section_id):
    """对指定章节执行联网调研，返回格式化的调研结果"""
    if not config.get("enable_research", True):
        return ""

    task_fn = RESEARCH_TASKS.get(section_id)
    if not task_fn:
        return ""

    # 检查缓存
    cache_dir = RESEARCH_CACHE_DIR / project_info.get("project_name", "default")
    cache_file = cache_dir / f"{section_id}.json"
    if cache_file.exists():
        try:
            with open(cache_file, "r", encoding="utf-8") as f:
                cached = json.load(f)
            # 缓存24小时内有效
            if time.time() - cached.get("timestamp", 0) < 86400:
                print(f"    (使用缓存的调研数据)")
                return cached.get("formatted", "")
        except Exception:
            pass

    queries = task_fn(project_info)
    all_results = []

    for q in queries:
        if not q.strip():
            continue
        print(f"    搜索: {q}")
        results = web_search(config, q, max_results=5)
        all_results.extend(results)
        time.sleep(0.5)  # 避免请求过快

    if not all_results:
        return ""

    formatted = format_search_results(all_results)

    # 用LLM提炼调研结果为结构化摘要
    summarize_prompt = f"""以下是关于"{project_info.get('industry', '')} / {project_info.get('project_name', '')}"的网络搜索结果。

请从中提炼出对撰写商业计划书有价值的关键信息，包括：
1. 具体的市场数据（市场规模、增速、CAGR等）和数据来源
2. 竞品/标杆公司的关键指标（用户数、营收、融资等）
3. 行业趋势和关键事件
4. 政策/法规相关信息

要求：
- 只保留有具体数字和来源的信息，删除模糊描述
- 标注每条信息的来源
- 如果搜索结果中有矛盾数据，都保留并标注
- 用简洁的列表格式输出
- 区分"确认的事实"和"预测/估计"

搜索结果：
{formatted}
"""

    summary = call_llm(
        config,
        "你是一位严谨的商业分析师，擅长从杂乱的搜索结果中提炼关键数据。只保留有据可查的信息，不要编造数据。",
        summarize_prompt,
        temperature=0.3,
    )

    result_text = summary if summary else formatted

    # 保存缓存
    try:
        cache_dir.mkdir(parents=True, exist_ok=True)
        with open(cache_file, "w", encoding="utf-8") as f:
            json.dump({
                "timestamp": time.time(),
                "queries": queries,
                "raw_results": all_results,
                "formatted": result_text,
            }, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

    return result_text


def run_full_research(config, project_info):
    """在BP生成前执行全面调研，覆盖所有需要数据的章节"""
    if not config.get("enable_research", True):
        print("\n  联网调研已禁用，将仅使用用户提供的信息生成BP")
        return {}

    if not HAS_DDGS and not config.get("tavily_api_key") and not config.get("serper_api_key"):
        print("\n  警告：未安装搜索库且未配置搜索API，无法联网调研")
        print("  请运行: pip install duckduckgo_search")
        print("  或在bp_config.json中配置tavily_api_key/serper_api_key")
        return {}

    print("\n" + "=" * 60)
    print("  第一阶段：联网深度调研")
    print("=" * 60)
    print(f"  项目: {project_info.get('project_name', '')}")
    print(f"  行业: {project_info.get('industry', '')}")
    print(f"  搜索引擎: {config.get('search_provider', 'duckduckgo')}")
    print()

    research_data = {}
    sections_to_research = list(RESEARCH_TASKS.keys())

    for i, section_id in enumerate(sections_to_research, 1):
        section_name = next(
            (s["title"] for s in BP_SECTIONS if s["id"] == section_id),
            section_id,
        )
        print(f"  [{i}/{len(sections_to_research)}] 调研：{section_name}")

        result = run_research(config, project_info, section_id)
        if result:
            research_data[section_id] = result
            print(f"    ✓ 获取到调研数据 ({len(result)} 字)")
        else:
            print(f"    - 无额外调研数据")

    print(f"\n  调研完成，共获取 {len(research_data)} 个章节的参考数据\n")
    return research_data


# ============================================================
# BP章节定义与Prompt模板
# ============================================================

# 通用风格指令 —— 注入到每个章节的system prompt中
STYLE_GUIDE = """你是一位顶级的商业计划书撰写专家，擅长为初创公司撰写面向投资人的BP。

写作风格要求：
1. 专业、自信、有说服力，像一个经验丰富的创业者在和投资人对话
2. 善用"先说问题/痛点 → 再给解决方案 → 用数据佐证"的论证结构
3. 善用对比和类比让复杂概念一句话说清
4. 语言简洁有力，多用短句，避免冗长学术腔
5. 适度使用修辞手法："不是XXX，而是YYY"、"别人在做X，我们在做Y" 等
6. 关键论点用加粗或独立成段强调
7. 每个观点都要有数据支撑（市场数据、用户数据、竞品数据等）
8. 用分号（；）连接并列要素，用冒号（：）引出解释
9. 中文写作，专业术语保留英文（如GTM、CAGR、ARPPU、MAU等）
10. 不要使用emoji，保持商务专业感

格式要求：
- 用 ## 标记二级标题
- 用 ### 标记三级标题
- 用 - 或数字列表标记要点
- 需要强调的关键句用 **加粗**
- 段落之间空行分隔
- 表格用 | 列1 | 列2 | 格式
"""

# 章节定义：(章节ID, 中文标题, 章节编号, 系统提示, 用户提示模板)
BP_SECTIONS = [
    {
        "id": "summary",
        "title": "摘要",
        "number": "一",
        "system_extra": """
这是BP最重要的部分，投资人可能只看这一页就决定是否继续。
要求：
- 一段话说清"我们是谁、做什么、为谁做、怎么赚钱"
- 分C端/B端/G端（如适用）各一句话说明价值主张
- 突出核心技术壁垒（用1-2句话）
- 说明战略路径（用什么打法切入市场）
- 列出3-4个核心壁垒
- 最后一句用金句收尾，如"我们不做XXX，而是做YYY"
- 总长度控制在500-800字
""",
        "prompt_template": """请为以下项目撰写BP的摘要部分：

项目名称：{project_name}
一句话描述：{one_liner}
解决的问题：{problem}
目标用户：{target_users}
核心产品/技术：{core_product}
商业模式：{business_model}
当前进展：{progress}
团队亮点：{team_highlights}
融资需求：{funding}
""",
    },
    {
        "id": "problem_opportunity",
        "title": "问题与机会",
        "number": "二",
        "system_extra": """
这一章要讲清"为什么这个问题值得解决，为什么现在是最佳时机"。

结构要求：
1. 先讲行业演进历程（3-4个阶段），用生动的比喻，让投资人感受到行业正在发生什么
2. 指出当前市场的关键问题——"能XXX，但不能YYY"
3. 分析现有的2-3条主流路线，各自的优缺点
4. 引出"我们选择的第三条路"——融合前述路线的优势
5. 用"为什么现在是最佳时机？"收束，从技术窗口、需求侧、供给侧三个维度论证
6. 最后说明切入策略

每个论点都要数据支撑，有市场参考案例（如Character.AI月活2000万等）。
总长度800-1200字。
""",
        "prompt_template": """请为以下项目撰写"问题与机会"章节：

项目名称：{project_name}
所在行业/赛道：{industry}
解决的核心问题：{problem}
行业现状和痛点：{industry_pain_points}
现有解决方案的不足：{existing_solutions}
我们的差异化方案：{our_solution}
为什么现在是好时机：{timing}
核心技术/产品：{core_product}
目标用户：{target_users}
""",
    },
    {
        "id": "market",
        "title": "市场与规模",
        "number": "三",
        "system_extra": """
用数据证明"这是一个足够大、增长足够快的市场"。

结构要求：
1. 先给出核心市场概览——我们横跨哪几大市场，叠加空间多大
2. 分3-5个细分市场逐一分析：
   - 每个市场的全球/中国规模、CAGR
   - 标杆产品/公司的数据（月活、营收、融资等）
   - 市场痛点
3. 最后说明"我们的市场切入点"——从哪个细分市场切入，为什么

每个市场数据要标注来源（可以用"据XXX数据"的格式）。
用表格呈现关键数据更清晰。
总长度600-1000字。
""",
        "prompt_template": """请为以下项目撰写"市场与规模"章节：

项目名称：{project_name}
所在行业/赛道：{industry}
目标市场（可多个）：{target_markets}
已知的市场数据：{market_data}
竞品/标杆公司：{competitors}
我们的市场切入点：{market_entry}
""",
    },
    {
        "id": "user_persona",
        "title": "用户与客户画像",
        "number": "四",
        "system_extra": """
让投资人清晰看到"谁会用、谁会买、为什么付费"。

结构要求：
1. 如果有C/B/G多端，分端描述
2. 每类用户/客户包含：
   - 画像（年龄、身份、设备偏好等）
   - 核心需求（1-2句话）
   - 现状痛点（现有方案为什么不行）
   - 我们的价值（我们怎么解决）
   - 使用场景（2-3个具体场景）
   - 付费意愿（愿意为什么付费）
3. C端至少3类用户画像，B/G端各1-2类

风格：每类画像用简洁的标签式写法，避免大段叙述。
总长度800-1200字。
""",
        "prompt_template": """请为以下项目撰写"用户与客户画像"章节：

项目名称：{project_name}
目标用户群体：{target_users}
用户的核心需求：{user_needs}
用户的痛点：{user_pain_points}
我们的产品如何满足需求：{our_solution}
商业模式（谁付费）：{business_model}
产品形态：{product_form}
""",
    },
    {
        "id": "solution_product",
        "title": "解决方案与产品",
        "number": "五",
        "system_extra": """
展示"我们的产品是什么、怎么工作、核心技术壁垒在哪"。

结构要求：
1. 先用一段话概述产品全貌和技术架构
2. 核心技术优势（2-3个，每个配解释，说明为什么是壁垒）
3. 产品矩阵/产品线（按形态或端口分）
4. 关键功能和使用流程
5. 技术路线图（当前 → 近期 → 远期）

重点突出"为什么我们做得到别人做不到"。
用技术语言但确保投资人能看懂。
总长度600-1000字。
""",
        "prompt_template": """请为以下项目撰写"解决方案与产品"章节：

项目名称：{project_name}
核心产品/技术：{core_product}
技术架构概述：{tech_architecture}
核心技术壁垒：{tech_moat}
产品形态和功能：{product_form}
与竞品的技术差异：{tech_diff}
技术路线规划：{tech_roadmap}
""",
    },
    {
        "id": "business_model",
        "title": "商业模式",
        "number": "六",
        "system_extra": """
说清楚"怎么赚钱、赚谁的钱、能赚多少"。

结构要求：
1. 业务定位（一句话说清商业逻辑）
2. 收入来源分类（3-5条线，每条说明：对谁收费、怎么收、定价逻辑）
3. 每条业务线的毛利率测算（如有成本数据）
4. 定价策略（分档/分层设计）
5. 综合毛利率目标

参考案例BP的商业模式写法：
- 平台服务（订阅体系）→ 详细分档
- 增值消费（道具/皮肤）→ 价格带
- API/技术服务 → 按量计费
- IP运营 → 授权/联名/周边
- B/G端项目 → 定制开发+年费

总长度600-1000字。
""",
        "prompt_template": """请为以下项目撰写"商业模式"章节：

项目名称：{project_name}
商业模式概述：{business_model}
收入来源：{revenue_sources}
定价策略：{pricing}
成本结构：{cost_structure}
目标毛利率：{margin_target}
参考竞品的商业模式：{competitor_models}
""",
    },
    {
        "id": "competitive",
        "title": "竞品对比",
        "number": "七",
        "system_extra": """
让投资人看到"我们在竞争格局中的独特位置"。

结构要求：
1. 竞品分类（按路线/类型分2-4类）
2. 每类选1-3个代表性竞品，对比：
   - 产品定位
   - 核心能力（评分：强/中/弱）
   - 商业模式
   - 优势和短板
3. 用竞品对比表格展示（横轴：竞品，纵轴：对比维度）
4. 总结我们的差异化优势（3-4点）

关键：不要贬低竞品，而是客观分析后说明我们的独特价值。
用"他们做X，我们做Y"的结构。
总长度500-800字。
""",
        "prompt_template": """请为以下项目撰写"竞品对比"章节：

项目名称：{project_name}
所在赛道：{industry}
主要竞品：{competitors}
竞品的优势和短板：{competitor_analysis}
我们的差异化：{our_differentiation}
核心技术壁垒：{tech_moat}
""",
    },
    {
        "id": "gtm",
        "title": "GTM与增长策略",
        "number": "八",
        "system_extra": """
说明"怎么获客、怎么增长、增长飞轮是什么"。

结构要求：
1. C端获客策略
   - 渠道矩阵（社媒、KOL、内容营销等）
   - 冷启动方案
   - 裂变/传播机制
2. B/G端获客策略（如适用）
   - 标杆客户策略
   - 渠道合作
3. 增长飞轮
   - 用"A → B → C → D → 回到A"的闭环结构描述
   - 说明每个环节的关键指标
4. 关键里程碑指标（MAU、转化率、留存率等）

参考AARRR模型但不要生搬硬套。
总长度500-800字。
""",
        "prompt_template": """请为以下项目撰写"GTM与增长策略"章节：

项目名称：{project_name}
目标用户：{target_users}
获客渠道：{channels}
冷启动策略：{cold_start}
增长机制：{growth_mechanism}
关键指标目标：{kpi_targets}
现有数据/验证：{validation_data}
""",
    },
    {
        "id": "progress",
        "title": "进展与里程碑",
        "number": "九",
        "system_extra": """
展示"我们已经做了什么、接下来要做什么"。

结构要求：
1. 已完成进展（用时间线列出，每项配结果数据）
2. 近期里程碑（1-3个月内）
3. 中期里程碑（3-6个月）
4. 远期里程碑（6-12个月）

重点突出：已有验证数据（用户数、收入、合作案例等）。
让投资人看到"这不是PPT项目，已经有实际进展"。
总长度400-600字。
""",
        "prompt_template": """请为以下项目撰写"进展与里程碑"章节：

项目名称：{project_name}
当前进展/已完成事项：{progress}
近期计划（1-3个月）：{near_term}
中期计划（3-6个月）：{mid_term}
远期目标（6-12个月）：{long_term}
已有验证数据：{validation_data}
""",
    },
    {
        "id": "financial",
        "title": "财务预测",
        "number": "十",
        "system_extra": """
给出"合理且有说服力的财务模型"。

结构要求：
1. 收入预测（按业务线分，月度或季度）
2. 成本与费用预测
   - 技术成本（服务器、API调用等）
   - 人力成本
   - 运营/营销费用
3. 毛利预测
4. 关键经营指标（盈亏平衡点、单位经济模型等）
5. 关键假设说明

要求：
- 数据要合理、可推导、可自洽
- 增长率不要过于激进（月环比不超过30-50%）
- 标注关键假设（付费率、ARPPU、留存率等）
- 用表格展示月度/季度数据

总长度600-1000字。
""",
        "prompt_template": """请为以下项目撰写"财务预测"章节：

项目名称：{project_name}
商业模式和收入来源：{business_model}
当前收入/用户数据：{current_metrics}
成本结构：{cost_structure}
团队规模和人力成本：{team_cost}
融资金额：{funding}
预期盈亏平衡时间：{breakeven}
关键假设：{assumptions}
""",
    },
    {
        "id": "funding",
        "title": "融资计划",
        "number": "十一",
        "system_extra": """
说清楚"要多少钱、出让多少、钱怎么花"。

结构要求：
1. 本轮融资概况
   - 融资金额
   - 出让股份比例
   - 对应估值
2. 为什么是这个估值？（2-3个理由）
3. 资金用途（用饼图/表格分配）
   - 研发/技术
   - 市场/获客
   - 运营/人力
   - 储备金
4. 资金使用节奏（按季度或关键节点）

总长度400-600字。
""",
        "prompt_template": """请为以下项目撰写"融资计划"章节：

项目名称：{project_name}
融资金额：{funding}
出让比例和估值：{valuation}
资金用途计划：{fund_usage}
当前进展（作为估值依据）：{progress}
预期回报/退出路径：{exit_strategy}
""",
    },
    {
        "id": "risks",
        "title": "风险与对策",
        "number": "十二",
        "system_extra": """
展示"我们清楚风险，并且有应对方案"。

结构要求：
按以下类别各写1-2个风险点+对策：
1. 技术风险
2. 市场与竞争风险
3. 合规与政策风险
4. 商业模式风险
5. 团队与运营风险

每个风险点格式：
- 风险描述（一句话）
- 对策（2-3条具体措施）

语气：坦诚但自信，"我们已经想到了，也准备好了"。
总长度400-600字。
""",
        "prompt_template": """请为以下项目撰写"风险与对策"章节：

项目名称：{project_name}
所在行业：{industry}
核心技术：{core_product}
商业模式：{business_model}
团队情况：{team_highlights}
已知的主要风险：{known_risks}
合规相关要求：{compliance}
""",
    },
    {
        "id": "team",
        "title": "团队介绍",
        "number": "十三",
        "system_extra": """
让投资人相信"这个团队能把事情做成"。

结构要求：
1. 先用"为什么是我们？"开头，2-3句话说明团队的核心竞争力
2. 核心成员介绍（每人3-5行）：
   - 职位/角色
   - 教育背景（学校+专业）
   - 核心经历（与项目最相关的2-3段经历）
   - 在项目中的角色和贡献
3. 如有顾问/外部资源也列出

风格：突出"做过什么"而非"学过什么"，用成果说话。
总长度400-600字。
""",
        "prompt_template": """请为以下项目撰写"团队介绍"章节：

项目名称：{project_name}
团队成员信息：{team_info}
团队的核心优势：{team_highlights}
与项目的匹配度：{team_fit}
""",
    },
]


# ============================================================
# 信息收集
# ============================================================

def collect_info():
    """交互式收集项目信息"""
    print("\n" + "=" * 60)
    print("  BP智能生成器 - 项目信息收集")
    print("=" * 60)
    print("  请回答以下问题，我会为你生成完整的商业计划书")
    print("  提示：回答越详细，生成的BP质量越高")
    print("  输入为空则跳过（使用默认值）")
    print("=" * 60)

    questions = [
        ("project_name", "项目/公司名称", "我的项目", False),
        ("one_liner", "一句话描述你们做什么", "", False),
        ("industry", "所在行业/赛道（如：AI、游戏、SaaS、教育等）", "", False),
        ("problem", "你们解决什么核心问题？（用户/行业的痛点是什么）", "", True),
        ("industry_pain_points", "行业现状和痛点有哪些？", "", True),
        ("existing_solutions", "现有解决方案有哪些？它们的不足是什么？", "", True),
        ("target_users", "目标用户是谁？（年龄、身份、场景等）", "", True),
        ("user_needs", "用户的核心需求是什么？", "", True),
        ("user_pain_points", "用户的具体痛点？（现有方案为什么不能满足）", "", True),
        ("core_product", "核心产品/技术是什么？有什么技术壁垒？", "", True),
        ("tech_architecture", "技术架构概述（如有）", "", True),
        ("tech_moat", "核心技术壁垒（专利、数据、算法等）", "", True),
        ("product_form", "产品形态（App/小程序/SaaS/硬件等）", "", False),
        ("tech_diff", "与竞品的技术差异？", "", True),
        ("tech_roadmap", "技术路线规划（近期/中期/远期）", "", True),
        ("our_solution", "你们的解决方案/差异化优势是什么？", "", True),
        ("business_model", "商业模式（怎么赚钱？订阅/广告/交易/服务等）", "", True),
        ("revenue_sources", "具体收入来源有哪些？", "", True),
        ("pricing", "定价策略（价格带、分档设计等）", "", True),
        ("cost_structure", "成本结构（主要成本项和占比）", "", True),
        ("margin_target", "目标毛利率", "", False),
        ("target_markets", "目标市场（有哪些、规模多大）", "", True),
        ("market_data", "已知的市场数据（规模、增速等，如有）", "", True),
        ("market_entry", "从哪个细分市场切入？为什么？", "", True),
        ("competitors", "主要竞品有哪些？", "", True),
        ("competitor_analysis", "竞品的优势和短板分析", "", True),
        ("competitor_models", "竞品的商业模式参考", "", True),
        ("our_differentiation", "我们的差异化优势（3-4点）", "", True),
        ("channels", "获客渠道有哪些？", "", True),
        ("cold_start", "冷启动策略是什么？", "", True),
        ("growth_mechanism", "增长飞轮/增长机制是什么？", "", True),
        ("kpi_targets", "关键指标目标（MAU、转化率、留存等）", "", True),
        ("timing", "为什么现在是好时机？", "", True),
        ("progress", "当前进展（已完成的事、已有数据）", "", True),
        ("validation_data", "已有验证数据（用户数、收入、合作等）", "", True),
        ("near_term", "近期计划（1-3个月）", "", True),
        ("mid_term", "中期计划（3-6个月）", "", True),
        ("long_term", "远期目标（6-12个月）", "", True),
        ("current_metrics", "当前收入/用户数据（如有）", "", True),
        ("team_cost", "团队规模和人力成本", "", True),
        ("assumptions", "财务预测的关键假设", "", True),
        ("breakeven", "预期多久达到盈亏平衡？", "", False),
        ("funding", "融资金额需求", "", False),
        ("valuation", "出让比例和估值", "", False),
        ("fund_usage", "资金用途计划（研发/市场/运营的分配）", "", True),
        ("exit_strategy", "预期回报/退出路径", "", True),
        ("known_risks", "你认为的主要风险有哪些？", "", True),
        ("compliance", "合规相关要求（如有）", "", True),
        ("team_info", "团队成员信息（每人：姓名、职位、学历、核心经历）", "", True),
        ("team_highlights", "团队的核心竞争力/亮点", "", True),
        ("team_fit", "团队与项目的匹配度说明", "", True),
    ]

    info = {}
    section_labels = {
        "project_name": "\n--- 基本信息 ---",
        "problem": "\n--- 问题与机会 ---",
        "target_users": "\n--- 用户画像 ---",
        "core_product": "\n--- 产品与技术 ---",
        "our_solution": "\n--- 差异化 ---",
        "business_model": "\n--- 商业模式 ---",
        "target_markets": "\n--- 市场 ---",
        "competitors": "\n--- 竞争 ---",
        "channels": "\n--- 增长策略 ---",
        "timing": "\n--- 时机 ---",
        "progress": "\n--- 进展与规划 ---",
        "current_metrics": "\n--- 财务 ---",
        "funding": "\n--- 融资 ---",
        "known_risks": "\n--- 风险 ---",
        "team_info": "\n--- 团队 ---",
    }

    for key, question, default, multiline in questions:
        if key in section_labels:
            print(section_labels[key])

        if multiline:
            print(f"\n  {question}")
            print("  (可多行输入，输入空行结束)")
            lines = []
            while True:
                line = input("  > ")
                if line == "":
                    break
                lines.append(line)
            value = "\n".join(lines) if lines else default
        else:
            value = input(f"\n  {question}: ").strip()
            if not value:
                value = default

        info[key] = value

    return info


def collect_info_from_file(filepath):
    """从JSON文件加载项目信息"""
    with open(filepath, "r", encoding="utf-8") as f:
        return json.load(f)


def save_info(info, filepath=None):
    """保存项目信息到JSON"""
    if filepath is None:
        filepath = Path(__file__).parent / f"{info.get('project_name', 'project')}_info.json"
    with open(filepath, "w", encoding="utf-8") as f:
        json.dump(info, f, ensure_ascii=False, indent=2)
    print(f"  项目信息已保存到: {filepath}")
    return filepath


# ============================================================
# 文档生成
# ============================================================


def setup_document_styles(doc):
    """设置文档样式"""
    # 设置默认字体
    style = doc.styles["Normal"]
    font = style.font
    font.name = "微软雅黑"
    font.size = Pt(11)
    font.color.rgb = RGBColor(0x33, 0x33, 0x33)
    style.element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
    pf = style.paragraph_format
    pf.space_after = Pt(6)
    pf.line_spacing = 1.35

    # Heading 1
    h1 = doc.styles["Heading 1"]
    h1.font.name = "微软雅黑"
    h1.font.size = Pt(22)
    h1.font.bold = True
    h1.font.color.rgb = RGBColor(0x1A, 0x1A, 0x2E)
    h1.element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
    h1.paragraph_format.space_before = Pt(24)
    h1.paragraph_format.space_after = Pt(12)

    # Heading 2
    h2 = doc.styles["Heading 2"]
    h2.font.name = "微软雅黑"
    h2.font.size = Pt(16)
    h2.font.bold = True
    h2.font.color.rgb = RGBColor(0x2C, 0x3E, 0x50)
    h2.element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
    h2.paragraph_format.space_before = Pt(18)
    h2.paragraph_format.space_after = Pt(8)

    # Heading 3
    h3 = doc.styles["Heading 3"]
    h3.font.name = "微软雅黑"
    h3.font.size = Pt(13)
    h3.font.bold = True
    h3.font.color.rgb = RGBColor(0x34, 0x49, 0x5E)
    h3.element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
    h3.paragraph_format.space_before = Pt(12)
    h3.paragraph_format.space_after = Pt(6)


def parse_markdown_to_docx(doc, text, base_heading_level=2):
    """将LLM生成的markdown格式文本转换为docx内容"""
    if not text:
        doc.add_paragraph("（此部分内容生成失败，请手动补充）")
        return

    lines = text.split("\n")
    i = 0
    table_buffer = []
    in_table = False

    while i < len(lines):
        line = lines[i]
        stripped = line.strip()

        # 跳过空行
        if not stripped:
            if in_table and table_buffer:
                _add_table(doc, table_buffer)
                table_buffer = []
                in_table = False
            i += 1
            continue

        # 表格行
        if stripped.startswith("|") and stripped.endswith("|"):
            in_table = True
            # 跳过分隔行
            if re.match(r"^\|[\s\-:|]+\|$", stripped):
                i += 1
                continue
            cells = [c.strip() for c in stripped.split("|")[1:-1]]
            table_buffer.append(cells)
            i += 1
            continue

        # 如果退出表格
        if in_table and table_buffer:
            _add_table(doc, table_buffer)
            table_buffer = []
            in_table = False

        # 标题
        if stripped.startswith("####"):
            text_content = stripped.lstrip("#").strip()
            doc.add_heading(text_content, level=min(base_heading_level + 2, 4))
            i += 1
            continue
        if stripped.startswith("###"):
            text_content = stripped.lstrip("#").strip()
            doc.add_heading(text_content, level=min(base_heading_level + 1, 4))
            i += 1
            continue
        if stripped.startswith("##"):
            text_content = stripped.lstrip("#").strip()
            doc.add_heading(text_content, level=base_heading_level)
            i += 1
            continue

        # 列表项
        list_match = re.match(r"^(\s*)([-•]|\d+[.、])\s+(.+)$", stripped)
        if list_match:
            indent_level = len(line) - len(line.lstrip())
            bullet_char = list_match.group(2)
            content = list_match.group(3)

            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.8 + (indent_level // 2) * 0.4)
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)

            # 数字列表 vs 符号列表
            if re.match(r"\d+[.、]", bullet_char):
                prefix = bullet_char
            else:
                prefix = "• "

            _add_formatted_run(p, prefix + content)
            i += 1
            continue

        # 普通段落
        p = doc.add_paragraph()
        _add_formatted_run(p, stripped)
        i += 1

    # 处理剩余表格
    if in_table and table_buffer:
        _add_table(doc, table_buffer)


def _add_formatted_run(paragraph, text):
    """处理加粗等内联格式"""
    parts = re.split(r"(\*\*[^*]+\*\*)", text)
    for part in parts:
        if part.startswith("**") and part.endswith("**"):
            run = paragraph.add_run(part[2:-2])
            run.bold = True
        else:
            paragraph.add_run(part)


def _add_table(doc, rows):
    """添加表格到文档"""
    if not rows or not rows[0]:
        return

    num_cols = len(rows[0])
    table = doc.add_table(rows=len(rows), cols=num_cols, style="Light Grid Accent 1")

    for i, row_data in enumerate(rows):
        row = table.rows[i]
        for j, cell_text in enumerate(row_data):
            if j < num_cols:
                cell = row.cells[j]
                cell.text = cell_text
                # 首行加粗
                if i == 0:
                    for paragraph in cell.paragraphs:
                        for run in paragraph.runs:
                            run.bold = True

    # 表格后加空行
    doc.add_paragraph()


def add_cover_page(doc, project_info):
    """添加封面页"""
    # 空行让标题居中偏下
    for _ in range(6):
        doc.add_paragraph()

    # 项目名称
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run(project_info.get("project_name", "商业计划书"))
    run.font.size = Pt(36)
    run.bold = True
    run.font.color.rgb = RGBColor(0x1A, 0x1A, 0x2E)

    # 一句话描述
    if project_info.get("one_liner"):
        subtitle = doc.add_paragraph()
        subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = subtitle.add_run(project_info["one_liner"])
        run.font.size = Pt(16)
        run.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

    doc.add_paragraph()
    doc.add_paragraph()

    # 商业计划书标签
    label = doc.add_paragraph()
    label.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = label.add_run("商 业 计 划 书")
    run.font.size = Pt(20)
    run.font.color.rgb = RGBColor(0x2C, 0x3E, 0x50)

    # 分页
    doc.add_page_break()


def add_toc_page(doc):
    """添加目录页占位"""
    doc.add_heading("目录", level=1)
    p = doc.add_paragraph("（请在Word中更新目录：引用 → 更新目录）")
    p.italic = True

    # 插入TOC域代码
    paragraph = doc.add_paragraph()
    run = paragraph.add_run()
    fldChar = run._r.makeelement(qn("w:fldChar"), {qn("w:fldCharType"): "begin"})
    run._r.append(fldChar)

    run2 = paragraph.add_run()
    instrText = run2._r.makeelement(qn("w:instrText"), {})
    instrText.text = ' TOC \\o "1-3" \\h \\z \\u '
    run2._r.append(instrText)

    run3 = paragraph.add_run()
    fldChar2 = run3._r.makeelement(qn("w:fldChar"), {qn("w:fldCharType"): "end"})
    run3._r.append(fldChar2)

    doc.add_page_break()


# ============================================================
# 主流程
# ============================================================


def generate_bp(config, project_info, output_path=None, research_data=None):
    """生成完整BP文档"""
    if output_path is None:
        output_path = Path(__file__).parent / f"{project_info.get('project_name', 'BP')}_商业计划书.docx"
    if research_data is None:
        research_data = {}

    print("\n" + "=" * 60)
    print("  第二阶段：生成商业计划书")
    print("=" * 60)

    # 创建文档
    doc = Document()
    setup_document_styles(doc)

    # 封面
    add_cover_page(doc, project_info)

    # 目录
    add_toc_page(doc)

    # 联系信息页
    contact_info = doc.add_paragraph()
    parts = [
        f"公司/项目：{project_info.get('project_name', '')}",
        f"所在行业：{project_info.get('industry', '')}",
    ]
    contact_info.add_run("\n".join(parts))
    doc.add_paragraph()

    total = len(BP_SECTIONS)
    generated_contents = {}

    # 逐章生成
    for idx, section in enumerate(BP_SECTIONS):
        section_label = f"{section['number']}、{section['title']}"
        print(f"\n  [{idx + 1}/{total}] 正在生成：{section_label}...")

        # 构建prompt
        system_prompt = STYLE_GUIDE + "\n\n" + section["system_extra"]

        # 如果该章节有调研数据，增强system prompt
        if section["id"] in research_data:
            system_prompt += """

重要：以下提供了通过联网搜索获得的真实市场数据和行业信息。
请优先使用这些真实数据，而非凭空编造数据。
引用数据时请标注来源（如"据Grand View Research数据"）。
如果搜索数据与用户提供的信息有冲突，以用户提供的为准，但可以用搜索数据补充。
"""

        # 填充用户prompt模板
        user_prompt = section["prompt_template"]
        for key, value in project_info.items():
            placeholder = "{" + key + "}"
            if placeholder in user_prompt:
                user_prompt = user_prompt.replace(placeholder, value or "（未提供）")

        # 注入调研数据
        if section["id"] in research_data:
            user_prompt += f"""

---
以下是联网调研获得的真实参考数据（请基于这些真实数据撰写，标注来源）：

{research_data[section['id']]}
"""

        # 如果有前面章节的内容，提供上下文
        if generated_contents:
            context = "\n\n---\n已生成的前序章节摘要（保持连贯性）：\n"
            for prev_id, prev_content in list(generated_contents.items())[-3:]:
                # 只取前200字作为上下文
                summary = prev_content[:200] + "..." if len(prev_content) > 200 else prev_content
                context += f"\n[{prev_id}]: {summary}\n"
            user_prompt += context

        # 调用LLM
        content = call_llm(config, system_prompt, user_prompt)

        if content:
            generated_contents[section["id"]] = content
            has_research = " [含调研数据]" if section["id"] in research_data else ""
            print(f"  ✓ {section_label} 生成完成 ({len(content)} 字){has_research}")
        else:
            content = f"（{section_label}内容生成失败，请手动补充）"
            print(f"  ✗ {section_label} 生成失败")

        # 写入文档
        doc.add_heading(f"{section['number']}、{section['title']}", level=1)
        parse_markdown_to_docx(doc, content)
        doc.add_page_break()

    # 附录
    doc.add_heading("附录", level=1)
    doc.add_paragraph("（可附加详细财务模型、技术文档、合作协议等补充材料）")

    # 保存
    doc.save(str(output_path))
    print(f"\n{'=' * 60}")
    print(f"  ✓ 商业计划书已生成：{output_path}")
    print(f"{'=' * 60}")

    return output_path


# ============================================================
# 快速生成模式（从简要信息自动扩展）
# ============================================================


def quick_generate(config, brief_info):
    """
    快速模式：只需提供少量核心信息，AI自动扩展补全所有细节。
    brief_info 只需包含：project_name, one_liner, industry, problem, core_product, business_model, team_info, funding
    """
    print("\n  正在用AI扩展项目信息...")

    expand_prompt = f"""基于以下项目简要信息，请为每个字段生成合理的详细内容，用于撰写商业计划书。
请以JSON格式返回，确保所有字段都有值。

项目简要信息：
{json.dumps(brief_info, ensure_ascii=False, indent=2)}

需要补全的字段（如果上面已提供则保留原值，未提供则生成合理内容）：
- industry_pain_points: 行业现状和痛点
- existing_solutions: 现有解决方案及不足
- target_users: 目标用户画像
- user_needs: 用户核心需求
- user_pain_points: 用户痛点
- tech_architecture: 技术架构概述
- tech_moat: 技术壁垒
- product_form: 产品形态
- tech_diff: 与竞品技术差异
- tech_roadmap: 技术路线
- our_solution: 差异化方案
- revenue_sources: 收入来源
- pricing: 定价策略
- cost_structure: 成本结构
- margin_target: 目标毛利率
- target_markets: 目标市场
- market_data: 市场数据
- market_entry: 市场切入点
- competitors: 主要竞品
- competitor_analysis: 竞品分析
- competitor_models: 竞品商业模式
- our_differentiation: 差异化优势
- channels: 获客渠道
- cold_start: 冷启动策略
- growth_mechanism: 增长机制
- kpi_targets: 关键指标目标
- timing: 为什么现在
- progress: 当前进展
- validation_data: 验证数据
- near_term: 近期计划
- mid_term: 中期计划
- long_term: 远期目标
- current_metrics: 当前数据
- team_cost: 团队成本
- assumptions: 关键假设
- breakeven: 盈亏平衡时间
- valuation: 估值信息
- fund_usage: 资金用途
- exit_strategy: 退出路径
- known_risks: 主要风险
- compliance: 合规要求
- team_highlights: 团队亮点
- team_fit: 团队匹配度

请直接返回JSON，不要有其他文字。JSON的key要和上面的字段名完全一致。
"""

    system = "你是一位经验丰富的创业顾问和商业分析师。请根据提供的项目简要信息，推导并补全所有商业计划书需要的详细信息。确保内容合理、专业、自洽。直接返回纯JSON，不要包含markdown代码块标记。"

    result = call_llm(config, system, expand_prompt, temperature=0.6)

    if result:
        # 清理可能的markdown代码块
        result = result.strip()
        if result.startswith("```"):
            result = re.sub(r"^```(?:json)?\n?", "", result)
            result = re.sub(r"\n?```$", "", result)

        try:
            expanded = json.loads(result)
            # 合并：用户提供的优先
            for k, v in brief_info.items():
                if v:
                    expanded[k] = v
            print("  ✓ 信息扩展完成")
            return expanded
        except json.JSONDecodeError:
            print("  ✗ AI返回格式解析失败，使用原始信息")

    return brief_info


# ============================================================
# 入口
# ============================================================


def main():
    print("\n" + "=" * 60)
    print("  BP智能生成器 v2.0")
    print("  联网调研 + AI生成 商业计划书")
    print("=" * 60)

    # 加载/配置API
    config = load_config()
    if not config.get("api_key"):
        print("\n  首次使用，请先配置API...")
        config = setup_api()

    # 选择模式
    print("\n  请选择模式：")
    print("  1. 完整模式 - 交互式回答所有问题（最佳质量）")
    print("  2. 快速模式 - 只答核心问题，AI联网调研+自动补全（推荐）")
    print("  3. 文件导入 - 从JSON文件导入项目信息")
    print("  4. 重新配置API")
    print("  5. 配置搜索引擎")
    print()

    choice = input("  请选择 [1/2/3/4/5]: ").strip()

    if choice == "4":
        config = setup_api()
        return main()

    if choice == "5":
        config = setup_search(config)
        return main()

    if choice == "3":
        filepath = input("  JSON文件路径: ").strip().strip('"')
        if not Path(filepath).exists():
            print(f"  ✗ 文件不存在: {filepath}")
            return
        project_info = collect_info_from_file(filepath)

    elif choice == "2":
        print("\n--- 快速模式：请回答以下核心问题 ---\n")
        brief = {}
        quick_questions = [
            ("project_name", "项目名称"),
            ("one_liner", "一句话描述（做什么）"),
            ("industry", "所在行业/赛道"),
            ("problem", "解决什么核心问题"),
            ("core_product", "核心产品/技术"),
            ("business_model", "怎么赚钱"),
            ("target_users", "目标用户是谁"),
            ("funding", "融资金额需求"),
            ("team_info", "团队成员简介（姓名+职位+一句话背景，多人用分号隔开）"),
        ]
        for key, q in quick_questions:
            brief[key] = input(f"  {q}: ").strip()

        project_info = quick_generate(config, brief)

    else:
        project_info = collect_info()

    # 保存项目信息
    save_info(project_info)

    # 确认生成
    print(f"\n  项目：{project_info.get('project_name', '未命名')}")
    print(f"  行业：{project_info.get('industry', '未指定')}")
    print(f"  联网调研：{'开启' if config.get('enable_research', True) else '关闭'}")

    confirm = input("  确认开始生成BP？[Y/n]: ").strip().lower()
    if confirm == "n":
        print("  已取消")
        return

    # 阶段一：联网调研
    research_data = run_full_research(config, project_info)

    # 阶段二：生成BP
    output_path = generate_bp(config, project_info, research_data=research_data)

    print(f"\n  完成！请用Word打开文件进行最终调整：")
    print(f"  {output_path}")
    print(f"\n  建议：")
    print(f"  1. 在Word中更新目录（引用 → 更新目录）")
    print(f"  2. 核查标注了来源的市场数据是否准确")
    print(f"  3. 添加图表、截图等视觉素材")
    print(f"  4. 根据投资人偏好微调措辞")
    if research_data:
        cache_dir = RESEARCH_CACHE_DIR / project_info.get("project_name", "default")
        print(f"\n  调研数据已缓存至: {cache_dir}")
        print(f"  24小时内重新生成将复用缓存，无需重新搜索\n")


def setup_search(config):
    """配置搜索引擎"""
    print("\n" + "=" * 60)
    print("  搜索引擎配置")
    print("=" * 60)
    print("  可选搜索引擎：")
    print("  1. DuckDuckGo  (免费，无需API Key，默认)")
    print("  2. Tavily      (质量更高，需API Key，https://tavily.com)")
    print("  3. Serper      (Google结果，需API Key，https://serper.dev)")
    print("  0. 关闭联网调研")
    print()

    choice = input("  选择搜索引擎 [1/2/3/0]: ").strip()

    if choice == "0":
        config["enable_research"] = False
        print("  ✓ 联网调研已关闭")
    elif choice == "2":
        config["search_provider"] = "tavily"
        config["enable_research"] = True
        key = input("  Tavily API Key: ").strip()
        if key:
            config["tavily_api_key"] = key
    elif choice == "3":
        config["search_provider"] = "serper"
        config["enable_research"] = True
        key = input("  Serper API Key: ").strip()
        if key:
            config["serper_api_key"] = key
    else:
        config["search_provider"] = "duckduckgo"
        config["enable_research"] = True
        print("  ✓ 使用DuckDuckGo（免费）")

    save_config(config)
    print("  ✓ 搜索配置已保存\n")
    return config


if __name__ == "__main__":
    main()
