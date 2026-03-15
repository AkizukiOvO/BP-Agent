#!/usr/bin/env python3
"""
端到端测试：用实际数据跑通BP生成全流程
测试项目：次元社交平台
"""
import sys
import io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8')

import json
import time
from pathlib import Path

# 导入BP生成器
import bp_generator as bp

def main():
    print("=" * 60)
    print("  端到端测试：次元社交平台 BP生成")
    print("=" * 60)

    # 1. 加载项目信息
    print("\n[1/4] 加载项目信息...")
    info_path = Path("D:/BP智能体/二次元平台/project_info.json")
    project_info = bp.collect_info_from_file(str(info_path))
    print(f"  项目: {project_info['project_name']}")
    print(f"  行业: {project_info['industry']}")
    print(f"  字段数: {len(project_info)}")
    filled = sum(1 for v in project_info.values() if v and v.strip())
    print(f"  已填字段: {filled}/{len(project_info)}")

    # 2. 加载API配置
    print("\n[2/4] 加载API配置...")
    config = bp.load_config()
    if not config.get("api_key"):
        print("  ✗ 未配置API Key，请先运行 python bp_generator.py 配置API")
        print("  或手动编辑 bp_config.json")
        return False
    print(f"  API: {config['api_base_url']}")
    print(f"  模型: {config['model']}")
    print(f"  搜索: {config.get('search_provider', 'duckduckgo')}")
    print(f"  调研: {'开启' if config.get('enable_research', True) else '关闭'}")

    # 3. 执行联网调研
    print("\n[3/4] 联网深度调研...")
    t0 = time.time()
    research_data = bp.run_full_research(config, project_info)
    t_research = time.time() - t0
    print(f"  调研耗时: {t_research:.1f}秒")
    print(f"  获取数据: {len(research_data)} 个章节")
    for sid, data in research_data.items():
        sec_name = next((s['title'] for s in bp.BP_SECTIONS if s['id'] == sid), sid)
        print(f"    {sec_name}: {len(data)} 字")

    # 4. 生成BP文档
    print("\n[4/4] 生成BP文档...")
    output_path = Path("D:/BP智能体/二次元平台/次元社交平台_商业计划书.docx")
    t0 = time.time()
    result_path = bp.generate_bp(config, project_info, output_path=output_path, research_data=research_data)
    t_generate = time.time() - t0
    print(f"  生成耗时: {t_generate:.1f}秒")

    # 5. 验证输出
    print("\n" + "=" * 60)
    print("  测试结果")
    print("=" * 60)
    if Path(result_path).exists():
        size = Path(result_path).stat().st_size
        print(f"  ✓ 文件生成成功: {result_path}")
        print(f"  ✓ 文件大小: {size/1024:.1f} KB")

        # 验证文档内容
        from docx import Document
        doc = Document(str(result_path))
        para_count = len(doc.paragraphs)
        table_count = len(doc.tables)
        heading_count = sum(1 for p in doc.paragraphs if p.style.name.startswith('Heading'))
        print(f"  ✓ 段落数: {para_count}")
        print(f"  ✓ 表格数: {table_count}")
        print(f"  ✓ 标题数: {heading_count}")

        # 检查各章节是否都有内容
        headings = [p.text for p in doc.paragraphs if p.style.name == 'Heading 1']
        print(f"  ✓ 一级标题: {len(headings)}")
        for h in headings:
            print(f"    - {h}")

        print(f"\n  总耗时: {t_research + t_generate:.1f}秒")
        print(f"  调研: {t_research:.1f}秒 | 生成: {t_generate:.1f}秒")
        print(f"\n  ✓ 端到端测试通过！")
        return True
    else:
        print(f"  ✗ 文件未生成")
        return False


if __name__ == "__main__":
    success = main()
    sys.exit(0 if success else 1)
