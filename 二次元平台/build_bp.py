#!/usr/bin/env python3
"""
从已生成的章节内容组装BP文档
"""
import sys, io, json
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent.parent))
import bp_generator as bp

def build():
    # 加载项目信息
    info = bp.collect_info_from_file("D:/BP智能体/二次元平台/project_info.json")

    # 加载已生成的章节
    with open("D:/BP智能体/二次元平台/_generated_sections.json", "r", encoding="utf-8") as f:
        sections = json.load(f)

    print(f"已生成 {len(sections)}/{len(bp.BP_SECTIONS)} 个章节")
    for sid, content in sections.items():
        sec_name = next((s['title'] for s in bp.BP_SECTIONS if s['id'] == sid), sid)
        print(f"  ✓ {sec_name}: {len(content)} 字")

    # 创建文档
    from docx import Document
    doc = Document()
    bp.setup_document_styles(doc)
    bp.add_cover_page(doc, info)
    bp.add_toc_page(doc)

    # 联系信息
    p = doc.add_paragraph()
    p.add_run(f"公司/项目：{info['project_name']}\n所在行业：{info['industry']}")
    doc.add_paragraph()

    # 逐章写入
    for section in bp.BP_SECTIONS:
        sid = section["id"]
        label = f"{section['number']}、{section['title']}"
        doc.add_heading(label, level=1)

        content = sections.get(sid, f"（{label}待生成）")
        bp.parse_markdown_to_docx(doc, content)
        doc.add_page_break()

    # 附录
    doc.add_heading("附录", level=1)
    doc.add_paragraph("（可附加详细财务模型、技术文档、合作协议等补充材料）")

    # 保存
    output = "D:/BP智能体/二次元平台/次元社交平台_商业计划书.docx"
    doc.save(output)
    print(f"\n✓ BP已生成: {output}")

    # 统计
    doc2 = Document(output)
    print(f"  段落数: {len(doc2.paragraphs)}")
    print(f"  表格数: {len(doc2.tables)}")
    headings = [p.text for p in doc2.paragraphs if p.style.name == 'Heading 1']
    print(f"  一级标题: {len(headings)}")
    for h in headings:
        print(f"    - {h}")

if __name__ == "__main__":
    build()
