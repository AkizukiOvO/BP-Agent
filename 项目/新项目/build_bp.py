"""从生成的章节JSON组装完整BP文档"""
import sys, io, json
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
sys.path.insert(0, "D:/BP智能体")
from bp_generator import (
    Document, setup_document_styles, add_cover_page,
    add_toc_page, parse_markdown_to_docx, BP_SECTIONS
)

sections_file = "D:/BP智能体/项目/新项目/_generated_sections.json"
output_file = "D:/BP智能体/项目/新项目/娜迦智能体_AI原生二游_商业计划书.docx"

with open(sections_file, "r", encoding="utf-8") as f:
    sections = json.load(f)

project_info = {
    "project_name": "娜迦智能体",
    "one_liner": "AI原生二游——让你抽到的角色，真的「活」过来",
    "industry": "AI游戏 / 二次元",
}

doc = Document()
setup_document_styles(doc)
add_cover_page(doc, project_info)
add_toc_page(doc)

# 联系信息
contact = doc.add_paragraph()
contact.add_run("公司：暂无｜项目：娜迦智能体\n业务邮箱：\n对接方式（微信号）：\n所在地：")
doc.add_paragraph()

# 按BP_SECTIONS顺序生成
count = 0
for sec in BP_SECTIONS:
    sid = sec["id"]
    content = sections.get(sid, "")
    if not content:
        continue
    heading = f"{sec['number']}、{sec['title']}"
    doc.add_heading(heading, level=1)
    parse_markdown_to_docx(doc, content)
    doc.add_page_break()
    count += 1
    print(f"  ✓ {heading}: {len(content)} 字")

# 附录
doc.add_heading("附录", level=1)
doc.add_paragraph("（可附加产品Demo截图、IP形象展示、技术架构图等补充材料）")

doc.save(output_file)

# 统计
paras = len(doc.paragraphs)
tables = len(doc.tables)
total_chars = sum(len(p.text) for p in doc.paragraphs)
total_chars += sum(len(c.text) for t in doc.tables for r in t.rows for c in r.cells)
h1 = sum(1 for p in doc.paragraphs if p.style.name == 'Heading 1')

print(f"\n  已生成 {count}/13 个章节")
print(f"  ✓ BP已生成: {output_file}")
print(f"    段落数: {paras}")
print(f"    表格数: {tables}")
print(f"    总字数: {total_chars:,}")
print(f"    一级标题: {h1}")
