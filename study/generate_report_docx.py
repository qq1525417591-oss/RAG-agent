"""
将 kluft-rag-debug-report.md 转换为 Word 文档
"""

from docx import Document
from docx.shared import Pt, Inches, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
import re

doc = Document()

# ── 全局样式 ──────────────────────────────────────────────
style = doc.styles['Normal']
font = style.font
font.name = '微软雅黑'
font.size = Pt(11)
font.color.rgb = RGBColor(0x33, 0x33, 0x33)
style.paragraph_format.line_spacing = 1.5
style.paragraph_format.space_after = Pt(6)
# 设置中文字体
style.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

# 标题样式
for level in range(1, 4):
    heading_style = doc.styles[f'Heading {level}']
    heading_style.font.name = '微软雅黑'
    heading_style.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    heading_style.font.color.rgb = RGBColor(0x1a, 0x1a, 0x2e)
    heading_style.font.bold = True
    if level == 1:
        heading_style.font.size = Pt(22)
        heading_style.paragraph_format.space_before = Pt(24)
        heading_style.paragraph_format.space_after = Pt(12)
    elif level == 2:
        heading_style.font.size = Pt(16)
        heading_style.paragraph_format.space_before = Pt(18)
        heading_style.paragraph_format.space_after = Pt(8)
    else:
        heading_style.font.size = Pt(13)
        heading_style.paragraph_format.space_before = Pt(12)
        heading_style.paragraph_format.space_after = Pt(6)

# ── 辅助函数 ──────────────────────────────────────────────

def add_code_block(text: str):
    """添加代码块（灰色背景段落）"""
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(1)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run(text)
    run.font.name = 'Consolas'
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(0xd4, 0xd4, 0xd4)
    # 背景色通过 shading 设置
    from docx.oxml import OxmlElement
    shading = OxmlElement('w:shd')
    shading.set(qn('w:val'), 'clear')
    shading.set(qn('w:color'), 'auto')
    shading.set(qn('w:fill'), '1e1e1e')
    run.element.rPr.append(shading)
    p_format = p.paragraph_format
    pBg = OxmlElement('w:shd')
    pBg.set(qn('w:val'), 'clear')
    pBg.set(qn('w:fill'), '1e1e1e')
    p_format.element.pPr.append(pBg)

def add_table_from_data(headers, rows):
    """添加格式化表格"""
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = 'Light Grid Accent 1'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    # 表头
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = h
        for paragraph in cell.paragraphs:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in paragraph.runs:
                run.font.bold = True
                run.font.size = Pt(10)
                run.font.name = '微软雅黑'
                run.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    # 数据行
    for r_idx, row in enumerate(rows):
        for c_idx, val in enumerate(row):
            cell = table.rows[r_idx + 1].cells[c_idx]
            cell.text = str(val)
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.font.size = Pt(10)
                    run.font.name = '微软雅黑'
                    run.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    doc.add_paragraph()  # 表后空行

def add_bold_text(paragraph, bold_part, normal_part):
    run_b = paragraph.add_run(bold_part)
    run_b.bold = True
    run_n = paragraph.add_run(normal_part)

def add_bullet(text, level=0):
    p = doc.add_paragraph(style='List Bullet')
    p.clear()
    p.paragraph_format.left_indent = Cm(1.5 + level * 1)
    run = p.add_run(text)
    run.font.size = Pt(11)
    run.font.name = '微软雅黑'
    run.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    return p

# ── 文档正文 ──────────────────────────────────────────────

# 封面标题
doc.add_paragraph()
doc.add_paragraph()
title = doc.add_paragraph()
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = title.add_run('Kluft RAG 调试报告')
run.font.size = Pt(32)
run.font.bold = True
run.font.color.rgb = RGBColor(0x1a, 0x1a, 0x2e)
run.font.name = '微软雅黑'
run.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

subtitle = doc.add_paragraph()
subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = subtitle.add_run('200×220×22 尺寸查询问题 —— 从发现到解决的全过程')
run.font.size = Pt(14)
run.font.color.rgb = RGBColor(0x66, 0x66, 0x66)
run.font.name = '微软雅黑'
run.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

date_p = doc.add_paragraph()
date_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = date_p.add_run('2026 年 4 月 15 日')
run.font.size = Pt(12)
run.font.color.rgb = RGBColor(0x99, 0x99, 0x99)

doc.add_page_break()

# ── 1. 问题背景 ──────────────────────────────────────────
doc.add_heading('1. 问题背景', level=1)

doc.add_paragraph(
    '在构建基于 Milvus 向量数据库和通义千问（Qwen）大语言模型的 RAG（Retrieval-Augmented Generation）'
    '系统过程中，我们遇到了一个典型的"数值型字符串检索偏差"问题。'
)
doc.add_paragraph(
    '核心场景：用户在聊天界面查询 Kluft 品牌尺寸为 200×220×22 的床垫，系统应返回 Viscount Firm 系列，'
    '价格 ¥62,800。但实际查询结果要么找不到，要么返回错误的产品信息。'
)

doc.add_heading('1.1 技术栈', level=2)
tech_items = [
    '后端：Java / Spring Boot',
    '向量数据库：Milvus',
    '嵌入模型：text-embedding-v1（阿里通义）',
    '大语言模型：Qwen（通义千问）→ 后切换为 DeepSeek',
    '知识库数据：Kluft 床垫 165 条 SKU（JSON 格式）',
    '分块策略：fixed_size，chunkSize=512, overlapSize=128',
]
for item in tech_items:
    add_bullet(item)

doc.add_heading('1.2 知识库数据格式', level=2)
doc.add_paragraph(
    '知识库数据采用自然语言化的 SKU 文本，每条格式为：'
)
add_code_block(
    'Kluft品牌床垫，系列：Viscount Firm，硬度：Firm，宽度200厘米，'
    '长度220厘米，厚度22厘米，价格62800元。'
)

# ── 2. 问题发现与排查过程 ─────────────────────────────────
doc.add_heading('2. 问题发现与排查过程', level=1)

# --- 2.1 ---
doc.add_heading('2.1 第一层问题：旧 Collection 脏数据干扰', level=2)
p = doc.add_paragraph()
add_bold_text(p, '现象：', '查询 200x220x22 时，系统返回不相关或碎片化的信息。')

doc.add_paragraph('排查步骤：')
steps = [
    '检查 Milvus 中的 collection 列表，发现存在 product、product1、product4 三个 collection',
    'product 和 product1 是早期测试遗留的 collection，里面存储了碎片化的 JSON 字段和 OCR 识别的脏数据',
    '向量检索时，这些旧 collection 的数据也被召回，严重干扰了结果信噪比',
    '正确的数据实际在 product4 collection 中',
]
for i, s in enumerate(steps, 1):
    add_bullet(f'{i}. {s}')

p = doc.add_paragraph()
add_bold_text(p, '解决：', '删除 product 和 product1 两个旧 collection，只保留 product4。')

p = doc.add_paragraph()
add_bold_text(p, '效果：', '检索结果的信噪比明显提升，但仍有部分查询返回不准确结果。')

# --- 2.2 ---
doc.add_heading('2.2 第二层问题：chunkSize 过小导致数据截断', level=2)
p = doc.add_paragraph()
add_bold_text(p, '现象：', '删除旧 collection 后，查询结果有改善但不稳定，部分正确 SKU 仍然无法被召回。')

doc.add_paragraph('排查步骤：')
steps = [
    '检查上传知识库时的 chunkSize 配置，发现 kluft_price_list3.json 使用了 chunkSize=95, overlapSize=10',
    '每条自然语言化 SKU 文本约 70 个字符，在 chunkSize=95 的限制下，部分 SKU 被从中间截断',
    '截断后的 chunk 最大仅 95 字符，丢失了关键的尺寸或价格信息',
    'chunker 的 fixed_size 策略会在换行符 > 中英文句号 > 硬切的优先级回退查找边界，但回退距离受 overlapSize 限制',
    'overlapSize=10 太小，导致在大多数情况下找不到合适的分隔符，最终硬切截断',
]
for i, s in enumerate(steps, 1):
    add_bullet(f'{i}. {s}')

p = doc.add_paragraph()
add_bold_text(p, '解决：', '改为默认值 chunkSize=512, overlapSize=128。在 512 字符的 chunk 中，每条 SKU（~70 字符）可以完整保留，不会被截断。')

p = doc.add_paragraph()
add_bold_text(p, '效果：', '数据完整性问题解决，向量检索能正确召回包含完整尺寸信息的 chunk。')

# --- 2.3 ---
doc.add_heading('2.3 第三层问题：Qwen 模型吞掉星号符号', level=2)
p = doc.add_paragraph()
add_bold_text(p, '现象：', '向量检索正确返回了包含 200*220*22 的 chunk，但 LLM 生成的回答中尺寸变成了 20022022，星号被吞掉。')

doc.add_paragraph('排查步骤：')
steps = [
    '通过 RAG 应用的日志确认向量检索返回的结果是正确的（包含 200*220*22）',
    '但 Qwen 模型在生成最终回答时，将星号 * 吞掉了',
    '这是 Qwen 模型在处理特殊符号时的已知行为，* 在 Markdown 中是加粗/斜体标记，模型可能尝试解析导致吞字符',
]
for i, s in enumerate(steps, 1):
    add_bullet(f'{i}. {s}')

p = doc.add_paragraph()
add_bold_text(p, '解决：', '将 Chat 模型从 Qwen 切换为 DeepSeek（deepseek-chat）。DeepSeek 对特殊符号的处理更加稳定。')

p = doc.add_paragraph()
add_bold_text(p, '效果：', '最终回答正确返回 200*220*22，价格 ¥62,800，正答率 100%。')

# ── 3. 完整优化措施 ──────────────────────────────────────
doc.add_heading('3. 完整优化措施（按执行顺序）', level=1)

optimizations = [
    ['1', '扩大召回范围', 'top-k-multiplier 从 3 改到 6', 'application.yaml'],
    ['2', '关闭查询改写', 'query-rewrite.enabled: false', 'application.yaml'],
    ['3', '配置意图树', 'Kluft床垫(DOMAIN) → 产品查询(CATEGORY) → 尺寸价格查询(TOPIC)，绑定 product4 collection', '后台意图管理'],
    ['4', '添加格式保护规则', 'answer-chat-kb.st 中增加保留 * 和三维度匹配的特殊规则', 'Prompt 模板文件'],
    ['5', '切换 Chat 模型', 'Qwen → DeepSeek（deepseek-chat 默认，deepseek-reasoner 深度思考）', 'application.yaml + 运行时配置'],
    ['6', '清理旧 collection', '删除 product / product1 / product3，只保留 product4', 'Milvus 数据库'],
    ['7', '修正分块参数', 'chunkSize: 95→512, overlapSize: 10→128', '上传配置'],
]
add_table_from_data(
    ['序号', '优化项', '具体改动', '配置位置'],
    optimizations
)

# ── 4. 最终成功配置 ──────────────────────────────────────
doc.add_heading('4. 最终成功配置', level=1)

config_items = [
    ['知识库模式', 'CHUNK 模式（非 Pipeline 模式）', ''],
    ['分块策略', 'fixed_size', 'chunkSize=512, overlapSize=128'],
    ['嵌入模型', 'text-embedding-v1', '阿里通义'],
    ['Chat 模型', 'DeepSeek', 'deepseek-chat（默认）/ deepseek-reasoner（深度思考）'],
    ['知识库 Collection', 'product4', '仅保留一个干净的 collection'],
    ['查询改写', '关闭', 'query-rewrite.enabled: false'],
    ['top-k-multiplier', '6', 'application.yaml'],
    ['SKU 格式', '自然语言化', '完整信息不截断'],
]
add_table_from_data(
    ['配置项', '值', '备注'],
    config_items
)

# ── 5. 关键经验总结 ──────────────────────────────────────
doc.add_heading('5. 关键经验总结', level=1)

doc.add_heading('5.1 PDF 直接入库效果差', level=2)
doc.add_paragraph(
    'Pipeline 的 parser 底层使用 Apache Tika 解析 PDF，对表格的提取效果很差（无论是 Pipeline 模式还是 '
    'CHUNK 模式）。对于包含结构化 SKU 数据的 PDF（如报价本、产品目录），正确做法是：'
)
steps = [
    '用 Python 脚本手工提取 PDF 中的结构化 SKU 数据（可用多模态视觉模型辅助识别表格）',
    '保存为 JSON 格式',
    '将 JSON 文件以 CHUNK 模式上传到 RAG 系统',
    '使用默认的 chunkSize=512 和 overlapSize=128 即可保证每条 SKU 完整不被截断',
]
for i, s in enumerate(steps, 1):
    add_bullet(f'{i}. {s}')

doc.add_heading('5.2 自然语言化并非必须但推荐', level=2)
doc.add_paragraph(
    '原始 JSON 格式在 chunkSize=512 下也能正确工作，关键是信息完整不截断。但自然语言化有以下优势：'
)
items = [
    '嵌入模型对自然语言文本的编码效果优于 JSON 键值对',
    '用户查询更接近自然语言表述，语义匹配度更高',
    'LLM 生成回答时更容易从自然语言 chunk 中提取信息',
]
for item in items:
    add_bullet(item)

doc.add_paragraph(
    '推荐的 SKU 自然语言化模板：'
)
add_code_block(
    '{brand}品牌{category}，系列：{series}，硬度：{firmness}，'
    '宽度{w}厘米，长度{l}厘米，厚度{h}厘米，价格{price}元。'
)

doc.add_heading('5.3 多 Collection 噪声是最大杀手', level=2)
doc.add_paragraph(
    '在调试过程中，最大的性能杀手不是嵌入模型、不是分块策略、不是 LLM 能力，而是旧 collection 中残留的脏数据。'
    '这些碎片化、不完整的 chunk 在向量检索时被召回，大幅降低了信噪比。'
)
p = doc.add_paragraph()
add_bold_text(p, '原则：', '每个知识库只保持一个干净的 collection，旧的测试 collection 必须及时清理。')

doc.add_heading('5.4 Chunker 边界对齐机制', level=2)
doc.add_paragraph(
    'fixed_size 策略的边界查找优先级为：换行符（\\n） > 中文句号（。！？） > 英文句号（.!?） > 硬切。'
    '但回退查找的距离受 overlapSize 限制——overlapSize 太小（如 10），则往往找不到任何分隔符，'
    '最终在 chunkSize 限制处硬切，导致数据截断。'
)
p = doc.add_paragraph()
add_bold_text(p, '建议：', 'overlapSize 至少设为 chunkSize 的 20%-25%（如 chunkSize=512, overlapSize=128）。')

doc.add_heading('5.5 模型选型要点', level=2)
doc.add_paragraph(
    '在 RAG 系统中，Chat 模型的选择不仅影响回答质量，还影响特殊字符的处理。Qwen 模型在处理 * 等特殊符号时'
    '存在吞字符问题，而 DeepSeek 表现更稳定。对于包含大量数值、尺寸、特殊符号的垂直领域知识库，建议优先测试'
    '候选模型对这类内容的处理能力。'
)

# ── 6. 被否决的方案 ──────────────────────────────────────
doc.add_heading('6. 被否决的方案', level=1)

doc.add_heading('关键词映射方案（已否决）', level=2)
doc.add_paragraph(
    '曾考虑为每个 SKU 手动配置关键词映射（如 "200x220x22" → "Viscount Firm"），但该方案被否决：'
)
items = [
    '165 条 SKU 需要逐一配置，维护成本极高',
    '不具备通用性，新增品牌或产品时需要重新配置',
    '本质上是绕开向量检索做精确匹配，失去了 RAG 系统的核心价值',
]
for item in items:
    add_bullet(item)

# ── 页脚 ──────────────────────────────────────────────────
doc.add_paragraph()
doc.add_paragraph()
footer = doc.add_paragraph()
footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = footer.add_run('—— 报告完 ——')
run.font.size = Pt(10)
run.font.color.rgb = RGBColor(0x99, 0x99, 0x99)

# ── 保存 ──────────────────────────────────────────────────
output_path = r'D:\工作资料\agent-test\study\Kluft-RAG调试报告.docx'
doc.save(output_path)
print(f'Done: {output_path}')
