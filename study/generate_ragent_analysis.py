"""
将 Ragent AI 项目分析报告转换为 Word 文档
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
    from docx.oxml import OxmlElement
    shading = OxmlElement('w:shd')
    shading.set(qn('w:val'), 'clear')
    shading.set(qn('w:color'), 'auto')
    shading.set(qn('w:fill'), '1e1e1e')
    run.element.rPr.append(shading)
    pBg = OxmlElement('w:shd')
    pBg.set(qn('w:val'), 'clear')
    pBg.set(qn('w:fill'), '1e1e1e')
    p.paragraph_format.element.pPr.append(pBg)

def add_table_from_data(headers, rows):
    """添加格式化表格"""
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = 'Light Grid Accent 1'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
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
    for r_idx, row in enumerate(rows):
        for c_idx, val in enumerate(row):
            cell = table.rows[r_idx + 1].cells[c_idx]
            cell.text = str(val)
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.font.size = Pt(10)
                    run.font.name = '微软雅黑'
                    run.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    doc.add_paragraph()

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
run = title.add_run('Ragent AI 项目深度分析报告')
run.font.size = Pt(32)
run.font.bold = True
run.font.color.rgb = RGBColor(0x1a, 0x1a, 0x2e)
run.font.name = '微软雅黑'
run.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

subtitle = doc.add_paragraph()
subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = subtitle.add_run('文档处理全流程、RAG 核心组件、幻觉与噪音解决方案')
run.font.size = Pt(14)
run.font.color.rgb = RGBColor(0x66, 0x66, 0x66)
run.font.name = '微软雅黑'
run.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

date_p = doc.add_paragraph()
date_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = date_p.add_run('2026 年 4 月 17 日')
run.font.size = Pt(12)
run.font.color.rgb = RGBColor(0x99, 0x99, 0x99)

doc.add_page_break()

# ── 第一章：文档处理全流程分析 ──────────────────────────────────────────
doc.add_heading('第一章：文档处理全流程分析', level=1)

doc.add_heading('1.1 整体架构', level=2)
doc.add_paragraph(
    'Ragent AI 的文档处理采用 Pipeline 节点编排模式，支持两种处理模式：'
)

add_bullet('CHUNK 模式：直接上传文档，系统自动分块向量化')
add_bullet('PIPELINE 模式：支持自定义节点编排，灵活处理复杂文档')

doc.add_heading('1.2 Pipeline 节点类型', level=2)

nodes_data = [
    ['FETCHER', '文档获取节点', '从各种数据源获取文档'],
    ['PARSER', '文档解析节点', '解析文档内容为文本（支持 PDF、Word、Excel 等）'],
    ['ENHANCER', '文档增强节点', '对整个文档进行 AI 增强处理'],
    ['CHUNKER', '文档分块节点', '将文档切分为多个文本块'],
    ['ENRICHER', '分块增强节点', '对每个文本块进行 AI 增强处理（关键词提取、摘要生成等）'],
    ['INDEXER', '索引节点', '将文本块向量化并存储到向量数据库'],
]
add_table_from_data(
    ['节点类型', '名称', '职责'],
    nodes_data
)

doc.add_heading('1.3 分块策略（ChunkingStrategy）', level=2)
doc.add_paragraph(
    '项目实现了结构感知的分块策略（StructureAwareTextChunker），支持以下特性：'
)

add_bullet('代码块保护：识别代码围栏（```），保持代码块完整性')
add_bullet('段落边界识别：优先在换行符、中文句号、英文句号处切分')
add_bullet('重叠窗口：overlapSize 建议设置为 chunkSize 的 20%-25%')
add_bullet('边界回退查找：换行符 > 中文句号 > 英文句号 > 硬切')

doc.add_paragraph('推荐配置：')
add_code_block('chunkSize: 512\noverlapSize: 128')

doc.add_heading('1.4 向量化处理（Embedding）', level=2)
doc.add_paragraph(
    '项目使用路由式向量嵌入服务（RoutingEmbeddingService），支持多模型供应商：'
)

add_bullet('阿里百炼：text-embedding-v1（默认）')
add_bullet('SiliconFlow：可配置')
add_bullet('模型路由：支持优先级调度和失败降级')

doc.add_heading('1.5 索引存储', level=2)
doc.add_paragraph('支持两种向量存储方案：')

add_bullet('PostgreSQL + pgvector（默认）：使用 HNSW 索引，ef_search=200 提升召回率')
add_bullet('Milvus（可选）：支持大规模向量检索')

doc.add_page_break()

# ── 第二章：RAG 核心组件分析 ──────────────────────────────────────────
doc.add_heading('第二章：RAG 核心组件分析', level=1)

doc.add_heading('2.1 向量检索实现', level=2)
doc.add_paragraph(
    '项目实现了 RetrieverService 接口，封装向量检索能力：'
)

add_bullet('PgRetrieverService：基于 PostgreSQL pgvector 的检索')
add_bullet('MilvusRetrieverService：基于 Milvus 的检索')
add_bullet('检索流程：Query → Embedding → 向量相似度搜索 → 返回 RetrievedChunk 列表')

doc.add_heading('2.2 混合检索策略（多通道检索引擎）', level=2)
doc.add_paragraph(
    '项目实现了 MultiChannelRetrievalEngine，支持多通道并行检索：'
)

channels_data = [
    ['INTENT_DIRECTED', '意图定向检索', '1', '基于意图识别结果，在特定知识库中检索，最精确'],
    ['KEYWORD_ES', 'ES 关键词检索', '2', '基于 Elasticsearch 的关键词分词检索'],
    ['VECTOR_GLOBAL', '向量全局检索', '3', '在所有知识库中进行向量检索，作为兜底策略'],
    ['HYBRID', '混合检索', '-', '结合多种检索策略'],
]
add_table_from_data(
    ['通道类型', '名称', '优先级', '说明'],
    channels_data
)

doc.add_paragraph('多通道检索流程：')
add_bullet('阶段1：并行执行所有启用的检索通道')
add_bullet('阶段2：后置处理器链处理（去重 → Rerank）')
add_bullet('结果合并：按通道优先级排序，保留分数最高的结果')

doc.add_heading('2.3 意图识别（Intent Recognition）', level=2)
doc.add_paragraph(
    '项目实现了基于 LLM 的树形意图分类器（DefaultIntentClassifier）：'
)

doc.add_heading('意图树结构', level=3)
add_bullet('DOMAIN（领域）：最高层级，如"集团信息化"、"业务系统"')
add_bullet('CATEGORY（类目）：中间层级，如"人事"、"IT 支持"')
add_bullet('TOPIC（话题）：叶子节点，如"请假流程"、"VPN 配置"')

doc.add_heading('分类流程', level=3)
add_bullet('从 Redis/数据库加载意图树')
add_bullet('提取所有叶子节点，构建 Prompt（包含 id、路径、描述、示例）')
add_bullet('调用 LLM 进行一次性分类打分（temperature=0.1, topP=0.3）')
add_bullet('解析 LLM 返回的 JSON，提取节点 ID 和 score')
add_bullet('按 score 降序排序，过滤阈值（INTENT_MIN_SCORE）')

doc.add_heading('意图引导（Intent Guidance）', level=3)
doc.add_paragraph(
    '当意图识别置信度不足时，系统会主动引导用户澄清：'
)
add_bullet('检测多个候选意图分数接近（second/top >= ambiguityScoreRatio）')
add_bullet('判断是否涉及多个系统/知识库')
add_bullet('生成引导 Prompt，让用户选择正确的意图')

doc.add_heading('2.4 重排序策略（Rerank）', level=2)
doc.add_paragraph(
    '项目实现了完整的 Rerank 后置处理链：'
)

doc.add_heading('后置处理器执行顺序', level=3)
processors_data = [
    ['1', 'DeduplicationPostProcessor', '去重', '合并多通道结果，去除重复 Chunk，保留分数最高的'],
    ['10', 'RerankPostProcessor', '重排序', '使用 Rerank 模型对结果进行精排，输出最终 Top-K'],
]
add_table_from_data(
    ['执行顺序', '处理器名称', '功能', '说明'],
    processors_data
)

doc.add_heading('Rerank 实现', level=3)
add_bullet('RoutingRerankService：路由式重排服务，支持多模型供应商')
add_bullet('BaiLianRerankClient：阿里百炼 qwen3-rerank 模型')
add_bullet('NoopRerankClient：跳过重排序（用于测试或不需要 Rerank 的场景）')
add_bullet('Rerank 流程：Query + 候选 Chunk 列表 → Rerank 模型 → 按相关性重新排序 → 返回 Top-N')

doc.add_heading('2.5 问题重写（Query Rewrite）', level=2)
doc.add_paragraph(
    '项目支持查询改写功能，优化检索效果：'
)
add_bullet('多轮对话上下文补全：结合历史消息改写当前问题')
add_bullet('复杂问题拆分：将复合问题拆分为多个子问题分别检索')
add_bullet('可配置开关：rag.query-rewrite.enabled 控制是否启用')
add_bullet('上下文限制：最大历史消息数 4 条，最大字符数 500')

doc.add_heading('2.6 会话记忆管理', level=2)
doc.add_paragraph(
    '项目实现了滑动窗口 + 自动摘要的会话管理：'
)
add_bullet('保留近 N 轮对话（默认 4 轮）')
add_bullet('超限自动摘要压缩，控制 Token 成本')
add_bullet('摘要生成：调用 LLM 对历史对话进行摘要')

doc.add_page_break()

# ── 第三章：幻觉与噪音问题解决方案 ──────────────────────────────────────────
doc.add_heading('第三章：幻觉与噪音问题解决方案', level=1)

doc.add_heading('3.1 幻觉问题的成因', level=2)
doc.add_paragraph(
    '在 RAG 系统中，幻觉（Hallucination）主要指模型生成与知识库内容不符或编造的信息。'
    '常见成因包括：'
)
add_bullet('检索结果不相关或噪声过多')
add_bullet('Prompt 约束不足，模型自由发挥')
add_bullet('模型本身的能力限制')
add_bullet('特殊字符处理不当（如 * 被吞掉）')

doc.add_heading('3.2 现有防幻觉机制', level=2)

doc.add_heading('3.2.1 Prompt 约束', level=3)
doc.add_paragraph(
    '项目在 Prompt 模板中设置了严格的约束规则：'
)

doc.add_paragraph('answer-chat-kb.st 核心规则：')
add_bullet('严格基于知识库内容，不编造')
add_bullet('直接回答，先给结论再展开细节')
add_bullet('用自己的话理解后表达，不机械复述')
add_bullet('简单问题简单答，复杂内容才用格式')

doc.add_paragraph('answer-chat-mcp-kb-mixed.st 冲突处理：')
add_bullet('当动态数据与文档内容不一致时，优先以动态数据为准')
add_bullet('文档内容仅补充背景、边界或定义（需文字明确出现）')

doc.add_heading('3.2.2 PDF 格式保护', level=3)
doc.add_paragraph(
    '项目专门设计了 pdf-format-guard.st 模板，防止 PDF 解析过程中的信息丢失：'
)
add_bullet('最高原则：任何内容不得被改写、删减、补充、纠错、润色')
add_bullet('合并错误换行，保持段落完整性')
add_bullet('保留原文字，逐字符一致')
add_bullet('保守去除噪声：仅当 100% 确认是页眉/页脚/页码时才删除')

doc.add_heading('3.2.3 意图引导澄清', level=3)
doc.add_paragraph(
    '当意图识别置信度不足时，系统不会盲目回答，而是：'
)
add_bullet('检测多个候选意图分数接近')
add_bullet('生成引导 Prompt，让用户选择正确的意图')
add_bullet('避免基于错误意图检索到不相关知识')

doc.add_heading('3.2.4 置信度阈值控制', level=3)
add_bullet('意图识别最低分数阈值：INTENT_MIN_SCORE')
add_bullet('只有 score >= 阈值的意图才会被用于检索')
add_bullet('过滤低质量检索结果，减少噪声输入')

doc.add_heading('3.3 噪音过多的解决方案', level=2)

doc.add_heading('3.3.1 多 Collection 噪声清理', level=3)
doc.add_paragraph(
    '项目中最大的性能杀手是旧 collection 中残留的脏数据：'
)
add_bullet('原则：每个知识库只保持一个干净的 collection')
add_bullet('旧的测试 collection 必须及时清理')
add_bullet('碎片化、不完整的 chunk 会大幅降低信噪比')

doc.add_heading('3.3.2 去重处理器', level=3)
doc.add_paragraph(
    'DeduplicationPostProcessor 处理多通道检索结果的重复问题：'
)
add_bullet('按通道优先级排序（意图定向 > 关键词 > 全局）')
add_bullet('使用 LinkedHashMap 去重，保留分数最高的结果')
add_bullet('基于 Chunk ID 或内容哈希生成唯一键')

doc.add_heading('3.3.3 Rerank 精排', level=3)
doc.add_paragraph(
    'Rerank 模型对检索结果进行相关性重排序：'
)
add_bullet('过滤不相关的 Chunk')
add_bullet('按与 Query 的相关度重新排序')
add_bullet('只返回 Top-N 最相关的结果给 LLM')

doc.add_heading('3.3.4 查询改写开关', level=3)
doc.add_paragraph(
    '在某些场景下，查询改写可能引入噪声：'
)
add_bullet('关闭查询改写：rag.query-rewrite.enabled: false')
add_bullet('避免改写后的 Query 偏离原始意图')
add_bullet('对于精确匹配场景（如尺寸查询），建议关闭改写')

doc.add_heading('3.4 模型选型建议', level=2)
doc.add_paragraph(
    '不同模型对特殊字符和数值型内容的处理能力差异较大：'
)

model_data = [
    ['Qwen', '稳定', '较好', '处理 * 等特殊符号时存在吞字符问题'],
    ['DeepSeek', '稳定', '优秀', '对特殊符号处理更稳定，推荐用于数值/尺寸场景'],
]
add_table_from_data(
    ['模型', '稳定性', '特殊字符处理', '备注'],
    model_data
)

doc.add_heading('3.5 回答质量自检机制', level=2)
doc.add_paragraph(
    '项目在 Prompt 中内置了回答质量自检清单：'
)
add_bullet('内容准确性：是否严格基于数据与文档内容？有没有编造或推测？')
add_bullet('表达自然性：读起来像人在说话，还是机器在念稿？')
add_bullet('格式合理性：简单问题有没有被过度格式化？')
add_bullet('禁止项检查：有没有暴露系统术语？有没有输出内网链接？')

doc.add_page_break()

# ── 第四章：改进建议 ──────────────────────────────────────────
doc.add_heading('第四章：改进建议', level=1)

doc.add_heading('4.1 针对幻觉问题的改进', level=2)
add_bullet('增加引用标注：在回答中标注引用来源的文档 ID 和段落')
add_bullet('置信度输出：在 Trace 中记录每次回答的置信度')
add_bullet('答案验证：生成回答后，用 Rerank 模型验证答案与检索结果的相关性')
add_bullet('多模型投票：关键场景使用多个模型生成答案，取一致性最高的')

doc.add_heading('4.2 针对噪音问题的改进', level=2)
add_bullet('增加 BM25 关键词检索通道：与向量检索互补，提升精确匹配能力')
add_bullet('动态 Top-K 调整：根据 Query 复杂度动态调整检索数量')
add_bullet('语义去重：不仅基于 ID 去重，还基于语义相似度去重')
add_bullet('噪声评分：为每个 Chunk 计算噪声分数，过滤低质量结果')

doc.add_heading('4.3 针对意图识别的改进', level=2)
add_bullet('向量相似度预筛选：先用向量相似度过滤候选意图，减少 LLM 调用成本')
add_bullet('意图置信度分级：区分高置信度、中置信度、低置信度，采取不同策略')
add_bullet('意图反馈学习：记录用户选择，优化意图树')

doc.add_heading('4.4 针对 Rerank 的改进', level=2)
add_bullet('多级 Rerank：先轻量级 Rerank 粗排，再重量级 Rerank 精排')
add_bullet('Rerank 缓存：对常见 Query 的 Rerank 结果进行缓存')
add_bullet('Rerank 跳过：当检索结果已经很少时，跳过 Rerank 节省成本')

# ── 页脚 ──────────────────────────────────────────────────
doc.add_paragraph()
doc.add_paragraph()
footer = doc.add_paragraph()
footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = footer.add_run('—— 报告完 ——')
run.font.size = Pt(10)
run.font.color.rgb = RGBColor(0x99, 0x99, 0x99)

# ── 保存 ──────────────────────────────────────────────────
output_path = r'D:\工作资料\agent-test\RagentAI项目分析报告.docx'
doc.save(output_path)
print(f'Done: {output_path}')
