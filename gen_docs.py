#!/usr/bin/env python3
"""生成 single-cell-crosscheck v2.1 小白文档三件套"""
import os

OUT = os.path.dirname(os.path.abspath(__file__))
DOC_DIR = os.path.join(OUT, "小白文档")
os.makedirs(DOC_DIR, exist_ok=True)

# ============================================================
# 公共内容片段
# ============================================================

COMMON_INTRO = [
    "当两个分析人员对同一批单细胞数据独立运行下游分析后，",
    "快速核查两个路径下同名样本的 filter_matrix 三联文件是否对应一致。",
    "",
    "核心原理：基因重叠率 = 金标准（分子指纹，不可伪造）",
    "Barcode 重叠率 = 仅供参考（C4 平台共享 barcode 池，天然重叠 8-24%）",
]

FAQ_ITEMS = [
    ("Q1: 基因重叠率100%但细胞数差很多？", "正常。过滤参数不同导致，只要基因对得上就不是错配。"),
    ("Q2: Barcode最高不是自身？", "C4平台正常现象！共享barcode池。以基因验证为准。"),
    ("Q3: 基因重叠率只有93%？", "严重警告！排查：①FASTQ文件名 ②参考基因组版本 ③数据完整性"),
    ("Q4: v2.0→v2.1区别？", "v2.0 barcode误报；v2.1纯基因判定，barcode仅供参考。"),
    ("Q5: 目录结构不同？", "改脚本开头 A_FILTER / B_FILTER 变量即可。"),
    ("Q6: 10x平台适用？", "完全适用！10x barcode更可靠但仍以基因为金标准。"),
    ("Q7: 样本名不一致？", "脚本只比共同目录名。先统一命名。"),
    ("Q8: 不需要scipy？", "v2.1已移除该依赖。纯Python标准库即可。"),
    ("Q9: 只比特定样本？", "脚本中过滤 common 列表即可。"),
    ("Q10: 基因数差>5000？", "可能不同物种/参考版本。确认注释文件一致。"),
    ("Q11: 保存输出？", "python3 crosscheck_samples.py > result.txt 2>&1"),
]

STEPS = [
    ("步骤1", "基因重叠率全交叉矩阵 ⭐", "金标准。对角线约100%，非对角线明显偏低。"),
    ("步骤2", "基因交叉验证 Top 3", "每个A样本基因匹配排名。第1名应为自身。"),
    ("步骤3", "Barcode重叠率矩阵 ⚠️", "仅参考！C4平台对角线不一定最高。"),
    ("步骤4", "Barcode最佳匹配 Top 3", "仅参考！✅不在第1位也是正常的。"),
    ("步骤5", "逐样本综合总结", "汇总表：细胞数/基因数/基因重叠率/判定。"),
    ("🏁", "最终结论", "仅基于基因重叠率的判决。"),
]

VERDICT_TABLE = [
    ("≥99.5%且自身最高", "✅ MATCH", "放心使用"),
    ("≥99.5%但非自身最高(差<1%)", "✅ MATCH", "参考基因组差异"),
    ("≥99.5%但非自身也≥99.5%", "🚩 需排查", "可能错配"),
    ("95-99.5%", "⚠️ AMBIGUOUS", "人工复核"),
    ("<95%", "❌ MISMATCH", "样本错配或损坏"),
]

CASE_DATA = [
    ("KY064003", "12,197", "12,100", "26,168", "27,952", "100.0%", "✅"),
    ("KY064004", "16,080", "16,112", "26,273", "28,052", "100.0%", "✅"),
    ("KY064005", "19,697", "19,745", "26,056", "27,836", "100.0%", "✅"),
    ("KY064006", "13,871", "13,891", "26,163", "27,936", "100.0%", "✅"),
    ("KY064007", "17,740", "17,781", "26,078", "27,843", "100.0%", "✅"),
    ("KY064008", "17,736", "17,763", "26,160", "27,946", "100.0%", "✅"),
    ("KY064009", "11,379", "11,420", "26,236", "27,920", "100.0%", "✅"),
    ("KY064010", "16,470", "13,453", "26,384", "28,318", "100.0%", "✅"),
    ("KY064011", "10,822", "10,857", "27,796", "29,765", "100.0%", "✅"),
    ("KY064012", "8,660", "8,702", "27,107", "28,804", "100.0%", "✅"),
    ("KY064013", "9,463", "9,496", "26,569", "28,242", "100.0%", "✅"),
    ("KY064014", "14,781", "14,803", "26,045", "27,823", "100.0%", "✅"),
]

MISMATCH_CASE = [
    ("KY064011", "KY064004 (19.2%)", "第3 (13.0%)", "✅ 100%", "✅ 正确"),
    ("KY064012", "KY064010 (21.8%)", "第4 (14.4%)", "✅ 100%", "✅ 正确"),
    ("KY064013", "KY064006 (24.4%)", "第5 (16.9%)", "✅ 100%", "✅ 正确"),
]

PLATFORM_DIFF = [
    ("Barcode策略", "组合索引（共享池）", "唯一barcode（独立池）"),
    ("样本间barcode重叠", "8-24%（正常）", "<1%（几乎不重叠）"),
    ("Barcode可用于判样本？", "❌ 不可靠", "✅ 较可靠"),
    ("基因仍是金标准？", "✅ 是", "✅ 是"),
]

# ============================================================
# 1. Word 文档
# ============================================================
from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn

doc = Document()

style = doc.styles['Normal']
font = style.font
font.name = 'Microsoft YaHei'
font.size = Pt(11)
style.element.rPr.rFonts.set(qn('w:eastAsia'), 'Microsoft YaHei')

# Helper functions
def add_heading(doc, text, level=1):
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.color.rgb = RGBColor(0x1a, 0x56, 0xdb) if level == 1 else RGBColor(0x2d, 0x3a, 0x4a)
    return h

def add_para(doc, text, bold=False, size=None, color=None, alignment=None):
    p = doc.add_paragraph()
    run = p.add_run(text)
    if bold: run.bold = True
    if size: run.font.size = Pt(size)
    if color: run.font.color.rgb = RGBColor(*color)
    if alignment is not None: p.alignment = alignment
    return p

def add_code(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(1)
    run = p.add_run(text)
    run.font.name = 'Consolas'
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(0x33, 0x33, 0x33)
    return p

def add_table(doc, headers, rows, col_widths=None):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = 'Light Grid Accent 1'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    # Header
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = h
        for p in cell.paragraphs:
            for run in p.runs:
                run.bold = True
                run.font.size = Pt(9)
    # Data
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            cell = table.rows[r + 1].cells[c]
            cell.text = str(val)
            for p in cell.paragraphs:
                for run in p.runs:
                    run.font.size = Pt(9)
    return table

def add_bullet(doc, text, level=0):
    p = doc.add_paragraph(text, style='List Bullet')
    p.paragraph_format.left_indent = Cm(1 + level * 1)
    return p

def add_warning(doc, title, text):
    p = doc.add_paragraph()
    run = p.add_run(f'⚠️ {title}：')
    run.bold = True
    run.font.color.rgb = RGBColor(0xcc, 0x55, 0x00)
    run = p.add_run(text)
    run.font.color.rgb = RGBColor(0xcc, 0x55, 0x00)

def add_tip(doc, title, text):
    p = doc.add_paragraph()
    run = p.add_run(f'💡 {title}：')
    run.bold = True
    run.font.color.rgb = RGBColor(0x00, 0x7a, 0x33)
    run = p.add_run(text)

def add_key(doc, title, text):
    p = doc.add_paragraph()
    run = p.add_run(f'🔑 {title}：')
    run.bold = True
    run.font.color.rgb = RGBColor(0x1a, 0x56, 0xdb)
    run = p.add_run(text)

# ---- Title ----
add_para(doc, "单细胞下游数据错配核查", bold=True, size=24, color=(0x1a, 0x56, 0xdb), alignment=WD_ALIGN_PARAGRAPH.CENTER)
add_para(doc, "小白操作手册 v2.1", bold=True, size=14, color=(0x66, 0x66, 0x66), alignment=WD_ALIGN_PARAGRAPH.CENTER)
add_para(doc, "适用平台：华大 DNBelab C4 / 10x Genomics | 脚本版本：crosscheck_samples.py v2.1", size=9, color=(0x99, 0x99, 0x99), alignment=WD_ALIGN_PARAGRAPH.CENTER)
doc.add_paragraph()

# ---- 目录 ----
add_heading(doc, "目录", 2)
toc_items = [
    "第一章  认识单细胞三联文件",
    "第二章  核查原理（必读！）",
    "第三章  操作步骤（5分钟上手）",
    "第四章  结果解读（手把手）",
    "第五章  判定标准（记住这个顺序）",
    "第六章  实战案例：食蟹猴咬肌12例复盘",
    "第七章  常见问题排查（11个FAQ）",
    "附录A  平台差异速查",
    "附录B  命令速查表",
]
for item in toc_items:
    add_para(doc, item)

doc.add_page_break()

# ======== 第一章 ========
add_heading(doc, "第一章  认识单细胞三联文件", 1)

add_para(doc, "1.1  什么是三联文件？")
add_para(doc, '单细胞下游分析（Cell Ranger / DNBC4Tools / STARsolo）的输出中，每个样本的 filter_matrix 目录包含三个文件：')

add_table(doc,
    ["文件", "内容", "格式", "行数含义"],
    [
        ("barcodes.tsv.gz", "细胞barcode列表", "每行一个barcode", "= 细胞数"),
        ("features.tsv.gz", "基因ID+名称列表", "每行一个基因", "= 基因数"),
        ("matrix.mtx.gz", "稀疏表达矩阵", "MatrixMarket格式", "= 细胞×基因"),
    ]
)
doc.add_paragraph()

add_tip(doc, "脚本优化", "v2.1 只读取 barcodes.tsv.gz 和 features.tsv.gz，不读取巨大的 matrix.mtx.gz。速度快且零依赖。")

add_para(doc, "1.2  典型目录结构")
add_para(doc, "不同分析人员的 filter_matrix 可能在不同深度的子目录下：")
add_code(doc, "A: /xxx/上游/墨文/26SC-KY064003/filter_matrix/")
add_code(doc, "B: /xxx/下游/0.RAW/26SC-KY064003/output/filter_matrix/")
add_para(doc, "只需修改脚本开头的 A_FILTER 和 B_FILTER 变量即可适配。")

add_para(doc, "1.3  手动确认三联文件完整性")
add_code(doc, "ls -lh /xxx/墨文/26SC-KY064003/filter_matrix/")
add_code(doc, "# 应看到三个文件：barcodes.tsv.gz  features.tsv.gz  matrix.mtx.gz")

doc.add_page_break()

# ======== 第二章 ========
add_heading(doc, "第二章  核查原理（必读！）", 1)

add_para(doc, "2.1  核心概念：基因是分子指纹 ⭐")
add_para(doc, "基因是细胞内转录的分子指纹——不同样本的基因表达谱有本质差异。即使两个分析人员使用了不同的参考基因组和过滤参数，同名样本的基因重叠率仍然应该 ≥ 99.5%。")
doc.add_paragraph()

add_para(doc, "举个直观的例子：")
add_code(doc, "A分析：样本003表达了26,168个基因")
add_code(doc, "A分析：样本009表达了26,236个基因")
add_code(doc, "")
add_code(doc, "A.003基因 vs B.003基因 → 99.96%重叠 ✅ 同一样本！")
add_code(doc, "A.003基因 vs B.009基因 → 96%重叠   ❌ 不同样本！")
add_code(doc, "")
add_code(doc, "差4% = 约1,000个基因对不上 → 绝不可能是同一样本")
doc.add_paragraph()

add_key(doc, "核心结论", "基因重叠率 ≥ 99.5% = 同一样本。这是生物学规律，不可伪造。")

add_para(doc, "2.2  为什么barcode不可靠（华大C4平台）？")

add_warning(doc, "重要", "华大 DNBelab C4 平台使用组合条形码策略，同一批次所有样本共享同一套 CELLx_Ny 格式的 barcode 池。不同样本间天然有 8-24% 的 barcode 重叠！")

add_code(doc, "样本003: CELL2_N2, CELL4_N2, CELL5_N2, ...")
add_code(doc, "样本004: CELL2_N2, CELL4_N2, CELL5_N2, ...  ← 同一套barcode！")
add_code(doc, "样本005: CELL2_N2, CELL4_N2, CELL5_N2, ...  ← 同一套barcode！")
doc.add_paragraph()

add_para(doc, "2.3  两个检查维度对比")

add_table(doc,
    ["检查维度", "方法", "可靠性", "用途"],
    [
        ("基因重叠率", "A样本基因集在B各样本覆盖率", "⭐⭐⭐⭐⭐", "唯一判决依据"),
        ("Barcode重叠率", "A与B各样本barcode交叉匹配", "⭐⭐", "辅助理解（非判决）"),
    ]
)
doc.add_paragraph()

add_para(doc, "2.4  判定逻辑（记住这个！）")
add_code(doc, "基因重叠率（金标准）")
add_code(doc, "    ├── ≥ 99.5% 且自身最高 ──→ ✅ MATCH")
add_code(doc, "    ├── ≥ 99.5% 但非自身也≥99.5% ──→ 🚩 需排查")
add_code(doc, "    ├── 95-99.5% ──→ ⚠️ AMBIGUOUS")
add_code(doc, "    └── < 95% ──→ ❌ MISMATCH")
add_code(doc, "")
add_code(doc, "Barcode重叠率（仅供参考）")
add_code(doc, "    └── 最高≠自身 ──→ 💡 正常！（C4共享barcode）")
add_code(doc, "    └── 不影响最终判决！")

doc.add_page_break()

# ======== 第三章 ========
add_heading(doc, "第三章  操作步骤（5分钟上手）", 1)

add_para(doc, "3.1  准备工作")
add_para(doc, "确保服务器上有 Python 3（系统自带即可，无需安装任何包）：")
add_code(doc, "python3 --version")
add_code(doc, "# 期望: Python 3.6 或更高")
doc.add_paragraph()

add_tip(doc, "依赖", "v2.1 只用 Python 标准库（gzip, os, sys, collections），不需要 pip install 任何东西！")

add_para(doc, "3.2  配置脚本")
add_para(doc, "打开 crosscheck_samples.py，找到开头的配置区，修改 4 个变量：")
add_code(doc, "PATH_A = '/home/user/上游/墨文'      # A分析人员路径")
add_code(doc, "PATH_B = '/home/user/下游/0.RAW'     # B分析人员路径")
add_code(doc, "A_FILTER = 'filter_matrix'          # A的filter_matrix位置")
add_code(doc, "B_FILTER = 'output/filter_matrix'   # B的filter_matrix位置")

add_para(doc, "3.3  运行")
add_code(doc, "python3 crosscheck_samples.py")
add_para(doc, "脚本约需 10-60 秒，输出 6 个步骤。")

add_para(doc, "3.4  保存结果到文件")
add_code(doc, "python3 crosscheck_samples.py > result.txt 2>&1")
add_code(doc, "cat result.txt")

add_para(doc, "3.5  操作检查清单（做一勾一）")
checklist = [
    "☐ 确认两个路径下都有 12 个（或 N 个）样本目录",
    "☐ 确认每个样本目录下都有 filter_matrix 三文件",
    "☐ 修改 crosscheck_samples.py 中的 PATH_A 和 PATH_B",
    "☐ 修改 A_FILTER 和 B_FILTER（如需要）",
    "☐ 运行 python3 crosscheck_samples.py",
    "☐ 查看步骤1（基因矩阵）：对角线是否接近100%？",
    "☐ 查看步骤2（基因Top3）：第1名是否=自身？有无🚩？",
    "☐ 查看步骤5（逐样本总结）：全部✅？",
    "☐ 查看最终结论：是否全部通过？",
    "☐ 如有⚠️或❌，按第七章FAQ排查",
]
for item in checklist:
    add_bullet(doc, item)

doc.add_page_break()

# ======== 第四章 ========
add_heading(doc, "第四章  结果解读（手把手）", 1)

add_para(doc, "脚本输出共 6 个步骤。下面逐一教你如何看懂每步输出：")

for step_id, step_title, step_desc in STEPS:
    add_heading(doc, f"  {step_id}：{step_title}", 2)
    add_para(doc, step_desc)
    
    if "步骤1" in step_id:
        add_para(doc, "输出示例：")
        add_code(doc, "A↓/B→     003     004     005     006")
        add_code(doc, "  003   99.9%   97.0%   97.1%   97.0%")
        add_code(doc, "  004   97.0%  100.0%   96.1%   97.1%")
        add_key(doc, "正确", "对角线（自己对自己）约100%，非对角线明显偏低（差2-4%）。")
        add_warning(doc, "警告", "如果某非对角线也接近100%，才是真正的错配信号！")
    
    elif "步骤2" in step_id:
        add_para(doc, "输出示例：")
        add_code(doc, "A样本    🥇第1基因匹配         🥈第2基因匹配")
        add_code(doc, "KY064003 ✅ KY064003=99.96%    KY064009=96.99%")
        add_code(doc, "KY064011 ✅ KY064011=99.99%    KY064004=93.17%")
        add_key(doc, "正确", "第1名=自身✅，且与第2名差距>2%。")
        add_warning(doc, "警告", "如果非自身出现🚩标记（≥99.5%），需排查！")
    
    elif "步骤3" in step_id:
        add_para(doc, "输出示例：")
        add_code(doc, "A↓/B→     003     004     005     006")
        add_code(doc, "  003   29.4%   22.2%   10.1%   27.7%")
        add_code(doc, "  011   13.0%   19.2%   16.7%   15.1%  ← 自身仅第3！")
        add_warning(doc, "重要", "不要根据这个矩阵做任何判决！011自身排第3是C4平台正常现象。")
    
    elif "步骤4" in step_id:
        add_para(doc, "输出示例：")
        add_code(doc, "KY064003 ✅ KY064003=29.4%   KY064009=28.4%")
        add_code(doc, "KY064011    KY064004=19.2% ✅ KY064011=13.0%")
        add_tip(doc, "注意", "✅出现在第2位是C4正常现象。回头看步骤1/2的基因验证！")
    
    elif "步骤5" in step_id:
        add_para(doc, "输出示例：")
        add_code(doc, "Sample    A cells B cells A genes B genes Gene ovlp       Verdict")
        add_code(doc, "KY064003   12197   12100   26168   27952  26158/26168(100%) ✅ MATCH")
        add_para(doc, "各列含义：A cells= A的细胞数; B cells= B的细胞数; A genes= A的基因数; B genes= B的基因数; Gene ovlp= 基因重叠数/百分比; Verdict= 判定结论")
    
    elif "🏁" in step_id:
        add_para(doc, "输出示例：")
        add_code(doc, "✅ 全部12个样本基因重叠率≥99.5%，无样本错配。")
        add_code(doc, "💡 3/12样本barcode最佳匹配不是自身。C4正常现象。")
        add_key(doc, "最终", "只看基因重叠率判定。barcode提示仅供了解。")

doc.add_page_break()

# ======== 第五章 ========
add_heading(doc, "第五章  判定标准（记住这个顺序）", 1)

add_para(doc, "5.1  判定矩阵")
add_table(doc,
    ["基因重叠率", "判定", "操作"],
    VERDICT_TABLE
)
doc.add_paragraph()

add_para(doc, "5.2  判定优先级（最重要的口诀）")
add_code(doc, "1️⃣ 基因重叠率≥99.5%且自身唯一最高 → ✅ 正确（最常见）")
add_code(doc, "2️⃣ 基因重叠率≥99.5%但非自身也≥99.5% → 🚩 排查")
add_code(doc, "3️⃣ 基因重叠率95-99.5% → ⚠️ 复核")
add_code(doc, "4️⃣ 基因重叠率<95% → ❌ 错配")
add_code(doc, "")
add_code(doc, "注意：Barcode重叠率不进入以上任何判定路径！")

add_para(doc, "5.3  ⚠️ 常见误判场景（必须避免！）")
add_table(doc,
    ["误判", "错误做法", "正确做法"],
    [
        ("barcode最高≠自身→报告错配", "❌ v2.0的bug", "✅ 看基因验证，忽略barcode"),
        ("细胞数差异大→怀疑错配", "❌ 细胞数≠身份", "✅ 过滤参数不同可解释"),
        ("基因数不同→怀疑错配", "❌ 基因数≠身份", "✅ 参考基因组版本差异"),
        ("MD5不一致→怀疑错配", "❌ MD5≠身份", "✅ 不同分析必然不同MD5"),
    ]
)

add_para(doc, "5.4  判定口诀")
add_code(doc, "基因重叠率看对角线，")
add_code(doc, "99.5%以上就安全。")
add_code(doc, "Barcode不靠自己最高？")
add_code(doc, "华大C4共享是常态。")
add_code(doc, "步骤2看Top3，")
add_code(doc, "自身第一最心安。")
add_code(doc, "非自身出现🚩标记？")
add_code(doc, "那才需要认真看。")

doc.add_page_break()

# ======== 第六章 ========
add_heading(doc, "第六章  实战案例：食蟹猴咬肌12例复盘", 1)

add_para(doc, "6.1  背景")
add_bullet(doc, "平台：华大 DNBelab C4")
add_bullet(doc, "样本：12 例食蟹猴咬肌单细胞核")
add_bullet(doc, "A分析人员：结果在 /上游/墨文/，filter_matrix目录")
add_bullet(doc, "B分析人员：结果在 /下游/0.RAW/，output/filter_matrix目录")
add_bullet(doc, "两次分析独立运行，使用不同参考基因组和过滤参数")

add_para(doc, "6.2  核查结果（全部通过 ✅）")
add_table(doc,
    ["样本", "A细胞", "B细胞", "A基因", "B基因", "基因重叠率", "判定"],
    CASE_DATA
)
doc.add_paragraph()

add_para(doc, "6.3  Barcode误报事件（重要教训！）")
add_para(doc, "脚本v2.0使用barcode重叠率判定时，错误报告了3个样本'疑似错配'：")

add_table(doc,
    ["A样本", "BC第1匹配", "BC自身排名", "基因验证", "实际判定"],
    MISMATCH_CASE
)
doc.add_paragraph()

add_key(doc, "教训", "这3个样本barcode最佳匹配都不是自身，但基因验证全部100%确认正确。C4平台barcode共享导致的现象，不代表错配。v2.1已彻底修复。")

add_para(doc, "6.4  关键发现")
add_bullet(doc, "B多了约1,800个基因 → B使用的参考基因组注释更丰富")
add_bullet(doc, "细胞数差异1-30% → 过滤参数不同导致")
add_bullet(doc, "Barcode重叠率仅12-35% → C4共享barcode的典型特征")
add_bullet(doc, "基因验证12/12通过 → 样本身份完全正确 ✅")

doc.add_page_break()

# ======== 第七章 ========
add_heading(doc, "第七章  常见问题排查（11个FAQ）", 1)

for q, a in FAQ_ITEMS:
    add_para(doc, q, bold=True)
    add_para(doc, f"  {a}")
    doc.add_paragraph()

doc.add_page_break()

# ======== 附录 ========
add_heading(doc, "附录A  平台差异速查", 1)
add_table(doc,
    ["特性", "华大DNBelab C4", "10x Genomics"],
    PLATFORM_DIFF
)
doc.add_paragraph()

add_heading(doc, "附录B  命令速查表", 1)
add_table(doc,
    ["你要做什么", "命令/操作"],
    [
        ("安装依赖", "❌ 不需要！Python3标准库即可"),
        ("配置路径", "修改脚本开头PATH_A/PATH_B/A_FILTER/B_FILTER"),
        ("运行比对", "python3 crosscheck_samples.py"),
        ("保存结果", "python3 crosscheck_samples.py > result.txt 2>&1"),
        ("确认无错配", "看最终结论✅"),
        ("排查可疑样本", "看步骤2基因交叉验证中是否有🚩"),
        ("诊断错配样本", "看步骤1基因矩阵中非同名是否接近100%"),
        ("只比特定样本", "脚本中过滤common列表"),
    ]
)
doc.add_paragraph()

add_para(doc, "— 文档版本 v2.1 | 2026-07-18 | 基于 crosscheck_samples.py v2.1 —", size=8, color=(0x99, 0x99, 0x99), alignment=WD_ALIGN_PARAGRAPH.CENTER)

# Save
docx_path = os.path.join(DOC_DIR, "单细胞错配核查_小白操作手册.docx")
doc.save(docx_path)
print(f"[OK] Word: {docx_path}")

# ============================================================
# 2. Excel 文档
# ============================================================
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
from openpyxl.utils import get_column_letter

wb = Workbook()

# --- Sheet styles ---
header_font = Font(name='Microsoft YaHei', size=11, bold=True, color='FFFFFF')
header_fill = PatternFill(start_color='1A56DB', end_color='1A56DB', fill_type='solid')
title_font = Font(name='Microsoft YaHei', size=14, bold=True, color='1A56DB')
normal_font = Font(name='Microsoft YaHei', size=10)
bold_font = Font(name='Microsoft YaHei', size=10, bold=True)
warning_font = Font(name='Microsoft YaHei', size=10, color='CC5500', bold=True)
tip_font = Font(name='Microsoft YaHei', size=10, color='007A33')
thin_border = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)

def style_header(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = thin_border

def style_data(ws, start_row, end_row, ncols):
    for r in range(start_row, end_row + 1):
        for c in range(1, ncols + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = normal_font
            cell.alignment = Alignment(vertical='center', wrap_text=True)
            cell.border = thin_border

def add_title(ws, row, col, text):
    cell = ws.cell(row=row, column=col, value=text)
    cell.font = title_font

# ====== Sheet 1: 快速开始 ======
ws = wb.active
ws.title = "快速开始"
ws.column_dimensions['A'].width = 5
ws.column_dimensions['B'].width = 25
ws.column_dimensions['C'].width = 50
ws.column_dimensions['D'].width = 40

add_title(ws, 1, 1, "单细胞下游数据错配核查 — 快速开始")
ws.cell(row=3, column=1, value="步骤").font = header_font; ws.cell(row=3, column=1).fill = header_fill
ws.cell(row=3, column=2, value="操作").font = header_font; ws.cell(row=3, column=2).fill = header_fill
ws.cell(row=3, column=3, value="命令/说明").font = header_font; ws.cell(row=3, column=3).fill = header_fill
ws.cell(row=3, column=4, value="预期结果").font = header_font; ws.cell(row=3, column=4).fill = header_fill
for c in range(1,5): ws.cell(row=3, column=c).border = thin_border

steps_data = [
    ("1", "确认Python3", "python3 --version", "Python 3.6+"),
    ("2", "修改脚本路径", "PATH_A='/xxx/墨文'; PATH_B='/xxx/0.RAW'", "路径正确"),
    ("3", "修改filter位置", "A_FILTER='filter_matrix'; B_FILTER='output/filter_matrix'", "匹配实际结构"),
    ("4", "运行脚本", "python3 crosscheck_samples.py", "6个步骤输出"),
    ("5", "看步骤1基因矩阵", "对角线约100%？", "✅ 约100%"),
    ("6", "看步骤2基因Top3", "第1名=自身？有🚩？", "✅ 自身第一，无🚩"),
    ("7", "看最终结论", "全部通过？", "✅ 全部通过"),
]
for i, (step, op, cmd, expect) in enumerate(steps_data):
    r = 4 + i
    ws.cell(row=r, column=1, value=step).font = bold_font
    ws.cell(row=r, column=2, value=op).font = normal_font
    ws.cell(row=r, column=3, value=cmd).font = normal_font
    ws.cell(row=r, column=4, value=expect).font = normal_font
    for c in range(1,5): ws.cell(row=r, column=c).border = thin_border

ws.cell(row=13, column=1, value="💡 v2.1 亮点：纯基因判定，barcode仅供参考；零pip依赖；6步输出").font = tip_font

# ====== Sheet 2: 核查原理 ======
ws2 = wb.create_sheet("核查原理")
ws2.column_dimensions['A'].width = 25
ws2.column_dimensions['B'].width = 25
ws2.column_dimensions['C'].width = 25
ws2.column_dimensions['D'].width = 25

add_title(ws2, 1, 1, "核查原理：基因 vs Barcode")
# Two dimensions
ws2.cell(row=3, column=1, value="检查维度").font = header_font; ws2.cell(row=3, column=1).fill = header_fill
ws2.cell(row=3, column=2, value="方法").font = header_font; ws2.cell(row=3, column=2).fill = header_fill
ws2.cell(row=3, column=3, value="可靠性").font = header_font; ws2.cell(row=3, column=3).fill = header_fill
ws2.cell(row=3, column=4, value="用途").font = header_font; ws2.cell(row=3, column=4).fill = header_fill
for c in range(1,5): ws2.cell(row=3, column=c).border = thin_border

dim_data = [
    ("基因重叠率（⭐金标准）", "A样本基因集在B各样本覆盖率", "⭐⭐⭐⭐⭐", "唯一判决依据"),
    ("Barcode重叠率（辅助）", "A与B各样本barcode交叉匹配", "⭐⭐", "辅助理解（非判决！）"),
]
for i, (dim, method, rel, use) in enumerate(dim_data):
    r = 4 + i
    ws2.cell(row=r, column=1, value=dim).font = bold_font
    ws2.cell(row=r, column=2, value=method).font = normal_font
    ws2.cell(row=r, column=3, value=rel).font = normal_font
    ws2.cell(row=r, column=4, value=use).font = normal_font
    for c in range(1,5): ws2.cell(row=r, column=c).border = thin_border

# Platform diff
ws2.cell(row=8, column=1, value="平台差异").font = title_font
ws2.cell(row=9, column=1, value="特性").font = header_font; ws2.cell(row=9, column=1).fill = header_fill
ws2.cell(row=9, column=2, value="华大DNBelab C4").font = header_font; ws2.cell(row=9, column=2).fill = header_fill
ws2.cell(row=9, column=3, value="10x Genomics").font = header_font; ws2.cell(row=9, column=3).fill = header_fill
for c in range(1,4): ws2.cell(row=9, column=c).border = thin_border

for i, (feat, c4, tenx) in enumerate(PLATFORM_DIFF):
    r = 10 + i
    ws2.cell(row=r, column=1, value=feat).font = bold_font
    ws2.cell(row=r, column=2, value=c4).font = normal_font
    ws2.cell(row=r, column=3, value=tenx).font = normal_font
    for c in range(1,4): ws2.cell(row=r, column=c).border = thin_border

# Warning
ws2.cell(row=16, column=1, value="⚠️ C4平台barcode不可靠！同一批次共享barcode池，天然8-24%重叠。只看基因！").font = warning_font

# ====== Sheet 3: 操作步骤 ======
ws3 = wb.create_sheet("操作步骤")
ws3.column_dimensions['A'].width = 8
ws3.column_dimensions['B'].width = 30
ws3.column_dimensions['C'].width = 55
ws3.column_dimensions['D'].width = 30

add_title(ws3, 1, 1, "操作步骤详解")
ws3.cell(row=3, column=1, value="步骤").font = header_font; ws3.cell(row=3, column=1).fill = header_fill
ws3.cell(row=3, column=2, value="操作").font = header_font; ws3.cell(row=3, column=2).fill = header_fill
ws3.cell(row=3, column=3, value="命令/详情").font = header_font; ws3.cell(row=3, column=3).fill = header_fill
ws3.cell(row=3, column=4, value="注意").font = header_font; ws3.cell(row=3, column=4).fill = header_fill
for c in range(1,5): ws3.cell(row=3, column=c).border = thin_border

op_data = [
    ("1", "确认Python3", "python3 --version", "3.6+即可"),
    ("2", "修改PATH_A", "PATH_A='/home/user/上游/墨文'", "绝对路径"),
    ("3", "修改PATH_B", "PATH_B='/home/user/下游/0.RAW'", "绝对路径"),
    ("4", "修改A_FILTER", "A_FILTER='filter_matrix'", "A的filter_matrix目录名"),
    ("5", "修改B_FILTER", "B_FILTER='output/filter_matrix'", "B的filter_matrix目录名"),
    ("6", "运行脚本", "python3 crosscheck_samples.py", "10-60秒"),
    ("7", "保存结果", "python3 crosscheck_samples.py > result.txt 2>&1", "方便分享"),
]
for i, (step, op, cmd, note) in enumerate(op_data):
    r = 4 + i
    ws3.cell(row=r, column=1, value=step).font = bold_font
    ws3.cell(row=r, column=2, value=op).font = normal_font
    ws3.cell(row=r, column=3, value=cmd).font = normal_font
    ws3.cell(row=r, column=4, value=note).font = normal_font
    for c in range(1,5): ws3.cell(row=r, column=c).border = thin_border

# ====== Sheet 4: 判定标准 ======
ws4 = wb.create_sheet("判定标准")
ws4.column_dimensions['A'].width = 30
ws4.column_dimensions['B'].width = 20
ws4.column_dimensions['C'].width = 40

add_title(ws4, 1, 1, "判定标准（基因优先）")
ws4.cell(row=3, column=1, value="基因重叠率").font = header_font; ws4.cell(row=3, column=1).fill = header_fill
ws4.cell(row=3, column=2, value="判定").font = header_font; ws4.cell(row=3, column=2).fill = header_fill
ws4.cell(row=3, column=3, value="操作").font = header_font; ws4.cell(row=3, column=3).fill = header_fill
for c in range(1,4): ws4.cell(row=3, column=c).border = thin_border

for i, (cond, verdict, action) in enumerate(VERDICT_TABLE):
    r = 4 + i
    ws4.cell(row=r, column=1, value=cond).font = normal_font
    ws4.cell(row=r, column=2, value=verdict).font = bold_font
    ws4.cell(row=r, column=3, value=action).font = normal_font
    for c in range(1,4): ws4.cell(row=r, column=c).border = thin_border

# Common mistakes
ws4.cell(row=11, column=1, value="⚠️ 常见误判").font = title_font
ws4.cell(row=12, column=1, value="误判").font = header_font; ws4.cell(row=12, column=1).fill = header_fill
ws4.cell(row=12, column=2, value="错误做法").font = header_font; ws4.cell(row=12, column=2).fill = header_fill
ws4.cell(row=12, column=3, value="正确做法").font = header_font; ws4.cell(row=12, column=3).fill = header_fill
for c in range(1,4): ws4.cell(row=12, column=c).border = thin_border

mistakes = [
    ("barcode最高≠自身→报告错配", "❌ v2.0的bug", "✅ 看基因验证，忽略barcode"),
    ("细胞数差异大→怀疑错配", "❌ 细胞数≠身份", "✅ 过滤参数不同"),
    ("基因数不同→怀疑错配", "❌ 基因数≠身份", "✅ 参考基因组差异"),
    ("MD5不一致→怀疑错配", "❌ MD5≠身份", "✅ 不同分析必然不同MD5"),
]
for i, (mistake, wrong, right) in enumerate(mistakes):
    r = 13 + i
    ws4.cell(row=r, column=1, value=mistake).font = normal_font
    ws4.cell(row=r, column=2, value=wrong).font = normal_font
    ws4.cell(row=r, column=3, value=right).font = normal_font
    for c in range(1,4): ws4.cell(row=r, column=c).border = thin_border

# ====== Sheet 5: 实战案例 ======
ws5 = wb.create_sheet("实战案例")
ws5.column_dimensions['A'].width = 16
for c in range(2, 8): ws5.column_dimensions[get_column_letter(c)].width = 12

add_title(ws5, 1, 1, "实战案例：食蟹猴咬肌12例 (2026-07-17)")
ws5.cell(row=3, column=1, value="样本").font = header_font; ws5.cell(row=3, column=1).fill = header_fill
for i, h in enumerate(["A细胞", "B细胞", "A基因", "B基因", "基因重叠率", "判定"], start=2):
    ws5.cell(row=3, column=i, value=h).font = header_font; ws5.cell(row=3, column=i).fill = header_fill
    ws5.cell(row=3, column=i).border = thin_border
ws5.cell(row=3, column=1).border = thin_border

for r_idx, row_data in enumerate(CASE_DATA):
    r = 4 + r_idx
    for c_idx, val in enumerate(row_data):
        ws5.cell(row=r, column=c_idx+1, value=val).font = normal_font
        ws5.cell(row=r, column=c_idx+1).border = thin_border

# Barcode mismatch event
ws5.cell(row=18, column=1, value="⚠️ Barcode误报事件（v2.0→v2.1修复）").font = warning_font
ws5.cell(row=19, column=1, value="A样本").font = header_font; ws5.cell(row=19, column=1).fill = header_fill
ws5.cell(row=19, column=2, value="BC第1匹配").font = header_font; ws5.cell(row=19, column=2).fill = header_fill
ws5.cell(row=19, column=3, value="BC自身排名").font = header_font; ws5.cell(row=19, column=3).fill = header_fill
ws5.cell(row=19, column=4, value="基因验证").font = header_font; ws5.cell(row=19, column=4).fill = header_fill
ws5.cell(row=19, column=5, value="实际判定").font = header_font; ws5.cell(row=19, column=5).fill = header_fill
for c in range(1,6): ws5.cell(row=19, column=c).border = thin_border

for i, row_data in enumerate(MISMATCH_CASE):
    r = 20 + i
    for c_idx, val in enumerate(row_data):
        ws5.cell(row=r, column=c_idx+1, value=val).font = normal_font
        ws5.cell(row=r, column=c_idx+1).border = thin_border

# ====== Sheet 6: 故障排查 ======
ws6 = wb.create_sheet("故障排查FAQ")
ws6.column_dimensions['A'].width = 5
ws6.column_dimensions['B'].width = 35
ws6.column_dimensions['C'].width = 60

add_title(ws6, 1, 1, "常见问题排查（11个FAQ）")
ws6.cell(row=3, column=1, value="#").font = header_font; ws6.cell(row=3, column=1).fill = header_fill
ws6.cell(row=3, column=2, value="问题").font = header_font; ws6.cell(row=3, column=2).fill = header_fill
ws6.cell(row=3, column=3, value="解答").font = header_font; ws6.cell(row=3, column=3).fill = header_fill
for c in range(1,4): ws6.cell(row=3, column=c).border = thin_border

for i, (q, a) in enumerate(FAQ_ITEMS):
    r = 4 + i
    ws6.cell(row=r, column=1, value=str(i+1)).font = bold_font
    ws6.cell(row=r, column=2, value=q).font = bold_font
    ws6.cell(row=r, column=3, value=a).font = normal_font
    for c in range(1,4): ws6.cell(row=r, column=c).border = thin_border

# ====== Sheet 7: 命令速查 ======
ws7 = wb.create_sheet("命令速查表")
ws7.column_dimensions['A'].width = 30
ws7.column_dimensions['B'].width = 55

add_title(ws7, 1, 1, "命令速查表")
ws7.cell(row=3, column=1, value="你要做什么").font = header_font; ws7.cell(row=3, column=1).fill = header_fill
ws7.cell(row=3, column=2, value="命令/操作").font = header_font; ws7.cell(row=3, column=2).fill = header_fill
for c in range(1,3): ws7.cell(row=3, column=c).border = thin_border

cmds = [
    ("安装依赖", "❌ 不需要！Python3标准库即可"),
    ("配置路径", "修改脚本开头PATH_A/PATH_B/A_FILTER/B_FILTER"),
    ("运行比对", "python3 crosscheck_samples.py"),
    ("保存结果", "python3 crosscheck_samples.py > result.txt 2>&1"),
    ("确认无错配", "看步骤5/最终结论✅"),
    ("排查可疑样本", "看步骤2基因交叉验证中是否有🚩"),
    ("诊断错配样本", "看步骤1基因矩阵中非同名是否接近100%"),
    ("只比特定样本", "脚本中过滤common列表"),
    ("查看基因矩阵", "步骤1：对角线约100%，非对角线明显偏低"),
    ("查看基因Top3", "步骤2：第1名应为自身✅"),
    ("忽略barcode警告", "步骤3/4仅供参考，不影响判决"),
]
for i, (what, how) in enumerate(cmds):
    r = 4 + i
    ws7.cell(row=r, column=1, value=what).font = bold_font
    ws7.cell(row=r, column=2, value=how).font = normal_font
    for c in range(1,3): ws7.cell(row=r, column=c).border = thin_border

# ====== Sheet 8: 检查清单 ======
ws8 = wb.create_sheet("检查清单(25项)")
ws8.column_dimensions['A'].width = 5
ws8.column_dimensions['B'].width = 55
ws8.column_dimensions['C'].width = 8

add_title(ws8, 1, 1, "操作检查清单（25项，做一勾一）")
ws8.cell(row=3, column=1, value="#").font = header_font; ws8.cell(row=3, column=1).fill = header_fill
ws8.cell(row=3, column=2, value="检查项").font = header_font; ws8.cell(row=3, column=2).fill = header_fill
ws8.cell(row=3, column=3, value="✅/❌").font = header_font; ws8.cell(row=3, column=3).fill = header_fill
for c in range(1,4): ws8.cell(row=3, column=c).border = thin_border

checklist_items = [
    "确认 Python3 可用（python3 --version）",
    "确认两个路径下都有 N 个样本目录",
    "确认每个样本目录下都有 filter_matrix 三文件",
    "修改 PATH_A 为 A 分析人员路径",
    "修改 PATH_B 为 B 分析人员路径",
    "修改 A_FILTER（如需要）",
    "修改 B_FILTER（如需要）",
    "运行 python3 crosscheck_samples.py",
    "查看步骤1：基因矩阵对角线是否~100%？",
    "查看步骤1：非对角线是否明显低于对角线？",
    "查看步骤2：基因Top3第1名是否=自身？",
    "查看步骤2：是否有🚩标记（非自身≥99.5%）？",
    "查看步骤3：barcode矩阵（仅参考，不判决）",
    "查看步骤4：barcode Top3（仅参考，不判决）",
    "查看步骤5：逐样本总结是否全部✅？",
    "查看最终结论：是否全部通过？",
    "如有⚠️LOW：基因重叠率95-99.5%？人工复核",
    "如有❌MISMATCH：确认非同名≥99.5%？排查错配",
    "如有🚩：确认原始FASTQ文件名与样本编号一致",
    "确认两个分析人员使用的参考基因组版本",
    "确认基因数差异<5000（不同物种参考可能有差异）",
    "将结果保存到文件（> result.txt）",
    "向团队报告核查结果",
    "如有问题，按FAQ Q1-Q11排查",
    "记住：基因是金标准，barcode仅供参！",
]
for i, item in enumerate(checklist_items):
    r = 4 + i
    ws8.cell(row=r, column=1, value=str(i+1)).font = normal_font
    ws8.cell(row=r, column=2, value=item).font = normal_font
    ws8.cell(row=r, column=3, value="").font = normal_font
    for c in range(1,4): ws8.cell(row=r, column=c).border = thin_border

xlsx_path = os.path.join(DOC_DIR, "单细胞错配核查_操作表格.xlsx")
wb.save(xlsx_path)
print(f"[OK] Excel: {xlsx_path}")

# ============================================================
# 3. PPT 文档
# ============================================================
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

BLUE = RGBColor(0x1A, 0x56, 0xDB)
DARK = RGBColor(0x2D, 0x3A, 0x4A)
GRAY = RGBColor(0x66, 0x66, 0x66)
ORANGE = RGBColor(0xCC, 0x55, 0x00)
GREEN = RGBColor(0x00, 0x7A, 0x33)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

def add_slide(title, content_lines):
    slide = prs.slides.add_slide(prs.slide_layouts[1])  # Title and Content
    if slide.shapes.title:
        slide.shapes.title.text = title
        for run in slide.shapes.title.text_frame.paragraphs[0].runs:
            run.font.size = Pt(28)
            run.font.color.rgb = BLUE
    if len(slide.placeholders) > 1:
        tf = slide.placeholders[1].text_frame
        tf.clear()
        for i, line in enumerate(content_lines):
            if i == 0:
                p = tf.paragraphs[0]
            else:
                p = tf.add_paragraph()
            p.text = line
            p.font.size = Pt(16)
            p.font.color.rgb = DARK
            p.space_after = Pt(6)
    return slide

def add_title_slide(title, subtitle):
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    if slide.shapes.title:
        slide.shapes.title.text = title
        for run in slide.shapes.title.text_frame.paragraphs[0].runs:
            run.font.size = Pt(36)
            run.font.color.rgb = BLUE
    if len(slide.placeholders) > 1:
        slide.placeholders[1].text = subtitle
        for run in slide.placeholders[1].text_frame.paragraphs[0].runs:
            run.font.size = Pt(18)
            run.font.color.rgb = GRAY
    return slide

def add_section_slide(title):
    slide = prs.slides.add_slide(prs.slide_layouts[2])  # Section Header
    if slide.shapes.title:
        slide.shapes.title.text = title
        for run in slide.shapes.title.text_frame.paragraphs[0].runs:
            run.font.size = Pt(32)
            run.font.color.rgb = BLUE
    return slide

# ---- Slide 1: Title ----
add_title_slide("单细胞下游数据错配核查", "小白演示文稿 v2.1\n适用平台：华大 DNBelab C4 / 10x Genomics\n2026-07-18")

# ---- Slide 2: 目录 ----
add_slide("目录", [
    "1. 为什么需要这个工具？",
    "2. 核查原理：基因 vs Barcode",
    "3. 认识三联文件",
    "4. 操作步骤（5分钟上手）",
    "5. 结果解读：6步输出详解",
    "6. 判定标准：基因优先",
    "7. 实战案例：食蟹猴咬肌12例复盘",
    "8. Barcode误报事件（重要教训）",
    "9. 常见问题排查",
    "10. 总结与速查",
])

# ---- Slide 3: 为什么 ----
add_slide("1. 为什么需要这个工具？", [
    "场景：两个分析人员独立分析同一批单细胞数据",
    "  A → /上游/墨文/<样本>/filter_matrix/",
    "  B → /下游/0.RAW/<样本>/output/filter_matrix/",
    "",
    "风险：",
    "  • 参考基因组版本不同 → 基因数差~1,800",
    "  • Cell calling阈值不同 → 细胞数差1-30%",
    "  • 软件版本不同 → 结果不同但可解释",
    "  • ⚠️ 样本标签贴错 → 文件名对但内容不对！",
    "",
    "本工具通过基因重叠率（分子指纹）验证样本身份一致性",
])

# ---- Slide 4: 原理 ----
add_slide("2. 核查原理：基因是分子指纹 ⭐", [
    "基因重叠率 = 金标准（唯一判决依据）",
    "  A.003的26,168个基因 vs B.003 → 99.96% ✅ 同一样本！",
    "  A.003的26,168个基因 vs B.009 → 96%    ❌ 不同样本！",
    "",
    "Barcode重叠率 = 仅供参考（不参与判决！）",
    "  华大C4平台：组合条形码，同一批次共享barcode池",
    "  不同样本天然8-24%重叠 → barcode不可靠！",
    "  样本003: CELL2_N2, CELL4_N2, CELL5_N2, ...",
    "  样本004: CELL2_N2, CELL4_N2, CELL5_N2, ... ← 共享！",
    "",
    "判定优先级：基因 ≥ 99.5% → ✅; < 95% → ❌",
])

# ---- Slide 5: 三联文件 ----
add_slide("3. 认识三联文件", [
    "filter_matrix 目录的三个文件：",
    "  • barcodes.tsv.gz — 细胞barcode列表（行数=细胞数）",
    "  • features.tsv.gz — 基因列表（行数=基因数）",
    "  • matrix.mtx.gz — 稀疏表达矩阵（细胞×基因）",
    "",
    "路径结构示例：",
    "  A: /xxx/墨文/26SC-KY064003/filter_matrix/",
    "  B: /xxx/0.RAW/26SC-KY064003/output/filter_matrix/",
    "",
    "💡 v2.1 只读前两个文件，不读matrix.mtx.gz，速度快零依赖！",
])

# ---- Slide 6: 操作步骤 ----
add_slide("4. 操作步骤（5分钟上手）", [
    "① python3 --version           # 确认Python3可用",
    "② 修改 PATH_A 和 PATH_B        # 两个分析人员路径",
    "③ 修改 A_FILTER 和 B_FILTER    # filter_matrix目录名",
    "④ python3 crosscheck_samples.py # 运行！",
    "⑤ 查看6步输出 → 判定结论",
    "",
    "💡 零依赖！只用Python标准库，无需pip install任何东西",
    "",
    "保存结果：",
    "  python3 crosscheck_samples.py > result.txt 2>&1",
])

# ---- Slide 7: 结果解读1 ----
add_slide("5a. 结果解读：步骤1-2（核心）", [
    "步骤1：基因重叠率全交叉矩阵 ⭐金标准",
    "  对角线（自己对自己）≈ 100% → ✅ 正确",
    "  非对角线明显偏低 → ✅ 不同样本间基因差异正常",
    "",
    "步骤2：基因交叉验证 Top 3",
    "  🥇 第1名 = 自身 ✅ → 样本身份正确",
    "  🚩 非自身也 ≥ 99.5% → 需排查错配！",
    "",
    "示例：",
    "  KY064003: 🥇 ✅ KY064003=99.96%  🥈 KY064009=96.99%",
    "  第1名自身，与第2名差3% → 确定！",
])

# ---- Slide 8: 结果解读2 ----
add_slide("5b. 结果解读：步骤3-4（仅供参考！）", [
    "步骤3：Barcode重叠率矩阵 ⚠️",
    "  对角线不一定最高！C4平台正常现象",
    "  011自身仅排第3（13.0% vs 004的19.2%）→ 不是错配！",
    "",
    "步骤4：Barcode最佳匹配Top 3",
    "  ✅出现在第2/3位 → C4正常，回头看基因验证",
    "",
    "⚠️ 关键：步骤3/4的输出不参与任何判决！",
    "  只看步骤1/2（基因）和步骤5/🏁（结论）",
])

# ---- Slide 9: 步骤5+结论 ----
add_slide("5c. 结果解读：步骤5 + 最终结论", [
    "步骤5：逐样本综合总结",
    "  Sample | A cells | B cells | Gene overlap | Verdict",
    "  KY064003 | 12197 | 12100 | 26158/26168(100%) | ✅ MATCH",
    "",
    "🏁 最终结论（仅基于基因重叠率）",
    "  ✅ 全部N个样本基因重叠率≥99.5%，无样本错配",
    "  💡 X/N样本barcode最佳匹配不是自身（C4正常现象）",
    "",
    "判定矩阵：",
    "  基因≥99.5%且自身最高 → ✅ MATCH",
    "  基因≥99.5%在非自身 → 🚩 需排查",
    "  基因95-99.5% → ⚠️ 复核",
    "  基因<95% → ❌ MISMATCH",
])

# ---- Slide 10: 判定标准 ----
add_slide("6. 判定标准：记住这个顺序", [
    "判定优先级（唯一正确的顺序）：",
    "",
    "  1️⃣ 基因重叠率 ≥ 99.5% 且自身唯一最高 → ✅ 正确",
    "  2️⃣ 基因重叠率 ≥ 99.5% 但非自身也 ≥ 99.5% → 🚩 排查",
    "  3️⃣ 基因重叠率 95-99.5% → ⚠️ 复核",
    "  4️⃣ 基因重叠率 < 95% → ❌ 错配",
    "",
    "  ⚠️ Barcode重叠率不进入任何判定路径！",
    "",
    "常见误判（必须避免！）：",
    "  ❌ barcode最高≠自身 → 报告错配   ✅ 看基因！",
    "  ❌ 细胞数差异大 → 怀疑错配      ✅ 过滤参数可解释",
    "  ❌ 基因数不同 → 怀疑错配        ✅ 参考基因组差异",
])

# ---- Slide 11: 实战案例 ----
add_slide("7. 实战案例：食蟹猴咬肌12例", [
    "平台：华大DNBelab C4 | 12例食蟹猴咬肌单细胞核",
    "",
    "核查结果：12/12 基因重叠率100% → ✅ 全部通过",
    "",
    "关键发现：",
    "  • B多了约1,800个基因 → 参考基因组注释更丰富",
    "  • 细胞数差异1-30% → 过滤参数不同",
    "  • Barcode重叠率仅12-35% → C4共享barcode典型特征",
    "  • 基因验证12/12通过 → 样本身份完全正确",
    "",
    "样本010特殊：A=16,470细胞，B=13,453细胞（差3,017）",
    "  基因重叠率仍100% → 过滤参数差异，非错配",
])

# ---- Slide 12: Barcode误报 ----
add_slide("8. ⚠️ Barcode误报事件（重要教训！）", [
    "脚本v2.0使用barcode重叠率判定时错误报告3个样本'疑似错配'：",
    "",
    "  KY064011: BC第1=004(19.2%), 自身第3(13.0%) → 基因✅100% → ✅正确",
    "  KY064012: BC第1=010(21.8%), 自身第4(14.4%) → 基因✅100% → ✅正确",
    "  KY064013: BC第1=006(24.4%), 自身第5(16.9%) → 基因✅100% → ✅正确",
    "",
    "🔑 教训：这3个样本barcode最佳匹配都不是自身，",
    "  但基因验证全部100%确认正确！",
    "  C4平台barcode共享 → 不是错配 → v2.1已修复",
    "",
    "💡 永远记住：基因重叠率 > Barcode重叠率",
])

# ---- Slide 13: FAQ ----
add_slide("9. 常见问题排查", [
    "Q1: 基因100%但细胞数差很多？ → ✅ 正常，过滤参数不同",
    "Q2: Barcode最高不是自身？ → ✅ C4正常现象，看基因！",
    "Q3: 基因重叠率只有93%？ → ❌ 严重警告，按三步骤排查",
    "Q4: v2.0→v2.1区别？ → barcode误报已修复，纯基因判定",
    "Q5: 目录结构不同？ → 改A_FILTER/B_FILTER变量",
    "Q6: 10x平台适用？ → ✅ 完全适用！barcode更可靠但基因仍是金标准",
    "Q7: 样本名不一致？ → 脚本只比共同目录名，先统一命名",
    "Q8: 不需要scipy？ → v2.1已移除，纯Python标准库",
    "Q9: 只比几个样本？ → 过滤common列表",
    "Q10: 基因数差>5000？ → 可能不同物种参考，确认注释文件",
    "Q11: 保存输出？ → python3 crosscheck_samples.py > result.txt",
])

# ---- Slide 14: 平台差异 ----
add_slide("10a. 平台差异速查", [
    "            华大DNBelab C4          10x Genomics",
    "Barcode      组合索引（共享池）       唯一barcode（独立池）",
    "样本间重叠    8-24%（正常）            <1%（几乎不重叠）",
    "Barcode判样   ❌ 不可靠               ✅ 较可靠",
    "基因金标准？  ✅ 必须                 ✅ 推荐",
    "",
    "建议：无论哪个平台，始终以基因重叠率为最终判决依据",
])

# ---- Slide 15: 总结 ----
add_slide("10b. 总结与速查", [
    "核心口诀：",
    "  基因重叠率看对角线，99.5%以上就安全。",
    "  Barcode不靠自己最高？华大C4共享是常态。",
    "  步骤2看Top3，自身第一最心安。",
    "  非自身出现🚩标记？那才需要认真看。",
    "",
    "操作速查：",
    "  安装：❌ 不需要！Python3标准库",
    "  配置：改4个变量（PATH_A/B, A/B_FILTER）",
    "  运行：python3 crosscheck_samples.py",
    "  判定：看最终结论（基因优先）",
    "",
    "  脚本版本：v2.1 | 文档版本：v2.1 | 2026-07-18",
])

pptx_path = os.path.join(DOC_DIR, "单细胞错配核查_演示文稿.pptx")
prs.save(pptx_path)
print(f"[OK] PPT: {pptx_path}")
print("\n[DONE] Three documents generated!")
