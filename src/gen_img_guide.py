"""
生成清晰的图片插入说明 —— 每一条就是一行：第几节 + 插入什么文件 + 图注建议
"""
import os
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn

BASE = r"d:\自然语言处理\大作业"
OUT = os.path.join(BASE, "图片插入说明.docx")

doc = Document()

def h(text, size=16, bold=True):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold = bold
    r.font.size = Pt(size)
    r.font.name = "宋体"
    r._element.find(qn("w:rPr")).find(qn("w:rFonts")).set(qn("w:eastAsia"), "宋体")
    return p

def line(text, size=12):
    p = doc.add_paragraph(text)
    for run in p.runs:
        run.font.size = Pt(size)
        run.font.name = "宋体"
        rPr = run._element.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is not None:
            rFonts.set(qn("w:eastAsia"), "宋体")
        else:
            rFonts = rPr.makeelement(qn("w:rFonts"), {})
            rFonts.set(qn("w:ascii"), "宋体"); rFonts.set(qn("w:eastAsia"), "宋体")
            rPr.insert(0, rFonts)
    return p

def bold_para(bold_part, normal_part):
    """一段里前半部分加粗后半部分正常"""
    p = doc.add_paragraph()
    r1 = p.add_run(bold_part)
    r1.bold = True
    r1.font.size = Pt(12); r1.font.name = "宋体"
    r2 = p.add_run(normal_part)
    r2.font.size = Pt(12); r2.font.name = "宋体"
    for r in [r1, r2]:
        rPr = r._element.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = rPr.makeelement(qn("w:rFonts"), {})
            rPr.insert(0, rFonts)
        rFonts.set(qn("w:eastAsia"), "宋体")
    return p


h("大作业报告 —— 图片与表格插入清单", size=18)
line("按报告里出现的顺序排。先看报告里的 【图片：】 或 【表格：】 标记，找到位置后，"
     "按照下面对应编号，把 outputs/ 目录下的文件插进去，图注/表注复制建议文字即可。")
doc.add_paragraph()

# ============ 图片部分 ============
h("一、图片（共 7 张）", size=15)

items = [
    ("图 1  标签分布图",
     "插入位置：一、背景介绍 → 1.2 数据集介绍段落后\n"
     "文件：outputs/label_distribution.png\n"
     "图注建议：图 1  clarity_label 在训练集和测试集上的分布",
     "从 outputs/eda_stats.json 可得：Ambivalent Reply 占训练集 59%，Clear Non-Reply 仅 10%。"
     "本图直观看出类别不均衡程度。"),
    ("图 2  回答长度分布图",
     "插入位置：紧接图 1\n"
     "文件：outputs/length_distribution.png\n"
     "图注建议：图 2  问题和回答长度按 clarity_label 的分布",
     "问题长度多在 50-100 字符，回答长度平均 1663 字符。不同标签的长度分布差异不显著。"),
    ("图 3  TF-IDF bigram 混淆矩阵",
     "插入位置：四、实验结果 → 4.1 原任务基线结果\n"
     "文件：outputs/cm_tfidf_bigram.png\n"
     "图注建议：图 3  TF-IDF bigram 在测试集上的混淆矩阵（行归一化）",
     "最佳模型。Ambivalent Reply 69% 正确识别，表现最好；Clear Non-Reply 召回率仅 39%。"),
    ("图 4  QNLI 迁移数据混淆矩阵",
     "插入位置：四、实验结果 → 4.2 迁移实验结果\n"
     "文件：outputs/cm_transfer.png\n"
     "图注建议：图 4  TF-IDF bigram 在 QNLI 验证集上的混淆矩阵",
     "迁移任务二分类。Macro-F1 达 0.611，高于原任务 0.453。"),
    ("图 5  Direct 9 类混淆矩阵",
     "插入位置：四、实验结果 → 4.3 扩展①标签层级分析\n"
     "文件：outputs/cm_hierarchy_direct.png\n"
     "图注建议：图 5  Direct 策略 9 类 evasion 分类器的混淆矩阵（5-fold CV 聚合）",
     "Direct 策略：直接在 9 类 evasion 上训练 TF-IDF + LR。Macro-F1 = 0.3103。"),
    ("图 6  Two-Stage 9 类混淆矩阵",
     "插入位置：紧接图 5\n"
     "文件：outputs/cm_hierarchy_twostage.png\n"
     "图注建议：图 6  Two-Stage 策略 9 类 evasion 分类器的混淆矩阵（5-fold CV 聚合）",
     "Two-Stage：先判 clarity（3 类），再在各子空间判 evasion（细分）。Macro-F1 = 0.3113，"
     "与 Direct 几乎持平，说明错误传播抵消了层级结构优势。"),
    ("图 7  9 类 evasion 难度条形图",
     "插入位置：四、实验结果 → 4.3 扩展①（紧接两张混淆矩阵）\n"
     "文件：outputs/evasion_difficulty.png\n"
     "图注建议：图 7  细粒度 evasion 子类识别难度（Direct 策略，5-fold CV）",
     "按 F1 升序排列，红色=F1<0.5，黄色=0.5-0.7，绿色=>0.7。最难 Partial/half-answer（0.07），"
     "最易 Claims ignorance（0.50）。"),
]

for i, (title, loc, note) in enumerate(items, 1):
    bold_para(f"{i}. {title}  ", "")
    for line_text in loc.split("\n"):
        if line_text.strip():
            p = doc.add_paragraph(line_text.strip(), style="List Bullet")
    bold_para("简短说明：", note.strip())
    doc.add_paragraph()


# ============ 表格部分 ============
h("二、表格（共 6 个）", size=15)

tables = [
    ("表 1  数据统计记录",
     "插入位置：四、实验结果 → 4.1 原任务基线结果\n"
     "数据来源：outputs/eda_stats.json + outputs/transfer_stats.json\n"
     "表注建议：表 1  数据集基本统计\n\n"
     "| 数据集          | 样本数   | 平均 question 长度 | 平均 answer 长度 |\n"
     "|----------------|---------|-------------------|------------------|\n"
     "| QEvasion train | 3448    | 84.5 字符         | 1663.3 字符      |\n"
     "| QEvasion test  | 308     | 88.5 字符         | 1856.3 字符      |\n"
     "| QNLI train     | 104743  | 58.5 字符         | 165.6 字符       |\n"
     "| QNLI val       | 5463    | 58.9 字符         | 171.2 字符       |"),
    ("表 2  模型总体性能对比",
     "插入位置：四、实验结果 → 4.1 原任务基线结果\n"
     "数据来源：outputs/tfidf_metrics_unigram.json / tfidf_metrics_bigram.json / st_metrics.json\n"
     "表注建议：表 2  原任务三种基线模型在测试集上的分类性能\n\n"
     "| 模型                     | Accuracy | Macro-F1 | Clear Reply F1 | Ambivalent F1 | Clear Non-Reply F1 |\n"
     "|-------------------------|----------|----------|----------------|---------------|--------------------|\n"
     "| 多数类（恒判 Ambivalent） | 0.669    | 0.280    | 0.000          | 0.500         | 0.000              |\n"
     "| TF-IDF unigram + LR     | 0.529    | 0.409    | 0.294          | 0.675         | 0.259              |\n"
     "| TF-IDF bigram + LR      | 0.565    | 0.453    | 0.279          | 0.705         | 0.375              |\n"
     "| SentenceTransformer + LR| 0.542    | 0.448    | 0.409          | 0.658         | 0.277              |"),
    ("表 3  三种扩展策略 CV 结果",
     "插入位置：四、实验结果 → 4.3 扩展①标签层级分析\n"
     "数据来源：outputs/hierarchy_cv_results.json\n"
     "表注建议：表 3  标签层级分析三种策略的 5-fold CV 结果（均值±标准差）\n\n"
     "| 策略                 | Accuracy          | Macro-F1          |\n"
     "|----------------------|-------------------|-------------------|\n"
     "| Direct（直接 9 类）   | 0.3121 ± 0.0096   | 0.3103 ± 0.0085   |\n"
     "| Two-Stage（先粗后细） | 0.3300 ± 0.0031   | 0.3113 ± 0.0118   |\n"
     "| Oracle（gold clarity）| 0.6091 ± 0.0112   | 0.5391 ± 0.0173   |"),
    ("表 4  evasion 子类难度排序",
     "插入位置：四、实验结果 → 4.3 扩展①（紧接表 3 或图 7 都可以）\n"
     "数据来源：outputs/hierarchy_per_evasion.json\n"
     "表注建议：表 4  Direct 策略下 9 个 evasion 子类的 Macro-F1 排序\n\n"
     "| 排名 | Evasion 子类         | Macro-F1 | 粗粒度父类     |\n"
     "|------|----------------------|----------|---------------|\n"
     "| 1    | Partial/half-answer  | 0.0705   | Ambivalent    |\n"
     "| 2    | General              | 0.2016   | Ambivalent    |\n"
     "| 3    | Deflection           | 0.2231   | Ambivalent    |\n"
     "| 4    | Declining to answer  | 0.2771   | Clear Non-Reply|\n"
     "| 5    | Dodging              | 0.3373   | Ambivalent    |\n"
     "| 6    | Explicit             | 0.3675   | Clear Reply   |\n"
     "| 7    | Implicit             | 0.3856   | Ambivalent    |\n"
     "| 8    | Clarification        | 0.4255   | Clear Non-Reply|\n"
     "| 9    | Claims ignorance     | 0.5048   | Clear Non-Reply|"),
    ("表 5  五个典型误判案例",
     "插入位置：四、实验结果 → 4.4 误判案例分析\n"
     "数据来源：outputs/wrong_cases.csv + 自己挑 5 个有代表性的\n"
     "表注建议：表 5  TF-IDF bigram 模型的五个典型误判案例\n\n"
     "| 案例 | 真实标签      | 预测标签      | 简要原因               |\n"
     "|------|--------------|--------------|------------------------|\n"
     "| 1    | Clear Reply  | Ambivalent   | 标签边界模糊，回答不直接|\n"
     "| 2    | Clear Non-Reply | Ambivalent | 少数类拒答触发词权重不足|\n"
     "| 3    | Ambivalent   | Clear Reply  | 长回答被误判为充分回答  |\n"
     "| 4    | Ambivalent   | Clear Reply  | 转移话题未被识别        |\n"
     "| 5    | Ambivalent   | Clear Reply  | 半回答触发词权重不足    |"),
    ("表 6  三个研究问题列表",
     "插入位置：一、背景介绍 → 1.3 三个研究问题\n"
     "数据来源：手填\n"
     "表注建议：表 6  本研究的三个核心问题\n\n"
     "| 编号 | 问题描述 | 预期结论 |\n"
     "|------|---------|---------|\n"
     "| RQ1  | TF-IDF vs SentenceTransformer 在回避检测上的表现 | TF-IDF bigram 略优（0.453 vs 0.448） |\n"
     "| RQ2  | 统一接口能否迁移到 QNLI | 可以，Macro-F1 达 0.611 |\n"
     "| RQ3  | 层级结构能否提升细粒度 evasion 分类 | Direct≈Two-Stage<<Oracle，错误传播抵消层级优势 |"),
]

for i, (title, content) in enumerate(tables, 1):
    bold_para(f"{i}. {title}  ", "")
    for line_text in content.split("\n"):
        if line_text.strip():
            doc.add_paragraph(line_text.strip())
    doc.add_paragraph()

# 最后给个总览说明
doc.add_page_break()
h("三、快速对照", size=15)
line("下面两行是报告里所有需要插图片/表格的位置标记。在 Word 里按 Ctrl+F 搜索「【图片：】」"
     "或「【表格：】」就能一个不漏地找到。标记里写的 \"【图片：插入 图X xxx】\"，"
     "对应上面清单里编号 X 的那一项。")
doc.add_paragraph()

line("报告中 【图片：】 标记出现位置（共 7 处）：", size=12)
for i in range(1, 8):
    line(f"  图 {i}  →  见上方清单第 {i} 条", size=11)

doc.add_paragraph()
line("报告中 【表格：】 标记出现位置（共 6 处）：", size=12)
for i in range(1, 7):
    line(f"  表 {i}  →  见上方清单第 {i} 条", size=11)

doc.save(OUT)
print(f"已保存: {OUT}")
