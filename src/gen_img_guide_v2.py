"""
图片插入说明 —— Word版，全部宋体小五
"""
import os
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

BASE = r"d:\自然语言处理\大作业"
OUT = os.path.join(BASE, "图片插入说明.docx")

doc = Document()

# Word 默认的 Normal 样式是正文，把它改成小五宋体，这样粘贴时格式一致
normal = doc.styles['Normal']
normal.font.name = '宋体'
normal.font.size = __import__('docx').shared.Pt(9)
rPr = normal.element.get_or_add_rPr()
rFonts = rPr.find(qn('w:rFonts'))
if rFonts is None:
    rFonts = rPr.makeelement(qn('w:rFonts'), {})
    rPr.insert(0, rFonts)
rFonts.set(qn('w:ascii'), '宋体')
rFonts.set(qn('w:eastAsia'), '宋体')
rFonts.set(qn('w:hAnsi'), '宋体')
rFonts.set(qn('w:cs'), '宋体')

def add(text, bold=False):
    if not text.strip():
        p = doc.add_paragraph()
        return p
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = bold
    run.font.name = '宋体'
    run.font.size = __import__('docx').shared.Pt(9)
    rPr2 = run._element.get_or_add_rPr()
    rFonts2 = rPr2.find(qn('w:rFonts'))
    if rFonts2 is None:
        rFonts2 = rPr2.makeelement(qn('w:rFonts'), {})
        rPr2.insert(0, rFonts2)
    rFonts2.set(qn('w:ascii'), '宋体')
    rFonts2.set(qn('w:eastAsia'), '宋体')
    rFonts2.set(qn('w:hAnsi'), '宋体')
    return p

# 标题
add("大作业报告 —— 图片与表格插入清单", bold=True)
add("用法：在 Word 报告里按 Ctrl+F 搜 【图片：】 或 【表格：】，搜到一个就对照下面编号，把 outputs/ 里的文件插进去，图注/表注复制对应建议。")
add()

# ============ 图片 ============
add("一、图片（共 7 张）", bold=True)
add()

imgs = [
    ("1. 图 1  标签分布图",
     "插入位置：一、背景介绍 → 1.2 数据集介绍段落后",
     "文件：outputs/label_distribution.png",
     "图注建议：图 1  clarity_label 在训练集和测试集上的分布",
     "简短说明：Ambivalent Reply 占训练集 59%，Clear Non-Reply 仅 10%，直观展示类别不均衡。"),
    ("2. 图 2  回答长度分布图",
     "插入位置：紧接图 1",
     "文件：outputs/length_distribution.png",
     "图注建议：图 2  问题和回答长度按 clarity_label 的分布",
     "简短说明：问题平均 84 字符，回答平均 1663 字符，不同标签长度分布差异不显著。"),
    ("3. 图 3  TF-IDF bigram 混淆矩阵",
     "插入位置：四、实验结果 → 4.1 原任务基线结果",
     "文件：outputs/cm_tfidf_bigram.png",
     "图注建议：图 3  TF-IDF bigram 在测试集上的混淆矩阵（行归一化）",
     "简短说明：最佳模型。Ambivalent Reply 69% 正确识别，Clear Non-Reply 召回率仅 39%。"),
    ("4. 图 4  QNLI 迁移数据混淆矩阵",
     "插入位置：四、实验结果 → 4.2 迁移实验结果",
     "文件：outputs/cm_transfer.png",
     "图注建议：图 4  TF-IDF bigram 在 QNLI 验证集上的混淆矩阵",
     "简短说明：迁移任务二分类，Macro-F1 达 0.611，高于原任务的 0.453。"),
    ("5. 图 5  Direct 9 类混淆矩阵",
     "插入位置：四、实验结果 → 4.3 扩展①标签层级分析",
     "文件：outputs/cm_hierarchy_direct.png",
     "图注建议：图 5  Direct 策略 9 类 evasion 分类器的混淆矩阵（5-fold CV 聚合）",
     "简短说明：Direct 直接在 9 类 evasion 上训练 TF-IDF+LR，Macro-F1=0.3103。"),
    ("6. 图 6  Two-Stage 9 类混淆矩阵",
     "插入位置：紧接图 5",
     "文件：outputs/cm_hierarchy_twostage.png",
     "图注建议：图 6  Two-Stage 策略 9 类 evasion 分类器的混淆矩阵（5-fold CV 聚合）",
     "简短说明：先判 clarity(3类) 再判 evasion(细分)，Macro-F1=0.3113，与 Direct 几乎持平，错误传播抵消层级优势。"),
    ("7. 图 7  9 类 evasion 难度条形图",
     "插入位置：四、实验结果 → 4.3 扩展①（紧接两张混淆矩阵）",
     "文件：outputs/evasion_difficulty.png",
     "图注建议：图 7  细粒度 evasion 子类识别难度（Direct 策略，5-fold CV）",
     "简短说明：按 F1 升序，红<0.5 黄 0.5-0.7 绿>0.7。最难 Partial/half-answer(0.07)，最易 Claims ignorance(0.50)。"),
]

for title, loc, fpath, cap, desc in imgs:
    add(title, bold=True)
    add(loc)
    add(fpath)
    add(cap)
    add(desc)
    add()

# ============ 表格 ============
add("二、表格（共 6 个）", bold=True)
add()

tables = [
    ("1. 表 1  数据统计记录",
     "插入位置：四、实验结果 → 4.1 原任务基线结果",
     "数据来源：outputs/eda_stats.json + outputs/transfer_stats.json",
     "表注建议：表 1  数据集基本统计",
     "表格内容：",
     "| 数据集          | 样本数   | 平均 question 长度 | 平均 answer 长度 |",
     "|----------------|---------|-------------------|------------------|",
     "| QEvasion train | 3448    | 84.5 字符         | 1663.3 字符      |",
     "| QEvasion test  | 308     | 88.5 字符         | 1856.3 字符      |",
     "| QNLI train     | 104743  | 58.5 字符         | 165.6 字符       |",
     "| QNLI val       | 5463    | 58.9 字符         | 171.2 字符       |"),
    ("2. 表 2  模型总体性能对比",
     "插入位置：四、实验结果 → 4.1 原任务基线结果",
     "数据来源：outputs/tfidf_metrics_unigram.json / tfidf_metrics_bigram.json / st_metrics.json",
     "表注建议：表 2  原任务三种基线模型在测试集上的分类性能",
     "表格内容：",
     "| 模型                     | Accuracy | Macro-F1 | Clear Reply F1 | Ambivalent F1 | Clear Non-Reply F1 |",
     "|-------------------------|----------|----------|----------------|---------------|--------------------|",
     "| 多数类（恒判 Ambivalent） | 0.669    | 0.280    | 0.000          | 0.500         | 0.000              |",
     "| TF-IDF unigram + LR     | 0.529    | 0.409    | 0.294          | 0.675         | 0.259              |",
     "| TF-IDF bigram + LR      | 0.565    | 0.453    | 0.279          | 0.705         | 0.375              |",
     "| SentenceTransformer + LR| 0.542    | 0.448    | 0.409          | 0.658         | 0.277              |"),
    ("3. 表 3  三种扩展策略 CV 结果",
     "插入位置：四、实验结果 → 4.3 扩展①标签层级分析",
     "数据来源：outputs/hierarchy_cv_results.json",
     "表注建议：表 3  标签层级分析三种策略的 5-fold CV 结果（均值±标准差）",
     "表格内容：",
     "| 策略                 | Accuracy          | Macro-F1          |",
     "|----------------------|-------------------|-------------------|",
     "| Direct（直接 9 类）   | 0.3121 ± 0.0096   | 0.3103 ± 0.0085   |",
     "| Two-Stage（先粗后细） | 0.3300 ± 0.0031   | 0.3113 ± 0.0118   |",
     "| Oracle（gold clarity）| 0.6091 ± 0.0112   | 0.5391 ± 0.0173   |"),
    ("4. 表 4  evasion 子类难度排序",
     "插入位置：四、实验结果 → 4.3 扩展①（紧接表 3 或图 7）",
     "数据来源：outputs/hierarchy_per_evasion.json",
     "表注建议：表 4  Direct 策略下 9 个 evasion 子类的 Macro-F1 排序",
     "表格内容：",
     "| 排名 | Evasion 子类         | Macro-F1 | 粗粒度父类     |",
     "|------|----------------------|----------|---------------|",
     "| 1    | Partial/half-answer  | 0.0705   | Ambivalent    |",
     "| 2    | General              | 0.2016   | Ambivalent    |",
     "| 3    | Deflection           | 0.2231   | Ambivalent    |",
     "| 4    | Declining to answer  | 0.2771   | Clear Non-Reply|",
     "| 5    | Dodging              | 0.3373   | Ambivalent    |",
     "| 6    | Explicit             | 0.3675   | Clear Reply   |",
     "| 7    | Implicit             | 0.3856   | Ambivalent    |",
     "| 8    | Clarification        | 0.4255   | Clear Non-Reply|",
     "| 9    | Claims ignorance     | 0.5048   | Clear Non-Reply|"),
    ("5. 表 5  五个典型误判案例",
     "插入位置：四、实验结果 → 4.4 误判案例分析",
     "数据来源：outputs/wrong_cases.csv + 自己挑 5 个",
     "表注建议：表 5  TF-IDF bigram 模型的五个典型误判案例",
     "表格内容（简要框架，可自己补充具体问题/回答）：",
     "| 案例 | 真实标签        | 预测标签    | 简要原因               |",
     "|------|----------------|------------|------------------------|",
     "| 1    | Clear Reply    | Ambivalent | 标签边界模糊，回答不直接|",
     "| 2    | Clear Non-Reply| Ambivalent | 少数类拒答触发词权重不足|",
     "| 3    | Ambivalent     | Clear Reply| 长回答被误判为充分回答  |",
     "| 4    | Ambivalent     | Clear Reply| 转移话题未被识别        |",
     "| 5    | Ambivalent     | Clear Reply| 半回答触发词权重不足    |"),
    ("6. 表 6  三个研究问题列表（可选）",
     "插入位置：一、背景介绍 → 1.3 三个研究问题",
     "表注建议：表 6  本研究的三个核心问题",
     "表格内容：",
     "| 编号 | 问题描述                                   | 预期结论                                    |",
     "|------|-------------------------------------------|---------------------------------------------|",
     "| RQ1  | TF-IDF vs SentenceTransformer 在回避检测上的表现 | TF-IDF bigram 略优（0.453 vs 0.448）        |",
     "| RQ2  | 统一接口能否迁移到 QNLI                      | 可以，Macro-F1 达 0.611                      |",
     "| RQ3  | 层级结构能否提升细粒度 evasion 分类          | Direct≈Two-Stage<<Oracle，错误传播抵消层级优势 |"),
]

for item in tables:
    for line in item:
        bold = (line == item[0])
        add(line, bold=bold)
    add()

doc.save(OUT)
print(f"已保存: {OUT}，全部宋体小五")
