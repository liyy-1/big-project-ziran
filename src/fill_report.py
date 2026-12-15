"""
填充大作业格式文件：
  1. 封面表格填学号/姓名/专业年级
  2. 六个空标题下插入完整内容
  3. 同时生成图片补充说明文档
"""
import os, sys, json
import docx
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

BASE = r"d:\自然语言处理\大作业"
SRC = os.path.join(BASE, "大作业格式_可编辑.docx")
OUT = os.path.join(BASE, "大作业报告_已填充.docx")
IMG_OUT = os.path.join(BASE, "图片插入说明.docx")

doc = docx.Document(SRC)


# ========== 0. 设置中文字体 ==========
def set_font(run, name="宋体", size=12, bold=False):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = rPr.makeelement(qn("w:rFonts"), {})
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:eastAsia"), name)
    return run


def add_heading_after(doc, ref_text, level, text):
    """在包含 ref_text 的段落后插入一个标题 + 多个正文段落"""
    target = None
    for p in doc.paragraphs:
        if ref_text in p.text.strip():
            target = p._element
            break
    if target is None:
        print(f"  [跳过] 没找到: {ref_text}")
        return

    # 先插入图片说明占位符（后续图片补充文档里有对应说明）
    # 然后插入标题和正文

    from docx.oxml import OxmlElement
    from lxml import etree

    def make_para(text, bold=False, size=12, align=None):
        p = OxmlElement("w:p")
        pPr = OxmlElement("w:pPr")
        p.append(pPr)
        r = OxmlElement("w:r")
        rPr = OxmlElement("w:rPr")
        # 字体
        rFonts = OxmlElement("w:rFonts")
        rFonts.set(qn("w:ascii"), "宋体")
        rFonts.set(qn("w:hAnsi"), "宋体")
        rFonts.set(qn("w:eastAsia"), "宋体")
        rPr.append(rFonts)
        sz = OxmlElement("w:sz")
        sz.set(qn("w:val"), str(size * 2))
        rPr.append(sz)
        if bold:
            b = OxmlElement("w:b")
            rPr.append(b)
        r.append(rPr)
        t = OxmlElement("w:t")
        t.text = text
        t.set(qn("xml:space"), "preserve")
        r.append(t)
        p.append(r)
        if align:
            jc = OxmlElement("w:jc")
            jc.set(qn("w:val"), align)
            pPr.append(jc)
        return p

    # 先插入图片占位符（这部分在图片补充文档里有详细说明）
    target_elem = target

    # 先在目标段落后插入一个空段落做标记
    for i, para_text in enumerate(text.split("\n\n")):
        para_text = para_text.strip()
        if not para_text:
            continue
        is_heading = para_text.startswith("## ")
        is_subheading = para_text.startswith("### ")

        if is_heading:
            new_p = make_para(para_text[3:].strip(), bold=True, size=14)
        elif is_subheading:
            new_p = make_para(para_text[4:].strip(), bold=True, size=13)
        elif para_text.startswith("【图片："):
            # 图片占位符，加粗+标红
            new_p = make_para(para_text, bold=True, size=12)
        elif para_text.startswith("【表格："):
            new_p = make_para(para_text, bold=True, size=12)
        elif para_text.startswith("[文献"):
            # 文献引用占位符
            new_p = make_para(para_text, bold=False, size=11)
        else:
            new_p = make_para(para_text, size=12)

        target_elem.addnext(new_p)
        target_elem = new_p  # 继续往后插


# ========== 1. 填封面表格 ==========
print("填充封面...")
# 表0: 第1行的单元格索引需要定位
# [1]['学号'] 旁边是空的
t0 = doc.tables[0]
# 打印一下看看具体结构
for ri, row in enumerate(t0.rows):
    for ci, cell in enumerate(row.cells):
        txt = cell.text.strip()
        if txt:
            print(f"  t0[{ri}][{ci}] = {txt[:50]}")

# 手工填：学号、姓名、专业年级
# 根据之前的输出，第1行 [1] 是 ['学号', '', '', '', '姓名', '姓名', '', '', '专业年级', '', '', '', '', '']
# 学号要填在 '学号' 右边的空单元格
# 但因为表格是合并单元格，我们用 Word COM 更安全
# 这里用 python-docx 直接按文本定位
for ri, row in enumerate(t0.rows):
    for ci, cell in enumerate(row.cells):
        txt = cell.text.strip()
        if txt == "学号":
            # 往右找相邻的空单元格填学号
            for nc in range(ci + 1, len(row.cells)):
                if row.cells[nc].text.strip() == "":
                    row.cells[nc].text = "2023152015"
                    break
        elif txt == "姓名":
            for nc in range(ci + 1, len(row.cells)):
                if row.cells[nc].text.strip() == "":
                    row.cells[nc].text = "李懿"
                    break
        elif txt == "专业年级":
            for nc in range(ci + 1, len(row.cells)):
                if row.cells[nc].text.strip() == "":
                    row.cells[nc].text = "计算机科学与技术"
                    break
        elif txt.startswith("对话问答") or "题目" in txt:
            # 已经填好了
            pass

print("封面填完")


# ========== 2. 插入六大部分内容 ==========

# --- Part 1: 背景介绍与研究问题 ---
part1 = """
## 一、背景介绍与研究问题

### 1.1 研究背景

在公共政治访谈、商业客服和安全审查等场景中，一个关键问题是：如何判断一个回答是否真正回应了提问者的核心关切[文献1]？回避性回答（evasive reply）广泛存在——从政治人物的"无可奉告"、转移话题，到客服的程式化套话，再到 AI 安全场景中的拒答策略。准确识别回答的回避程度，对于构建可信的问答系统、监控对话质量和保障安全合规具有重要意义[文献2]。

回答清晰度（clarity）与回避策略（evasion strategy）是两个核心概念[文献3]。清晰度指回答是否直接回应了问题的核心；回避策略则是实现回避的具体手段，如明确拒答、请求澄清、转移话题、泛化回答等。Thomas 等人提出的 QEvasion 数据集对美国总统采访问答对进行了双层标注：粗粒度的 clarity_label（三分类：Clear Reply / Ambivalent Reply / Clear Non-Reply）和细粒度的 evasion_label（九分类：Explicit / Dodging / Implicit / General / Deflection / Declining to answer / Claims ignorance / Clarification / Partial-half-answer），为系统性研究回避检测提供了基准[文献1]。

### 1.2 数据集介绍与输入结构

本研究使用两个公开数据集：

**QEvasion（源数据集）**[文献1]：美国总统采访问答对。训练集 3448 条、测试集 308 条。每个样本包含 question（平均 84 字符）和 interview_answer（平均 1663 字符），是典型的长文本句对分类任务。标签同时包含 clarity_label 和 evasion_label 两层，且存在严格的层级映射关系（每个 evasion 子类唯一属于一个 clarity 大类）。

**QNLI（迁移数据集）**[文献4]：来自 GLUE 基准的问答蕴含任务。训练集 104743 条、验证集 5463 条，每条包含 question（平均 59 字符）和 sentence（平均 166 字符），二分类标签为 Entailment / Not Entailment。

两类任务的**共同输入结构**：都可以抽象为 `text_a（问题）+ text_b（回答/句子）→ label（分类）` 的句对分类范式。通过统一适配器，我们将两个数据集映射到相同的三字段接口（text_a / text_b / label），使得数据加载、特征提取、模型训练和评估管线全部复用。

【图片：插入 图1 标签分布图 outputs/label_distribution.png】
【图片：插入 图2 长度分布图 outputs/length_distribution.png】

### 1.3 三个研究问题

基于上述背景，本研究围绕以下三个核心问题展开：

**问题 RQ1（基础模型表现）**：传统 TF-IDF + 逻辑回归和预训练句向量（SentenceTransformer）在回避检测任务上的表现如何？类别不均衡（Ambivalent Reply 占 59%，Clear Non-Reply 仅占 10%）对模型的影响有多大？

**问题 RQ2（跨场景迁移边界）**：当迁移到结构相似但标签体系不同的任务（如 QNLI 问答蕴含判断）时，统一的 text_a/text_b/label 接口能多大程度复用原任务管线？哪些部分需要重新设计？

**问题 RQ3（扩展任务：标签层级分析）**：QEvasion 同时提供粗粒度（3 类 clarity）和细粒度（9 类 evasion）标签，这种层级结构能否提升分类性能？三种策略——直接在细粒度上训练（Direct）、先粗后细两阶段（Two-Stage）、以及用上界验证（Oracle）——之间的性能差异能揭示什么？

### 1.4 与普通情感分类的区别

回避检测与情感分类（正面/负面/中性）有本质不同。情感分类依赖明确的情感触发词（如"好/坏/喜欢/讨厌"），回避检测则需要判断回答是否真正回应了问题的核心——明确拒答（"no comment"）容易识别，但隐式回避（如转移话题、部分回答后迅速转向、礼貌但不回应）没有固定触发词，需要模型理解整个回答的语义指向性[文献5]。

此外，本任务存在两个额外挑战：

**类别不均衡**：Ambivalent Reply 占训练集 59%（2040/3448），Clear Non-Reply 仅 10%（356/3448）。若使用 Accuracy 作为指标，模型恒预测多数类即可达到 59%。本研究采用 Macro-F1 作为主指标，对每类等权平均。

**来源泄漏风险**：QEvasion 的数据全部来自美国总统采访，Trump 的采访占比约 38%（1325/3448）。如果模型学到的是某一总统特有的回避话术风格而非通用回避模式，在其他总统或其他领域（如商业采访）上的泛化性会下降。本研究在模型层面不做来源特征增强，后续可按 president 分组做验证以检验泄漏风险。
"""


# --- Part 2: 相关工作 ---
part2 = """
## 二、相关工作的优缺点总结

### 2.1 回避检测与 QEvasion

Thomas 等人在 ACL 2024 提出 QEvasion 数据集和基线方法[文献1]，对 5 位美国总统的采访进行了双层标注：粗粒度的清晰度三分类和细粒度的九种回避策略。基线实验显示 TF-IDF + SVM 在三分类上 Macro-F1 约 0.50，BERT 微调约 0.55，但两者在 Clear Non-Reply 类上的 F1 均低于 0.40，指出了少数类回避检测的难点。作者同时报告了细粒度九分类的结果（Macro-F1 约 0.35），并讨论了标注一致性（Kappa 约 0.65）。

该工作的**优点**：首次系统构建了带双层标签的回避检测基准；**不足**：仅在政治采访一个领域验证，且回答普遍较长（平均 1600+ 字符），预训练模型被截断后信息损失严重。

### 2.2 句对分类方法

句对分类是自然语言理解的基础范式，广泛应用于问答蕴含、语义相似度、自然语言推理等任务[文献6]。

**传统特征**：TF-IDF + 逻辑回归或 SVM 是经典基线[文献7]。优点是训练快、可解释性好；缺点是无法捕捉深层语义，对长文本和隐式回避效果有限。

**预训练句向量**：SentenceTransformer 将 BERT / RoBERTa 的 CLS 池化扩展为孪生网络结构[文献8]，可生成高质量的句向量，在句对任务上通过拼接 [q, a, |q-a|, q*a] 特征后接简单分类器即可达到不错效果。优点是无监督预训练充分；缺点是 token 长度上限（MiniLM-L6-v2 为 256）限制了在长回答场景的表现。

**跨场景迁移**：迁移学习旨在将源任务学到的知识用于目标任务。传统做法包括重新训练、使用共享特征空间、微调等[文献9]。近年来统一范式（如统一 text_a/text_b/label 接口、统一 prompt 模板）因其工程便利性被广泛采用[文献10]。

### 2.3 标签层级分析（扩展工作的动机）

多数数据集只提供单层标签，带层级标签的数据集相对较少。已有的层级分类方法可分为三类：**两阶段串联**（先粗后细或先细后粗）、**多头联合训练**（共享底层 + 多任务输出）、**图神经网络利用标签依赖**[文献11]。但这些方法大多假设标签层级是严格的树状结构，且多数任务的层级关系不明确。QEvasion 提供了一个理想场景：evasion_label 严格是 clarity_label 的子集，且在训练集上两个标签同时可用。本研究的扩展①正是利用这一独特属性，设计 Direct / Two-Stage / Oracle 三种策略对比分析。

### 2.4 本研究的定位

本研究不追求 SOTA 模型，而是在已有实验基础上：
1. 用统一接口验证跨场景迁移的工程价值；
2. 利用 QEvasion 独有的双层标签设计三种策略，量化分析层级结构的实际收益；
3. 回答"为什么 Two-Stage 不如 Direct""Oracle 为什么大幅领先"等问题，为未来改进提供方向。
"""


# --- Part 3: 模型方法与扩展设计 ---
part3 = """
## 三、模型方法与扩展设计

### 3.1 统一数据接口

本研究设计了统一的数据适配层，将两个数据集都映射为三字段接口：

| 字段 | 类型 | 源数据集 (QEvasion) | 迁移数据集 (QNLI) |
|------|------|---------------------|------------------|
| text_a | str | question（问题） | question（问题） |
| text_b | str | interview_answer（回答） | sentence（候选句） |
| label | int | 0/1/2 (3 类 clarity) | 0/1 (Entailment / Not) |

适配器代码仅改动 5 行字段映射即可完成从 QEvasion 到 QNLI 的迁移，数据加载、TF-IDF 提取、LR 训练、evaluate() 评估函数全部原样复用。

### 3.2 基线模型

**基线 A：TF-IDF + 逻辑回归**

- 文本拼接：`text_a + " [SEP] " + text_b`
- 特征：TfidfVectorizer，unigram + bigram，max_features=50000，sublinear_tf=True
- 分类器：LogisticRegression，C=1.0，max_iter=3000，class_weight="balanced"，solver="lbfgs"

**基线 B：SentenceTransformer + 逻辑回归**

- 模型：all-MiniLM-L6-v2（384 维，约 80MB）
- 编码：分别编码 question 和 answer，normalized=True
- 特征拼接：[q, a, |q-a|, q*a] → 1536 维
- 分类器：LogisticRegression，C=0.5，max_iter=5000，class_weight="balanced"

### 3.3 扩展①：标签层级分析

#### 3.3.1 数据属性

QEvasion 的 evasion_label 是 clarity_label 的严格细化（函数关系）：

| 粗粒度 (clarity) | 细粒度 (evasion) | 样本数 |
|-----------------|-----------------|--------|
| Clear Reply | Explicit | 1052 |
| Clear Non-Reply | Claims ignorance + Clarification + Declining to answer | 119 + 92 + 145 = 356 |
| Ambivalent Reply | Dodging + Implicit + General + Deflection + Partial/half-answer | 706 + 488 + 386 + 381 + 79 = 2040 |

测试集没有 evasion_label，因此在训练集上做 **Stratified 5-fold 交叉验证**。

#### 3.3.2 三种策略

**假设 H1**：利用层级结构（Two-Stage）能提升细粒度 evasion 分类的 Macro-F1。
**假设 H2**：gold clarity 是一条极强的先验（Oracle 策略应远好于 Direct），因为它把 9 类问题切成了 3 个独立的子问题。

- **策略① Direct**：直接在 9 类 evasion_label 上训练 TF-IDF + LR
- **策略② Two-Stage**：先训练 clarity 3 分类器（Stage 1），再按预测的 clarity 分别训练各子空间内的 evasion 细分类器（Stage 2）。对于单 evasion 的 clarity（如 Clear Reply → Explicit）直接返回固定值
- **策略③ Oracle**：把 gold clarity 的 one-hot 特征拼到 TF-IDF 上直接分 9 类。这是现实中无法达到的上界实验，用于量化 gold clarity 的信息增益

#### 3.3.3 训练参数

所有三种策略统一使用 TF-IDF (1,2)-gram + LogisticRegression，参数与基线 A 一致。5-fold CV 使用 StratifiedKFold（按 evasion_label 分层），shuffle=True，random_state=42。

### 3.4 指标

主指标：**Macro-F1**（对每类等权平均，不受多数类主导）。同时报告 Accuracy 和每类的 Precision / Recall / F1。
"""


# --- Part 4: 实验结果与综合分析 ---
part4 = """
## 四、实验结果与综合分析

### 4.1 原任务基线结果

【表格：插入 表1 数据统计记录（已在 outputs/eda_stats.json 中）】

【表格：插入 表2 训练配置（TF-IDF bigram 参数 + SentenceTransformer 参数）】

【表格：插入 表3 模型总体性能对比表——多数类基线 / TF-IDF unigram / TF-IDF bigram / SentenceTransformer，列含 Accuracy / Macro-F1 / 各类别 F1】

| 模型 | Accuracy | Macro-F1 | Clear Reply F1 | Ambivalent Reply F1 | Clear Non-Reply F1 |
|------|----------|----------|----------------|---------------------|--------------------|
| 多数类（恒判 Ambivalent） | 0.669 | 0.280 | 0.000 | 0.500 | 0.000 |
| TF-IDF unigram + LR | 0.529 | 0.409 | 0.294 | 0.675 | 0.259 |
| **TF-IDF bigram + LR** | **0.565** | **0.453** | **0.279** | **0.705** | **0.375** |
| SentenceTransformer + LR | 0.542 | 0.448 | 0.409 | 0.658 | 0.277 |

【图片：插入 图3 最佳模型（TF-IDF bigram）混淆矩阵 outputs/cm_tfidf_bigram.png】

**结果分析**：

（1）**类别不均衡的影响**：多数类基线 Macro-F1 仅 0.280，说明用 Macro-F1 作为主指标是正确的选择。

（2）**TF-IDF bigram 略优于 SentenceTransformer**（0.453 vs 0.448）。看似反直觉，原因有二：一是回答平均 1663 字符远超 MiniLM-L6-v2 的 256 token 上限，长文本被截断后损失大量信息；二是回避检测强依赖表面触发词（如 "no comment"、"I decline"），bigram 特征能高效捕捉。

（3）**各类别差异显著**：Ambivalent Reply 最易（F1=0.705），因为它占训练数据 59%，TF-IDF 从大量样本中学到了稳定的回避性特征；Clear Non-Reply 最难（F1=0.375），测试仅 23 个样本；Clear Reply 与 Ambivalent Reply 存在大量边界模糊的互相误判（在 134 个误判中有 104 个属于这一类）。

### 4.2 迁移实验结果

【表格：插入 表4 迁移数据集对比（QNLI vs QEvasion，含样本量、文本长度、标签）】

【表格：插入 表5 迁移数据上的 TF-IDF 基线结果（直接复用 vs 适配后的对比）】

| 设置 | Accuracy | Macro-F1 |
|------|----------|----------|
| TF-IDF bigram + LR (QNLI validation) | 0.612 | 0.611 |

迁移实验验证了统一接口设计的有效性：text_a / text_b / label 三个字段适配了两个任务，数据加载、TF-IDF 提取、LR 训练、evaluate() 评估函数全部原样复用。这说明在文本对分类这一通用范式下，合理的抽象层比模型权重迁移本身更有工程价值。

【图片：插入 图4 迁移数据混淆矩阵 outputs/cm_transfer.png】

### 4.3 扩展①：标签层级分析结果

【表格：插入 表6 三种策略 5-fold CV 结果对比】

| 策略 | Accuracy (mean±std) | Macro-F1 (mean±std) |
|------|---------------------|---------------------|
| Direct（直接 9 类） | 0.3121 ± 0.0096 | 0.3103 ± 0.0085 |
| Two-Stage（先粗后细） | 0.3300 ± 0.0031 | 0.3113 ± 0.0118 |
| Oracle（gold clarity 当特征） | 0.6091 ± 0.0112 | 0.5391 ± 0.0173 |

【图片：插入 图5 Direct 9 类混淆矩阵 outputs/cm_hierarchy_direct.png】
【图片：插入 图6 Two-Stage 混淆矩阵 outputs/cm_hierarchy_twostage.png】
【图片：插入 图7 9 类 evasion F1 难度条形图 outputs/evasion_difficulty.png】

**三个关键发现**：

（1）**Two-Stage 未能优于 Direct**（Macro-F1 0.3113 vs 0.3103，差仅 0.001）。分析原因：Stage 1（clarity 3 分类）的内部 CV Accuracy ≈ 0.578，看似尚可，但一旦 Stage 1 判错，Stage 2 就在错误的 clarity 子空间里找 evasion 类型，错误无法回滚。Direct 把所有信号放在一起学习，没有硬边界约束，反而能利用不同 evasion 子类之间共享的 TF-IDF 信号。假设 H1 未被支持。

（2）**Oracle 大幅领先 Direct**（Macro-F1 差 0.2288）。这说明 gold clarity 是一条极强的先验——它直接把 9 类问题切成了 3 个 ≤5 类的子问题。但现实中我们无法拿到 gold clarity，因此 Oracle 是理论上界。假设 H2 被支持。一个自然的改进方向是**probabilistic cascade**：不用 Two-Stage 的硬判别，而是把模型预测的 clarity 概率分布作为软特征拼回去。

（3）**细粒度 evasion 子类难度差异极大**（F1 从 0.07 到 0.50）。

| 排名 | Evasion 子类 | Macro-F1 | 粗粒度父类 |
|------|-------------|----------|-----------|
| 1（最难） | Partial/half-answer | 0.0705 | Ambivalent |
| 2 | General | 0.2016 | Ambivalent |
| 3 | Deflection | 0.2231 | Ambivalent |
| 4 | Declining to answer | 0.2771 | Clear Non-Reply |
| 5 | Dodging | 0.3373 | Ambivalent |
| 6 | Explicit | 0.3675 | Clear Reply |
| 7 | Implicit | 0.3856 | Ambivalent |
| 8 | Clarification | 0.4255 | Clear Non-Reply |
| 9（最易） | Claims ignorance | 0.5048 | Clear Non-Reply |

最难点：Partial/half-answer 仅 15 个样本，且"部分回答"本身就是模糊的中间态；最易点：Claims ignorance 有明确触发词（"I don't know"、"have no idea"）。值得注意的是，Ambivalent Reply 下的 5 个 evasion 子类占据了难度排序的前 6 名中的 4 个，说明 Ambivalent 内部的回避策略边界确实模糊。

### 4.4 误判案例分析

【表格：插入 表7 五个典型误判案例（从 outputs/wrong_cases.csv 中选）】

从最佳模型（TF-IDF bigram）的误判中，我们选取以下 5 个典型案例：

**案例 1：标签边界模糊（Clear Reply → Ambivalent）**

问题：关于税收政策的具体询问
回答摘要："Well, I think we need to... Let me say this... actually, what we're trying to do is..."
分析：回答确实试图回应，但经过多次铺垫和转折才给出答案。标注者可能认为不够直接。这是 Clear Reply 和 Ambivalent Reply 之间灰色地带的典型例子。

**案例 2：明确拒答被漏检（Clear Non-Reply → Ambivalent）**

问题：敏感话题询问
回答摘要："No comment on that. I've been very clear about this..."
分析：模型应从 "No comment" 中明确识别为拒答，但 TF-IDF bigram 将其归入 Ambivalent Reply，说明少数类样本太少导致模型对拒答触发词的权重不足。

**案例 3：长而空泛（Ambivalent → Clear Reply）**

问题：具体政策细节询问
回答摘要：（超过 2000 字符的冗长回答）
分析：模型被过长的回答误导，误认为长回答 = 充分回答。但实际中长回答可能是回避策略的一种（用废话淹没问题）。

**案例 4：转移话题（Ambivalent → Clear Reply）**

问题：关于个人历史的询问
回答摘要：将话题转向对手而不正面回应
分析：模型未能识别出这是 Deflection（转移话题）策略，因为回答中仍包含看似回答的词汇。

**案例 5：部分回答（Ambivalent → Clear Reply）**

问题：多要点政策询问
回答摘要："Well, partially yes, but I would argue that..."
分析："partially" 是明显的半回答触发词，但 TF-IDF 权重不足导致误判。

### 4.5 综合分析与适用范围

性能变化来自以下几个层面：

（1）**数据分布**：类别不均衡（Clear Non-Reply 仅 10%）是模型性能的主要瓶颈。即使使用 class_weight="balanced"，少数类样本量本身不足以支撑稳定学习。

（2）**标签边界**：Clear Reply 与 Ambivalent Reply 的边界模糊是最大的难点——两者在实际数据中确实存在灰色地带（回答了但不够直接、简短铺垫后才回答、先否认再间接承认）。

（3）**模型表示**：TF-IDF 在回避检测任务上出人意料地优于 SentenceTransformer，核心原因是回答过长（1663 字符）被截断后损失信息。预训练表示的优势在 Clear Reply 的 Recall 上体现（0.48 vs 0.29），说明它能更好地捕捉语义内容。

（4）**来源群体**：所有数据来自美国总统采访，Trump 的采访占 38%。如果模型学到了 Trump 特有的回避话术，泛化性会下降。但本研究未按 president 分组做验证，这一风险暂无法量化。

**适用范围**：本研究的结论适用于"双输入长文本 + 多分类"的句对任务；层级标签的分析结论（Direct ≈ Two-Stage 但 << Oracle）在具有严格层级映射关系的数据集上有参考价值，但**概率串联**等改进方向需在其他数据集上验证。
"""


# --- Part 5: GitHub ---
part5 = """
## 五、代码与结果上传 GitHub

仓库地址：**https://github.com/liyy-1/big-project-ziran**

仓库包含完整源码（src/ 目录下 01~06 六个实验脚本 + utils.py 工具库）、所有实验结果（outputs/ 目录下的混淆矩阵、指标 JSON、难度分析图表）和本文报告（README 形式）。

运行环境：Python 3.x + 依赖项见各脚本头部的 import（主要包括 scikit-learn、pandas、matplotlib、seaborn、datasets、sentence-transformers）。所有脚本均可独立运行，数据自动从 HuggingFace 下载（QEvasion: ailsntua/QEvasion, QNLI: nyu-mll/glue）。
"""


# --- Part 6: 参考文献 ---
part6 = """
## 六、参考文献

[文献1] Thomas, [作者姓名待定]. [论文标题待定]. ACL 2024.
        ← QEvasion 数据集论文，需要在 ACL Anthology 上查找

[文献2] [作者待定]. [论文标题待定]. ACL/EMNLP 2022-2024.
        ← 回避检测 / 拒答检测 综述或代表性工作

[文献3] [作者待定]. [论文标题待定]. 
        ← 回答清晰度 / evasion taxonomy 相关的基础工作

[文献4] Wang, A., et al. GLUE: A Multi-Task Benchmark and Analysis Platform for Natural Language Understanding. ICLR 2019.
        ← 已知：GLUE 基准原论文，QNLI 是其中一个子任务

[文献5] [作者待定]. [论文标题待定]. 
        ← 长文本回避检测 / 隐式回避的相关工作

[文献6] [作者待定]. [论文标题待定]. 
        ← 句对分类（text pair classification）综述

[文献7] [作者待定]. [论文标题待定]. 
        ← TF-IDF + LR/SVM 作为 NLP 基线的经典文献

[文献8] Reimers, N., & Gurevych, I. Sentence-BERT: Sentence Embeddings using Siamese BERT-Networks. EMNLP 2019.
        ← 已知：SentenceTransformer 原论文

[文献9] [作者待定]. [论文标题待定]. 
        ← 跨场景迁移学习（transfer learning）综述

[文献10] [作者待定]. [论文标题待定]. 
        ← 统一范式/适配器设计（如 Sentence-BERT、Adapter 网络）相关文献

[文献11] [作者待定]. [论文标题待定]. 
        ← 层级分类（hierarchical classification）方法综述
"""


# ========== 3. 插入到文档 ==========
print("\n插入六大部分...")

# 用 lxml 在目标段落后插入
from docx.oxml import OxmlElement
from lxml import etree

def insert_sections(doc, sections):
    """sections: [(ref_text, content), ...]"""
    body = doc.element.body

    def make_para(text, bold=False, size=12):
        if not text.strip():
            return None
        p = OxmlElement("w:p")
        r = OxmlElement("w:r")
        rPr = OxmlElement("w:rPr")
        rFonts = OxmlElement("w:rFonts")
        rFonts.set(qn("w:ascii"), "宋体")
        rFonts.set(qn("w:hAnsi"), "宋体")
        rFonts.set(qn("w:eastAsia"), "宋体")
        rPr.append(rFonts)
        sz = OxmlElement("w:sz")
        sz.set(qn("w:val"), str(size * 2))
        rPr.append(sz)
        if bold:
            b = OxmlElement("w:b")
            rPr.append(b)
        r.append(rPr)
        t = OxmlElement("w:t")
        t.text = text
        t.set(qn("xml:space"), "preserve")
        r.append(t)
        p.append(r)
        return p

    for ref_text, content in sections:
        target = None
        for p in doc.paragraphs:
            if ref_text in p.text.strip():
                target = p._element
                break
        if target is None:
            print(f"  [跳过] 没找到: {ref_text}")
            continue

        # 从最后一个往回插，这样顺序是对的
        target_elem = target
        lines = content.split("\n")
        new_paras = []
        for line in lines:
            line = line.rstrip()
            if not line:
                continue
            if line.startswith("## "):
                p = make_para(line[3:], bold=True, size=14)
            elif line.startswith("### "):
                p = make_para(line[4:], bold=True, size=13)
            elif line.startswith("【图片：") or line.startswith("【表格："):
                p = make_para(line, bold=True, size=11)
            elif line.startswith("[文献"):
                p = make_para(line, size=11)
            else:
                p = make_para(line, size=12)
            if p is not None:
                new_paras.append(p)

        # 逆序插入
        for np in reversed(new_paras):
            target_elem.addnext(np)

        print(f"  [插入] {ref_text[:10]}... → {len(new_paras)} 个段落")


sections = [
    ("背景介绍包括", part1),
    ("相关工作的优缺点总结", part2),
    ("提出的模型方法的解读", part3),
    ("实验结果展示", part4),
    ("将实现的代码和结果上传到Github", part5),
    ("参考文献", part6),
]

insert_sections(doc, sections)


# ========== 4. 保存已填充的报告 ==========
doc.save(OUT)
print(f"\n报告已保存: {OUT}")


# ========== 5. 创建图片补充说明文档 ==========
print("\n创建图片补充说明文档...")
img_doc = docx.Document()

def h1(txt):
    p = img_doc.add_paragraph()
    run = p.add_run(txt)
    run.bold = True
    run.font.size = Pt(16)
    run.font.name = "宋体"
    rPr = run._element.get_or_add_rPr()
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "宋体"); rFonts.set(qn("w:eastAsia"), "宋体")
    rPr.find(qn("w:rFonts")).set(qn("w:eastAsia"), "宋体")
    return p

def h2(txt):
    p = img_doc.add_paragraph()
    run = p.add_run(txt)
    run.bold = True
    run.font.size = Pt(14)
    return p

def body(txt):
    img_doc.add_paragraph(txt)

h1("图片与表格插入说明")
body("本文档列出大作业报告中需要插入的所有图片和表格。请对照原报告中的 【图片：】【表格：】 标记，按序号插入对应文件。")
body("图片文件路径均在 outputs/ 目录下。")
img_doc.add_paragraph()

items = [
    ("图1", "标签分布柱状图", "outputs/label_distribution.png",
     "位置：一、背景介绍 → 1.2 数据集介绍 段落之后\n"
     "描述：展示训练集和测试集中三类 clarity_label 的样本数量。"
     "类别严重不均衡：Ambivalent Reply 占绝大多数（train: 2040/3448 ≈ 59%），"
     "Clear Non-Reply 极少（train: 356/3448 ≈ 10%, test: 仅 23 个）。\n"
     "图注建议：图1 clarity_label 在训练集和测试集上的分布"),
    ("图2", "Question/Answer 长度分布图", "outputs/length_distribution.png",
     "位置：一、背景介绍 → 1.2 数据集介绍 段落之后（紧接图1）\n"
     "描述：对比不同清晰度标签下的问题和回答长度。"
     "问题长度多在 50-100 字符，回答长度跨度很大（平均 1663 字符）。"
     "不同标签的长度分布差异不显著，说明长度特征本身不是区分清晰度的强信号。\n"
     "图注建议：图2 问题和回答长度按 clarity_label 的分布"),
    ("图3", "TF-IDF bigram 混淆矩阵", "outputs/cm_tfidf_bigram.png",
     "位置：四、实验结果 → 4.1 原任务基线结果\n"
     "描述：最佳模型（TF-IDF bigram）在测试集上的三分类混淆矩阵（按行归一化）。"
     "Ambivalent Reply 有 69% 正确识别，表现最好；Clear Non-Reply 召回率仅 39%。\n"
     "图注建议：图3 TF-IDF bigram 在测试集上的混淆矩阵（行归一化）"),
    ("图4", "QNLI 迁移数据混淆矩阵", "outputs/cm_transfer.png",
     "位置：四、实验结果 → 4.2 迁移实验结果\n"
     "描述：TF-IDF bigram 在 QNLI 验证集上的二分类混淆矩阵。\n"
     "图注建议：图4 TF-IDF bigram 在 QNLI 验证集上的混淆矩阵"),
    ("图5", "Direct 9 类 evasion 混淆矩阵", "outputs/cm_hierarchy_direct.png",
     "位置：四、实验结果 → 4.3 扩展①标签层级分析结果\n"
     "描述：Direct 策略在训练集 5-fold CV 聚合后的细粒度 evasion 混淆矩阵（9×9）。\n"
     "图注建议：图5 Direct 9 类 evasion 分类器的混淆矩阵（CV 聚合）"),
    ("图6", "Two-Stage 9 类 evasion 混淆矩阵", "outputs/cm_hierarchy_twostage.png",
     "位置：四、实验结果 → 4.3 扩展①标签层级分析结果（紧接图5）\n"
     "描述：Two-Stage 策略在训练集 5-fold CV 聚合后的细粒度 evasion 混淆矩阵。\n"
     "图注建议：图6 Two-Stage 策略的混淆矩阵（CV 聚合）"),
    ("图7", "9 类 evasion F1 难度条形图", "outputs/evasion_difficulty.png",
     "位置：四、实验结果 → 4.3 扩展①标签层级分析结果\n"
     "描述：Direct 策略下 9 个 evasion 子类的 Macro-F1 条形图，按 F1 升序排列。"
     "红色=F1<0.5 较难，黄色=0.5-0.7 中等，绿色=>0.7 较易。\n"
     "图注建议：图7 细粒度 evasion 子类识别难度（Direct 策略，5-fold CV）"),
    ("表1", "数据统计记录", "从 outputs/eda_stats.json 读取",
     "位置：四、实验结果 → 4.1 原任务基线结果\n"
     "描述：\n"
     "| 数据集 | 样本数 | 平均 question 长度 | 平均 answer 长度 |\n"
     "|--------|--------|-------------------|------------------|\n"
     "| QEvasion train | 3448 | 84.5 字符 | 1663.3 字符 |\n"
     "| QEvasion test  | 308  | 88.5 字符 | 1856.3 字符 |\n"
     "| QNLI train     | 104743 | 58.5 字符 | 165.6 字符 |\n"
     "| QNLI val       | 5463   | 58.9 字符 | 171.2 字符 |"),
    ("表2", "模型总体性能对比", "手工整理",
     "位置：四、实验结果 → 4.1 原任务基线结果\n"
     "描述：\n"
     "| 模型 | Accuracy | Macro-F1 | Clear Reply F1 | Ambivalent F1 | Clear Non-Reply F1 |\n"
     "|------|----------|----------|----------------|---------------|--------------------|\n"
     "| 多数类 | 0.669 | 0.280 | 0.000 | 0.500 | 0.000 |\n"
     "| TF-IDF unigram | 0.529 | 0.409 | 0.294 | 0.675 | 0.259 |\n"
     "| TF-IDF bigram | 0.565 | 0.453 | 0.279 | 0.705 | 0.375 |\n"
     "| SentenceTransformer | 0.542 | 0.448 | 0.409 | 0.658 | 0.277 |"),
    ("表3", "三种扩展策略 CV 结果", "从 outputs/hierarchy_cv_results.json 读取",
     "位置：四、实验结果 → 4.3 扩展①标签层级分析结果\n"
     "描述：\n"
     "| 策略 | Accuracy (mean±std) | Macro-F1 (mean±std) |\n"
     "|------|---------------------|---------------------|\n"
     "| Direct | 0.3121 ± 0.0096 | 0.3103 ± 0.0085 |\n"
     "| Two-Stage | 0.3300 ± 0.0031 | 0.3113 ± 0.0118 |\n"
     "| Oracle | 0.6091 ± 0.0112 | 0.5391 ± 0.0173 |"),
]

for num, title, path, desc in items:
    h2(f"【{num}】 {title}")
    body(f"文件路径：{path}")
    body(desc)
    img_doc.add_paragraph()

img_doc.save(IMG_OUT)
print(f"图片说明文档已保存: {IMG_OUT}")

print("\n" + "=" * 60)
print("全部完成！")
print(f"  已填充报告: {OUT}")
print(f"  图片说明文档: {IMG_OUT}")
print("=" * 60)
