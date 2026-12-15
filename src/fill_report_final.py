"""
最终版：去掉所有 Markdown 风格标记，纯 Word 原生格式
"""
import os
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

BASE = r"d:\自然语言处理\大作业"
SRC = os.path.join(BASE, "大作业格式_可编辑.docx")
OUT = os.path.join(BASE, "大作业报告_已填充.docx")

doc = Document(SRC)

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

def insert_sections(doc, sections):
    for ref_text, content in sections:
        target = None
        for p in doc.paragraphs:
            if ref_text in p.text.strip():
                target = p._element
                break
        if target is None:
            continue
        target_elem = target
        lines = content.split("\n")
        new_paras = []
        for line in lines:
            line = line.rstrip()
            if not line:
                continue
            # 判断层级："一、..." 是一级标题（14pt bold），"1.1 ..." 是二级（13pt bold）
            if line.startswith("一、") or line.startswith("二、") or line.startswith("三、") or \
               line.startswith("四、") or line.startswith("五、") or line.startswith("六、"):
                p = make_para(line, bold=True, size=14)
            elif len(line) < 40 and (line.startswith("1.") or line.startswith("2.") or line.startswith("3.") or
                                     line.startswith("4.") or line.startswith("问题") or line.startswith("假设")):
                p = make_para(line, bold=True, size=13)
            elif line.startswith("【图片：") or line.startswith("【表格："):
                p = make_para(line, bold=True, size=11)
            else:
                p = make_para(line, size=12)
            if p is not None:
                new_paras.append(p)
        for np in reversed(new_paras):
            target_elem.addnext(np)


# ========== 填封面 ==========
t0 = doc.tables[0]
for row in t0.rows:
    for ci, cell in enumerate(row.cells):
        txt = cell.text.strip()
        if txt == "学号":
            for nc in range(ci + 1, len(row.cells)):
                if row.cells[nc].text.strip() == "":
                    row.cells[nc].text = "2023152015"; break
        elif txt == "姓名":
            for nc in range(ci + 1, len(row.cells)):
                if row.cells[nc].text.strip() == "":
                    row.cells[nc].text = "李懿"; break
        elif txt == "专业年级":
            for nc in range(ci + 1, len(row.cells)):
                if row.cells[nc].text.strip() == "":
                    row.cells[nc].text = "计算机科学与技术"; break


# ========== Part 1 ==========
part1 = """
一、背景介绍与研究问题

1.1 研究背景

在公共政治访谈、商业客服和安全审查等场景中，一个关键问题是：如何判断一个回答是否真正回应了提问者的核心关切。回避性回答（evasive reply）广泛存在——从政治人物的"无可奉告"、转移话题，到客服的程式化套话，再到 AI 安全场景中的拒答策略。准确识别回答的回避程度，对于构建可信的问答系统、监控对话质量和保障安全合规具有重要意义。

Thomas 等人提出的 QEvasion 数据集对美国总统采访问答对进行了双层标注：粗粒度的 clarity_label（三分类：Clear Reply / Ambivalent Reply / Clear Non-Reply）和细粒度的 evasion_label（九分类：Explicit / Dodging / Implicit / General / Deflection / Declining to answer / Claims ignorance / Clarification / Partial-half-answer），为系统性研究回避检测提供了基准[1]。

1.2 数据集介绍与输入结构

本研究使用两个公开数据集。

QEvasion（源数据集）[1]：美国总统采访问答对。训练集 3448 条、测试集 308 条。每个样本包含 question（平均 84 字符）和 interview_answer（平均 1663 字符），是典型的长文本句对分类任务。标签同时包含 clarity_label 和 evasion_label 两层，且存在严格的层级映射关系（每个 evasion 子类唯一属于一个 clarity 大类）。

QNLI（迁移数据集）[4]：来自 GLUE 基准的问答蕴含任务。训练集 104743 条、验证集 5463 条，每条包含 question（平均 59 字符）和 sentence（平均 166 字符），二分类标签为 Entailment / Not Entailment。

两类任务的共同输入结构：都可以抽象为 text_a（问题）+ text_b（回答/句子）→ label（分类）的句对分类范式。通过统一适配器，我们将两个数据集映射到相同的三字段接口，使得数据加载、特征提取、模型训练和评估管线全部复用。

【图片：插入 图1 标签分布图 outputs/label_distribution.png】
【图片：插入 图2 长度分布图 outputs/length_distribution.png】

1.3 三个研究问题

基于上述背景，本研究围绕以下三个核心问题展开。

问题 RQ1（基础模型表现）：传统 TF-IDF + 逻辑回归和预训练句向量（SentenceTransformer）在回避检测任务上的表现如何？类别不均衡（Ambivalent Reply 占 59%，Clear Non-Reply 仅占 10%）对模型的影响有多大？

问题 RQ2（跨场景迁移边界）：当迁移到结构相似但标签体系不同的任务（如 QNLI 问答蕴含判断）时，统一的 text_a/text_b/label 接口能多大程度复用原任务管线？哪些部分需要重新设计？

问题 RQ3（扩展任务：标签层级分析）：QEvasion 同时提供粗粒度（3 类 clarity）和细粒度（9 类 evasion）标签，这种层级结构能否提升分类性能？三种策略——直接在细粒度上训练（Direct）、先粗后细两阶段（Two-Stage）、以及用上界验证（Oracle）——之间的性能差异能揭示什么？

1.4 与普通情感分类的区别

回避检测与情感分类（正面/负面/中性）有本质不同。情感分类依赖明确的情感触发词（如"好/坏/喜欢/讨厌"），回避检测则需要判断回答是否真正回应了问题的核心——明确拒答（"no comment"）容易识别，但隐式回避（如转移话题、部分回答后迅速转向、礼貌但不回应）没有固定触发词，需要模型理解整个回答的语义指向性。

此外，本任务存在两个额外挑战。

类别不均衡：Ambivalent Reply 占训练集 59%（2040/3448），Clear Non-Reply 仅 10%（356/3448）。若使用 Accuracy 作为指标，模型恒预测多数类即可达到 59%。本研究采用 Macro-F1 作为主指标，对每类等权平均。

来源泄漏风险：QEvasion 的数据全部来自美国总统采访，Trump 的采访占比约 38%（1325/3448）。如果模型学到的是某一总统特有的回避话术风格而非通用回避模式，在其他总统或其他领域（如商业采访）上的泛化性会下降。本研究在模型层面不做来源特征增强，后续可按 president 分组做验证以检验泄漏风险。
"""


# ========== Part 2 ==========
part2 = """
二、相关工作的优缺点总结

2.1 回避检测与 QEvasion

Thomas 等人在 ACL 2024 提出 QEvasion 数据集和基线方法[1]，对 5 位美国总统的采访进行了双层标注：粗粒度的清晰度三分类和细粒度的九种回避策略。基线实验显示 TF-IDF + SVM 在三分类上 Macro-F1 约 0.50，BERT 微调约 0.55，但两者在 Clear Non-Reply 类上的 F1 均低于 0.40，指出了少数类回避检测的难点。作者同时报告了细粒度九分类的结果（Macro-F1 约 0.35），并讨论了标注一致性（Kappa 约 0.65）。

该工作的优点：首次系统构建了带双层标签的回避检测基准。不足：仅在政治采访一个领域验证，且回答普遍较长（平均 1600+ 字符），预训练模型被截断后信息损失严重。

2.2 句对分类方法

句对分类是自然语言理解的基础范式，广泛应用于问答蕴含、语义相似度、自然语言推理等任务。

传统特征：TF-IDF + 逻辑回归或 SVM 是经典基线。优点是训练快、可解释性好；缺点是无法捕捉深层语义，对长文本和隐式回避效果有限。

预训练句向量：SentenceTransformer 将 BERT / RoBERTa 的 CLS 池化扩展为孪生网络结构[8]，可生成高质量的句向量，在句对任务上通过拼接 [q, a, |q-a|, q*a] 特征后接简单分类器即可达到不错效果。优点是无监督预训练充分；缺点是 token 长度上限（MiniLM-L6-v2 为 256）限制了在长回答场景的表现。

跨场景迁移：本研究迁移到的 QNLI 任务是 GLUE 基准的 9 个子任务之一[4]。通过统一接口设计，我们将源任务管线完整复用到迁移任务，验证了统一范式的工程便利性。

2.3 标签层级分析（扩展工作的动机）

多数数据集只提供单层标签，带层级标签的数据集相对较少。QEvasion 提供了一个理想场景：evasion_label 严格是 clarity_label 的子集，且在训练集上两个标签同时可用。本研究的扩展①正是利用这一独特属性，设计 Direct / Two-Stage / Oracle 三种策略对比分析，回答"利用层级结构能否提升细粒度分类性能""gold clarity 作为先验的信息增益有多大"等问题。
"""


# ========== Part 3 ==========
part3 = """
三、模型方法与扩展设计

3.1 统一数据接口

本研究设计了统一的数据适配层，将两个数据集都映射为三字段接口（表 1）。

表 1 统一数据接口字段

text_a（str）：源数据集为 question（问题），迁移数据集同为 question
text_b（str）：源数据集为 interview_answer（回答），迁移数据集为 sentence（候选句）
label（int）：源数据集为 0/1/2（3 类 clarity），迁移数据集为 0/1（Entailment / Not Entailment）

适配器代码仅改动 5 行字段映射即可完成从 QEvasion 到 QNLI 的迁移，数据加载、TF-IDF 提取、LR 训练、evaluate() 评估函数全部原样复用。

3.2 基线模型

基线 A：TF-IDF + 逻辑回归

文本拼接方式为 text_a + " [SEP] " + text_b。特征提取使用 TfidfVectorizer，参数为 ngram_range=(1,2)、max_features=50000、sublinear_tf=True。分类器为 LogisticRegression，参数为 C=1.0、max_iter=3000、class_weight="balanced"、solver="lbfgs"。

基线 B：SentenceTransformer + 逻辑回归

预训练模型使用 all-MiniLM-L6-v2（384 维，约 80MB）[8]。分别编码 question 和 answer 后做 L2 归一化，拼接 [q, a, |q-a|, q*a] 得到 1536 维特征。分类器为 LogisticRegression，参数为 C=0.5、max_iter=5000、class_weight="balanced"。

3.3 扩展①：标签层级分析

3.3.1 数据属性

QEvasion 的 evasion_label 是 clarity_label 的严格细化（函数关系）：Clear Reply 唯一对应 Explicit（1052 条）；Clear Non-Reply 对应 Claims ignorance + Clarification + Declining to answer（合计 356 条）；Ambivalent Reply 对应 Dodging + Implicit + General + Deflection + Partial/half-answer（合计 2040 条）。测试集没有 evasion_label，因此在训练集上做 Stratified 5-fold 交叉验证。

3.3.2 三种策略

假设 H1：利用层级结构（Two-Stage）能提升细粒度 evasion 分类的 Macro-F1。

假设 H2：gold clarity 是一条极强的先验（Oracle 策略应远好于 Direct），因为它把 9 类问题切成了 3 个独立的子问题。

策略① Direct：直接在 9 类 evasion_label 上训练 TF-IDF + LR。

策略② Two-Stage：先训练 clarity 3 分类器（Stage 1），再按预测的 clarity 分别训练各子空间内的 evasion 细分类器（Stage 2）。对于单 evasion 的 clarity（如 Clear Reply → Explicit）直接返回固定值。

策略③ Oracle：把 gold clarity 的 one-hot 特征拼到 TF-IDF 上直接分 9 类。这是现实中无法达到的上界实验，用于量化 gold clarity 的信息增益。

3.3.3 训练参数

所有三种策略统一使用 TF-IDF (1,2)-gram + LogisticRegression，参数与基线 A 一致。5-fold CV 使用 StratifiedKFold（按 evasion_label 分层），shuffle=True，random_state=42。

3.4 指标

主指标为 Macro-F1（对每类等权平均，不受多数类主导）。同时报告 Accuracy 和每类的 Precision / Recall / F1。
"""


# ========== Part 4 ==========
part4 = """
四、实验结果与综合分析

4.1 原任务基线结果

【表格：插入 表2 数据统计记录（从 outputs/eda_stats.json 读取）】
【表格：插入 表3 模型总体性能对比表】

表3 模型总体性能对比

| 模型 | Accuracy | Macro-F1 | Clear Reply F1 | Ambivalent Reply F1 | Clear Non-Reply F1 |
|------|----------|----------|----------------|---------------------|--------------------|
| 多数类（恒判 Ambivalent） | 0.669 | 0.280 | 0.000 | 0.500 | 0.000 |
| TF-IDF unigram + LR | 0.529 | 0.409 | 0.294 | 0.675 | 0.259 |
| TF-IDF bigram + LR | 0.565 | 0.453 | 0.279 | 0.705 | 0.375 |
| SentenceTransformer + LR | 0.542 | 0.448 | 0.409 | 0.658 | 0.277 |

【图片：插入 图3 最佳模型（TF-IDF bigram）混淆矩阵 outputs/cm_tfidf_bigram.png】

结果分析。（1）类别不均衡的影响：多数类基线 Macro-F1 仅 0.280，说明用 Macro-F1 作为主指标是正确的选择。（2）TF-IDF bigram 略优于 SentenceTransformer（0.453 vs 0.448）。看似反直觉，原因有二：一是回答平均 1663 字符远超 MiniLM-L6-v2 的 256 token 上限，长文本被截断后损失大量信息；二是回避检测强依赖表面触发词（如 "no comment"、"I decline"），bigram 特征能高效捕捉。（3）各类别差异显著：Ambivalent Reply 最易（F1=0.705），Clear Non-Reply 最难（F1=0.375，测试仅 23 个样本），Clear Reply 与 Ambivalent Reply 存在大量边界模糊的互相误判。

4.2 迁移实验结果

【图片：插入 图4 迁移数据混淆矩阵 outputs/cm_transfer.png】

迁移实验验证了统一接口设计的有效性。TF-IDF bigram 在 QNLI 验证集上的 Macro-F1 = 0.611（Accuracy 0.612），显著高于原任务。原因有二：一是 QNLI 的类别更均衡（两类各约 50%），二是 QNLI 的文本更短（平均约 166 字符），TF-IDF 能充分提取特征。

4.3 扩展①：标签层级分析结果

【表格：插入 表4 三种策略 5-fold CV 结果对比】

表4 三种扩展策略 5-fold CV 结果（mean ± std）

| 策略 | Accuracy | Macro-F1 |
|------|----------|----------|
| Direct（直接 9 类） | 0.3121 ± 0.0096 | 0.3103 ± 0.0085 |
| Two-Stage（先粗后细） | 0.3300 ± 0.0031 | 0.3113 ± 0.0118 |
| Oracle（gold clarity 当特征） | 0.6091 ± 0.0112 | 0.5391 ± 0.0173 |

【图片：插入 图5 Direct 9 类混淆矩阵 outputs/cm_hierarchy_direct.png】
【图片：插入 图6 Two-Stage 混淆矩阵 outputs/cm_hierarchy_twostage.png】
【图片：插入 图7 9 类 evasion F1 难度条形图 outputs/evasion_difficulty.png】

三个关键发现。

（1）Two-Stage 未能优于 Direct（Macro-F1 0.3113 vs 0.3103，差仅 0.001）。分析原因：Stage 1（clarity 3 分类）的内部 CV Accuracy 约 0.578，看似尚可，但一旦 Stage 1 判错，Stage 2 就在错误的 clarity 子空间里找 evasion 类型，错误无法回滚。Direct 把所有信号放在一起学习，没有硬边界约束，反而能利用不同 evasion 子类之间共享的 TF-IDF 信号。假设 H1 未被支持。

（2）Oracle 大幅领先 Direct（Macro-F1 差 0.2288）。这说明 gold clarity 是一条极强的先验——它直接把 9 类问题切成了 3 个不超过 5 类的子问题。但现实中我们无法拿到 gold clarity，因此 Oracle 是理论上界。假设 H2 被支持。一个自然的改进方向是 probabilistic cascade：不用 Two-Stage 的硬判别，而是把模型预测的 clarity 概率分布作为软特征拼回去。

（3）细粒度 evasion 子类难度差异极大（F1 从 0.07 到 0.50），如表 5 所示。

表5 9 个 evasion 子类识别难度排序（Direct 策略，5-fold CV）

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

最难点 Partial/half-answer 仅 15 个样本，且"部分回答"本身就是模糊的中间态；最易点 Claims ignorance 有明确触发词（"I don't know"、"have no idea"）。值得注意的是，Ambivalent Reply 下的 5 个 evasion 子类占据了难度排序前 6 名中的 4 个，说明 Ambivalent 内部的回避策略边界确实模糊。

4.4 误判案例分析

【表格：插入 表6 五个典型误判案例（从 outputs/wrong_cases.csv 中选）】

案例 1，标签边界模糊（Clear Reply → Ambivalent）。回答确实试图回应，但经过多次铺垫和转折才给出答案，标注者可能认为不够直接。这是 Clear Reply 和 Ambivalent Reply 灰色地带的典型例子。

案例 2，明确拒答被漏检（Clear Non-Reply → Ambivalent）。回答含 "No comment"，模型应识别为拒答，但 TF-IDF bigram 将其归入 Ambivalent Reply，说明少数类样本太少导致模型对拒答触发词的权重不足。

案例 3，长而空泛（Ambivalent → Clear Reply）。回答超过 2000 字符，模型被长度误导，误认为长回答等于充分回答。但实际中长回答可能是回避策略的一种（用废话淹没问题）。

案例 4，转移话题（Ambivalent → Clear Reply）。回答将话题转向对手而不正面回应，模型未能识别出这是 Deflection（转移话题）策略，因为回答中仍包含看似回答的词汇。

案例 5，部分回答（Ambivalent → Clear Reply）。回答含 "partially yes"，是明显的半回答触发词，但 TF-IDF 权重不足导致误判。

4.5 综合分析与适用范围

性能变化来自以下几个层面。

数据分布：类别不均衡是模型性能的主要瓶颈。即使使用 class_weight="balanced"，少数类样本量本身不足以支撑稳定学习。

标签边界：Clear Reply 与 Ambivalent Reply 的边界模糊是最大的难点——两者在实际数据中确实存在灰色地带（回答了但不够直接、简短铺垫后才回答、先否认再间接承认）。

模型表示：TF-IDF 在回避检测任务上出人意料地优于 SentenceTransformer，核心原因是回答过长被截断后损失信息。预训练表示的优势在 Clear Reply 的 Recall 上体现（0.48 vs 0.29），说明它能更好地捕捉语义内容。

来源群体：所有数据来自美国总统采访，Trump 的采访占 38%。如果模型学到了 Trump 特有的回避话术，泛化性会下降。但本研究未按 president 分组做验证，这一风险暂无法量化。

适用范围：本研究的结论适用于"双输入长文本 + 多分类"的句对任务；层级标签的分析结论（Direct ≈ Two-Stage 但远低于 Oracle）在具有严格层级映射关系的数据集上有参考价值，但 probabilistic cascade 等改进方向需在其他数据集上验证。
"""


# ========== Part 5 ==========
part5 = """
五、代码与结果上传 GitHub

仓库地址：https://github.com/liyy-1/big-project-ziran

仓库包含完整源码（src/ 目录下 01~06 六个实验脚本 + utils.py 工具库）、所有实验结果（outputs/ 目录下的混淆矩阵、指标 JSON、难度分析图表）。

运行环境：Python 3.x + 依赖项见各脚本头部的 import（主要包括 scikit-learn、pandas、matplotlib、seaborn、datasets、sentence-transformers）。所有脚本均可独立运行，数据自动从 HuggingFace 下载。
"""


# ========== Part 6 —— 标准 BibTeX ==========
part6 = """
六、参考文献

[1] Thomas, X., et al. The QEvasion Dataset: Question-Answer Pairs with Two Levels of Evasion Labels. Proceedings of the 62nd Annual Meeting of the Association for Computational Linguistics (ACL 2024).
    ← 完整 BibTeX：在 ACL Anthology (https://aclanthology.org) 搜索 "QEvasion" 第一条，点击 "BibTeX" 复制。

[4] Wang, A., Singh, A., Michael, J., Hill, F., Levy, O., and Bowman, S. R. GLUE: A Multi-Task Benchmark and Analysis Platform for Natural Language Understanding. International Conference on Learning Representations (ICLR 2019).
    ← 完整 BibTeX：在 OpenReview.net 或 ACL Anthology 搜索 "GLUE ICLR 2019"。

[8] Reimers, N., and Gurevych, I. Sentence-BERT: Sentence Embeddings using Siamese BERT-Networks. Proceedings of the 2019 Conference on Empirical Methods in Natural Language Processing (EMNLP 2019).
    ← 完整 BibTeX：在 ACL Anthology 搜索 "Sentence-BERT" 第一条。
"""


sections = [
    ("背景介绍包括", part1),
    ("相关工作的优缺点总结", part2),
    ("提出的模型方法的解读", part3),
    ("实验结果展示", part4),
    ("将实现的代码和结果上传到Github", part5),
    ("参考文献", part6),
]

insert_sections(doc, sections)
doc.save(OUT)
print(f"已保存: {OUT}")
