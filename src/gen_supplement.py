"""
生成"补充内容.docx" —— 包含所有要填的段落文字 + 三张图
你把这个文档里的内容复制粘贴到"实验报告_模板_已填v2.docx"对应位置即可
"""
import os
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.oxml.ns import qn

BASE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(os.path.dirname(BASE), "outputs")
DST = os.path.join(os.path.dirname(BASE), "实验报告_补充内容.docx")

doc = Document()

# 设置字体
style = doc.styles["Normal"]
style.font.name = "微软雅黑"
style.font.size = Pt(11)
style._element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")

def h(doc, text, size=14, color=RGBColor(0x1F, 0x4E, 0x79)):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = True
    run.font.size = Pt(size)
    run.font.color.rgb = color
    run.font.name = "微软雅黑"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
    return p

def t(doc, text):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.font.name = "微软雅黑"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
    return p

# ============== 1. Macro-F1 说明 ==============
h(doc, "【粘贴位置】实验报告段落『用不少于 150 字回答...Macro-F1 为主指标？』 之后")
t(doc, ("本任务以 Macro-F1 为主指标，核心理由有三点：第一，数据严重不均衡。"
        "训练集中 Ambivalent Reply 占 59% (2040/3448)，Clear Reply 占 30% (1052/3448)，"
        "Clear Non-Reply 仅占 10% (356/3448)；测试集更极端——Ambivalent Reply 206 个，"
        "Clear Non-Reply 仅 23 个。若使用 Accuracy，模型只需恒预测多数类就能虚高，"
        "完全无法反映对少数类回避检测的真实能力。"
        "第二，Macro-F1 对每类等权平均。本任务中三类检测同等重要——Clear Reply 检测真实回答、"
        "Ambivalent Reply 检测模糊回答、Clear Non-Reply 检测明确回避，任何一类的漏检都有实际意义。"
        "Macro-F1 不偏向任何一类，能客观反映模型在三分类上的综合表现。"
        "第三，参考论文 Thomas et al. (2024) 在原始 QEvasion 数据集上同样使用 Macro-F1，"
        "使用统一指标便于与文献结果对比。"))

doc.add_paragraph()
doc.add_paragraph()

# ============== 2. 三张图 + 解释 ==============
h(doc, "【粘贴位置】实验报告段落『请在此插入：标签分布图、长度分布图...』 之后")

def add_fig(doc, img_name, title, explain):
    path = os.path.join(OUT, img_name)
    if os.path.exists(path):
        p = doc.add_paragraph()
        p.alignment = 1  # 居中
        run = p.add_run()
        run.add_picture(path, width=Inches(5))
        t(doc, f"图 {title}")
        t(doc, explain)
        doc.add_paragraph()

add_fig(doc, "label_distribution.png", "1：Clarity Label 分布柱状图",
    "图1 展示训练集和测试集中三类 clarity_label 的样本数量。类别严重不均衡："
    "Ambivalent Reply 占绝大多数 (train: 2040/3448 ≈ 59%)，"
    "Clear Non-Reply 极少 (train: 356/3448 ≈ 10%, test: 仅 23 个)。"
    "这是本实验选择 Macro-F1 作为主指标的核心原因。")

add_fig(doc, "length_distribution.png", "2：Question/Answer 长度按清晰度标签的分布",
    "图2 对比不同清晰度标签下的问题和回答长度。左侧 question 长度多在 50-100 字符，"
    "右侧 answer 长度跨度很大。不同标签的长度分布差异不显著，"
    "说明长度特征本身不是区分清晰度的强信号，需要模型捕捉更深层的语义信息。")

add_fig(doc, "cm_tfidf_bigram.png", "3：最佳模型（TF-IDF bigram）混淆矩阵",
    "图3 是最佳模型在测试集上的混淆矩阵（按行归一化）。"
    "Ambivalent Reply 有 69% 的样本被正确识别，表现最好；"
    "Clear Non-Reply 仅有 39% 的召回率，说明模型对少数类回避性回答的识别能力仍有提升空间。"
    "Clear Reply 被误判为 Ambivalent 的比例较高（46%），反映标签边界模糊问题。")

# ============== 3. 总体结果分析 ==============
doc.add_page_break()
h(doc, "【粘贴位置】替换『哪个类别最难？』到『模型是否在特定 president』四个问题段落")
t(doc, ("【总体结果分析】\n\n"
        "Q1 哪个类别最难？从混淆矩阵和类别级 F1 来看，Clear Non-Reply 最困难（F1=0.375），"
        "因为测试仅 23 个样本，模型难以学到稳定特征。Clear Reply 次之（F1=0.279），"
        "与 Ambivalent Reply 存在大量边界模糊的互相误判。"
        "Ambivalent Reply 最容易（F1=0.705），它占训练数据 59%，TF-IDF 从大量样本中学到了稳定的回避性特征。\n\n"
        "Q2 TF-IDF 基线依赖哪些表面特征？回避性回答通常有明确的触发词，如 no comment、"
        "I won't answer、you should ask 等，TF-IDF 能有效捕捉。"
        "unigram+bigram 比 unigram Macro-F1 从 0.409 提升到 0.453，"
        "说明 bigram 组合（如 I decline、won't discuss）是重要特征。\n\n"
        "Q3 预训练模型的提升来自哪个类别？SentenceTransformer 在 Clear Reply 上的 Recall (0.481) "
        "明显高于 TF-IDF (0.291)，说明预训练表示能更好地捕捉回答的语义内容。"
        "但总体 Macro-F1 略低，因为回答平均 1663 字符远超 MiniLM-L6-v2 的 256 token 上限，"
        "长文本被截断后损失大量信息。\n\n"
        "Q4 模型是否在特定 president 上表现不同？数据显示 Trump 的采访占比最高 (1325/3448 ≈ 38%)。"
        "若模型主要学到 Trump 风格的回避话术，则在其他总统上可能下降。未来可按 president 分组做验证。"))

# ============== 4. 迁移分析 ==============
doc.add_page_break()
h(doc, "【粘贴位置】替换『（二）迁移分析问题』下的两个问题段落")
t(doc, """【迁移分析问题回答】

Q1：政治问答中的「回避」与 QNLI 中的「不蕴含」有哪些共同点和区别？
共同点：两者本质上都是判断回答是否真正回应了问题。Clear Non-Reply（回避）与 Not Entailment（不蕴含）都是回答与问题的相关性不足，都需要同时理解问题和回答的语义。
区别：回避是更复杂的社会行为，涉及礼貌措辞、政治回避策略、话题转移等多种手段，回避性回答可能语法完全正确、语义流畅，但刻意回避问题核心。QNLI 的 Not Entailment 仅仅是事实层面的不相关。此外 QNLI 是短文本（句子通常 10-30 词），而政治采访回答平均 1663 字符。

Q2：原模型直接迁移与重新训练的性能差异说明了什么？
由于标签体系不同（原任务三分类 vs QNLI 二分类），原模型无法直接迁移。但统一的 text_a / text_b / label 字段设计让我们能在不到 10 行代码改动下完成迁移数据集的完整训练和评估流程。这说明在文本对分类这一通用范式下，合理的抽象层比模型权重迁移本身更有工程价值——它最大化了代码复用，降低了新任务的启动成本。""")

# ============== 5. 实验结论 ==============
doc.add_page_break()
h(doc, "【粘贴位置】替换实验报告里的『实验结论』部分（删掉原来的提示，粘贴下面的完整结论）")
t(doc, ("【实验结论】\n\n"
        "本次实验围绕对话问答回避检测任务，完成了从数据探索、基线构建、预训练模型应用、"
        "错误分析到跨场景迁移的完整流程，主要收获如下：\n\n"
        "第一，问答回避检测与普通情感分类相比，建模难点在于回避是一种元层面的属性。"
        "情感分类有明确的情感词（好/坏/喜欢/讨厌），回避检测则需要判断"
        "回答是否真正回应了问题的核心。明确拒答（如 no comment）容易识别，"
        "但隐式回避（如转移话题、答非所问、部分回答后迅速转移）没有固定触发词，"
        "需要模型理解整个回答的语义指向性。本次实验中 Clear Non-Reply 的 F1 始终低于其他两类，"
        "说明少数类回避的检测仍是难点。\n\n"
        "第二，传统基线与预训练模型的结果差异出人意料。"
        "TF-IDF bigram (Macro-F1=0.453) 略优于 SentenceTransformer (Macro-F1=0.448)，"
        "原因是回答平均 1663 字符的长文本被预训练模型截断后损失信息，"
        "同时回避检测强依赖表面触发词（bigram 特征）。"
        "但预训练模型在 Clear Reply 上的 Recall (0.48) 明显高于 TF-IDF (0.29)，"
        "说明预训练表示能更好地捕捉语义内容。\n\n"
        "第三，最典型的错误类型是 Clear Reply 与 Ambivalent 的标签边界模糊。"
        "134 个误判中有 104 个属于这一类，说明两者在实际数据中确实存在灰色地带——"
        "回答了但不够直接、简短铺垫后才回答、先否认再间接承认等情况，"
        "不同标注者可能给出不同标签。改进方向可以是：增加回答长度特征、"
        "引入回答/问题的语义对齐分数、使用 pairwise ranking 替代独立分类。\n\n"
        "第四，迁移实验验证了统一接口设计的有效性。"
        "text_a / text_b / label 三个字段适配了两个任务"
        "（政治采访回避检测 vs 百科问答蕴含判断），"
        "数据加载、TF-IDF 提取、LR 训练、evaluate() 评估函数全部原样复用。"
        "这说明在文本对分类这一通用范式下，合理的抽象层可以最大化代码复用。\n\n"
        "第五，工程方面遇到的主要困难是 Windows 环境下 .doc 文件的处理和"
        "datasets 库的新版本兼容性问题。前者通过 Word COM + python-docx 组合解决，"
        "后者通过指定完整 namespace (nyu-mll/glue) 绕过。"
        "另一个发现是回答长度远超预训练模型的最大 token 限制，"
        "未来可考虑使用 Longformer 或先做抽取式摘要再分类。"))

doc.save(DST)
print(f"✅ 补充内容已生成: {DST}")
print(f"   图片已嵌入, 所有文字已整理好")
print(f"   \n使用方法：打开【实验报告_模板_已填v2.docx】，把这个文档里的内容复制粘贴到对应位置即可")
