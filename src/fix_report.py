import docx, docx.oxml
from docx.oxml.ns import qn

path = r"d:\自然语言处理\大作业\大作业报告_李懿_2023152015.docx"
d = docx.Document(path)

# 1. 改被顶掉的章节标题
fixes = {
    "背景介绍概括": "一、背景介绍与研究问题",
    "提出的模型方法的解读": "三、模型方法与扩展设计",
    "实验结果展示": "四、实验结果与综合分析",
    "将实现的代码和结果上传到Github": "五、代码与结果上传 GitHub",
    "参考文献": "六、参考文献",
}

for p in d.paragraphs:
    t = p.text.strip()
    if t in fixes and p.runs:
        # 只改第一个 run 的前几个字？不行，直接改第一个 run 的全部文字
        p.runs[0].text = fixes[t]
        for run in p.runs[1:]:
            run.text = ""
        print(f"改标题: {t} → {fixes[t]}")

# 2. 找「六、参考文献」段落
ref_idx = None
for i, p in enumerate(d.paragraphs):
    if p.text.strip() == "六、参考文献":
        ref_idx = i
        break

# 3. 在它后面追加三篇文献
if ref_idx is not None:
    refs = [
        "[1] Thomas, K., Filandrianos, G., Lymperaiou, M., Zerva, C., and Stamou, G. I Never Said That: A dataset, taxonomy and baselines on response clarity classification. Findings of the Association for Computational Linguistics: EMNLP 2024.",
        "",
        "[2] Wang, A., Singh, A., Michael, J., Hill, F., Levy, O., and Bowman, S. R. GLUE: A Multi-Task Benchmark and Analysis Platform for Natural Language Understanding. International Conference on Learning Representations (ICLR 2019).",
        "",
        "[3] Reimers, N., and Gurevych, I. Sentence-BERT: Sentence Embeddings using Siamese BERT-Networks. Proceedings of the 2019 Conference on Empirical Methods in Natural Language Processing (EMNLP-IJCNLP 2019), pages 3982-3992.",
    ]
    target = d.paragraphs[ref_idx]._element
    for line in reversed(refs):
        new_p = docx.oxml.OxmlElement("w:p")
        r = docx.oxml.OxmlElement("w:r")
        rPr = docx.oxml.OxmlElement("w:rPr")
        rFonts = docx.oxml.OxmlElement("w:rFonts")
        rFonts.set(qn("w:ascii"), "宋体")
        rFonts.set(qn("w:eastAsia"), "宋体")
        rPr.append(rFonts)
        sz = docx.oxml.OxmlElement("w:sz")
        sz.set(qn("w:val"), "18")
        rPr.append(sz)
        r.append(rPr)
        t_elem = docx.oxml.OxmlElement("w:t")
        t_elem.text = line
        t_elem.set(qn("xml:space"), "preserve")
        r.append(t_elem)
        new_p.append(r)
        target.addnext(new_p)
    print("在参考文献后追加了 5 行")

d.save(path)
print("保存完成")
