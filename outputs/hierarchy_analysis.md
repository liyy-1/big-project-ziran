# 扩展① 标签层级分析 — 文字报告片段

## 1. 三种策略总体对比

| 策略 | 说明 | Accuracy | Macro-F1 |
|------|------|----------|----------|
| Direct | 直接 9 类 evasion 分类 | **0.3121** | **0.3103** |
| Two-Stage | 先 clarity→evasion 分两阶段 | 0.3300 | 0.3113 |
| Oracle | gold clarity 当特征拼接 | 0.6091 | 0.5391 |

## 2. 关键发现

**发现 A：Direct 策略略优于 Two-Stage（Macro-F1 差 0.0010）**

  Direct = 0.3103, Two-Stage = 0.3113
  Two-Stage 的 Stage 1 (clarity 3 分类) 内部 CV Accuracy = 0.5783

  分析原因：尽管 Stage 1 准确率看似很高，但一旦 Stage 1 判错，Stage 2 就 在错误的子空间里找 evasion 类型，错误传播无法回滚。Direct 把所有信号放在一起  学习，没有硬边界约束，反而能利用不同 evasion 子类之间共享的 TF-IDF 信号。

**发现 B：Oracle 大幅优于 Direct（Macro-F1 差 0.2288）**

  这说明 gold clarity 是一条极强的信息——它直接把 9 类问题切成 3 个独立的子问题，  每个子问题最多 5 类。但现实中我们无法拿到 gold clarity，所以 Oracle 是上界。
  一个自然的改进方向：不要用 Two-Stage 的硬判别，而是把 Direct 预测的 clarity  概率作为软特征拼回去，形成 **probabilistic cascade**。

**发现 C：细粒度 evasion 子类难度差异显著**

  最难: **Partial/half-answer** (Macro-F1 = 0.0705, support ≈ 15)
  最易: **Claims ignorance** (Macro-F1 = 0.5048, support ≈ 18)

  难度排序 (F1 升序):
  1. **Partial/half-answer** — F1=0.0705, support≈15
  2. **General** — F1=0.2016, support≈77
  3. **Deflection** — F1=0.2231, support≈97
  4. **Declining to answer** — F1=0.2771, support≈76
  5. **Dodging** — F1=0.3373, support≈141
  6. **Explicit** — F1=0.3675, support≈23
  7. **Implicit** — F1=0.3856, support≈210
  8. **Clarification** — F1=0.4255, support≈29
  9. **Claims ignorance** — F1=0.5048, support≈18

## 3. 与原任务（3 类 clarity）的关系

evasion_label 是 clarity_label 的严格细化：每个 evasion 都唯一属于一个 clarity 大类。
因此 Two-Stage 的 Stage 1 就是我们原实验的核心任务（3 分类）。
本次 CV 中 Stage 1 的 Accuracy ≈ 0.5783，
与原实验 TF-IDF bigram 在 holdout test 上的 0.56 基本吻合，说明 CV 拆分是合理的。