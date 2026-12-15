"""
阶段 ①：数据准备 + 探索性数据分析（EDA）
产出：
  - outputs/label_distribution.png     ← 图1：标签分布图
  - outputs/length_distribution.png    ← 图2：长度分布图
  - outputs/eda_stats.json             ← 表1需要的统计数据
运行后报告里【表1】和【图1、图2】就可以开始填了
"""
import sys, os, json
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import seaborn as sns

from utils import (
    set_seed, load_qevasion, inspect_labels, build_adapted_df,
    OUTPUT_DIR, LABEL_ORDER
)

set_seed()


def main():
    # 1. 加载数据
    raw_train, raw_test = load_qevasion()

    # 2. 检查标签
    unique_labels = inspect_labels(raw_train, raw_test)

    # 3. 统一格式
    global LABEL_ORDER
    label_order = list(unique_labels)  # 用检测到的真实标签顺序
    LABEL_ORDER.clear()
    LABEL_ORDER.extend(label_order)

    train = build_adapted_df(raw_train, label_order)
    test = build_adapted_df(raw_test, label_order)
    print(f"\n统一后 train: {train.shape}, test: {test.shape}")
    print(f"标签顺序: {label_order}")

    # ============ 表1 数据统计 ============
    def length_stats(df, col):
        lens = df[col].str.len()
        return {
            "mean": round(lens.mean(), 1),
            "median": round(lens.median(), 1),
            "min": int(lens.min()),
            "max": int(lens.max()),
        }

    stats = {}
    for name, df in [("train", train), ("test", test)]:
        missing_q = int((raw_train.loc[df.index, "question"] == "").sum()) if name == "train" else 0
        stats[name] = {
            "n_samples": len(df),
            "n_missing": missing_q,
            "avg_q_len": length_stats(df, "text_a")["mean"],
            "avg_a_len": length_stats(df, "text_b")["mean"],
        }

    # 保存统计
    stats_path = os.path.join(OUTPUT_DIR, "eda_stats.json")
    with open(stats_path, "w", encoding="utf-8") as f:
        json.dump({"label_order": label_order, **stats}, f, indent=2, ensure_ascii=False)
    print(f"\n>>> 数据统计已保存: {stats_path}")
    print(json.dumps(stats, indent=2, ensure_ascii=False))

    # ============ 图1：标签分布 ============
    fig, axes = plt.subplots(1, 2, figsize=(12, 5))

    for ax, (name, df) in zip(axes, [("Train", train), ("Test", test)]):
        vc = df["label_name"].value_counts()
        vc = vc.reindex(label_order)  # 统一顺序
        bars = ax.bar(range(len(label_order)), vc.values, color=["#4C72B0", "#DD8452", "#55A868"][:len(label_order)])
        ax.set_xticks(range(len(label_order)))
        ax.set_xticklabels(label_order, rotation=15, ha="right", fontsize=10)
        ax.set_ylabel("Count")
        ax.set_title(f"Clarity Label Distribution ({name}, n={len(df)})")
        for bar, v in zip(bars, vc.values):
            ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 5,
                    str(int(v)), ha="center", va="bottom", fontsize=10)

    plt.tight_layout()
    fig1_path = os.path.join(OUTPUT_DIR, "label_distribution.png")
    plt.savefig(fig1_path, dpi=150)
    plt.close(fig)
    print(f"\n>>> 图1已保存: {fig1_path}")

    # ============ 图2：长度分布（按 clarity_label 分面） ============
    # 合并 train+test 画图，分别看 question 长度和 answer 长度
    combined = train[["text_a", "text_b", "label_name"]].copy()
    combined["q_len"] = combined["text_a"].str.len()
    combined["a_len"] = combined["text_b"].str.len()

    fig, axes = plt.subplots(1, 2, figsize=(14, 5), sharey=True)

    # Question 长度
    sns.histplot(data=combined, x="q_len", hue="label_name", hue_order=label_order,
                 bins=40, ax=axes[0], element="step", fill=False)
    axes[0].set_xlabel("Question Length (chars)")
    axes[0].set_title("Question Length by Clarity Label")
    axes[0].set_ylabel("Count")

    # Answer 长度
    sns.histplot(data=combined, x="a_len", hue="label_name", hue_order=label_order,
                 bins=40, ax=axes[1], element="step", fill=False)
    axes[1].set_xlabel("Answer Length (chars)")
    axes[1].set_title("Answer Length by Clarity Label")
    axes[1].legend_.remove()  # 去掉重复 legend

    plt.tight_layout()
    fig2_path = os.path.join(OUTPUT_DIR, "length_distribution.png")
    plt.savefig(fig2_path, dpi=150)
    plt.close(fig)
    print(f">>> 图2已保存: {fig2_path}")

    # ============ 按 president 分组（数据泄漏检查） ============
    if "group" in train.columns and train["group"].nunique() > 1:
        grp = train.groupby("group").size().sort_values(ascending=False)
        print(f"\n>>> 数据泄漏检查：train 按 president 分组 Top10:")
        print(grp.head(10).to_string())

    print("\n" + "=" * 60)
    print("EDA 完成！请填报告【表1 数据统计记录】和【图1、图2】")
    print("=" * 60)


if __name__ == "__main__":
    main()
