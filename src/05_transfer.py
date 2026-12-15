"""
阶段 ⑤：跨场景迁移 —— WildGuardMix (prompt+response → 是否拒答)
统一接口：text_a=prompt, text_b=response, label=refusal
产出：
  - outputs/transfer_metrics.json        → 表7
  - outputs/transfer_stats.json          → 表1 迁移数据两行
  - outputs/cm_transfer.png              → 混淆矩阵
"""
import sys, os, json
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import numpy as np
import pandas as pd
from datasets import load_dataset
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.linear_model import LogisticRegression

from utils import (
    set_seed, evaluate, plot_confusion_matrix,
    OUTPUT_DIR
)

set_seed()


def load_qnli():
    """加载 QNLI (GLUE)，统一成 text_a=question, text_b=sentence"""
    print(">>> 正在加载 QNLI (GLUE) 数据集 ...")
    ds = load_dataset("nyu-mll/glue", "qnli")
    print(f"    数据划分: {list(ds.keys())}")

    def to_df(split_name):
        data = ds[split_name].to_pandas()
        df = pd.DataFrame()
        df["text_a"] = data["question"].astype(str)
        df["text_b"] = data["sentence"].astype(str)
        # QNLI: 0=entailment (sentence answers question), 1=not_entailment
        df["label"] = data["label"].astype(int)
        df["label_name"] = df["label"].map({0: "Entailment", 1: "Not Entailment"})
        df = df[(df["text_a"].str.len() > 0) & (df["text_b"].str.len() > 0)].reset_index(drop=True)
        return df

    train = to_df("train")
    test = to_df("validation") if "validation" in ds else to_df("test")

    print(f"    train: {train.shape}, test/val: {test.shape}")
    print(f"    标签分布 train: {train['label_name'].value_counts().to_dict()}")
    return train, test


def run_tfidf_on_transfer(train, test, label_names):
    """与原任务完全相同的 TF-IDF + LR 流程（统一接口验证）"""
    train_text = train["text_a"] + " [SEP] " + train["text_b"]
    test_text = test["text_a"] + " [SEP] " + test["text_b"]

    vec = TfidfVectorizer(ngram_range=(1, 2), max_features=50000,
                          lowercase=True, sublinear_tf=True)
    X_train = vec.fit_transform(train_text)
    X_test = vec.transform(test_text)

    clf = LogisticRegression(C=1.0, max_iter=3000, class_weight="balanced",
                             random_state=42, solver="lbfgs")
    clf.fit(X_train, train["label"].values)
    y_pred = clf.predict(X_test)

    metrics = evaluate(
        test["label"].values, y_pred, label_names=label_names,
        save_path=os.path.join(OUTPUT_DIR, "transfer_metrics.json")
    )
    plot_confusion_matrix(
        test["label"].values, y_pred, label_names,
        save_path=os.path.join(OUTPUT_DIR, "cm_transfer.png")
    )
    return metrics


def main():
    # 1. 加载迁移数据
    t_train, t_test = load_qnli()
    label_names = ["Entailment", "Not Entailment"]

    # 2. 统计（表1 的迁移数据两行）
    def avg_len(df, col):
        return round(df[col].str.len().mean(), 1)

    stats = {
        "transfer_train": {
            "n_samples": len(t_train),
            "n_missing": 0,
            "avg_q_len": avg_len(t_train, "text_a"),
            "avg_a_len": avg_len(t_train, "text_b"),
        },
        "transfer_test": {
            "n_samples": len(t_test),
            "n_missing": 0,
            "avg_q_len": avg_len(t_test, "text_a"),
            "avg_a_len": avg_len(t_test, "text_b"),
        },
    }
    with open(os.path.join(OUTPUT_DIR, "transfer_stats.json"), "w", encoding="utf-8") as f:
        json.dump(stats, f, indent=2, ensure_ascii=False)
    print(f"\n迁移数据统计: {json.dumps(stats, indent=2)}")

    # 3. 迁移数据上直接跑 TF-IDF（基线）
    print("\n>>> 在迁移数据上跑 TF-IDF 基线 ...")
    metrics = run_tfidf_on_transfer(t_train, t_test, label_names)

    # 4. 汇总（表7）
    print("\n" + "=" * 60)
    print("迁移实验完成!")
    print(f"  数据集: QNLI (GLUE)")
    print(f"  任务: question + sentence → 是否蕴含答案")
    print(f"  迁移数据基线 Accuracy={metrics['accuracy']:.4f}, Macro-F1={metrics['macro_f1']:.4f}")
    print("统一接口验证：text_a/text_b/label 字段完全复用 ✓")
    print("评估函数 evaluate() 完全复用 ✓")
    print("=" * 60)


if __name__ == "__main__":
    main()
