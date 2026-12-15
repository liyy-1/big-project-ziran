"""
统一工具函数：种子固定、标签映射、评估指标、数据集适配器
所有脚本都 import 这个文件
"""
import os
import json
import random
import numpy as np
import pandas as pd

try:
    import torch
    _TORCH_AVAILABLE = True
except ImportError:
    _TORCH_AVAILABLE = False

from sklearn.metrics import (
    accuracy_score, precision_score, recall_score, f1_score,
    classification_report, confusion_matrix
)

# ============ 全局配置 ============
SEED = 42
OUTPUT_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "outputs")
os.makedirs(OUTPUT_DIR, exist_ok=True)

# 高层三分类标签（按报告顺序）
# 数据集实际值做了归一化：Ambivalent → Ambivalent Reply
LABEL_NORMALIZE = {
    "Ambivalent": "Ambivalent Reply",
    "Ambivalent Reply": "Ambivalent Reply",
    "Clear Reply": "Clear Reply",
    "Clear Non-Reply": "Clear Non-Reply",
}
LABEL_ORDER = ["Clear Reply", "Ambivalent Reply", "Clear Non-Reply"]


# ============ 种子固定 ============
def set_seed(seed=SEED):
    random.seed(seed)
    np.random.seed(seed)
    if _TORCH_AVAILABLE:
        torch.manual_seed(seed)
        torch.cuda.manual_seed_all(seed)
    os.environ["PYTHONHASHSEED"] = str(seed)


# ============ 数据集加载与适配 ============
def load_qevasion():
    """加载 QEvasion 数据集，返回 (train_df, test_df)"""
    from datasets import load_dataset
    print(">>> 正在加载 QEvasion 数据集 ...")
    ds = load_dataset("ailsntua/QEvasion")
    print(f"    数据划分: {list(ds.keys())}")

    # 转 pandas
    train = ds["train"].to_pandas()
    test = ds["test"].to_pandas()

    print(f"    train: {train.shape}, test: {test.shape}")
    print(f"    列名: {list(train.columns)}")

    return train, test


def inspect_labels(train_df, test_df):
    """打印标签分布，帮助确认标签映射"""
    print("\n>>> clarity_label 分布：")
    print("    train:", train_df["clarity_label"].value_counts().to_dict())
    print("    test :", test_df["clarity_label"].value_counts().to_dict())

    if "evasion_label" in train_df.columns:
        print("\n>>> evasion_label 分布：")
        print("    train:", train_df["evasion_label"].value_counts().to_dict())
        print("    test :", test_df["evasion_label"].value_counts().to_dict())

    # 根据实际标签动态设置 LABEL_ORDER
    unique_labels = sorted(train_df["clarity_label"].unique().tolist())
    print(f"\n>>> 检测到 {len(unique_labels)} 个 clarity_label: {unique_labels}")
    return unique_labels


def build_adapted_df(df, label_order=None):
    """
    把原始 DataFrame 转成统一格式:
    text_a, text_b, label (int), label_name, group
    """
    if label_order is None:
        label_order = LABEL_ORDER

    out = pd.DataFrame()
    out["text_a"] = df["question"].astype(str)
    out["text_b"] = df["interview_answer"].astype(str)
    out["label_name"] = df["clarity_label"].astype(str).map(LABEL_NORMALIZE).fillna(df["clarity_label"].astype(str))
    out["label"] = out["label_name"].map({name: i for i, name in enumerate(label_order)}).astype(int)

    # group 字段：优先 president，没有就 title
    if "president" in df.columns:
        out["group"] = df["president"].astype(str)
    elif "title" in df.columns:
        out["group"] = df["title"].astype(str)
    else:
        out["group"] = "unknown"

    # 保留细粒度标签（如果有）
    if "evasion_label" in df.columns:
        out["evasion_label"] = df["evasion_label"].astype(str)

    # 清洗空文本
    out = out[(out["text_a"].str.len() > 0) & (out["text_b"].str.len() > 0)].reset_index(drop=True)
    return out


# ============ 评估函数 ============
def evaluate(y_true, y_pred, label_names=None, save_path=None):
    """
    统一评估：返回 dict，同时可选保存到 json/csv
    """
    if label_names is None:
        label_names = LABEL_ORDER

    metrics = {}
    metrics["accuracy"] = float(accuracy_score(y_true, y_pred))
    metrics["macro_precision"] = float(precision_score(y_true, y_pred, average="macro", zero_division=0))
    metrics["macro_recall"] = float(recall_score(y_true, y_pred, average="macro", zero_division=0))
    metrics["macro_f1"] = float(f1_score(y_true, y_pred, average="macro", zero_division=0))

    # 类别级 P/R/F1
    per_class = classification_report(
        y_true, y_pred, target_names=label_names, output_dict=True, zero_division=0
    )
    metrics["per_class"] = {
        name: {
            "precision": v["precision"],
            "recall": v["recall"],
            "f1": v["f1-score"],
            "support": int(v["support"]),
        }
        for name, v in per_class.items()
        if name in label_names
    }

    print(f"\n  Accuracy={metrics['accuracy']:.4f}  Macro-F1={metrics['macro_f1']:.4f}")
    print(classification_report(y_true, y_pred, target_names=label_names, zero_division=0))

    if save_path:
        os.makedirs(os.path.dirname(save_path), exist_ok=True)
        with open(save_path, "w", encoding="utf-8") as f:
            json.dump(metrics, f, indent=2, ensure_ascii=False)
        print(f"  指标已保存: {save_path}")

    return metrics


def save_predictions(df, y_pred_proba, label_names, save_path):
    """保存每个样本的 gold、prediction、各类别概率"""
    out = df.copy()
    out["gold"] = df["label"]
    out["gold_name"] = df["label_name"]
    out["prediction"] = np.argmax(y_pred_proba, axis=1)
    out["pred_name"] = [label_names[i] for i in out["prediction"]]
    for i, name in enumerate(label_names):
        out[f"prob_{name}"] = y_pred_proba[:, i]
    out.to_csv(save_path, index=False, encoding="utf-8-sig")
    print(f"  预测已保存: {save_path}")
    return out


# ============ 混淆矩阵绘图 ============
def plot_confusion_matrix(y_true, y_pred, label_names, save_path, normalize=True):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    import seaborn as sns

    cm = confusion_matrix(y_true, y_pred)
    if normalize:
        cm = cm.astype(float) / cm.sum(axis=1, keepdims=True)
        fmt = ".2f"
    else:
        fmt = "d"

    fig, ax = plt.subplots(figsize=(6, 5))
    sns.heatmap(cm, annot=True, fmt=fmt, cmap="Blues",
                xticklabels=label_names, yticklabels=label_names, ax=ax)
    ax.set_xlabel("Predicted")
    ax.set_ylabel("True")
    ax.set_title("Confusion Matrix")
    plt.tight_layout()
    plt.savefig(save_path, dpi=150)
    plt.close(fig)
    print(f"  混淆矩阵已保存: {save_path}")
