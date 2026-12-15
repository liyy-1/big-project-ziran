"""
阶段 ④：错误分析 —— 从最佳模型（TF-IDF bigram）中挑典型误判
产出：outputs/wrong_cases.csv（按错误类型分组的典型样本）
"""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import numpy as np
import pandas as pd
from utils import (
    set_seed, load_qevasion, build_adapted_df, inspect_labels,
    OUTPUT_DIR, LABEL_ORDER
)

set_seed()


def classify_error_type(row):
    """根据 gold/pred/文本特征判断错误类型"""
    gold = row["label_name"]
    pred = row["pred_name"]
    q_len = len(row["text_a"])
    a_len = len(row["text_b"])
    text = (row["text_b"] or "").lower()

    # 标签边界模糊：Clear Reply ↔ Ambivalent 之间互相判错
    pair = {gold, pred}
    if pair == {"Clear Reply", "Ambivalent Reply"}:
        return "标签边界模糊（Clear Reply ↔ Ambivalent）"

    # 长而空泛：回答特别长但被判错
    if a_len > 2000 and gold != "Clear Non-Reply" and pred == "Ambivalent Reply":
        return "长而空泛（回答冗长未达清晰）"

    # 隐式回避 / 答非所问：回答提到但没直接回应问题
    dodge_words = ["no comment", "i'm not going", "i won't answer", "not my place",
                   "ask that", "you should ask", "i don't want to talk"]
    if any(w in text for w in dodge_words):
        return "隐式回避 / 主题转移"

    # 明确拒答被判成别的
    decline_words = ["i decline", "i refuse", "won't discuss", "can't comment",
                     "no comment", "not going to talk"]
    if gold == "Clear Non-Reply" and any(w in text for w in decline_words):
        return "明确拒答被模型漏检"

    # 部分/半回答
    partial_markers = ["in part", "to some extent", "i think partially"]
    if any(m in text for m in partial_markers):
        return "部分/半回答"

    # 默认
    return "其他混淆"


def main():
    # 加载最佳模型预测
    tfidf_pred_path = os.path.join(OUTPUT_DIR, "predictions_tfidf_bigram.csv")
    if not os.path.exists(tfidf_pred_path):
        print("请先运行 02_baseline_tfidf.py")
        return

    df = pd.read_csv(tfidf_pred_path)
    df = df[df["gold"] != df["prediction"]].reset_index(drop=True)
    print(f"总共 {len(df)} 个误判样本")

    # 错误分类
    df["error_type"] = df.apply(classify_error_type, axis=1)
    print("\n错误类型分布:")
    print(df["error_type"].value_counts().to_string())

    # 每个错误类型挑几个典型（按置信度差最大的，说明模型"很自信但错了"）
    df["conf_gap"] = df.apply(
        lambda r: r[f"prob_{r['gold_name']}"] - r[f"prob_{r['pred_name']}"],
        axis=1
    )

    selected = []
    for etype in df["error_type"].unique():
        sub = df[df["error_type"] == etype].nsmallest(2, "conf_gap")  # 最自信的错误
        selected.append(sub)

    result = pd.concat(selected).reset_index(drop=True)

    # 只保留需要的列
    out = pd.DataFrame({
        "序号": range(1, len(result) + 1),
        "问题摘要": result["text_a"].str.slice(0, 80) + "...",
        "回答摘要": result["text_b"].str.slice(0, 120) + "...",
        "真实标签": result["gold_name"],
        "预测标签": result["pred_name"],
        "误差类型/原因": result["error_type"],
    })

    out_path = os.path.join(OUTPUT_DIR, "wrong_cases.csv")
    out.to_csv(out_path, index=False, encoding="utf-8-sig")
    print(f"\n已保存 {len(out)} 条典型误判到 {out_path}")
    print("\n" + out.to_string(index=False))


if __name__ == "__main__":
    main()
