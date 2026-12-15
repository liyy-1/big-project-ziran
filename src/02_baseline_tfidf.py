"""
阶段 ②：基线 A —— TF-IDF + Logistic Regression
比较 unigram vs unigram+bigram，带 class_weight="balanced"
产出：
  - outputs/tfidf_metrics_unigram.json  → 表2/表3
  - outputs/tfidf_metrics_bigram.json   → 表2/表3
  - outputs/predictions_tfidf_bigram.csv → 错误分析用
  - outputs/cm_tfidf_bigram.png          → 混淆矩阵
运行后报告里【表2 训练配置】和【表3 模型总体性能】的 TF-IDF 行可填
"""
import sys, os, json
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import numpy as np
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.linear_model import LogisticRegression
from sklearn.preprocessing import LabelEncoder

from utils import (
    set_seed, load_qevasion, build_adapted_df, inspect_labels,
    evaluate, save_predictions, plot_confusion_matrix,
    OUTPUT_DIR, LABEL_ORDER, LABEL_NORMALIZE
)

set_seed()


def run_tfidf(train, test, ngram_range_name="unigram", class_weight="balanced"):
    ngram = (1, 1) if ngram_range_name == "unigram" else (1, 2)

    # 拼接文本
    train_text = train["text_a"] + " [SEP] " + train["text_b"]
    test_text = test["text_a"] + " [SEP] " + test["text_b"]

    # TF-IDF
    vec = TfidfVectorizer(
        ngram_range=ngram,
        max_features=50000,
        lowercase=True,
        stop_words="english",
        sublinear_tf=True,
    )
    X_train = vec.fit_transform(train_text)
    X_test = vec.transform(test_text)

    # Logistic Regression
    clf = LogisticRegression(
        C=1.0,
        max_iter=3000,
        class_weight=class_weight,
        random_state=42,
        solver="lbfgs",
    )
    clf.fit(X_train, train["label"].values)
    y_pred = clf.predict(X_test)
    y_proba = clf.predict_proba(X_test)

    print(f"\n>>> TF-IDF ({ngram_range_name}, ngram={ngram}) 特征维度: {X_train.shape[1]}")

    # 评估
    metrics = evaluate(
        test["label"].values, y_pred,
        label_names=LABEL_ORDER,
        save_path=os.path.join(OUTPUT_DIR, f"tfidf_metrics_{ngram_range_name}.json")
    )

    # 保存混淆矩阵 + 预测
    plot_confusion_matrix(
        test["label"].values, y_pred, LABEL_ORDER,
        save_path=os.path.join(OUTPUT_DIR, f"cm_tfidf_{ngram_range_name}.png")
    )

    return metrics, y_proba, vec, clf


def main():
    # 加载数据
    raw_train, raw_test = load_qevasion()
    _ = inspect_labels(raw_train, raw_test)

    train = build_adapted_df(raw_train, LABEL_ORDER)
    test = build_adapted_df(raw_test, LABEL_ORDER)

    # 跑两个变体
    results = {}
    best_proba = None
    best_name = None

    for ngram_name in ["unigram", "bigram"]:
        metrics, proba, vec, clf = run_tfidf(train, test, ngram_name)
        results[ngram_name] = metrics
        if best_proba is None or metrics["macro_f1"] > results[best_name]["macro_f1"]:
            best_proba = proba
            best_name = ngram_name

    # 保存最佳模型的预测
    out_pred = save_predictions(
        test, best_proba, LABEL_ORDER,
        save_path=os.path.join(OUTPUT_DIR, f"predictions_tfidf_{best_name}.csv")
    )

    # 汇总
    print("\n" + "=" * 60)
    print("TF-IDF 基线汇总:")
    for k, v in results.items():
        print(f"  {k}: Accuracy={v['accuracy']:.4f}, Macro-F1={v['macro_f1']:.4f}")
    print(f"\n最佳: {best_name}  → 预测文件已生成")
    print("请填报告【表2】和【表3】的 TF-IDF 行")
    print("=" * 60)


if __name__ == "__main__":
    main()
