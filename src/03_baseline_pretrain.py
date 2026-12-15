"""
阶段 ③：基线 B —— SentenceTransformer + Logistic Regression
分别编码 question 和 answer，拼接 [q, a, |q-a|, q*a] 后喂 LR
产出：
  - outputs/st_metrics.json
  - outputs/predictions_st.csv
  - outputs/cm_st.png
运行后报告里【表2/表3 预训练模型行】可填
"""
import sys, os, json
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import numpy as np
from sentence_transformers import SentenceTransformer
from sklearn.linear_model import LogisticRegression

from utils import (
    set_seed, load_qevasion, build_adapted_df, inspect_labels,
    evaluate, save_predictions, plot_confusion_matrix,
    OUTPUT_DIR, LABEL_ORDER
)

set_seed()


def encode_sentences(st_model, texts, batch_size=64):
    """批量编码，避免 OOM"""
    return st_model.encode(
        texts, batch_size=batch_size, show_progress_bar=True,
        convert_to_numpy=True, normalize_embeddings=True
    )


def main():
    # 加载数据
    raw_train, raw_test = load_qevasion()
    _ = inspect_labels(raw_train, raw_test)

    train = build_adapted_df(raw_train, LABEL_ORDER)
    test = build_adapted_df(raw_test, LABEL_ORDER)

    # 加载 SentenceTransformer（轻量模型，384维，约80MB）
    model_name = "all-MiniLM-L6-v2"
    print(f"\n>>> 加载 SentenceTransformer: {model_name}")
    st = SentenceTransformer(model_name)

    # 分别编码 question 和 answer
    print("\n>>> 编码 train question ...")
    q_train = encode_sentences(st, train["text_a"].tolist())
    print(">>> 编码 train answer ...")
    a_train = encode_sentences(st, train["text_b"].tolist())

    print("\n>>> 编码 test question ...")
    q_test = encode_sentences(st, test["text_a"].tolist())
    print(">>> 编码 test answer ...")
    a_test = encode_sentences(st, test["text_b"].tolist())

    # 经典句对特征拼接：[q, a, |q-a|, q*a]
    feat_train = np.hstack([q_train, a_train, np.abs(q_train - a_train), q_train * a_train])
    feat_test = np.hstack([q_test, a_test, np.abs(q_test - a_test), q_test * a_test])
    print(f"\n>>> 拼接后特征维度: {feat_train.shape[1]}")

    # Logistic Regression
    clf = LogisticRegression(
        C=0.5,
        max_iter=5000,
        class_weight="balanced",
        random_state=42,
        solver="lbfgs",
    )
    clf.fit(feat_train, train["label"].values)
    y_pred = clf.predict(feat_test)
    y_proba = clf.predict_proba(feat_test)

    # 评估
    metrics = evaluate(
        test["label"].values, y_pred,
        label_names=LABEL_ORDER,
        save_path=os.path.join(OUTPUT_DIR, "st_metrics.json")
    )

    # 混淆矩阵
    plot_confusion_matrix(
        test["label"].values, y_pred, LABEL_ORDER,
        save_path=os.path.join(OUTPUT_DIR, "cm_st.png")
    )

    # 保存预测
    save_predictions(
        test, y_proba, LABEL_ORDER,
        save_path=os.path.join(OUTPUT_DIR, "predictions_st.csv")
    )

    print("\n" + "=" * 60)
    print(f"SentenceTransformer 基线完成!")
    print(f"  模型: {model_name}")
    print(f"  特征维度: {feat_train.shape[1]}")
    print(f"  Accuracy={metrics['accuracy']:.4f}, Macro-F1={metrics['macro_f1']:.4f}")
    print("请填报告【表2/表3 预训练模型行】")
    print("=" * 60)


if __name__ == "__main__":
    main()
