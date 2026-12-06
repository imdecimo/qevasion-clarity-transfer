from __future__ import annotations

from dataclasses import dataclass
from typing import Iterable, Sequence

import numpy as np
import pandas as pd
from sklearn.dummy import DummyClassifier
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.linear_model import LogisticRegression

SEP = " [SEP] "


def join_text(df: pd.DataFrame) -> list[str]:
    return (df["text_a"].astype(str) + SEP + df["text_b"].astype(str)).tolist()


@dataclass
class TfidfBundle:
    vectorizer: TfidfVectorizer
    classifier: LogisticRegression

    def predict(self, df: pd.DataFrame) -> np.ndarray:
        return self.classifier.predict(self.vectorizer.transform(join_text(df)))

    def predict_proba(self, df: pd.DataFrame) -> np.ndarray:
        return self.classifier.predict_proba(self.vectorizer.transform(join_text(df)))


def fit_tfidf_lr(
    train_df: pd.DataFrame,
    C: float = 1.0,
    ngram_range: tuple[int, int] = (1, 2),
    min_df: int = 2,
    class_weight: str | None = "balanced",
    max_features: int | None = 200_000,
) -> TfidfBundle:
    vectorizer = TfidfVectorizer(
        lowercase=True,
        ngram_range=ngram_range,
        min_df=min_df,
        max_features=max_features,
        sublinear_tf=True,
    )
    X = vectorizer.fit_transform(join_text(train_df))
    classifier = LogisticRegression(
        C=C,
        max_iter=3000,
        class_weight=class_weight,
        random_state=42,
    )
    classifier.fit(X, train_df["label"].values)
    return TfidfBundle(vectorizer, classifier)


def fit_majority(train_df: pd.DataFrame) -> DummyClassifier:
    clf = DummyClassifier(strategy="most_frequent", random_state=42)
    clf.fit(np.zeros((len(train_df), 1)), train_df["label"].values)
    return clf


def predict_majority(clf: DummyClassifier, df: pd.DataFrame) -> np.ndarray:
    return clf.predict(np.zeros((len(df), 1)))


def fit_lr(
    X_train: np.ndarray,
    y_train: Sequence[str],
    C: float = 1.0,
    class_weight: str | None = "balanced",
    max_iter: int = 5000,
) -> LogisticRegression:
    clf = LogisticRegression(
        C=C,
        max_iter=max_iter,
        class_weight=class_weight,
        random_state=42,
    )
    clf.fit(X_train, np.asarray(y_train))
    return clf


def align_proba(clf: LogisticRegression, proba: np.ndarray, labels: Sequence[str]) -> np.ndarray:
    """Return probabilities in the requested label order."""
    out = np.zeros((proba.shape[0], len(labels)), dtype=float)
    for j, cls in enumerate(clf.classes_):
        if cls in labels:
            out[:, list(labels).index(cls)] = proba[:, j]
    return out


def tune_tfidf(
    train_df: pd.DataFrame,
    dev_df: pd.DataFrame,
    C_grid: Iterable[float] = (0.25, 1.0, 4.0),
    ngram_options: Iterable[tuple[int, int]] = ((1, 1), (1, 2)),
) -> tuple[float, tuple[int, int], float]:
    from .evaluate import macro_f1

    best = (-1.0, 1.0, (1, 2))
    for ngram in ngram_options:
        for C in C_grid:
            bundle = fit_tfidf_lr(train_df, C=C, ngram_range=ngram)
            score = macro_f1(dev_df["label"].values, bundle.predict(dev_df))
            if score > best[0]:
                best = (score, C, ngram)
    return best[1], best[2], best[0]


def tune_lr(
    X_train: np.ndarray,
    y_train: Sequence[str],
    X_dev: np.ndarray,
    y_dev: Sequence[str],
    C_grid: Iterable[float] = (0.1, 0.5, 1.0, 4.0),
) -> tuple[float, float]:
    from .evaluate import macro_f1

    best_C, best_score = 1.0, -1.0
    for C in C_grid:
        clf = fit_lr(X_train, y_train, C=C)
        score = macro_f1(y_dev, clf.predict(X_dev))
        if score > best_score:
            best_C, best_score = C, score
    return best_C, best_score
