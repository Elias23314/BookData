"""
Evaluation metrics and evaluation runner for recommender systems.

Metrics implemented
-------------------
precision_at_k    : fraction of top-k recommendations that are relevant.
ndcg_at_k         : normalised discounted cumulative gain at k.
catalog_coverage  : fraction of catalogue items covered across all recs.
rmse              : root mean squared error on rating predictions.

evaluate_recommender : end-to-end evaluation of any recommender that exposes
                       a .recommend(user_id, n) method.
evaluate_rmse        : computes RMSE for recommenders that expose
                       .predict_rating(user_id, isbn).
"""

from __future__ import annotations

import numpy as np
import pandas as pd
from typing import Dict, List, Set


# ---------------------------------------------------------------------------
# Metric primitives
# ---------------------------------------------------------------------------

def precision_at_k(recommended: List, relevant: Set, k: int = 10) -> float:
    """Fraction of the top-k recommended items that are in *relevant*."""
    if not relevant or k == 0:
        return 0.0
    hits = sum(1 for item in recommended[:k] if item in relevant)
    return hits / k


def ndcg_at_k(recommended: List, relevant: Set, k: int = 10) -> float:
    """
    Normalised Discounted Cumulative Gain at k.

    Assumes binary relevance: an item is either relevant (gain=1) or not
    (gain=0).  Positions are 1-indexed in the standard DCG formula:
        DCG  = Σ  1 / log2(rank + 1)   for relevant items in top-k
        IDCG = Σ  1 / log2(i + 1)      for i in 1..min(|relevant|, k)
    """
    if not relevant or k == 0:
        return 0.0

    dcg = sum(
        1.0 / np.log2(rank + 2)                  # rank is 0-indexed → +2
        for rank, item in enumerate(recommended[:k])
        if item in relevant
    )
    ideal_hits = min(len(relevant), k)
    idcg = sum(1.0 / np.log2(i + 2) for i in range(ideal_hits))
    return dcg / idcg if idcg > 0 else 0.0


def catalog_coverage(
    all_recommendations: Dict, catalog: Set
) -> float:
    """
    Fraction of catalogue items that appear in at least one recommendation list.

    Parameters
    ----------
    all_recommendations : dict  {user_id: [isbn, ...]}
    catalog : set of all ISBN strings in the training catalogue
    """
    if not catalog:
        return 0.0
    covered = set()
    for recs in all_recommendations.values():
        covered.update(recs)
    return len(covered & catalog) / len(catalog)


def rmse(predictions: List[float], actuals: List[float]) -> float:
    """Root Mean Squared Error between predicted and actual ratings."""
    p = np.array(predictions, dtype=float)
    a = np.array(actuals, dtype=float)
    return float(np.sqrt(np.mean((p - a) ** 2)))


# ---------------------------------------------------------------------------
# End-to-end evaluation helpers
# ---------------------------------------------------------------------------

def evaluate_recommender(
    recommender,
    eval_df: pd.DataFrame,
    train_df: pd.DataFrame,
    k: int = 10,
    n_users: int | None = None,
    random_state: int = 42,
    return_per_user: bool = False,
) -> dict:
    """
    Evaluate a recommender on Precision@k, NDCG@k, and Catalog Coverage.

    Protocol
    --------
    For each user in *eval_df* who also appears in *train_df*:
      - Relevant items = books the user rated in *eval_df*
      - Recommendations = top-k from recommender.recommend(user_id, n=k)
    Metrics are averaged across all evaluated users.

    Parameters
    ----------
    recommender : object with .recommend(user_id, n) → List[str]
    eval_df         : validation or test DataFrame (same schema as train_df)
    train_df        : training DataFrame used to fit the recommender
    k               : cutoff rank
    n_users         : if set, randomly subsample this many users to evaluate
                      (useful to cap runtime for slow recommenders)
    random_state    : seed for subsampling
    return_per_user : if True, also return a dict of per-user scores (needed
                      for statistical significance testing)

    Returns
    -------
    dict  — when return_per_user=False (default)
    (dict, dict)  — when return_per_user=True;  second element is
                    {user_id: {precision: float, ndcg: float}}
    """
    train_users = set(train_df["User-ID"].unique())
    eval_users = [
        u for u in eval_df["User-ID"].unique() if u in train_users
    ]

    if n_users is not None and n_users < len(eval_users):
        rng = np.random.default_rng(random_state)
        eval_users = rng.choice(eval_users, n_users, replace=False).tolist()

    user_relevant: Dict[any, Set] = (
        eval_df.groupby("User-ID")["ISBN"].apply(set).to_dict()
    )
    catalog = set(train_df["ISBN"].unique())

    precisions, ndcgs = [], []
    all_recs: Dict = {}
    per_user: Dict = {}

    for user_id in eval_users:
        relevant = user_relevant.get(user_id, set())
        if not relevant:
            continue
        recs = recommender.recommend(user_id, n=k)
        all_recs[user_id] = recs
        p = precision_at_k(recs, relevant, k)
        n = ndcg_at_k(recs, relevant, k)
        precisions.append(p)
        ndcgs.append(n)
        per_user[user_id] = {f"precision@{k}": p, f"ndcg@{k}": n}

    summary = {
        f"precision@{k}": float(np.mean(precisions)) if precisions else 0.0,
        f"ndcg@{k}": float(np.mean(ndcgs)) if ndcgs else 0.0,
        "catalog_coverage": catalog_coverage(all_recs, catalog),
        "n_users_evaluated": len(precisions),
    }
    if return_per_user:
        return summary, per_user
    return summary


def evaluate_rmse(
    recommender,
    eval_df: pd.DataFrame,
    train_df: pd.DataFrame,
    n_pairs: int | None = None,
    random_state: int = 42,
) -> float:
    """
    Compute RMSE for recommenders that expose .predict_rating(user_id, isbn).

    Only evaluates on user–book pairs where the user appears in *train_df*
    (i.e. the model has seen the user during training).

    Parameters
    ----------
    n_pairs : if set, subsample this many pairs (speeds up evaluation).
    """
    if not hasattr(recommender, "predict_rating"):
        raise AttributeError(
            "Recommender must implement predict_rating(user_id, isbn)."
        )

    train_users = set(train_df["User-ID"].unique())
    subset = eval_df[eval_df["User-ID"].isin(train_users)].copy()

    if n_pairs is not None and n_pairs < len(subset):
        subset = subset.sample(n_pairs, random_state=random_state)

    preds = [
        recommender.predict_rating(row["User-ID"], row["ISBN"])
        for _, row in subset.iterrows()
    ]
    return rmse(preds, subset["Rating"].tolist())


def summarise_results(results_dict: dict, k: int = 10) -> pd.DataFrame:
    """
    Convert a {model_name: metrics_dict} mapping into a pretty DataFrame.

    Parameters
    ----------
    results_dict : dict  {model_name: {metric: value, ...}}
    k            : cutoff used (for column naming)

    Returns
    -------
    DataFrame with models as rows and metrics as columns.
    """
    rows = []
    for name, metrics in results_dict.items():
        row = {"model": name}
        row.update(metrics)
        rows.append(row)
    df = pd.DataFrame(rows).set_index("model")
    return df
