"""
Hybrid Recommender — weighted combination of CF and content-based scores.

Pipeline
--------
Stage 1 — Candidate Generation (CF):
    The collaborative filter retrieves the top N_candidates books for a user
    ranked by predicted rating.

Stage 2 — Content Re-ranking (CB):
    The content-based component scores those N_candidates using TF-IDF cosine
    similarity to the user's taste profile.

Stage 3 — Hybrid Scoring:
    Both score vectors are min-max normalised to [0, 1], then combined:
        hybrid_score = alpha * norm_CF + (1 - alpha) * norm_CB

    alpha = 1.0 → pure CF       alpha = 0.0 → pure CB

Cold-start Handling (stretch goal, §2.6)
-----------------------------------------
Users with fewer than cold_start_threshold training ratings are redirected to
the content-based component entirely, since the CF model cannot produce
meaningful personalised scores for them.
"""

import pickle
import numpy as np
import pandas as pd


def _minmax_normalize(arr: np.ndarray) -> np.ndarray:
    """Normalise to [0, 1]; returns all-zeros if all values are equal."""
    lo, hi = arr.min(), arr.max()
    if hi == lo:
        return np.zeros_like(arr, dtype=float)
    return (arr - lo) / (hi - lo)


class HybridRecommender:
    """
    Two-stage hybrid recommender combining ALS collaborative filtering with
    TF-IDF content-based re-ranking.

    Parameters
    ----------
    cf_model : ALSCollaborativeFilter
        A *fitted* collaborative filter.
    cb_model : ContentBasedRecommender
        A *fitted* content-based recommender.
    alpha : float in [0, 1]
        Weight for the CF score component.
    n_candidates : int
        Number of CF candidates passed to the content-based re-ranker.
        A larger pool gives CB more freedom to reorder; a smaller pool is
        faster but stays closer to pure CF ranking.
    cold_start_threshold : int
        Users with fewer training ratings than this threshold fall back to
        pure content-based recommendations.
    """

    def __init__(
        self,
        cf_model,
        cb_model,
        alpha: float = 0.5,
        n_candidates: int = 100,
        cold_start_threshold: int = 5,
    ):
        if not 0.0 <= alpha <= 1.0:
            raise ValueError(f"alpha must be in [0, 1]; got {alpha}")
        self.alpha = alpha
        self.n_candidates = n_candidates
        self.cold_start_threshold = cold_start_threshold
        self._cf = cf_model
        self._cb = cb_model
        self._user_rating_count: dict = {}

    # ------------------------------------------------------------------
    # Training
    # ------------------------------------------------------------------

    def fit(self, train_df: pd.DataFrame) -> "HybridRecommender":
        """Record per-user training activity counts for cold-start detection."""
        self._user_rating_count = train_df.groupby("User-ID").size().to_dict()
        return self

    # ------------------------------------------------------------------
    # Recommendation
    # ------------------------------------------------------------------

    def recommend(
        self, user_id, n: int = 10, exclude_rated: bool = True
    ) -> list:
        """
        Return the top-n book ISBNs using the hybrid strategy.

        Cold-start fallback: users below cold_start_threshold get pure CB recs.
        """
        n_rated = self._user_rating_count.get(user_id, 0)

        if n_rated < self.cold_start_threshold:
            # Cold-start — delegate entirely to content-based component
            return self._cb.recommend(user_id, n=n, exclude_rated=exclude_rated)

        # Stage 1: CF candidate generation
        cf_candidates = self._cf.recommend_with_scores(
            user_id, n=self.n_candidates, exclude_rated=exclude_rated
        )
        if not cf_candidates:
            return self._cb.recommend(user_id, n=n, exclude_rated=exclude_rated)

        isbns = [isbn for isbn, _ in cf_candidates]
        cf_raw = np.array([score for _, score in cf_candidates], dtype=float)

        # Stage 2: CB scoring of the candidate pool
        cb_scores = self._cb.score_candidates(user_id, isbns)
        cb_raw = np.array([cb_scores.get(isbn, 0.0) for isbn in isbns], dtype=float)

        # Stage 3: Normalise and combine
        cf_norm = _minmax_normalize(cf_raw)
        cb_norm = _minmax_normalize(cb_raw)
        hybrid = self.alpha * cf_norm + (1.0 - self.alpha) * cb_norm

        ranked = sorted(zip(isbns, hybrid), key=lambda x: x[1], reverse=True)
        return [isbn for isbn, _ in ranked[:n]]

    def predict_rating(self, user_id, isbn: str) -> float:
        """Delegate rating prediction to the CF component."""
        return self._cf.predict_rating(user_id, isbn)

    # ------------------------------------------------------------------
    # Persistence
    # ------------------------------------------------------------------

    def save(self, path: str) -> None:
        with open(path, "wb") as f:
            pickle.dump(self, f)

    @staticmethod
    def load(path: str) -> "HybridRecommender":
        with open(path, "rb") as f:
            return pickle.load(f)
