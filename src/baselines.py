"""
Baseline Recommenders.

Three non-hybrid baselines for comparative evaluation:
  1. RandomRecommender       — random books from the catalog.
  2. PopularityRecommender   — globally most-rated (or highest-rated) books.
  3. StandaloneCollaborativeFilter — thin wrapper around ALSCollaborativeFilter
                                    exposed as a standalone baseline.
"""

import random
import numpy as np
import pandas as pd


class RandomRecommender:
    """
    Lower-bound baseline: recommends randomly sampled books from the catalog.

    Parameters
    ----------
    random_state : int
        Seed for reproducibility.
    """

    def __init__(self, random_state: int = 42):
        self.random_state = random_state
        self._rng = random.Random(random_state)
        self._all_books: list = []
        self._user_rated: dict = {}

    def fit(self, train_df: pd.DataFrame) -> "RandomRecommender":
        self._all_books = train_df["ISBN"].unique().tolist()
        self._user_rated = (
            train_df.groupby("User-ID")["ISBN"].apply(set).to_dict()
        )
        return self

    def recommend(
        self, user_id, n: int = 10, exclude_rated: bool = True
    ) -> list:
        rated = self._user_rated.get(user_id, set()) if exclude_rated else set()
        candidates = [b for b in self._all_books if b not in rated]
        return self._rng.sample(candidates, min(n, len(candidates)))


class PopularityRecommender:
    """
    Non-personalised baseline: recommends the globally most popular books.

    Parameters
    ----------
    by : str
        'count'  — rank by number of ratings (default).
        'rating' — rank by mean rating (Bayesian-smoothed to avoid noise from
                   books with very few ratings).
    min_ratings : int
        Minimum number of ratings a book must have to be considered (only used
        when by='rating').
    """

    def __init__(self, by: str = "count", min_ratings: int = 10):
        if by not in ("count", "rating"):
            raise ValueError("by must be 'count' or 'rating'")
        self.by = by
        self.min_ratings = min_ratings
        self._popular_books: list = []
        self._user_rated: dict = {}

    def fit(self, train_df: pd.DataFrame) -> "PopularityRecommender":
        if self.by == "count":
            self._popular_books = (
                train_df.groupby("ISBN")
                .size()
                .sort_values(ascending=False)
                .index.tolist()
            )
        else:
            stats = train_df.groupby("ISBN")["Rating"].agg(["count", "mean"])
            # Bayesian average: (count * mean + C * global_mean) / (count + C)
            global_mean = train_df["Rating"].mean()
            C = self.min_ratings
            stats["bayes_avg"] = (
                stats["count"] * stats["mean"] + C * global_mean
            ) / (stats["count"] + C)
            self._popular_books = (
                stats.sort_values("bayes_avg", ascending=False).index.tolist()
            )

        self._user_rated = (
            train_df.groupby("User-ID")["ISBN"].apply(set).to_dict()
        )
        return self

    def recommend(
        self, user_id, n: int = 10, exclude_rated: bool = True
    ) -> list:
        rated = self._user_rated.get(user_id, set()) if exclude_rated else set()
        return [b for b in self._popular_books if b not in rated][:n]


class StandaloneCollaborativeFilter:
    """
    Thin wrapper that exposes ALSCollaborativeFilter as a named baseline
    (ALS without the content-based re-ranking stage).

    Delegates all calls to an underlying ALSCollaborativeFilter instance so
    the baseline can be evaluated with the same interface as the hybrid model.
    """

    def __init__(self, als_model):
        """
        Parameters
        ----------
        als_model : ALSCollaborativeFilter
            A *fitted* collaborative filter instance.
        """
        self._model = als_model

    def fit(self, train_df: pd.DataFrame) -> "StandaloneCollaborativeFilter":
        self._model.fit(train_df)
        return self

    def recommend(
        self, user_id, n: int = 10, exclude_rated: bool = True
    ) -> list:
        return self._model.recommend(user_id, n=n, exclude_rated=exclude_rated)

    def predict_rating(self, user_id, isbn: str) -> float:
        return self._model.predict_rating(user_id, isbn)
