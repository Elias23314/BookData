"""
Collaborative Filtering Component — ALS Matrix Factorization via Surprise SVD.

Uses Surprise's SVD algorithm (matrix factorization) as the collaborative
filtering backbone. Decomposes the user-book ratings matrix into latent feature
vectors; users who rate similarly produce similar representations.
"""

import pickle
import numpy as np
import pandas as pd
from collections import defaultdict
from surprise import SVD, Dataset, Reader


class ALSCollaborativeFilter:
    """
    Matrix factorization recommender built on Surprise's SVD algorithm.

    Parameters
    ----------
    n_factors : int
        Number of latent factors.
    n_epochs : int
        Number of training iterations.
    lr_all : float
        Learning rate for all parameters.
    reg_all : float
        Regularisation term for all parameters.
    random_state : int
        Seed for reproducibility.
    """

    def __init__(
        self,
        n_factors: int = 50,
        n_epochs: int = 20,
        lr_all: float = 0.005,
        reg_all: float = 0.02,
        random_state: int = 42,
    ):
        self.n_factors = n_factors
        self.n_epochs = n_epochs
        self.lr_all = lr_all
        self.reg_all = reg_all
        self.random_state = random_state

        self._algo = SVD(
            n_factors=n_factors,
            n_epochs=n_epochs,
            lr_all=lr_all,
            reg_all=reg_all,
            random_state=random_state,
        )
        self._trainset = None
        self._all_books: list = []
        self._user_rated: dict = {}

    # ------------------------------------------------------------------
    # Training
    # ------------------------------------------------------------------

    def fit(self, train_df: pd.DataFrame) -> "ALSCollaborativeFilter":
        """
        Fit the model on a ratings DataFrame.

        Parameters
        ----------
        train_df : DataFrame with columns ['User-ID', 'ISBN', 'Rating']
        """
        reader = Reader(rating_scale=(1, 10))
        data = Dataset.load_from_df(
            train_df[["User-ID", "ISBN", "Rating"]], reader
        )
        self._trainset = data.build_full_trainset()
        self._algo.fit(self._trainset)

        self._all_books = train_df["ISBN"].unique().tolist()
        self._user_rated = (
            train_df.groupby("User-ID")["ISBN"].apply(set).to_dict()
        )
        return self

    # ------------------------------------------------------------------
    # Recommendation
    # ------------------------------------------------------------------

    def recommend(
        self, user_id, n: int = 10, exclude_rated: bool = True
    ) -> list:
        """
        Return the top-n book ISBNs for *user_id*.

        Books already rated by the user in the training set are excluded by
        default (set exclude_rated=False to include them).
        """
        if self._trainset is None:
            raise RuntimeError("Model not fitted. Call fit() first.")

        rated = self._user_rated.get(user_id, set()) if exclude_rated else set()
        candidates = [isbn for isbn in self._all_books if isbn not in rated]

        predictions = [self._algo.predict(user_id, isbn) for isbn in candidates]
        predictions.sort(key=lambda p: p.est, reverse=True)
        return [p.iid for p in predictions[:n]]

    def predict_rating(self, user_id, isbn: str) -> float:
        """Return the predicted rating for a single user–book pair."""
        return self._algo.predict(user_id, isbn).est

    # ------------------------------------------------------------------
    # Batch helpers
    # ------------------------------------------------------------------

    def recommend_with_scores(
        self, user_id, n: int = 100, exclude_rated: bool = True
    ) -> list:
        """
        Return a list of (isbn, predicted_rating) tuples sorted descending.

        Used by HybridRecommender for candidate generation — the CF stage
        produces a pool of candidates that the content-based stage re-ranks.
        """
        if self._trainset is None:
            raise RuntimeError("Model not fitted. Call fit() first.")

        rated = self._user_rated.get(user_id, set()) if exclude_rated else set()
        candidates = [isbn for isbn in self._all_books if isbn not in rated]

        predictions = [
            (isbn, self._algo.predict(user_id, isbn).est)
            for isbn in candidates
        ]
        predictions.sort(key=lambda x: x[1], reverse=True)
        return predictions[:n]

    def get_top_n_all_users(
        self, user_ids, n: int = 10, exclude_rated: bool = True
    ) -> dict:
        """
        Generate top-n recommendations for a list of users.

        Returns a dict  {user_id: [isbn, ...]}
        """
        return {uid: self.recommend(uid, n=n, exclude_rated=exclude_rated)
                for uid in user_ids}

    # ------------------------------------------------------------------
    # Persistence
    # ------------------------------------------------------------------

    def save(self, path: str) -> None:
        with open(path, "wb") as f:
            pickle.dump(self, f)

    @staticmethod
    def load(path: str) -> "ALSCollaborativeFilter":
        with open(path, "rb") as f:
            return pickle.load(f)
