"""
Content-Based Ranking Component.

Builds TF-IDF vectors from each book's author + title metadata, then ranks
candidate books by cosine similarity to a user's taste profile.

The taste profile is the rating-weighted centroid of the TF-IDF vectors of
books the user has already rated — higher-rated books exert more influence on
the profile.
"""

import pickle
import numpy as np
import pandas as pd
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.metrics.pairwise import cosine_similarity


class ContentBasedRecommender:
    """
    TF-IDF content-based recommender.

    Parameters
    ----------
    max_features : int
        Vocabulary cap for the TF-IDF vectorizer.
    ngram_range : tuple
        (min_n, max_n) n-gram range for the vectorizer.
    """

    def __init__(
        self,
        max_features: int = 20_000,
        ngram_range: tuple = (1, 2),
    ):
        self.max_features = max_features
        self.ngram_range = ngram_range

        self._vectorizer: TfidfVectorizer | None = None
        self._tfidf_matrix = None          # shape: (n_books, n_features)
        self._isbn_index: list = []
        self._isbn_to_idx: dict = {}
        self._user_rated: dict = {}
        self._train_df: pd.DataFrame | None = None
        self._profile_cache: dict = {}    # {user_id: np.ndarray}

    # ------------------------------------------------------------------
    # Training
    # ------------------------------------------------------------------

    def fit(self, train_df: pd.DataFrame) -> "ContentBasedRecommender":
        """
        Build the TF-IDF index from the training data.

        Parameters
        ----------
        train_df : DataFrame with columns ['User-ID', 'ISBN', 'Title', 'Author', 'Rating']
        """
        self._train_df = train_df.copy()
        self._profile_cache = {}

        book_meta = (
            train_df.drop_duplicates("ISBN")[["ISBN", "Title", "Author"]]
            .set_index("ISBN")
        )
        book_meta["text"] = (
            book_meta["Author"].fillna("") + " " + book_meta["Title"].fillna("")
        )

        self._isbn_index = book_meta.index.tolist()
        self._isbn_to_idx = {isbn: i for i, isbn in enumerate(self._isbn_index)}

        self._vectorizer = TfidfVectorizer(
            analyzer="word",
            ngram_range=self.ngram_range,
            max_features=self.max_features,
            sublinear_tf=True,
        )
        self._tfidf_matrix = self._vectorizer.fit_transform(book_meta["text"])

        self._user_rated = (
            train_df.groupby("User-ID")["ISBN"].apply(set).to_dict()
        )
        return self

    # ------------------------------------------------------------------
    # User profile
    # ------------------------------------------------------------------

    def _build_user_profile(self, user_id) -> np.ndarray | None:
        """
        Compute (and cache) a dense TF-IDF taste profile for *user_id*.

        Returns None if the user has no rated books in the index.
        """
        if user_id in self._profile_cache:
            return self._profile_cache[user_id]

        user_rows = self._train_df[self._train_df["User-ID"] == user_id]
        if user_rows.empty:
            return None

        indices, weights = [], []
        for _, row in user_rows.iterrows():
            idx = self._isbn_to_idx.get(row["ISBN"])
            if idx is not None:
                indices.append(idx)
                weights.append(float(row["Rating"]))

        if not indices:
            return None

        w = np.array(weights)
        w /= w.sum()

        # Weighted average of sparse TF-IDF rows → dense profile vector
        profile = np.asarray(self._tfidf_matrix[indices].T.dot(w)).flatten()
        self._profile_cache[user_id] = profile
        return profile

    # ------------------------------------------------------------------
    # Scoring
    # ------------------------------------------------------------------

    def score_candidates(self, user_id, candidates: list) -> dict:
        """
        Return cosine-similarity scores for each ISBN in *candidates*.

        Parameters
        ----------
        candidates : list of ISBN strings

        Returns
        -------
        dict {isbn: float}  — scores in [0, 1]; unknown ISBNs get 0.0
        """
        profile = self._build_user_profile(user_id)
        if profile is None:
            return {isbn: 0.0 for isbn in candidates}

        valid_pairs = [
            (isbn, self._isbn_to_idx[isbn])
            for isbn in candidates
            if isbn in self._isbn_to_idx
        ]
        if not valid_pairs:
            return {isbn: 0.0 for isbn in candidates}

        valid_isbns, valid_indices = zip(*valid_pairs)
        sims = cosine_similarity(
            profile.reshape(1, -1),
            self._tfidf_matrix[list(valid_indices)],
        )[0]

        result = {isbn: 0.0 for isbn in candidates}
        for isbn, sim in zip(valid_isbns, sims):
            result[isbn] = float(sim)
        return result

    # ------------------------------------------------------------------
    # Recommendation
    # ------------------------------------------------------------------

    def recommend(
        self, user_id, n: int = 10, exclude_rated: bool = True
    ) -> list:
        """Return the top-n book ISBNs for *user_id*."""
        rated = self._user_rated.get(user_id, set()) if exclude_rated else set()
        candidates = [isbn for isbn in self._isbn_index if isbn not in rated]
        scores = self.score_candidates(user_id, candidates)
        ranked = sorted(scores.items(), key=lambda x: x[1], reverse=True)
        return [isbn for isbn, _ in ranked[:n]]

    # ------------------------------------------------------------------
    # Persistence
    # ------------------------------------------------------------------

    def save(self, path: str) -> None:
        with open(path, "wb") as f:
            pickle.dump(self, f)

    @staticmethod
    def load(path: str) -> "ContentBasedRecommender":
        with open(path, "rb") as f:
            return pickle.load(f)
