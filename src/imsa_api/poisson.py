"""Poisson regression with an exposure offset, by iteratively reweighted least squares.

Small and dependency-free (numpy, scipy for p-values) so the model behind the FCY odds can be
read end to end. Standard errors are inflated by the Pearson dispersion when the counts are
more variable than Poisson (quasi-Poisson), which cautions are: one wet spell brings several.
"""

from __future__ import annotations

from dataclasses import dataclass

import numpy as np
import pandas as pd
from scipy import stats


@dataclass
class Fit:
    names: list[str]
    coef: np.ndarray
    se: np.ndarray
    cov: np.ndarray
    loglik: float
    deviance: float
    dispersion: float
    n: int
    events: float

    def table(self) -> pd.DataFrame:
        """Coefficient, rate ratio with its 95% interval, and the two-sided p-value."""
        z = self.coef / self.se
        return pd.DataFrame(
            {
                "term": self.names,
                "coef": self.coef,
                "se": self.se,
                "rate_ratio": np.exp(self.coef),
                "rr_lo": np.exp(self.coef - 1.96 * self.se),
                "rr_hi": np.exp(self.coef + 1.96 * self.se),
                "p": 2 * stats.norm.sf(np.abs(z)),
            }
        )


def poisson_loglik(y: np.ndarray, mu: np.ndarray) -> float:
    from scipy.special import gammaln

    mu = np.maximum(mu, 1e-300)
    return float(np.sum(y * np.log(mu) - mu - gammaln(y + 1)))


def fit(
    X: pd.DataFrame,
    y: np.ndarray,
    exposure: np.ndarray,
    *,
    ridge: np.ndarray | float = 0.0,
    groups: np.ndarray | None = None,
    tol: float = 1e-10,
    max_iter: int = 100,
) -> Fit:
    """log E[y] = log(exposure) + X b. `ridge` adds a quadratic penalty per coefficient (a
    normal prior centred on 0: a random effect when it is on a set of levels). `groups`
    (e.g. one label per race) measures the dispersion on group totals, where it is stable,
    rather than on sparse bins."""
    A = X.to_numpy(dtype=float)
    y = np.asarray(y, dtype=float)
    off = np.log(np.asarray(exposure, dtype=float))
    k = A.shape[1]
    P = np.diag(np.broadcast_to(np.asarray(ridge, dtype=float), (k,)))
    b = np.zeros(k)
    rate = y.sum() / np.exp(off).sum()
    if "const" in X.columns:
        b[list(X.columns).index("const")] = np.log(rate)
    for _ in range(max_iter):
        eta = A @ b + off
        mu = np.exp(eta)
        z = eta - off + (y - mu) / mu
        H = A.T @ (A * mu[:, None]) + P
        new = np.linalg.solve(H, A.T @ (mu * z))
        if np.max(np.abs(new - b)) < tol:
            b = new
            break
        b = new
    mu = np.exp(A @ b + off)
    H = A.T @ (A * mu[:, None]) + P
    cov = np.linalg.inv(H)
    unpenalized = int(np.sum(np.diag(P) < 1e-3))
    if groups is not None:
        g = pd.Series(np.asarray(groups))
        o = pd.Series(y).groupby(g.values).sum()
        e = pd.Series(mu).groupby(g.values).sum()
        dof = max(1, len(o) - unpenalized)
        pearson = float(np.sum((o - e) ** 2 / e) / dof)
    else:
        dof = max(1, len(y) - k)
        pearson = float(np.sum((y - mu) ** 2 / mu) / dof)
    dispersion = max(1.0, pearson)
    with np.errstate(divide="ignore", invalid="ignore"):
        dev = 2 * np.sum(np.where(y > 0, y * np.log(y / mu), 0) - (y - mu))
    return Fit(
        names=list(X.columns),
        coef=b,
        se=np.sqrt(np.diag(cov) * dispersion),
        cov=cov * dispersion,
        loglik=poisson_loglik(y, mu),
        deviance=float(dev),
        dispersion=dispersion,
        n=len(y),
        events=float(y.sum()),
    )


def predict(f: Fit, X: pd.DataFrame, exposure: np.ndarray) -> np.ndarray:
    A = X[f.names].to_numpy(dtype=float)
    return np.exp(A @ f.coef) * np.asarray(exposure, dtype=float)
