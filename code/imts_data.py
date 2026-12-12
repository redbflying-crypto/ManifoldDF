"""
imts_data.py  --  A synthetic Irregular Multivariate Time Series (IMTS) generator
================================================================================

Teaching companion for the lecture
    "ManiDF: A Manifold Distortion Field for Irregular Multivariate TimeSeries Forecasting"

Why synthetic data?  Real IMTS benchmarks (PhysioNet, MIMIC, USHCN, Human Activity)
need credentialed downloads and long training runs.  Here we build data whose
*manifold* we actually know, so the lecture's story is literal:

    latent trajectory   gamma(t) on a 2-torus  (Paper, Def. 1)
    observation map     x*(t) = Phi(gamma(t))  (a fixed smooth random MLP, R^4 -> R^D)
    irregular sampling  each variable has its own Poisson clock, its own sensor
                        outages (structured missingness) and there are global
                        "blackouts" that hit every variable at once (coverage collapse)

The output follows the layout used by the official ManiDF / tPatchGNN code:
a *union timestamp grid* per sample, i.e. one time step k for every instant at
which at least one variable was observed, plus a binary mask M[k, d].
"""
from __future__ import annotations

import math
from dataclasses import dataclass

import numpy as np
import torch

from distortion_field import variable_level_components

TIME_RESOLUTION = 1.0 / 400.0  # timestamps are rounded to this, so variables sometimes coincide


# --------------------------------------------------------------------------------------
# 1. The ground-truth manifold: a torus trajectory seen through a smooth observation map
# --------------------------------------------------------------------------------------
def latent_trajectory(t: np.ndarray, f1: float, f2: float, p1: float, p2: float) -> np.ndarray:
    """gamma(t) on the 2-torus embedded in R^4.  Shape (len(t), 4)."""
    a = 2 * math.pi * f1 * t + p1
    b = 2 * math.pi * f2 * t + p2
    return np.stack([np.cos(a), np.sin(a), np.cos(b), np.sin(b)], axis=-1)


@dataclass
class ObservationMap:
    """Phi: R^4 -> R^D, a fixed random 2-layer tanh network (smooth, generically bi-Lipschitz on the torus)."""
    W1: np.ndarray
    b1: np.ndarray
    W2: np.ndarray
    mu: np.ndarray
    sd: np.ndarray

    @classmethod
    def random(cls, D: int, hidden: int = 32, seed: int = 0) -> "ObservationMap":
        rng = np.random.default_rng(seed)
        W1 = rng.normal(0, 1.0, (4, hidden))
        b1 = rng.normal(0, 0.5, hidden)
        W2 = rng.normal(0, 1.0 / math.sqrt(hidden), (hidden, D))
        phi = cls(W1, b1, W2, np.zeros(D), np.ones(D))
        # standardise each channel to zero-mean / unit-variance over the torus
        z = latent_trajectory(np.linspace(0, 50, 20000), 1.37, 0.71, 0.0, 0.0)
        y = phi(z)
        phi.mu, phi.sd = y.mean(0), y.std(0) + 1e-8
        return phi

    def __call__(self, z: np.ndarray) -> np.ndarray:
        return (np.tanh(z @ self.W1 + self.b1) @ self.W2 - self.mu) / self.sd


# --------------------------------------------------------------------------------------
# 2. Irregular, structured sampling
# --------------------------------------------------------------------------------------
def _outages(rng, mean_count: float, min_len: float, max_len: float):
    n = rng.poisson(mean_count)
    starts = rng.uniform(0, 1, n)
    lens = rng.uniform(min_len, max_len, n)
    return list(zip(starts, starts + lens))


def _inside(t: np.ndarray, intervals) -> np.ndarray:
    hit = np.zeros_like(t, dtype=bool)
    for a, b in intervals:
        hit |= (t >= a) & (t < b)
    return hit


def simulate_sample(rng, phi: ObservationMap, D: int, rate_range=(10.0, 40.0), noise=0.02):
    """Return a list of D arrays of (time, value) pairs on [0, 1)."""
    f1, f2 = rng.uniform(1.0, 2.5), rng.uniform(0.4, 1.2)
    p1, p2 = rng.uniform(0, 2 * math.pi, 2)
    # global blackouts: every sensor is down at once  ->  coverage collapse + large Delta_max
    blackout = _outages(rng, mean_count=1.0, min_len=0.04, max_len=0.15)
    per_var = []
    for d in range(D):
        lam = rng.uniform(*rate_range)                       # each variable has its own clock
        n = rng.poisson(lam)
        t = np.sort(rng.uniform(0, 1, n))
        t = np.unique(np.round(t / TIME_RESOLUTION) * TIME_RESOLUTION)
        outage = _outages(rng, mean_count=1.5, min_len=0.05, max_len=0.20)  # per-sensor failures
        t = t[~_inside(t, outage) & ~_inside(t, blackout)]
        x = phi(latent_trajectory(t, f1, f2, p1, p2))[:, d] + noise * rng.normal(size=len(t))
        per_var.append((t, x))
    return per_var, (f1, f2, p1, p2)


def to_union_grid(per_var, D: int, t_lo: float, t_hi: float):
    """Map per-variable observations in [t_lo, t_hi) onto the union timestamp grid.

    Returns  t: (L,)  x: (L, D)  m: (L, D)   with m[k, d] = 1  iff variable d observed at t[k].
    """
    times = sorted({float(tt) for t, _ in per_var for tt in t if t_lo <= tt < t_hi})
    idx = {tt: k for k, tt in enumerate(times)}
    L = len(times)
    x = np.zeros((L, D), np.float32)
    m = np.zeros((L, D), np.float32)
    for d, (t, v) in enumerate(per_var):
        for tt, vv in zip(t, v):
            if t_lo <= tt < t_hi:
                k = idx[float(tt)]
                x[k, d], m[k, d] = vv, 1.0
    return np.asarray(times, np.float32), x, m


# --------------------------------------------------------------------------------------
# 3. Dataset + collate  (history window [0, T_hist), forecast window [T_hist, 1))
# --------------------------------------------------------------------------------------
class SyntheticIMTS(torch.utils.data.Dataset):
    def __init__(self, n_samples: int, D: int = 8, t_hist: float = 0.75, seed: int = 0, map_seed: int = 0):
        rng = np.random.default_rng(seed)
        self.phi = ObservationMap.random(D, seed=map_seed)
        self.D, self.t_hist = D, t_hist
        self.items = []
        for _ in range(n_samples):
            per_var, latent = simulate_sample(rng, self.phi, D)
            th, xh, mh = to_union_grid(per_var, D, 0.0, t_hist)
            tq, xq, mq = to_union_grid(per_var, D, t_hist, 1.0)
            if len(th) < 2 or len(tq) < 1:      # need some history and at least one query
                continue
            self.items.append(dict(t=th, x=xh, m=mh, tq=tq, xq=xq, mq=mq, latent=latent, raw=per_var))

    def __len__(self):
        return len(self.items)

    def __getitem__(self, i):
        return self.items[i]

    def missing_ratio(self) -> float:
        obs = sum(it["m"].sum() for it in self.items)
        cells = sum(it["m"].size for it in self.items)
        return 1.0 - obs / cells


def collate(batch, density_radius: int = 10):
    """Pad a list of samples to tensors and pre-compute the *input-only* parts of the
    Manifold Distortion Field (Irr_d and Den_{k,d} need no learning, see distortion_field.py).

    Padding convention: padded steps get mask 0, valid=False and repeat the last real
    timestamp, so they create no artificial time gap (a subtle but important detail:
    padding with t=0 would create a huge fake Delta_max!).
    """
    B, D = len(batch), batch[0]["x"].shape[1]
    L = max(len(b["t"]) for b in batch)
    Lq = max(len(b["tq"]) for b in batch)
    t = torch.zeros(B, L); x = torch.zeros(B, L, D); m = torch.zeros(B, L, D)
    valid = torch.zeros(B, L, dtype=torch.bool)
    tq = torch.zeros(B, Lq); xq = torch.zeros(B, Lq, D); mq = torch.zeros(B, Lq, D)
    for i, b in enumerate(batch):
        n, nq = len(b["t"]), len(b["tq"])
        t[i, :n] = torch.from_numpy(b["t"]); t[i, n:] = float(b["t"][-1])
        x[i, :n] = torch.from_numpy(b["x"]); m[i, :n] = torch.from_numpy(b["m"])
        valid[i, :n] = True
        tq[i, :nq] = torch.from_numpy(b["tq"]); tq[i, nq:] = float(b["tq"][-1])
        xq[i, :nq] = torch.from_numpy(b["xq"]); mq[i, :nq] = torch.from_numpy(b["mq"])
    irr, den = variable_level_components(m, t, valid, radius=density_radius)
    return dict(t=t, x=x, m=m, valid=valid, irr=irr, den=den, tq=tq, xq=xq, mq=mq)


if __name__ == "__main__":
    ds = SyntheticIMTS(200, seed=1)
    L = [len(it["t"]) for it in ds.items]
    print(f"samples={len(ds)}  D={ds.D}  history steps: mean={np.mean(L):.1f} max={max(L)}")
    print(f"missing ratio on the union grid = {100 * ds.missing_ratio():.1f}%   (MIMIC: 96.7%, USHCN: 95.0%)")
