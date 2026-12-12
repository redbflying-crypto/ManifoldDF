"""
distortion_field.py  --  The Manifold Distortion Field of ManiDF, written for teaching
====================================================================================

Every function cites the equation of the paper (arXiv:2612.15218) it implements.
Where the official code (github.com/ICT-Weijie/ManiDF, model/ManiDF.py) differs from
the paper's text, the comment says so.

Tensor conventions (union timestamp grid, see imts_data.py):
    m      (B, L, D)  observation mask  M_{k,d} in {0, 1}
    t      (B, L)     timestamp of step k
    valid  (B, L)     False on padding steps

The field has two granularities:
    step level     delta^step_k   in [0,1]  -- "how damaged is the whole time slice k?"
    variable level delta^var_{k,d} in [0,1] -- "how reliable is channel d around step k?"

None of the *components* below has a learnable parameter: they are read directly
off the sampling pattern, before the network sees a single value.  That is the
point of the paper: the missingness pattern itself is information.
"""
from __future__ import annotations

import torch
import torch.nn.functional as F

EPS = 1e-6


# ======================================================================================
# Step-level distortion   (paper Section "Step-level Distortion", Eqs. 8-11)
# ======================================================================================
def coverage_collapse(m: torch.Tensor) -> torch.Tensor:
    """Eq. (8):  r_k = 1 - (1/D) * sum_d M_{k,d}.      (B, L, D) -> (B, L)

    The fraction of variables that are *absent* at slice k.
    r_k = 0: everybody reported.   r_k -> 1: the slice is almost empty.
    """
    D = m.shape[-1]
    return 1.0 - m.sum(-1) / D


def temporal_interval_anomaly(m: torch.Tensor, t: torch.Tensor, valid: torch.Tensor) -> torch.Tensor:
    """Eqs. (9)-(10):  normalised gap between consecutive effective timestamps.  -> (B, L)

    Eq. (9) defines the effective timestamp of slice k as the mask-weighted centroid
        t_bar_k = sum_d t^d_k M_{k,d} / (sum_d M_{k,d} + eps).
    On a union grid every variable observed at step k shares the same time t_k, so
    t_bar_k = t_k.  (We still compute the centroid to show the formula.)

    Eq. (10):  Delta_hat_1 = 0,  Delta_hat_k = |t_bar_k - t_bar_{k-1}| / (max_j |t_bar_j - t_bar_{j-1}| + eps)
    A value near 1 means "this is (one of) the biggest hole(s) in the sequence".
    """
    t_d = t.unsqueeze(-1).expand_as(m)                                  # t^d_k
    t_bar = (t_d * m).sum(-1) / (m.sum(-1) + EPS)                      # Eq. (9)
    t_bar = torch.where(m.sum(-1) > 0, t_bar, t)                       # empty slice: fall back to t_k
    gap = torch.zeros_like(t_bar)
    gap[:, 1:] = (t_bar[:, 1:] - t_bar[:, :-1]).abs()
    gap = gap * valid                                                   # no gaps inside padding
    return gap / (gap.max(dim=1, keepdim=True).values + EPS)           # Eq. (10)


def step_level_distortion(m, t, valid, alpha: float = 1.0, beta: float = 1.0) -> torch.Tensor:
    """Eq. (11):  delta^step_k = clip(alpha * r_k + beta * Delta_hat_k, 0, 1).   -> (B, L)

    Official code: alpha = beta = 1.0 (getattr fall-backs; run scripts never override them).
    Discussion point for class: with 90%+ missingness r_k is already ~0.9, so with
    alpha = 1 the clip saturates quickly.  What would you change?
    """
    r = coverage_collapse(m)
    d_hat = temporal_interval_anomaly(m, t, valid)
    return torch.clamp(alpha * r + beta * d_hat, 0.0, 1.0)


# ======================================================================================
# Variable-level distortion   (paper Section "Variable-level Distortion", Eqs. 12-14)
# ======================================================================================
def interval_irregularity(m: torch.Tensor, t: torch.Tensor) -> torch.Tensor:
    """Eq. (12):  Irr_d = tanh( Std_i( log(t^d_i - t^d_{i-1} + eps) ) ).    -> (B, D)

    Look only at the timestamps where variable d was actually observed, take the
    log of the inter-observation intervals, and measure how much they fluctuate.
        perfectly periodic sensor  -> all log-intervals equal -> Std = 0 -> Irr = 0
        bursty sensor              -> log-intervals spread    -> Irr -> 1
    Why the log?  It makes the measure scale-free: intervals of 1 s vs 2 s are as
    "irregular" as 1 h vs 2 h.

    Edge case: with fewer than two intervals the standard deviation is undefined; we
    return 1.0 ("maximally unreliable").  The official code returns 1.0 only when there
    is no interval at all, so a variable seen exactly twice gets Irr = 0 there.
    """
    B, L, D = m.shape
    out = torch.ones(B, D)
    for b in range(B):                      # a readable loop; fine for teaching-sized batches
        for d in range(D):
            obs_t = t[b][m[b, :, d] > 0]
            if obs_t.numel() >= 3:
                log_dt = torch.log(obs_t.diff().abs() + EPS)
                out[b, d] = torch.tanh(log_dt.std(unbiased=False))
    return out


def local_continuity_fluctuation(m: torch.Tensor, valid: torch.Tensor, radius: int = 10) -> torch.Tensor:
    """Eq. (13):  Den_{k,d} = tanh( Std_r( C_{k,d} ) ).     -> (B, L, D)

    C_{k,d} = number of observations of variable d in the window [k-r, k+r]  (a raw count,
              as in the official code -- not a fraction).
    Std_r   = standard deviation of C over the same window, computed as sqrt(E[C^2] - E[C]^2)
              with two more box filters.  Windows are truncated at the edges and never
              count padding steps.
    Intuition: steady sampling -> C is flat -> Den ~ 0.   A sensor that flips between
    bursts and long blackouts -> C swings -> Den -> 1.

    Note: r counts *steps of the union grid*, not seconds.  Official default r = 10.
    """
    B, L, D = m.shape
    k = 2 * radius + 1
    kernel = torch.ones(1, 1, k, device=m.device)

    def box(z):  # z: (B, L, D) -> windowed sum along L, per variable
        z = z.permute(0, 2, 1).reshape(B * D, 1, L)
        return F.conv1d(z, kernel, padding=radius).reshape(B, D, L).permute(0, 2, 1)

    v = valid.unsqueeze(-1).expand(B, L, D).float()
    C = box(m * v)                               # local observation count C_{k,d}
    n = box(v)                                   # how many real steps are in each window
    n = n.clamp(min=1.0)
    mean = box(C * v) / n
    mean_sq = box(C * C * v) / n
    var = mean_sq - mean ** 2
    std = torch.sqrt(torch.where(var > 1e-6, var, torch.zeros_like(var)))   # kill float round-off
    return torch.tanh(std) * v


def variable_level_components(m, t, valid, radius: int = 10):
    """The two non-learnable ingredients of delta^var: Irr (B, D) and Den (B, L, D)."""
    return interval_irregularity(m, t), local_continuity_fluctuation(m, valid, radius)


def variable_level_distortion(irr, den, gamma, lam) -> torch.Tensor:
    """Eq. (14):  delta^var_{k,d} = clip(gamma * Irr_d + lambda * Den_{k,d}, 0, 1).   -> (B, L, D)

    Official code: gamma and lambda (called `delta` there) are *learnable* scalars
    initialised to 0.5.  Irr_d is constant in time and is broadcast over k.
    """
    return torch.clamp(gamma * irr.unsqueeze(1) + lam * den, 0.0, 1.0)


# ======================================================================================
# A worked example small enough for the blackboard
# ======================================================================================
def blackboard_example():
    """3 variables, 6 union-grid steps.  Use it to check the numbers you write on the board."""
    t = torch.tensor([[0.0, 1.0, 2.0, 3.0, 7.0, 8.0]])          # note the big hole between 3 and 7
    m = torch.tensor([[[1, 1, 1],
                       [1, 0, 0],
                       [1, 1, 0],
                       [0, 0, 0],                                  # an empty slice (never on a real union grid) to show r_k = 1
                       [1, 0, 1],
                       [1, 1, 0]]], dtype=torch.float32)
    valid = torch.ones(1, 6, dtype=torch.bool)
    torch.set_printoptions(precision=3, sci_mode=False)
    r = coverage_collapse(m)
    dh = temporal_interval_anomaly(m, t, valid)
    print("t            :", t[0].tolist())
    print("r_k   (Eq. 8):", r[0])
    print("D^_k  (Eq.10):", dh[0])
    print("d_step(Eq.11):", step_level_distortion(m, t, valid)[0], " (alpha=beta=1)")
    print("d_step a=.5  :", step_level_distortion(m, t, valid, 0.5, 0.5)[0], " (alpha=beta=0.5)")
    irr, den = variable_level_components(m, t, valid, radius=1)
    print("Irr_d (Eq.12):", irr[0], "  <- var 0: intervals 1,1,5,1 ; var 1: 2,6 ; var 2: 7 (too few)")
    print("Den   (Eq.13, r=1):\n", den[0])
    print("d_var (Eq.14, gamma=lambda=0.5):\n", variable_level_distortion(irr, den, 0.5, 0.5)[0])


if __name__ == "__main__":
    blackboard_example()
