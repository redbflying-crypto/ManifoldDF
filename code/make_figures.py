"""
make_figures.py  --  All figures used in the lecture slides (saved to ../figures)

    python make_figures.py

fig1_irregular_sample.png   what an IMTS sample looks like (dots, outages, blackouts)
fig2_psr_collapse.png       phase-space reconstruction: ground truth vs. TRC grids (cf. paper Fig. 2)
fig3_distortion_field.png   the Manifold Distortion Field of one sample, component by component
fig4_prop1_check.png        numerical check of Lemma 1 / Proposition 1 (chord vs. arc length)
fig5_blackboard.png         the 3x6 worked example from distortion_field.blackboard_example()
"""
from __future__ import annotations

import math
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import torch

from distortion_field import (coverage_collapse, local_continuity_fluctuation, interval_irregularity,
                              step_level_distortion, temporal_interval_anomaly, variable_level_distortion)
from imts_data import ObservationMap, SyntheticIMTS, collate, latent_trajectory

OUT = Path(__file__).resolve().parent.parent / "figures"
OUT.mkdir(exist_ok=True)
INK, MUTED, ACCENT, WARM = "#1f2a36", "#7a8691", "#2f6f8f", "#c4572a"
plt.rcParams.update({"font.size": 11, "axes.spines.top": False, "axes.spines.right": False,
                     "axes.edgecolor": MUTED, "axes.labelcolor": INK, "xtick.color": INK, "ytick.color": INK,
                     "figure.dpi": 150, "savefig.bbox": "tight"})


def pick_sample(ds, want_blackout=True):
    """A sample with a visible global blackout (largest union-grid gap) makes the best demo."""
    best, best_gap = 0, -1
    for i, it in enumerate(ds.items):
        g = np.diff(it["t"]).max()
        if g > best_gap:
            best, best_gap = i, g
    return best


# ---------------------------------------------------------------------------------- 1
def fig_irregular_sample(ds, i):
    it = ds.items[i]
    f1, f2, p1, p2 = it["latent"]
    tt = np.linspace(0, 1, 800)
    truth = ds.phi(latent_trajectory(tt, f1, f2, p1, p2))
    D = ds.D
    fig, axes = plt.subplots(D, 1, figsize=(11, 7.5), sharex=True)
    for d in range(D):
        ax = axes[d]
        ax.plot(tt, truth[:, d], color=MUTED, lw=0.8, alpha=0.6)
        t, x = it["raw"][d]
        h = t < ds.t_hist
        ax.scatter(t[h], x[h], s=10, color=ACCENT, zorder=3)
        ax.scatter(t[~h], x[~h], s=10, color=WARM, zorder=3)
        ax.axvspan(ds.t_hist, 1, color=WARM, alpha=0.06)
        ax.set_yticks([]); ax.set_ylabel(f"x{d + 1}", rotation=0, labelpad=12)
        ax.spines["left"].set_visible(False)
    gaps = np.diff(it["t"]); k = gaps.argmax()
    for ax in axes:
        ax.axvspan(it["t"][k], it["t"][k + 1], color="#e8d9a8", alpha=0.5, zorder=0)
    axes[0].set_title("One IMTS sample: grey = hidden true signal, blue = observed history, "
                      "orange = values to forecast, yellow = largest gap ($\\Delta_{max}$)", fontsize=10, loc="left")
    axes[-1].set_xlabel("time")
    fig.savefig(OUT / "fig1_irregular_sample.png"); plt.close(fig)


# ---------------------------------------------------------------------------------- 2
def delay_embed(x, tau, m=3):
    n = len(x) - (m - 1) * tau
    return np.stack([x[j * tau: j * tau + n] for j in range(m)], axis=1)


def fig_psr(ds):
    """PSR z(t) = [x(t), x(t+tau), x(t+2tau)] (paper App. A, m = 3) on a long single-variable series."""
    rng = np.random.default_rng(3)
    T, grid = 30.0, 3000                      # a long trajectory sampled on a fine regular grid
    tt = np.linspace(0, T, grid)
    lat = latent_trajectory(tt, 1.3, 0.55, 0.3, 1.1)
    x = ds.phi(lat)[:, 2]
    tau = 12
    # irregular observation: keep ~10% of grid points, in bursts (structured missingness)
    keep = np.zeros(grid, bool)
    on = False
    for k in range(grid):
        on = (rng.random() < 0.02) if not on else (rng.random() > 0.15)
        keep[k] = on and rng.random() < 0.6
    miss = 100 * (1 - keep.mean())
    zero_fill = np.where(keep, x, 0.0)                                       # TRC: direct imputation by zeros
    ffill = x.copy(); last = 0.0
    for k in range(grid):
        last = x[k] if keep[k] else last; ffill[k] = last                    # TRC: last-observation carry-forward
    panels = [("Ground truth (dense)", x, ACCENT), (f"TRC: zero-filled grid ({miss:.0f}% missing)", zero_fill, WARM),
              ("TRC: forward-filled grid", ffill, "#8a6bb0")]
    fig = plt.figure(figsize=(13, 4.4))
    for j, (title, s, c) in enumerate(panels):
        z = delay_embed(s, tau)
        ax = fig.add_subplot(1, 3, j + 1, projection="3d")
        ax.scatter(z[:, 0], z[:, 1], z[:, 2], s=1.5, color=c, alpha=0.5)
        ax.set_title(title, fontsize=11); ax.view_init(22, 40)
        for a in (ax.xaxis, ax.yaxis, ax.zaxis):
            a.set_ticklabels([])
        ax.set_xlabel("x(t)"); ax.set_ylabel("x(t+τ)"); ax.set_zlabel("x(t+2τ)")
    fig.suptitle("Phase-space reconstruction (Takens delay embedding, m = 3): forcing sparse data onto a grid "
                 "collapses / folds the manifold", fontsize=11, y=0.98)
    fig.savefig(OUT / "fig2_psr_collapse.png"); plt.close(fig)


# ---------------------------------------------------------------------------------- 3
def fig_field(ds, i):
    b = collate([ds.items[i]])
    m, t, valid = b["m"], b["t"], b["valid"]
    r = coverage_collapse(m)[0]
    dh = temporal_interval_anomaly(m, t, valid)[0]
    ds_ = step_level_distortion(m, t, valid)[0]
    ds_half = step_level_distortion(m, t, valid, 0.5, 0.5)[0]
    dv = variable_level_distortion(b["irr"], b["den"], 0.5, 0.5)[0]
    w = (1 - dv) * m[0]; w = w / (w.sum(0, keepdim=True) + 1e-6)
    L, D = m.shape[1], m.shape[2]
    k = np.arange(L)
    fig, axes = plt.subplots(4, 1, figsize=(11, 9), sharex=True,
                             gridspec_kw=dict(height_ratios=[1.3, 1.0, 1.3, 1.3]))
    axes[0].imshow(m[0].T, aspect="auto", cmap="Blues", vmin=0, vmax=1.3, interpolation="nearest")
    axes[0].set_ylabel("variable d"); axes[0].set_title(r"Observation mask $M_{k,d}$ on the union grid "
                                                       f"({100 * (1 - m.mean().item()):.0f}% empty)", loc="left")
    axes[1].plot(k, r, color=MUTED, lw=1, label=r"$r_k$ coverage collapse (Eq. 8)")
    axes[1].plot(k, dh, color=WARM, lw=1.2, label=r"$\hat\Delta_k$ interval anomaly (Eq. 10)")
    axes[1].plot(k, ds_, color=INK, lw=2, label=r"$\delta^{step}_k$, $\alpha=\beta=1$ (Eq. 11)")
    axes[1].plot(k, ds_half, color=ACCENT, lw=1.5, ls="--", label=r"$\delta^{step}_k$, $\alpha=\beta=0.5$")
    axes[1].set_ylim(-0.05, 1.08); axes[1].legend(fontsize=8, ncol=2, loc="lower left", frameon=False)
    axes[1].set_title("Step-level distortion: one number per time slice", loc="left")
    im = axes[2].imshow(dv.T, aspect="auto", cmap="magma_r", vmin=0, vmax=1, interpolation="nearest")
    axes[2].set_ylabel("variable d")
    axes[2].set_title(r"Variable-level distortion $\delta^{var}_{k,d}=\mathrm{clip}(\gamma\,Irr_d+\lambda\,Den_{k,d})$"
                      r", $\gamma=\lambda=0.5$ (Eq. 14)", loc="left")
    fig.colorbar(im, ax=axes[2], pad=0.01, fraction=0.03)
    im2 = axes[3].imshow(w.T, aspect="auto", cmap="Greens", interpolation="nearest")
    axes[3].set_ylabel("variable d"); axes[3].set_xlabel("step k (union grid index)")
    axes[3].set_title(r"Aggregation weights $\tilde w_{k,d}\propto(1-\delta^{var}_{k,d})M_{k,d}$ (Eqs. 20-21)", loc="left")
    fig.colorbar(im2, ax=axes[3], pad=0.01, fraction=0.03)
    irr = b["irr"][0].numpy()
    fig.text(0.01, -0.01, "Irr_d per variable: " + "  ".join(f"x{d + 1}={v:.2f}" for d, v in enumerate(irr)),
             fontsize=9, color=MUTED)
    fig.savefig(OUT / "fig3_distortion_field.png"); plt.close(fig)


# ---------------------------------------------------------------------------------- 4
def fig_prop1(ds):
    """Lemma 1 claims ||x*(t+Delta) - x*(t)|| >= v_x * Delta.  Check it on our torus trajectory."""
    f1, f2, p1, p2 = 1.3, 0.55, 0.3, 1.1
    t0 = 0.2
    gaps = np.linspace(0.0, 2.0, 400)
    fine = np.linspace(0, t0 + gaps[-1], 40000)
    x = ds.phi(latent_trajectory(fine, f1, f2, p1, p2))
    speed = np.linalg.norm(np.gradient(x, fine, axis=0), axis=1)
    arc = np.concatenate([[0], np.cumsum(0.5 * (speed[1:] + speed[:-1]) * np.diff(fine))])
    i0 = np.searchsorted(fine, t0)
    v_min = speed[i0:].min()
    chord, path = [], []
    for g in gaps:
        j = np.searchsorted(fine, t0 + g)
        chord.append(np.linalg.norm(x[j] - x[i0])); path.append(arc[j] - arc[i0])
    fig, ax = plt.subplots(figsize=(8.5, 4.6))
    ax.plot(gaps, path, color=ACCENT, lw=2, label=r"arc length $\int\|\dot x^*\|\,dt$  (what the paper's proof actually bounds)")
    ax.plot(gaps, chord, color=WARM, lw=2, label=r"displacement $\|x^*(t+\Delta)-x^*(t)\|$  (what Lemma 1 claims to bound)")
    ax.plot(gaps, v_min * gaps, color=INK, lw=1.2, ls="--", label=rf"$v_x\,\Delta$ with $v_x=\min\|\dot x^*\|={v_min:.2f}$")
    ax.set_xlabel(r"sampling gap $\Delta$"); ax.set_ylabel("distance in observation space")
    ax.set_title("Lemma 1 holds for arc length, not for displacement: a trajectory can come back", loc="left")
    ax.legend(fontsize=8.5, frameon=False, loc="upper left")
    fig.savefig(OUT / "fig4_prop1_check.png"); plt.close(fig)


# ---------------------------------------------------------------------------------- 5
def fig_blackboard():
    t = torch.tensor([[0.0, 1.0, 2.0, 3.0, 7.0, 8.0]])
    m = torch.tensor([[[1, 1, 1], [1, 0, 0], [1, 1, 0], [0, 0, 0], [1, 0, 1], [1, 1, 0]]], dtype=torch.float32)
    v = torch.ones(1, 6, dtype=torch.bool)
    r = coverage_collapse(m)[0]; dh = temporal_interval_anomaly(m, t, v)[0]
    st = step_level_distortion(m, t, v)[0]; st5 = step_level_distortion(m, t, v, 0.5, 0.5)[0]
    irr = interval_irregularity(m, t)[0]
    fig, ax = plt.subplots(figsize=(9, 3.6)); ax.axis("off")
    rows = [[r"$t_k$"] + [f"{x:g}" for x in t[0].tolist()]]
    for d in range(3):
        rows.append([f"M[k, x{d + 1}]"] + ["●" if m[0, k, d] else "·" for k in range(6)])
    rows += [[r"$r_k$"] + [f"{x:.2f}" for x in r.tolist()], [r"$\hat\Delta_k$"] + [f"{x:.2f}" for x in dh.tolist()],
             [r"$\delta^{step}_k$ ($\alpha=\beta=1$)"] + [f"{x:.2f}" for x in st.tolist()], [r"$\delta^{step}_k$ ($\alpha=\beta=0.5$)"] + [f"{x:.2f}" for x in st5.tolist()]]
    tb = ax.table(cellText=rows, loc="center", cellLoc="center", colWidths=[0.26] + [0.12] * 6)
    tb.scale(1, 1.5); tb.auto_set_font_size(False); tb.set_fontsize(10)
    ax.set_title("Blackboard example  |  Irr = " + ", ".join(f"x{d + 1}: {v:.2f}" for d, v in enumerate(irr.tolist())),
                 fontsize=11, loc="left")
    fig.savefig(OUT / "fig5_blackboard.png"); plt.close(fig)


if __name__ == "__main__":
    ds = SyntheticIMTS(60, seed=7)
    i = pick_sample(ds)
    fig_irregular_sample(ds, i); print("fig1 done")
    fig_psr(ds); print("fig2 done")
    fig_field(ds, i); print("fig3 done")
    fig_prop1(ds); print("fig4 done")
    fig_blackboard(); print("fig5 done")
    print("saved to", OUT)
