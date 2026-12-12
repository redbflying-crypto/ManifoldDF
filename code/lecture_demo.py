# %% [markdown]
# # ManiDF — live coding demo (Part V of the lecture, ~20 min)
#
# We walk the pipeline **in the order the data flows**:
#
# 1. raw irregular observations → union grid tensors
# 2. the Manifold Distortion Field (no learning involved!)
# 3. the four stages of the network, shape by shape
# 4. training + ablation (the paper's Table 2, on data whose manifold we know)
#
# Run from the `lecture/code` folder.  Everything runs on CPU in a few minutes; GPU is faster.

# %%
import torch
from imts_data import SyntheticIMTS, collate
from distortion_field import (coverage_collapse, temporal_interval_anomaly, step_level_distortion,
                              interval_irregularity, local_continuity_fluctuation, variable_level_distortion,
                              blackboard_example)
from manidf_model import ManiDF, masked_mse, count_parameters

torch.manual_seed(0)
torch.set_printoptions(precision=3, sci_mode=False)

# %% [markdown]
# ## 1. What does an IMTS sample look like?
# Each variable has its **own** clock. We merge all timestamps into a *union grid* and keep a mask.

# %%
ds = SyntheticIMTS(300, D=8, seed=1)
s = ds[0]
print("history:   t", s["t"].shape, "  x", s["x"].shape, "  mask", s["m"].shape)
print("forecast:  tq", s["tq"].shape)
print(f"missing ratio of the whole dataset: {100 * ds.missing_ratio():.1f}%")
print("first 6 rows of the mask (rows = time steps, cols = variables):\n", s["m"][:6])

# %% [markdown]
# **Ask the room:** a row of the mask has exactly one `1` most of the time. Why? What would a
# zero-filling TRC method feed to the network for the other seven entries?

# %% [markdown]
# ## 2. The Manifold Distortion Field — first on the blackboard example

# %%
blackboard_example()

# %% [markdown]
# ### … then on a real batch

# %%
batch = collate([ds[i] for i in range(4)])
m, t, valid = batch["m"], batch["t"], batch["valid"]
print({k: tuple(v.shape) for k, v in batch.items()})

r = coverage_collapse(m)                        # Eq. 8   (B, L)
d_hat = temporal_interval_anomaly(m, t, valid)  # Eq. 10  (B, L)
d_step = step_level_distortion(m, t, valid)     # Eq. 11  (B, L)
print("mean r_k        :", r[valid].mean().item())
print("mean delta_step :", d_step[valid].mean().item(), "  <- saturation! (alpha = beta = 1)")
print("fraction of steps clipped at 1:", (d_step[valid] >= 0.999).float().mean().item())

irr = interval_irregularity(m, t)                       # Eq. 12  (B, D)
den = local_continuity_fluctuation(m, valid, radius=10) # Eq. 13  (B, L, D)
d_var = variable_level_distortion(irr, den, 0.5, 0.5)   # Eq. 14  (B, L, D)
print("Irr_d of sample 0:", irr[0])
print("delta_var range  :", d_var.min().item(), "->", d_var.max().item())

# %% [markdown]
# ## 3. The network, stage by stage

# %%
model = ManiDF(D=8, H=64)
print(f"{count_parameters(model):,} trainable parameters   (official ManiDF on real data: 0.31 M)")

with torch.no_grad():
    h, (d_step, d_var, w_tilde) = model.encode(batch)
    y_hat = model(batch)
print("Stage 1-3 output  h_d      :", tuple(h.shape), "  -> one vector per variable")
print("aggregation weights w~     :", tuple(w_tilde.shape), "  sum over time =", w_tilde[0].sum(0))
print("Stage 4 forecast  x_hat    :", tuple(y_hat.shape), "  = (B, Lq, D)")
print("untrained loss             :", masked_mse(y_hat, batch["xq"], batch["mq"]).item())

# %% [markdown]
# **Checkpoint question:** in `encode`, the Transformer sees *every* union-grid step for every variable,
# including steps where that variable was not observed. Which term of Eq. (16) tells it the difference?

# %% [markdown]
# ## 4. Train for a minute

# %%
from train_demo import make_batches, evaluate, last_value_baseline

dev = "cuda" if torch.cuda.is_available() else "cpu"
train, test = SyntheticIMTS(800, seed=10), SyntheticIMTS(200, seed=30)
tr_b, te_b = make_batches(train, 32), make_batches(test, 32)


def quick_train(epochs=8, **kw):
    torch.manual_seed(1)
    net = ManiDF(D=8, H=64, **kw).to(dev)
    opt = torch.optim.Adam(net.parameters(), lr=1e-3)
    for ep in range(epochs):
        net.train()
        for b in tr_b:
            b = {k: v.to(dev) for k, v in b.items()}
            loss = masked_mse(net(b), b["xq"], b["mq"])
            opt.zero_grad(); loss.backward(); opt.step()
    return net, evaluate(net, te_b, dev)


print("last observed value  MSE/MAE:", last_value_baseline(te_b))
full, res_full = quick_train()
print("ManiDF (full)        MSE/MAE:", res_full)
both, res_both = quick_train(use_dist_emb=False, use_dist_agg=False)
print("w/o Both             MSE/MAE:", res_both)
print(f"learned gamma = {full.gamma.item():.3f}, lambda = {full.lam.item():.3f}")

# %% [markdown]
# The full multi-seed ablation (`python train_demo.py`) is in `results/ablation.md`.
# One seed and eight epochs are **not** evidence — this is exactly why the paper reports 5 seeds ± std.

# %%
import matplotlib.pyplot as plt
A = full.spatial.adjacency().detach().cpu()
plt.imshow(A, cmap="Blues"); plt.colorbar(); plt.title("learned adjacency softmax(ReLU(E1 E2))")
plt.xlabel("from variable"); plt.ylabel("to variable"); plt.show()

# %% [markdown]
# ## Exercises (take-home)
# 1. **Saturation.** Measure the fraction of steps with $\delta^{step}_k = 1$ for $\alpha=\beta\in\{1, 0.5, 0.25\}$.
#    Retrain with `--alpha 0.5 --beta 0.5`. Does it matter?
# 2. **Scale-free irregularity.** Prove that $Irr_d$ is unchanged if all timestamps are multiplied by $c>0$. Which line of code makes this true?
# 3. **Density in counts.** $Den_{k,d}$ uses raw counts. For radius $r=10$, what is the largest possible $Std_r(C)$? What does $\tanh$ do to it?
# 4. **Proposition 1.** Using `figures/fig4_prop1_check.png`, find the flaw in Lemma 1 and repair it (hint: arc length).
# 5. **Ablate the clock.** Remove `TimeEmbedding` (keep only the positional index). What happens, and why does that echo the TRC critique?
