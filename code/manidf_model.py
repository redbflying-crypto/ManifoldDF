"""
manidf_model.py  --  A compact, readable re-implementation of ManiDF (teaching version)
======================================================================================

Follows the four stages of the paper (Fig. 3) and the structure of the official code
(github.com/ICT-Weijie/ManiDF, model/ManiDF.py), with three simplifications that are
flagged in the comments:
  (a) one Transformer block + one graph-convolution hop (the official run scripts also
      use nlayer=1, tf_layer=1, nhead=1, hop=1);
  (b) the adaptive adjacency is static (official: node embeddings also gated per time step);
  (c) Irr_d / Den_{k,d} are pre-computed in the data collate (they have no parameters).

    Stage 1  Distortion-aware embedding     Eqs. (15)-(16)
    Stage 2  Spatio-temporal encoder        Eqs. (17)-(19)
    Stage 3  Distortion-weighted aggregation Eqs. (20)-(23)
    Stage 4  Forecasting decoder            Eqs. (24)-(25)

Shapes:  B batch, L history steps (union grid), D variables, Lq query steps, H = d_model.
"""
from __future__ import annotations

import math

import torch
import torch.nn as nn
import torch.nn.functional as F

from distortion_field import step_level_distortion, variable_level_distortion


# ---------------------------------------------------------------- building blocks ----
class TimeEmbedding(nn.Module):
    """E_time(t) = [ w0*t + b0 ,  sin(W t + b) ]  -- one linear + (H-1) learnable sinusoids (official embed.py)."""

    def __init__(self, H: int):
        super().__init__()
        self.linear = nn.Linear(1, 1)
        self.periodic = nn.Linear(1, H - 1)

    def forward(self, t):                       # (..., ) -> (..., H)
        t = t.unsqueeze(-1)
        return torch.cat([self.linear(t), torch.sin(self.periodic(t))], dim=-1)


class PositionalEncoding(nn.Module):
    """Standard sinusoidal encoding of the *index* k (this is the 'finite-step' part)."""

    def __init__(self, H: int, max_len: int = 2048):
        super().__init__()
        pos = torch.arange(max_len).unsqueeze(1)
        div = torch.exp(torch.arange(0, H, 2) * (-math.log(10000.0) / H))
        pe = torch.zeros(max_len, H)
        pe[:, 0::2] = torch.sin(pos * div)
        pe[:, 1::2] = torch.cos(pos * div)
        self.register_buffer("pe", pe)

    def forward(self, z):                       # (N, L, H)
        return z + self.pe[: z.shape[1]]


class AdaptiveGraphConv(nn.Module):
    """One hop of graph convolution with a *learned* adjacency  A = softmax(ReLU(E1 E2)).

    Nobody tells the model that 'heart rate' relates to 'blood pressure': A is learned.
    (Simplification (b): the official code also modulates E1, E2 per time step.)
    """

    def __init__(self, n_nodes: int, H: int, node_dim: int = 10):
        super().__init__()
        self.E1 = nn.Parameter(torch.randn(n_nodes, node_dim))
        self.E2 = nn.Parameter(torch.randn(node_dim, n_nodes))
        self.mix = nn.Linear(2 * H, H)

    def adjacency(self):
        return F.softmax(F.relu(self.E1 @ self.E2), dim=1)            # (D, D), rows sum to 1

    def forward(self, h):                                              # (..., D, H)
        neigh = torch.einsum("nm,...mh->...nh", self.adjacency(), h)   # sum_m A[n,m] h_m
        return self.mix(torch.cat([h, neigh], dim=-1))


# ---------------------------------------------------------------------- the model ----
class ManiDF(nn.Module):
    def __init__(self, D: int, H: int = 64, nhead: int = 1, dropout: float = 0.1,
                 alpha: float = 1.0, beta: float = 1.0,
                 use_dist_emb: bool = True, use_dist_agg: bool = True):
        super().__init__()
        self.D, self.H = D, H
        self.alpha, self.beta = alpha, beta                  # fixed (Eq. 11: "no learnable parameters")
        self.gamma = nn.Parameter(torch.tensor(0.5))         # learnable in the official code (Eq. 14)
        self.lam = nn.Parameter(torch.tensor(0.5))
        self.use_dist_emb, self.use_dist_agg = use_dist_emb, use_dist_agg   # ablation switches (Table 2)

        # Stage 1 -- embeddings
        self.value_emb = nn.Linear(2, H)                     # E_val(x, M)  on the pair [value, mask]
        self.time_emb = TimeEmbedding(H)                     # E_time(t)
        self.dist_emb = nn.Linear(1, H)                      # Eq. (15): e^step_k = W delta^step_k + b
        self.drop = nn.Dropout(dropout)
        # Stage 2 -- encoder
        self.refine = nn.Sequential(nn.Linear(H, H), nn.ReLU(), nn.Linear(H, H), nn.ReLU())   # Eq. (17)
        self.pos = PositionalEncoding(H)
        layer = nn.TransformerEncoderLayer(H, nhead, dim_feedforward=2 * H, dropout=dropout, batch_first=True)
        self.temporal = nn.TransformerEncoder(layer, num_layers=1, enable_nested_tensor=False)  # Eq. (18)
        self.spatial = AdaptiveGraphConv(D, H)                                                  # Eq. (19)
        # Stage 3 -- post-aggregation graph
        self.var_gnn = AdaptiveGraphConv(D, H)                                                  # Eq. (23)
        self.var_ln = nn.LayerNorm(H)
        # Stage 4 -- decoder
        self.decoder = nn.Sequential(nn.Linear(H + 1, H), nn.ReLU(), nn.Linear(H, H), nn.ReLU(), nn.Linear(H, 1))

    # ------------------------------------------------------------------------------
    def distortion_field(self, batch):
        """Assemble the full Manifold Distortion Field from the batch."""
        d_step = step_level_distortion(batch["m"], batch["t"], batch["valid"], self.alpha, self.beta)  # (B, L)
        d_var = variable_level_distortion(batch["irr"], batch["den"], self.gamma, self.lam)            # (B, L, D)
        return d_step, d_var

    def encode(self, batch):
        x, m, t, valid = batch["x"], batch["m"], batch["t"], batch["valid"]
        B, L, D = x.shape
        d_step, d_var = self.distortion_field(batch)

        # ---- Stage 1: distortion-aware embedding, Eq. (16) ------------------------
        #      z^d_k = E_val(x^d_k, M_kd) + M_kd * E_time(t_k) + e^step_k
        z = self.value_emb(torch.stack([x, m], dim=-1))                  # (B, L, D, H)
        z = z + m.unsqueeze(-1) * self.time_emb(t).unsqueeze(2)          # time only where observed
        if self.use_dist_emb:
            z = z + self.dist_emb(d_step.unsqueeze(-1)).unsqueeze(2)     # broadcast over the D variables
        z = self.drop(z)

        # ---- Stage 2: spatio-temporal encoder -------------------------------------
        z = self.refine(z)                                               # Eq. (17)
        z = z.permute(0, 2, 1, 3).reshape(B * D, L, self.H)              # one sequence per variable
        pad = (~valid).repeat_interleave(D, dim=0)                       # ignore padding steps
        z = self.temporal(self.pos(z), src_key_padding_mask=pad)         # Eq. (18)
        z = z.reshape(B, D, L, self.H).permute(0, 2, 1, 3)               # back to (B, L, D, H)
        h_spa = self.spatial(z)                                          # Eq. (19): mix variables at each step

        # ---- Stage 3: distortion-weighted aggregation, Eqs. (20)-(22) --------------
        w = (1.0 - d_var) * m if self.use_dist_agg else m.clone()        # Eq. (20)  (w/o Agg = plain mean)
        w = w * valid.unsqueeze(-1)
        w_tilde = w / (w.sum(dim=1, keepdim=True) + 1e-6)                # Eq. (21): normalise over time
        h = (w_tilde.unsqueeze(-1) * h_spa).sum(dim=1)                   # Eq. (22): (B, D, H)
        h = self.var_ln(h + self.var_gnn(h))                             # Eq. (23)
        return h, (d_step, d_var, w_tilde)

    def forward(self, batch):
        h, _ = self.encode(batch)                                        # (B, D, H)
        tq = batch["tq"]                                                 # (B, Lq)
        B, Lq = tq.shape
        # ---- Stage 4: decoder, Eq. (24):  x_hat^d_j = MLP([h_d || t_j]) ------------
        h_rep = h.unsqueeze(1).expand(B, Lq, self.D, self.H)
        t_rep = tq[:, :, None, None].expand(B, Lq, self.D, 1)
        return self.decoder(torch.cat([h_rep, t_rep], dim=-1)).squeeze(-1)   # (B, Lq, D)


def masked_mse(pred, target, mask):
    """Eq. (25) -- MSE over the queried (observed) future points only."""
    return ((pred - target) ** 2 * mask).sum() / mask.sum().clamp(min=1.0)


def masked_mae(pred, target, mask):
    return ((pred - target).abs() * mask).sum() / mask.sum().clamp(min=1.0)


def count_parameters(model: nn.Module) -> int:
    return sum(p.numel() for p in model.parameters() if p.requires_grad)
