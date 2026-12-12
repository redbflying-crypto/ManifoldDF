"""
train_demo.py  --  Train the teaching ManiDF and its ablations on synthetic IMTS
==============================================================================

Mirrors the ablation of the paper (Table 2):
    full      ManiDF
    w/o Emb   no step-level distortion embedding           (use_dist_emb=False)
    w/o Agg   mean aggregation instead of (1 - delta^var)   (use_dist_agg=False)
    w/o Both  neither
plus a naive "repeat the last observed value" baseline for scale.

    python train_demo.py                 # ~1-3 min on a GPU, a few more on CPU
    python train_demo.py --epochs 5      # quick smoke test for class
"""
from __future__ import annotations

import argparse
import sys
import json
import random
import time
from pathlib import Path

import numpy as np
import torch

from imts_data import SyntheticIMTS, collate
from manidf_model import ManiDF, count_parameters, masked_mae, masked_mse

VARIANTS = {
    "ManiDF (full)": dict(use_dist_emb=True, use_dist_agg=True),
    "w/o Emb": dict(use_dist_emb=False, use_dist_agg=True),
    "w/o Agg": dict(use_dist_emb=True, use_dist_agg=False),
    "w/o Both": dict(use_dist_emb=False, use_dist_agg=False),
}


def set_seed(s):
    random.seed(s); np.random.seed(s); torch.manual_seed(s)


def make_batches(ds, bs, shuffle_seed=None):
    idx = list(range(len(ds)))
    if shuffle_seed is not None:
        random.Random(shuffle_seed).shuffle(idx)
    return [collate([ds[i] for i in idx[j:j + bs]]) for j in range(0, len(idx), bs)]


def to_dev(b, dev):
    return {k: v.to(dev) for k, v in b.items()}


@torch.no_grad()
def evaluate(model, batches, dev):
    model.eval()
    se = ae = n = 0.0
    for b in batches:
        b = to_dev(b, dev)
        p = model(b)
        k = b["mq"].sum().item()
        se += masked_mse(p, b["xq"], b["mq"]).item() * k
        ae += masked_mae(p, b["xq"], b["mq"]).item() * k
        n += k
    return se / n, ae / n


@torch.no_grad()
def last_value_baseline(batches):
    se = ae = n = 0.0
    for b in batches:
        # last observed value of each variable in the history (0 if never observed)
        L = b["m"].shape[1]
        idx = torch.arange(L).view(1, L, 1).expand_as(b["m"])
        last = torch.where(b["m"] > 0, idx, torch.full_like(idx, -1)).max(dim=1).values      # (B, D)
        val = torch.gather(b["x"], 1, last.clamp(min=0).unsqueeze(1)).squeeze(1) * (last >= 0)
        p = val.unsqueeze(1).expand_as(b["xq"])
        k = b["mq"].sum().item()
        se += masked_mse(p, b["xq"], b["mq"]).item() * k
        ae += masked_mae(p, b["xq"], b["mq"]).item() * k
        n += k
    return se / n, ae / n


def train_one(variant_kwargs, data, args, seed, dev):
    set_seed(seed)
    D = data["train"].D
    model = ManiDF(D, H=args.hidden, alpha=args.alpha, beta=args.beta, **variant_kwargs).to(dev)
    opt = torch.optim.Adam(model.parameters(), lr=args.lr)
    best, best_state, bad = float("inf"), None, 0
    for ep in range(args.epochs):
        model.train()
        random.Random(seed * 1000 + ep).shuffle(data["train_batches"])
        for b in data["train_batches"]:
            b = to_dev(b, dev)
            loss = masked_mse(model(b), b["xq"], b["mq"])
            opt.zero_grad(); loss.backward(); opt.step()
        val_mse, _ = evaluate(model, data["val_batches"], dev)
        if val_mse < best:
            best, bad = val_mse, 0
            best_state = {k: v.detach().clone() for k, v in model.state_dict().items()}
        else:
            bad += 1
            if bad >= args.patience:
                break
    model.load_state_dict(best_state)
    return model, evaluate(model, data["test_batches"], dev)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--n_train", type=int, default=2000)
    ap.add_argument("--n_val", type=int, default=300)
    ap.add_argument("--n_test", type=int, default=500)
    ap.add_argument("--D", type=int, default=8)
    ap.add_argument("--hidden", type=int, default=64)
    ap.add_argument("--epochs", type=int, default=40)
    ap.add_argument("--patience", type=int, default=8)
    ap.add_argument("--lr", type=float, default=1e-3)
    ap.add_argument("--bs", type=int, default=32)
    ap.add_argument("--alpha", type=float, default=1.0)
    ap.add_argument("--beta", type=float, default=1.0)
    ap.add_argument("--seeds", type=int, nargs="+", default=[1, 2, 3])
    ap.add_argument("--variants", nargs="+", default=list(VARIANTS))
    ap.add_argument("--out", default="results")
    args = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    dev = "cuda" if torch.cuda.is_available() else "cpu"

    t0 = time.time()
    data = {"train": SyntheticIMTS(args.n_train, args.D, seed=10),
            "val": SyntheticIMTS(args.n_val, args.D, seed=20),
            "test": SyntheticIMTS(args.n_test, args.D, seed=30)}
    for split in ("train", "val", "test"):
        data[f"{split}_batches"] = make_batches(data[split], args.bs)
    print(f"data ready in {time.time() - t0:.1f}s | device={dev} | "
          f"missing ratio={100 * data['train'].missing_ratio():.1f}%")

    results = {"Last observed value": dict(zip(("mse", "mae"), last_value_baseline(data["test_batches"])))}
    for name in args.variants:
        mses, maes = [], []
        for s in args.seeds:
            t1 = time.time()
            model, (mse, mae) = train_one(VARIANTS[name], data, args, s, dev)
            mses.append(mse); maes.append(mae)
            print(f"  {name:14s} seed={s}  test MSE={mse:.4f}  MAE={mae:.4f}  "
                  f"({time.time() - t1:.0f}s, {count_parameters(model) / 1e6:.3f}M params, "
                  f"gamma={model.gamma.item():.2f} lambda={model.lam.item():.2f})")
        results[name] = dict(mse=float(np.mean(mses)), mse_std=float(np.std(mses)),
                             mae=float(np.mean(maes)), mae_std=float(np.std(maes)))

    lines = ["| Model | MSE | MAE |", "|---|---|---|"]
    for name, r in results.items():
        if "mse_std" in r:
            lines.append(f"| {name} | {r['mse']:.4f} ± {r['mse_std']:.4f} | {r['mae']:.4f} ± {r['mae_std']:.4f} |")
        else:
            lines.append(f"| {name} | {r['mse']:.4f} | {r['mae']:.4f} |")
    table = "\n".join(lines)
    print("\n" + table)
    out = Path(args.out); out.mkdir(exist_ok=True)
    (out / "ablation.json").write_text(json.dumps(dict(args=vars(args), results=results), indent=2), encoding="utf-8")
    (out / "ablation.md").write_text(table + "\n", encoding="utf-8")
    print(f"\nsaved to {out.resolve()}  (total {time.time() - t0:.0f}s)")


if __name__ == "__main__":
    main()
