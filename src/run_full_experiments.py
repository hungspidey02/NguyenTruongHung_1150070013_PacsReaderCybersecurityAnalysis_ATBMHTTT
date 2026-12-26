"""Full quantitative experiments, surrogate ML baselines (LOOCV & 5-Fold CV),
and exact statistical inference tests on the digitized Access Control Reader dataset
from Jones, Williams & Anthi (2026), Table 1 (n=16 readers, 12 features).
Pure Python implementation using only standard library for full reproducibility.
"""

import json
import math
import random
import statistics
from itertools import combinations
from pathlib import Path

from analyze_paper_data import RAW_TABLE_1, apply_cleaning, compute_exposure_profile

BINARY_FEATURES = ["BT", "SC", "125", "W", "C", "O", "S", "L", "B", "T", "K"]


def encode_features(row, use_all=True):
    """Encode reader into binary feature vector (12 dims: 11 binary + has_biometric/magstripe)."""
    feats = [float(row[c]) for c in BINARY_FEATURES]
    feats.append(1.0 if row["Other"] else 0.0)
    if use_all:
        return feats
    return feats


def get_dataset(rows):
    """Return X (16x12), y (1 if High exposure >= 6.5 else 0), scores, and tiers."""
    X, y, scores, tiers = [], [], [], []
    for r in rows:
        prof = compute_exposure_profile(r)
        X.append(encode_features(r))
        y.append(1 if prof["total"] >= 6.5 else 0)
        scores.append(prof["total"])
        tiers.append(prof["tier"])
    return X, y, scores, tiers


# ---------------------------------------------------------------------------
# Pure-Python ML Baselines & Single-Axis Related Baselines
# ---------------------------------------------------------------------------
def sigmoid(z):
    z = max(-30.0, min(30.0, z))
    return 1.0 / (1.0 + math.exp(-z))


def fit_predict_logreg(X_train, y_train, X_test, lr=0.25, epochs=400, l2=0.05):
    d = len(X_train[0])
    w = [0.0] * d
    b = 0.0
    n = len(X_train)
    for _ in range(epochs):
        gw = [0.0] * d
        gb = 0.0
        for xi, yi in zip(X_train, y_train):
            pred = sigmoid(sum(wj * xj for wj, xj in zip(w, xi)) + b)
            err = pred - yi
            for j in range(d):
                gw[j] += err * xi[j]
            gb += err
        for j in range(d):
            w[j] -= lr * (gw[j] / n + l2 * w[j])
        b -= lr * (gb / n)
    preds = []
    for xi in X_test:
        p = sigmoid(sum(wj * xj for wj, xj in zip(w, xi)) + b)
        preds.append(1 if p >= 0.5 else 0)
    return preds


def fit_predict_nb(X_train, y_train, X_test, alpha=1.0):
    """Bernoulli Naive Bayes with Laplace smoothing."""
    d = len(X_train[0])
    n1 = sum(y_train)
    n0 = len(y_train) - n1
    p1 = [(sum(X_train[i][j] for i in range(len(X_train)) if y_train[i] == 1) + alpha) / (n1 + 2 * alpha) for j in range(d)]
    p0 = [(sum(X_train[i][j] for i in range(len(X_train)) if y_train[i] == 0) + alpha) / (n0 + 2 * alpha) for j in range(d)]
    prior1 = math.log((n1 + 1e-9) / (len(y_train) + 2e-9))
    prior0 = math.log((n0 + 1e-9) / (len(y_train) + 2e-9))
    preds = []
    for xi in X_test:
        ll1 = prior1
        ll0 = prior0
        for j in range(d):
            ll1 += math.log(p1[j] if xi[j] > 0.5 else (1.0 - p1[j]))
            ll0 += math.log(p0[j] if xi[j] > 0.5 else (1.0 - p0[j]))
        preds.append(1 if ll1 >= ll0 else 0)
    return preds


def fit_predict_knn(X_train, y_train, X_test, k=3):
    preds = []
    for xt in X_test:
        dists = []
        for xi, yi in zip(X_train, y_train):
            dist = sum((a - b) ** 2 for a, b in zip(xt, xi))
            dists.append((dist, yi))
        dists.sort(key=lambda t: t[0])
        top = [t[1] for t in dists[:k]]
        preds.append(1 if sum(top) * 2 >= len(top) else 0)
    return preds


def gini(labels):
    if not labels:
        return 0.0
    p1 = sum(labels) / len(labels)
    p0 = 1.0 - p1
    return 1.0 - (p1 * p1 + p0 * p0)


def build_tree(X, y, depth=0, max_depth=3):
    if len(set(y)) == 1 or depth >= max_depth or len(y) < 3:
        return {"leaf": True, "pred": 1 if sum(y) * 2 >= len(y) else 0}
    best_gain = 0.0
    best_feat = None
    parent_g = gini(y)
    d = len(X[0])
    for j in range(d):
        left_y = [y[i] for i in range(len(X)) if X[i][j] <= 0.5]
        right_y = [y[i] for i in range(len(X)) if X[i][j] > 0.5]
        if not left_y or not right_y:
            continue
        wg = (len(left_y) * gini(left_y) + len(right_y) * gini(right_y)) / len(y)
        gain = parent_g - wg
        if gain > best_gain:
            best_gain = gain
            best_feat = j
    if best_feat is None:
        return {"leaf": True, "pred": 1 if sum(y) * 2 >= len(y) else 0}
    left_idx = [i for i in range(len(X)) if X[i][best_feat] <= 0.5]
    right_idx = [i for i in range(len(X)) if X[i][best_feat] > 0.5]
    return {
        "leaf": False,
        "feat": best_feat,
        "left": build_tree([X[i] for i in left_idx], [y[i] for i in left_idx], depth + 1, max_depth),
        "right": build_tree([X[i] for i in right_idx], [y[i] for i in right_idx], depth + 1, max_depth),
    }


def predict_tree_one(node, x):
    if node["leaf"]:
        return node["pred"]
    if x[node["feat"]] <= 0.5:
        return predict_tree_one(node["left"], x)
    return predict_tree_one(node["right"], x)


def fit_predict_dt(X_train, y_train, X_test, max_depth=3):
    tree = build_tree(X_train, y_train, 0, max_depth)
    return [predict_tree_one(tree, x) for x in X_test]


# Single-axis baselines (reflecting prior literature focus: Card/Air-only vs Panel-only vs Original 2-color)
def predict_air_only(rows):
    """Baseline reflecting card-centric papers (e.g., 125kHz/legacy air interface focus)."""
    return [1 if (r["125"] == 1 or r["Other"] == "Magnetic Stripe") else 0 for r in rows]


def predict_panel_only(rows):
    """Baseline reflecting transmission-centric papers (e.g., Wiegand/BLE Key focus)."""
    return [1 if (r["W"] == 1 and r["O"] == 0 and r["S"] == 0) else 0 for r in rows]


def predict_original_paper_qualitative(rows):
    """Baseline reflecting Fig. 25 2-color check: flags ANY yellow-history interface (125kHz or Wiegand or Keypad)."""
    return [1 if (r["125"] == 1 or r["W"] == 1 or r["C"] == 1 or r["K"] == 1) else 0 for r in rows]


def calc_metrics(y_true, y_pred):
    tp = sum(1 for a, b in zip(y_true, y_pred) if a == 1 and b == 1)
    tn = sum(1 for a, b in zip(y_true, y_pred) if a == 0 and b == 0)
    fp = sum(1 for a, b in zip(y_true, y_pred) if a == 0 and b == 1)
    fn = sum(1 for a, b in zip(y_true, y_pred) if a == 1 and b == 0)
    n = len(y_true)
    acc = (tp + tn) / n if n else 0.0
    prec = tp / (tp + fp) if (tp + fp) else 0.0
    rec = tp / (tp + fn) if (tp + fn) else 0.0
    f1 = 2 * prec * rec / (prec + rec) if (prec + rec) else 0.0
    fpr = fp / (fp + tn) if (fp + tn) else 0.0
    return {
        "tp": tp, "tn": tn, "fp": fp, "fn": fn,
        "accuracy": round(acc * 100, 2),
        "precision": round(prec * 100, 2),
        "recall": round(rec * 100, 2),
        "f1": round(f1 * 100, 2),
        "fpr": round(fpr * 100, 2),
    }


def eval_loocv(X, y, fn):
    preds = []
    train_accs = []
    for i in range(len(X)):
        X_tr = [X[j] for j in range(len(X)) if j != i]
        y_tr = [y[j] for j in range(len(X)) if j != i]
        tr_pred = fn(X_tr, y_tr, X_tr)
        train_accs.append(sum(1 for a, b in zip(y_tr, tr_pred) if a == b) / len(y_tr))
        preds.extend(fn(X_tr, y_tr, [X[i]]))
    m = calc_metrics(y, preds)
    m["mean_train_acc"] = round(statistics.mean(train_accs) * 100, 2)
    m["gen_gap"] = round(m["mean_train_acc"] - m["accuracy"], 2)
    return m, preds


def eval_stratified_kfold(X, y, fn, k=4, seed=42):
    """Repeated stratified k-fold CV (5 seeds x 4 folds) for small sample stability."""
    pos_idx = [i for i, v in enumerate(y) if v == 1]
    neg_idx = [i for i, v in enumerate(y) if v == 0]
    accs, f1s, train_accs = [], [], []
    for s in range(5):
        rng = random.Random(seed + s)
        p_shuf = list(pos_idx)
        n_shuf = list(neg_idx)
        rng.shuffle(p_shuf)
        rng.shuffle(n_shuf)
        folds = [[] for _ in range(k)]
        for idx, i in enumerate(p_shuf):
            folds[idx % k].append(i)
        for idx, i in enumerate(n_shuf):
            folds[idx % k].append(i)

        all_true, all_pred = [], []
        for f_i in range(k):
            test_set = set(folds[f_i])
            X_tr = [X[i] for i in range(len(X)) if i not in test_set]
            y_tr = [y[i] for i in range(len(X)) if i not in test_set]
            X_te = [X[i] for i in folds[f_i]]
            y_te = [y[i] for i in folds[f_i]]
            tr_pred = fn(X_tr, y_tr, X_tr)
            train_accs.append(sum(1 for a, b in zip(y_tr, tr_pred) if a == b) / len(y_tr))
            te_pred = fn(X_tr, y_tr, X_te)
            all_true.extend(y_te)
            all_pred.extend(te_pred)
        m = calc_metrics(all_true, all_pred)
        accs.append(m["accuracy"])
        f1s.append(m["f1"])
    return {
        "cv_acc_mean": round(statistics.mean(accs), 2),
        "cv_acc_std": round(statistics.stdev(accs), 2),
        "cv_f1_mean": round(statistics.mean(f1s), 2),
        "cv_f1_std": round(statistics.stdev(f1s), 2),
        "train_acc_mean": round(statistics.mean(train_accs) * 100, 2),
    }


# ---------------------------------------------------------------------------
# Exact Statistical Inference Tests
# ---------------------------------------------------------------------------
def exact_fisher_2x2(a, b, c, d):
    """Two-sided Fisher's exact test for 2x2 table [[a, b], [c, d]]."""
    n = a + b + c + d
    r1 = a + b
    c1 = a + c

    def hypergeom(x):
        return (math.comb(c1, x) * math.comb(n - c1, r1 - x)) / math.comb(n, r1)

    p_obs = hypergeom(a)
    lo = max(0, r1 + c1 - n)
    hi = min(r1, c1)
    p_val = sum(hypergeom(x) for x in range(lo, hi + 1) if hypergeom(x) <= p_obs + 1e-12)
    return min(1.0, p_val)


def exact_paired_permutation_test(x, y):
    """Exact paired two-sided permutation test for small sample n=16 (2^16 = 65,536)."""
    diffs = [a - b for a, b in zip(x, y)]
    obs = abs(sum(diffs))
    nonzero = [d for d in diffs if abs(d) > 1e-12]
    m = len(nonzero)
    if m == 0:
        return 1.0
    extreme = 0
    total = 1 << m
    for mask in range(total):
        s = 0.0
        for i in range(m):
            s += nonzero[i] if (mask & (1 << i)) else -nonzero[i]
        if abs(s) >= obs - 1e-12:
            extreme += 1
    return extreme / total


def mann_whitney_u(g1, g2):
    """Mann-Whitney U test with exact permutation p-value (C(16, len(g1)) <= 12870)."""
    n1, n2 = len(g1), len(g2)
    combined = g1 + g2
    # Rank average for ties
    indexed = sorted([(v, i) for i, v in enumerate(combined)], key=lambda t: t[0])
    ranks = [0.0] * len(combined)
    i = 0
    while i < len(indexed):
        j = i
        while j < len(indexed) and indexed[j][0] == indexed[i][0]:
            j += 1
        avg_r = (i + 1 + j) / 2.0
        for k in range(i, j):
            ranks[indexed[k][1]] = avg_r
        i = j
    r1_obs = sum(ranks[:n1])
    u1 = r1_obs - n1 * (n1 + 1) / 2.0
    u2 = n1 * n2 - u1
    u_stat = min(u1, u2)

    # Exact permutation over all combinations of size n1
    mean_r1 = n1 * (n1 + n2 + 1) / 2.0
    obs_dev = abs(r1_obs - mean_r1)
    total = 0
    extreme = 0
    for comb in combinations(range(n1 + n2), n1):
        total += 1
        r1_c = sum(ranks[idx] for idx in comb)
        if abs(r1_c - mean_r1) >= obs_dev - 1e-12:
            extreme += 1
    return {"u_stat": round(u_stat, 2), "p_exact": round(extreme / total, 6), "n1": n1, "n2": n2}


def spearman_corr(x, y):
    def rank_arr(arr):
        indexed = sorted([(v, i) for i, v in enumerate(arr)])
        r = [0.0] * len(arr)
        i = 0
        while i < len(indexed):
            j = i
            while j < len(indexed) and indexed[j][0] == indexed[i][0]:
                j += 1
            avg = (i + 1 + j) / 2.0
            for k in range(i, j):
                r[indexed[k][1]] = avg
            i = j
        return r

    rx, ry = rank_arr(x), rank_arr(y)
    mx, my = statistics.mean(rx), statistics.mean(ry)
    num = sum((a - mx) * (b - my) for a, b in zip(rx, ry))
    den = math.sqrt(sum((a - mx) ** 2 for a in rx) * sum((b - my) ** 2 for b in ry))
    rho = num / den if den else 0.0
    n = len(x)
    t_stat = rho * math.sqrt((n - 2) / max(1e-9, 1.0 - rho * rho))
    return round(rho, 4), round(t_stat, 4)


def bootstrap_ci(vals, n_boot=5000, seed=42):
    rng = random.Random(seed)
    means = []
    n = len(vals)
    for _ in range(n_boot):
        samp = [vals[rng.randrange(n)] for _ in range(n)]
        means.append(statistics.mean(samp))
    means.sort()
    lo = means[int(0.025 * n_boot)]
    hi = means[int(0.975 * n_boot)]
    return round(statistics.mean(vals), 3), round(lo, 3), round(hi, 3)


def main():
    cleaned = apply_cleaning(RAW_TABLE_1)
    X_cln, y_cln, scores_cln, tiers_cln = get_dataset(cleaned)
    X_raw, y_raw, scores_raw, tiers_raw = get_dataset(RAW_TABLE_1)

    # 1. Single-axis & Original baselines evaluated against Cleaned Risk Tier (High=1 vs Non-High=0)
    b_orig = calc_metrics(y_cln, predict_original_paper_qualitative(cleaned))
    b_air = calc_metrics(y_cln, predict_air_only(cleaned))
    b_panel = calc_metrics(y_cln, predict_panel_only(cleaned))

    # 2. Surrogate ML models on Cleaned Dataset (LOOCV + 4-Fold Stratified CV)
    ml_models = {
        "Logistic Regression (L2)": lambda Xtr, ytr, Xte: fit_predict_logreg(Xtr, ytr, Xte),
        "Decision Tree (CART, depth=3)": lambda Xtr, ytr, Xte: fit_predict_dt(Xtr, ytr, Xte, max_depth=3),
        "k-NN (k=3)": lambda Xtr, ytr, Xte: fit_predict_knn(Xtr, ytr, Xte, k=3),
        "Bernoulli Naive Bayes": lambda Xtr, ytr, Xte: fit_predict_nb(Xtr, ytr, Xte),
    }

    ml_results = {}
    for name, fn in ml_models.items():
        loocv_m, _ = eval_loocv(X_cln, y_cln, fn)
        kfold_m = eval_stratified_kfold(X_cln, y_cln, fn, k=4)
        ml_results[name] = {"loocv": loocv_m, "kfold_4": kfold_m}

    # Also test Decision Tree & LogReg on RAW uncleaned data vs CLEANED labels to quantify cleaning impact!
    raw_vs_clean_ml = {}
    for name in ["Logistic Regression (L2)", "Decision Tree (CART, depth=3)"]:
        fn = ml_models[name]
        # Evaluate how raw uncleaned features predict true cleaned risk tier
        preds_raw_feat = []
        for i in range(len(X_raw)):
            X_tr = [X_raw[j] for j in range(len(X_raw)) if j != i]
            y_tr = [y_raw[j] for j in range(len(y_raw)) if j != i]
            preds_raw_feat.extend(fn(X_tr, y_tr, [X_raw[i]]))
        raw_vs_clean_ml[name] = calc_metrics(y_cln, preds_raw_feat)

    # 3. Statistical Inference Tests
    # A. Cleaning impact on total protocol/UI capability count per reader
    raw_cap_counts = [sum(r[c] for c in BINARY_FEATURES) for r in RAW_TABLE_1]
    cln_cap_counts = [sum(r[c] for c in BINARY_FEATURES) for r in cleaned]
    p_clean_cap = exact_paired_permutation_test(cln_cap_counts, raw_cap_counts)
    p_clean_score = exact_paired_permutation_test(scores_cln, scores_raw)

    # B. Mann-Whitney U: 125kHz-enabled (n=11) vs non-125kHz (n=5) exposure scores
    g_125 = [s for r, s in zip(cleaned, scores_cln) if r["125"] == 1]
    g_no125 = [s for r, s in zip(cleaned, scores_cln) if r["125"] == 0]
    mw_125 = mann_whitney_u(g_125, g_no125)

    # C. Mann-Whitney U: Legacy/Dual-Risk tier (High, n=9) vs Transitional/Hardened (n=7)
    g_high = [s for s in scores_cln if s >= 6.5]
    g_nonhigh = [s for s in scores_cln if s < 6.5]
    mw_tier = mann_whitney_u(g_high, g_nonhigh)

    # D. Fisher's Exact Test: Support for 125kHz vs High Exposure Tier
    a = sum(1 for r, yv in zip(cleaned, y_cln) if r["125"] == 1 and yv == 1)
    b = sum(1 for r, yv in zip(cleaned, y_cln) if r["125"] == 1 and yv == 0)
    c = sum(1 for r, yv in zip(cleaned, y_cln) if r["125"] == 0 and yv == 1)
    d = sum(1 for r, yv in zip(cleaned, y_cln) if r["125"] == 0 and yv == 0)
    fisher_125_high = exact_fisher_2x2(a, b, c, d)

    # E. Spearman rank correlation between legacy interface count (125 + W + C + MagStripe) and total exposure
    legacy_cnt = [r["125"] + r["W"] + r["C"] + (1 if r["Other"] == "Magnetic Stripe" else 0) for r in cleaned]
    rho_leg, t_leg = spearman_corr(legacy_cnt, scores_cln)

    # F. Bootstrap 95% CIs
    ci_all = bootstrap_ci(scores_cln)
    ci_125 = bootstrap_ci(g_125)
    ci_no125 = bootstrap_ci(g_no125)

    out = {
        "baselines_on_cleaned_truth": {
            "Original Fig.25 Qualitative (Any Yellow)": b_orig,
            "Card/Air-Only Baseline (125kHz/MagStripe)": b_air,
            "Panel-Only Baseline (Wiegand without OSDP)": b_panel,
        },
        "ml_surrogates_cleaned": ml_results,
        "raw_uncleaned_features_vs_cleaned_truth": raw_vs_clean_ml,
        "statistical_inference": {
            "paired_perm_cleaning_capability_p": round(p_clean_cap, 6),
            "paired_perm_cleaning_score_p": round(p_clean_score, 6),
            "mann_whitney_125khz_vs_no125": mw_125,
            "mann_whitney_high_vs_nonhigh": mw_tier,
            "fisher_exact_125khz_high_tier": {
                "table_2x2": [[a, b], [c, d]],
                "p_exact": round(fisher_125_high, 6),
            },
            "spearman_legacy_count_vs_score": {"rho": rho_leg, "t_stat": t_leg},
            "bootstrap_95ci": {
                "all_16_readers": {"mean": ci_all[0], "ci_low": ci_all[1], "ci_high": ci_all[2]},
                "with_125khz_n11": {"mean": ci_125[0], "ci_low": ci_125[1], "ci_high": ci_125[2]},
                "without_125khz_n5": {"mean": ci_no125[0], "ci_low": ci_no125[1], "ci_high": ci_no125[2]},
            },
        },
    }

    root = Path(__file__).resolve().parent.parent
    data_dir = root / "data"
    data_dir.mkdir(parents=True, exist_ok=True)
    out_path = data_dir / "full_experiment_results.json"
    out_path.write_text(json.dumps(out, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"Saved {out_path} ({len(out)} top-level sections)")


if __name__ == "__main__":
    main()
