"""
thal_analysis_tables.py
Bảng phân tích & so sánh số liệu cho THAL-SCREEN AI (đặt cùng thư mục với file app chính).

Mọi con số trong module này được TÍNH THẬT từ dữ liệu/mô hình (DeLong, SHAP, bootstrap, Holm...),
không có số gõ cứng.
"""
import io
import math

import numpy as np
import pandas as pd
from scipy import stats

FEATURE_VN = {
    "RBC": "RBC (10¹²/L)", "Hb_gL": "Hb (g/L)", "HCT": "HCT (%)", "MCV": "MCV (fL)",
    "MCH": "MCH (pg)", "MCHC_gL": "MCHC (g/L)", "RDW-CV": "RDW-CV (%)", "Ferritin": "Ferritin (ng/mL)",
}


# ---------------------------------------------------------------- định dạng
def fnum(x, d=1):
    """Số kiểu Việt Nam: dấu phẩy thập phân."""
    if x is None or (isinstance(x, float) and (math.isnan(x) or math.isinf(x))):
        return "—"
    return f"{x:.{d}f}".replace(".", ",")


def fp(p):
    if p is None or (isinstance(p, float) and math.isnan(p)):
        return "—"
    return "< 0,001" if p < 0.001 else fnum(p, 3)


def wilson_ci(k, n, z=1.96):
    if n == 0:
        return (float("nan"), float("nan"))
    ph = k / n
    den = 1 + z * z / n
    c = (ph + z * z / (2 * n)) / den
    h = z * math.sqrt(ph * (1 - ph) / n + z * z / (4 * n * n)) / den
    return max(0.0, c - h) * 100, min(1.0, c + h) * 100


# ---------------------------------------------------------------- DeLong
def _midrank(x):
    j = np.argsort(x)
    z = x[j]
    n = len(x)
    t = np.zeros(n)
    i = 0
    while i < n:
        k = i
        while k < n and z[k] == z[i]:
            k += 1
        t[i:k] = 0.5 * (i + k - 1) + 1
        i = k
    out = np.empty(n)
    out[j] = t
    return out


def _delong_core(preds, m):
    """preds: (k, n) — m mẫu đầu là dương tính. Trả về (AUC, ma trận hiệp phương sai)."""
    k, n = preds.shape
    nn = n - m
    pos, neg = preds[:, :m], preds[:, m:]
    tx = np.array([_midrank(pos[r]) for r in range(k)])
    ty = np.array([_midrank(neg[r]) for r in range(k)])
    tz = np.array([_midrank(preds[r]) for r in range(k)])
    aucs = tz[:, :m].sum(axis=1) / m / nn - (m + 1.0) / 2.0 / nn
    v01 = (tz[:, :m] - tx) / nn
    v10 = 1.0 - (tz[:, m:] - ty) / m
    s = np.atleast_2d(np.cov(v01)) / m + np.atleast_2d(np.cov(v10)) / nn
    return aucs, s


def _order(y, *probs):
    y = np.asarray(y).astype(int)
    idx = np.argsort(-y, kind="stable")
    return np.vstack([np.asarray(p, float)[idx] for p in probs]), int(y.sum())


def auc_with_ci(y, p):
    preds, m = _order(y, p)
    if m == 0 or m == len(y):
        return float("nan"), float("nan"), float("nan")
    a, s = _delong_core(preds, m)
    se = math.sqrt(max(float(s[0, 0]), 0.0))
    return float(a[0]), max(0.0, a[0] - 1.96 * se), min(1.0, a[0] + 1.96 * se)


def delong_test(y, p1, p2):
    """So sánh 2 AUC cặp đôi (cùng tập kiểm định). Trả về dict."""
    preds, m = _order(y, p1, p2)
    a, s = _delong_core(preds, m)
    diff = float(a[1] - a[0])  # p2 - p1
    var = float(s[0, 0] + s[1, 1] - 2 * s[0, 1])
    if var <= 0:
        return {"auc1": float(a[0]), "auc2": float(a[1]), "diff": diff, "lo": diff, "hi": diff, "z": float("nan"), "p": float("nan")}
    se = math.sqrt(var)
    z = diff / se
    return {"auc1": float(a[0]), "auc2": float(a[1]), "diff": diff,
            "lo": diff - 1.96 * se, "hi": diff + 1.96 * se, "z": z, "p": float(2 * stats.norm.sf(abs(z)))}


# ---------------------------------------------------------------- chỉ số tại ngưỡng
def confusion_at(y, p, cut):
    y = np.asarray(y).astype(int)
    pred = (np.asarray(p) >= cut).astype(int)
    tp = int(((pred == 1) & (y == 1)).sum()); fp_ = int(((pred == 1) & (y == 0)).sum())
    fn = int(((pred == 0) & (y == 1)).sum()); tn = int(((pred == 0) & (y == 0)).sum())
    return tp, fp_, fn, tn


def rates(tp, fp_, fn, tn):
    d = lambda a, b: a / b * 100 if b else float("nan")
    return {"Sens": d(tp, tp + fn), "Spec": d(tn, tn + fp_), "PPV": d(tp, tp + fp_),
            "NPV": d(tn, tn + fn), "Acc": d(tp + tn, tp + fp_ + fn + tn)}


def youden_threshold(y, p):
    ths = np.unique(np.round(np.asarray(p), 4))
    best, best_j = 0.5, -1
    for t in ths:
        r = rates(*confusion_at(y, p, t))
        j = r["Sens"] + r["Spec"] - 100
        if j > best_j:
            best, best_j = float(t), j
    return best


# ---------------------------------------------------------------- BẢNG 1: so sánh toàn diện A vs B
def comparison_table(y, probs_a, probs_b, cut=0.45):
    """probs_a / probs_b: dict {tên thuật toán: mảng xác suất trên tập kiểm định}."""
    from sklearn.metrics import brier_score_loss
    rows, texts = [], []
    for name in probs_b:
        if name not in probs_a:
            continue
        pa, pb = probs_a[name], probs_b[name]
        t = delong_test(y, pa, pb)
        a_auc, a_lo, a_hi = auc_with_ci(y, pa)
        b_auc, b_lo, b_hi = auc_with_ci(y, pb)
        ra, rb = rates(*confusion_at(y, pa, cut)), rates(*confusion_at(y, pb, cut))
        ba, bb = brier_score_loss(y, pa), brier_score_loss(y, pb)
        if math.isnan(t["p"]):
            verdict = "Không tính được"
        elif t["p"] < 0.05 and t["diff"] > 0:
            verdict = "Ferritin cải thiện có ý nghĩa"
        elif t["p"] < 0.05:
            verdict = "Mô hình B kém hơn có ý nghĩa"
        else:
            verdict = "Chưa đủ bằng chứng khác biệt"
        rows.append({
            "Thuật toán": name,
            "AUC A [95% CI]": f"{fnum(a_auc,3)} [{fnum(a_lo,3)}–{fnum(a_hi,3)}]",
            "AUC B [95% CI]": f"{fnum(b_auc,3)} [{fnum(b_lo,3)}–{fnum(b_hi,3)}]",
            "ΔAUC (B−A) [95% CI]": f"{t['diff']:+.3f} [{t['lo']:+.3f}; {t['hi']:+.3f}]".replace(".", ","),
            "p (DeLong)": fp(t["p"]),
            "Độ nhạy A → B (%)": f"{fnum(ra['Sens'])} → {fnum(rb['Sens'])}",
            "Độ đặc hiệu A → B (%)": f"{fnum(ra['Spec'])} → {fnum(rb['Spec'])}",
            "PPV A → B (%)": f"{fnum(ra['PPV'])} → {fnum(rb['PPV'])}",
            "NPV A → B (%)": f"{fnum(ra['NPV'])} → {fnum(rb['NPV'])}",
            "Brier A → B": f"{fnum(ba,3)} → {fnum(bb,3)}",
            "Kết luận": verdict,
        })
        texts.append(
            f"**{name}**: AUC {fnum(a_auc,3)} (chỉ CBC) → {fnum(b_auc,3)} (CBC + Ferritin), "
            f"ΔAUC = {t['diff']:+.3f}".replace(".", ",") + f", p = {fp(t['p'])} → {verdict.lower()}."
        )
    npos = int(np.sum(y)); n = len(y)
    texts.append(f"Lưu ý: tập kiểm định chỉ có n = {n} (trong đó {npos} ca mang gen) nên khoảng tin cậy khá rộng; "
                 "cần diễn giải thận trọng.")
    return pd.DataFrame(rows), texts


# ---------------------------------------------------------------- BẢNG 2: ROC / ngưỡng
def roc_curve_table(y, probs, grid=101):
    """Bảng TPR theo lưới FPR để vẽ nhiều đường ROC trên cùng một biểu đồ."""
    from sklearn.metrics import roc_curve
    g = np.linspace(0, 1, grid)
    out = {}
    for name, p in probs.items():
        fpr, tpr, _ = roc_curve(y, p)
        out[name] = np.interp(g, fpr, tpr)
    return pd.DataFrame(out, index=pd.Index(np.round(g, 2), name="1 − Specificity"))


def threshold_table(y, p_a, p_b, thresholds=(0.10, 0.20, 0.30, 0.40, 0.50, 0.60, 0.70, 0.80)):
    rows = []
    cuts = list(thresholds) + [("Youden A", youden_threshold(y, p_a)), ("Youden B", youden_threshold(y, p_b))]
    for c in cuts:
        label, cut_a, cut_b = (f"{c:.2f}", c, c) if not isinstance(c, tuple) else (c[0], c[1], c[1])
        ra = rates(*confusion_at(y, p_a, cut_a))
        rb = rates(*confusion_at(y, p_b, cut_b))
        rows.append({
            "Ngưỡng": label.replace(".", ",") if not isinstance(c, tuple) else f"{label} = {fnum(c[1],2)}",
            "Độ nhạy A (%)": fnum(ra["Sens"]), "Độ nhạy B (%)": fnum(rb["Sens"]),
            "Độ đặc hiệu A (%)": fnum(ra["Spec"]), "Độ đặc hiệu B (%)": fnum(rb["Spec"]),
            "PPV A (%)": fnum(ra["PPV"]), "PPV B (%)": fnum(rb["PPV"]),
            "NPV A (%)": fnum(ra["NPV"]), "NPV B (%)": fnum(rb["NPV"]),
        })
    return pd.DataFrame(rows)


def screening_point_table(y, p_a, p_b, targets=(90, 95)):
    """Ngưỡng cần để đạt độ nhạy ≥ 90/95% (ưu tiên cho sàng lọc) và độ đặc hiệu tương ứng."""
    rows = []
    for tgt in targets:
        row = {"Mục tiêu": f"Độ nhạy ≥ {tgt}%"}
        for tag, p in (("A", p_a), ("B", p_b)):
            best = None
            for t in sorted(np.unique(np.round(p, 4)), reverse=True):
                r = rates(*confusion_at(y, p, t))
                if r["Sens"] >= tgt:
                    best = (t, r)
                    break
            row[f"Ngưỡng {tag}"] = fnum(best[0], 2) if best else "không đạt"
            row[f"Độ đặc hiệu {tag} (%)"] = fnum(best[1]["Spec"]) if best else "—"
        rows.append(row)
    return pd.DataFrame(rows)


# ---------------------------------------------------------------- BẢNG 3: tái phân loại (NRI)
def reclassification_table(y, p_a, p_b, cut=0.45):
    y = np.asarray(y).astype(int)
    a = (np.asarray(p_a) >= cut).astype(int)
    b = (np.asarray(p_b) >= cut).astype(int)
    rows = []
    for lab, mask in (("Mang gen (ca dương thật)", y == 1), ("Không mang gen (ca âm thật)", y == 0)):
        up = int(((a == 0) & (b == 1) & mask).sum()); down = int(((a == 1) & (b == 0) & mask).sum())
        same = int(mask.sum()) - up - down
        rows.append({"Nhóm thực tế": lab, "Tổng": int(mask.sum()),
                     "Chuyển lên 'nguy cơ cao' khi thêm Ferritin": up,
                     "Chuyển xuống 'nguy cơ thấp'": down, "Không đổi": same})
    ev, ne = rows[0], rows[1]
    nri_e = (ev["Chuyển lên 'nguy cơ cao' khi thêm Ferritin"] - ev["Chuyển xuống 'nguy cơ thấp'"]) / max(ev["Tổng"], 1)
    nri_n = (ne["Chuyển xuống 'nguy cơ thấp'"] - ne["Chuyển lên 'nguy cơ cao' khi thêm Ferritin"]) / max(ne["Tổng"], 1)
    summary = {"NRI ca mang gen": nri_e * 100, "NRI ca không mang gen": nri_n * 100, "NRI tổng": (nri_e + nri_n) * 100}
    return pd.DataFrame(rows), summary


# ---------------------------------------------------------------- BẢNG 4: hiệu chuẩn
def calibration_table(y, p, bins=5):
    from sklearn.linear_model import LogisticRegression
    y = np.asarray(y).astype(int); p = np.asarray(p, float)
    df = pd.DataFrame({"y": y, "p": p})
    df["bin"] = pd.qcut(df["p"].rank(method="first"), bins, labels=False)
    g = df.groupby("bin").agg(n=("y", "size"), pred=("p", "mean"), obs=("y", "mean")).reset_index(drop=True)
    tbl = pd.DataFrame({
        "Nhóm xác suất (thấp → cao)": [f"Nhóm {i+1}" for i in range(len(g))],
        "n": g["n"], "Xác suất dự đoán TB (%)": (g["pred"] * 100).round(1),
        "Tỷ lệ mang gen thực tế (%)": (g["obs"] * 100).round(1),
        "Chênh lệch (điểm %)": ((g["obs"] - g["pred"]) * 100).round(1),
    })
    eps = 1e-6
    lg = np.log(np.clip(p, eps, 1 - eps) / (1 - np.clip(p, eps, 1 - eps))).reshape(-1, 1)
    try:
        m = LogisticRegression(C=1e6, max_iter=1000).fit(lg, y)
        slope, inter = float(m.coef_[0, 0]), float(m.intercept_[0])
    except Exception:
        slope = inter = float("nan")
    return tbl, slope, inter


# ---------------------------------------------------------------- BẢNG 5: Mục tiêu 1 — so sánh 2 nhóm
def feature_comparison_table(df, features, label_col="Nhãn_Mang_Gen"):
    from sklearn.metrics import roc_auc_score
    g1 = df[df[label_col] == 1]; g0 = df[df[label_col] == 0]
    rows, pvals = [], []
    for f in features:
        a, b = g1[f].dropna().values, g0[f].dropna().values
        if len(a) < 3 or len(b) < 3:
            continue
        norm = True
        for arr in (a, b):
            try:
                norm &= stats.shapiro(arr[:5000])[1] > 0.05
            except Exception:
                norm = False
        if norm:
            t = stats.ttest_ind(a, b, equal_var=False)
            p = float(t.pvalue); test = "Welch t-test"
            d1 = f"{fnum(a.mean(),2)} ± {fnum(a.std(ddof=1),2)}"; d0 = f"{fnum(b.mean(),2)} ± {fnum(b.std(ddof=1),2)}"
            sp = math.sqrt(((len(a) - 1) * a.var(ddof=1) + (len(b) - 1) * b.var(ddof=1)) / (len(a) + len(b) - 2))
            eff = (a.mean() - b.mean()) / sp if sp else float("nan"); eff_name = "Cohen d"
        else:
            u = stats.mannwhitneyu(a, b, alternative="two-sided")
            p = float(u.pvalue); test = "Mann–Whitney U"
            q = lambda x: f"{fnum(np.median(x),2)} ({fnum(np.percentile(x,25),2)}–{fnum(np.percentile(x,75),2)})"
            d1, d0 = q(a), q(b)
            eff = 2 * u.statistic / (len(a) * len(b)) - 1; eff_name = "r hạng (rank-biserial)"
        auc = roc_auc_score(np.r_[np.ones(len(a)), np.zeros(len(b))], np.r_[a, b])
        rows.append({
            "Biến": FEATURE_VN.get(f, f),
            f"Mang gen (n={len(a)})": d1, f"Không mang gen (n={len(b)})": d0,
            "Kiểm định": test, "p": p, "Cỡ hiệu ứng": f"{eff_name} = {fnum(eff,2)}",
            "AUC đơn biến": fnum(max(auc, 1 - auc), 3),
            "Xu hướng ở nhóm mang gen": "Cao hơn" if a.mean() > b.mean() else "Thấp hơn",
        })
        pvals.append(p)
    # hiệu chỉnh Holm
    order = np.argsort(pvals); m = len(pvals); adj = np.empty(m); run = 0.0
    for rank, i in enumerate(order):
        run = max(run, (m - rank) * pvals[i]); adj[i] = min(run, 1.0)
    out = pd.DataFrame(rows)
    if len(out):
        out["p (Holm)"] = [fp(x) for x in adj]
        out["p"] = [fp(x) for x in pvals]
        out["Ý nghĩa (p Holm < 0,05)"] = ["Có" if x < 0.05 else "Không" for x in adj]
    return out


# ---------------------------------------------------------------- BẢNG 6: SHAP thật
def shap_importance(model, X_eval, y_eval, features):
    """Trả về (bảng, ma trận SHAP hoặc None, phương pháp). Dùng shap.TreeExplainer; nếu không có shap
    thì dùng permutation importance (và nói rõ phương pháp)."""
    X_eval = X_eval[features]
    sv, method = None, "SHAP (TreeExplainer)"
    try:
        import shap
        vals = shap.TreeExplainer(model).shap_values(X_eval)
        if isinstance(vals, list):
            vals = vals[1]
        vals = np.asarray(vals)
        if vals.ndim == 3:
            vals = vals[:, :, 1]
        sv = vals
        imp = np.abs(sv).mean(axis=0)
    except Exception:
        from sklearn.inspection import permutation_importance
        r = permutation_importance(model, X_eval, y_eval, scoring="roc_auc", n_repeats=20, random_state=42)
        imp = np.clip(r.importances_mean, 0, None)
        method = "Permutation importance (chưa cài shap)"
    tot = imp.sum() or 1.0
    y_eval = np.asarray(y_eval)
    rows = []
    for j, f in enumerate(features):
        col = X_eval[f].values
        if sv is not None and np.std(col) > 0 and np.std(sv[:, j]) > 0:
            c = float(np.corrcoef(col, sv[:, j])[0, 1])
            direction = "Giá trị cao → tăng nguy cơ" if c > 0.15 else ("Giá trị cao → giảm nguy cơ" if c < -0.15 else "Không đơn điệu")
        else:
            c, direction = float("nan"), "—"
        rows.append({
            "Biến": FEATURE_VN.get(f, f), "_f": f, "Mean |SHAP|": round(float(imp[j]), 4),
            "Tỷ trọng (%)": round(float(imp[j] / tot * 100), 1),
            "Tương quan giá trị–SHAP": fnum(c, 2), "Hướng tác động": direction,
            "TB nhóm mang gen": fnum(float(col[y_eval == 1].mean()), 2),
            "TB nhóm không mang gen": fnum(float(col[y_eval == 0].mean()), 2),
        })
    tbl = pd.DataFrame(rows).sort_values("Mean |SHAP|", ascending=False).reset_index(drop=True)
    tbl.insert(0, "Hạng", range(1, len(tbl) + 1))
    return tbl, sv, method


def shap_compare_a_b(tbl_a, tbl_b):
    """Bảng so sánh tầm quan trọng biến giữa Mô hình A và B."""
    a = tbl_a[["Biến", "Hạng", "Tỷ trọng (%)"]].rename(columns={"Hạng": "Hạng A", "Tỷ trọng (%)": "Tỷ trọng A (%)"})
    b = tbl_b[["Biến", "Hạng", "Tỷ trọng (%)"]].rename(columns={"Hạng": "Hạng B", "Tỷ trọng (%)": "Tỷ trọng B (%)"})
    m = b.merge(a, on="Biến", how="outer")
    m["Δ tỷ trọng (B−A, điểm %)"] = (m["Tỷ trọng B (%)"] - m["Tỷ trọng A (%)"]).round(1)
    m["Δ hạng (A−B)"] = m["Hạng A"] - m["Hạng B"]
    return m.sort_values("Hạng B", na_position="last").reset_index(drop=True)


# ---------------------------------------------------------------- BẢNG 7: ca cá thể
def reference_group_stats(df, features, label_col="Nhãn_Mang_Gen"):
    ref = {}
    for f in features:
        if f in df.columns:
            ref[f] = {
                "med1": float(df.loc[df[label_col] == 1, f].median()), "med0": float(df.loc[df[label_col] == 0, f].median()),
                "iqr1": float(df.loc[df[label_col] == 1, f].quantile(.75) - df.loc[df[label_col] == 1, f].quantile(.25)) or 1.0,
                "iqr0": float(df.loc[df[label_col] == 0, f].quantile(.75) - df.loc[df[label_col] == 0, f].quantile(.25)) or 1.0,
            }
    return ref


def individual_table(ml_res, ref=None):
    """Bảng đi kèm biểu đồ thanh SHAP của 1 người: giá trị, so với 2 nhóm tham chiếu, đóng góp."""
    rows = []
    for it in ml_res["shap"]:
        f, v = it["feature"], it["value"]
        row = {
            "Biến": it["label"], "Giá trị của người này": "Khuyết" if v is None else fnum(float(v), 1),
            "Đóng góp SHAP": f"{it['shap_value']:+.3f}".replace(".", ","),
            "Tỷ trọng |SHAP| (%)": fnum(it["abs_pct"]), "Hướng": it["direction"],
        }
        if ref and f in ref and v is not None:
            r = ref[f]
            d1 = abs(v - r["med1"]) / r["iqr1"]; d0 = abs(v - r["med0"]) / r["iqr0"]
            row["Trung vị nhóm mang gen"] = fnum(r["med1"], 1)
            row["Trung vị nhóm không mang gen"] = fnum(r["med0"], 1)
            row["Gần nhóm nào hơn"] = "Mang gen" if d1 < d0 else "Không mang gen"
        rows.append(row)
    return pd.DataFrame(rows)


def individual_ab_summary(ml_res):
    """Bảng tóm tắt A vs B cho 1 người (thêm chênh lệch và phân tầng)."""
    rows = []
    has_fer = ml_res["ferritin"] is not None
    for algo in ("Logistic Regression", "Random Forest", "XGBoost"):
        pa, pb = ml_res["probs_a"][algo] * 100, ml_res["probs_b"][algo] * 100
        rows.append({"Thuật toán": algo, "Xác suất A (%)": fnum(pa), "Xác suất B (%)": fnum(pb) if has_fer else "—",
                     "ΔP (điểm %)": f"{pb - pa:+.1f}".replace(".", ",") if has_fer else "—"})
    probs = [ml_res["probs_b" if has_fer else "probs_a"][a] * 100 for a in ("Logistic Regression", "Random Forest", "XGBoost")]
    rows.append({"Thuật toán": "Trung bình 3 thuật toán", "Xác suất A (%)": fnum(np.mean([ml_res["probs_a"][a] * 100 for a in ml_res["probs_a"]])),
                 "Xác suất B (%)": fnum(np.mean(probs)) if has_fer else "—", "ΔP (điểm %)": "—"})
    rows.append({"Thuật toán": "Độ lệch giữa 3 thuật toán (max−min)", "Xác suất A (%)": fnum(max(ml_res["probs_a"].values()) * 100 - min(ml_res["probs_a"].values()) * 100),
                 "Xác suất B (%)": fnum(max(probs) - min(probs)) if has_fer else "—", "ΔP (điểm %)": "—"})
    return pd.DataFrame(rows)


# ---------------------------------------------------------------- xuất Excel
def tables_to_excel(tables: dict) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="xlsxwriter") as w:
        for name, df in tables.items():
            d = df.drop(columns=[c for c in df.columns if str(c).startswith("_")], errors="ignore")
            d.to_excel(w, sheet_name=name[:31], index=False)
            ws = w.sheets[name[:31]]
            for i, c in enumerate(d.columns):
                ws.set_column(i, i, max(14, min(40, len(str(c)) + 4)))
    return buf.getvalue()


# ---------------------------------------------------------------- RENDER (Streamlit)
def render_analysis_tables(bundle, df_res, features_cbc, features_full, cut=0.45):
    import streamlit as st

    if bundle.get("fallback_mode") or "y_test" not in bundle:
        st.info("Chưa có dữ liệu kiểm định thật (máy chủ thiếu scikit-learn hoặc chưa cập nhật hàm huấn luyện) "
                "nên không thể tính các bảng phân tích. Cài `scikit-learn`, `xgboost`, `shap` rồi chạy lại.",
                icon=":material/info:")
        return

    y = bundle["y_test"]; pa_all, pb_all = bundle["probs_test_a"], bundle["probs_test_b"]
    best = "XGBoost"
    exports = {}

    # 1. So sánh toàn diện
    st.markdown("#### 1. So sánh toàn diện Mô hình A (chỉ CBC) và Mô hình B (CBC + Ferritin)")
    cmp_df, notes = comparison_table(y, pa_all, pb_all, cut)
    st.dataframe(cmp_df, hide_index=True, use_container_width=True)
    for t in notes:
        st.markdown(f"- {t}")
    exports["1_So_sanh_A_B"] = cmp_df

    # 2. ROC + bảng ngưỡng
    st.markdown("#### 2. Đường cong ROC và bảng số liệu theo ngưỡng")
    roc_in = {f"A – {k}": v for k, v in pa_all.items()}
    roc_in.update({f"B – {k}": v for k, v in pb_all.items()})
    st.line_chart(roc_curve_table(y, roc_in), height=320)
    th = threshold_table(y, pa_all[best], pb_all[best])
    st.caption(f"Số liệu của mô hình {best}. Ngưỡng Youden = ngưỡng cân bằng tốt nhất giữa độ nhạy và độ đặc hiệu.")
    st.dataframe(th, hide_index=True, use_container_width=True)
    sp = screening_point_table(y, pa_all[best], pb_all[best])
    st.markdown("**Điểm vận hành ưu tiên sàng lọc (không bỏ sót):**")
    st.dataframe(sp, hide_index=True, use_container_width=True)
    exports["2_Nguong"] = th; exports["2b_Diem_van_hanh"] = sp

    # 3. Tái phân loại
    st.markdown(f"#### 3. Tái phân loại khi thêm Ferritin ({best}, ngưỡng {fnum(cut,2)})")
    rc, nri = reclassification_table(y, pa_all[best], pb_all[best], cut)
    st.dataframe(rc, hide_index=True, use_container_width=True)
    c1, c2, c3 = st.columns(3)
    c1.metric("NRI ca mang gen", f"{nri['NRI ca mang gen']:+.1f}%")
    c2.metric("NRI ca không mang gen", f"{nri['NRI ca không mang gen']:+.1f}%")
    c3.metric("NRI tổng", f"{nri['NRI tổng']:+.1f}%")
    exports["3_Tai_phan_loai"] = rc

    # 4. Hiệu chuẩn
    st.markdown("#### 4. Hiệu chuẩn xác suất (calibration)")
    cc1, cc2 = st.columns(2)
    for col, tag, p in ((cc1, "A (chỉ CBC)", pa_all[best]), (cc2, "B (CBC + Ferritin)", pb_all[best])):
        with col:
            ct, slope, inter = calibration_table(y, p)
            st.markdown(f"**Mô hình {tag}** — slope = {fnum(slope,2)}, intercept = {fnum(inter,2)}")
            st.dataframe(ct, hide_index=True, use_container_width=True)
            exports[f"4_Calib_{tag[0]}"] = ct
    st.caption("Slope ≈ 1 và intercept ≈ 0 là hiệu chuẩn tốt; slope < 1 gợi ý mô hình dự đoán quá cực đoan (overfit).")

    # 5. SHAP thật
    st.markdown(f"#### 5. Tầm quan trọng biến — tính thật từ mô hình {best} đã huấn luyện")
    ta, _, meth = shap_importance(bundle["models_a"][best], bundle["X_test_a"], y, features_cbc)
    tb, _, _ = shap_importance(bundle["models_b"][best], bundle["X_test_b"], y, features_full)
    st.caption(f"Phương pháp: {meth}, tính trên tập kiểm định.")
    s1, s2 = st.columns(2)
    s1.markdown("**Mô hình A**"); s1.dataframe(ta.drop(columns=["_f"]), hide_index=True, use_container_width=True)
    s2.markdown("**Mô hình B**"); s2.dataframe(tb.drop(columns=["_f"]), hide_index=True, use_container_width=True)
    sc = shap_compare_a_b(ta, tb)
    st.markdown("**So sánh thứ hạng biến giữa A và B**")
    st.dataframe(sc, hide_index=True, use_container_width=True)
    exports["5_SHAP_A"] = ta; exports["5_SHAP_B"] = tb; exports["5c_SHAP_so_sanh"] = sc

    # 6. Mục tiêu 1
    st.markdown("#### 6. Đặc điểm CBC + Ferritin theo nhóm (Mục tiêu 1)")
    ft = feature_comparison_table(df_res, features_full)
    st.dataframe(ft, hide_index=True, use_container_width=True)
    st.caption("Dữ liệu chuẩn: Shapiro–Wilk → Welch t-test, ngược lại Mann–Whitney U; p được hiệu chỉnh Holm cho nhiều so sánh.")
    exports["6_Mo_ta_2_nhom"] = ft

    st.download_button("Tải toàn bộ bảng phân tích (.xlsx)", data=tables_to_excel(exports),
                       file_name="Bang_phan_tich_THAL_SCREEN_AI.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       icon=":material/download:", use_container_width=True)


def render_individual_tables(ml_res, df_res=None, features=None):
    """Gọi ở cuối render_shap_explanation_card."""
    import streamlit as st
    ref = reference_group_stats(df_res, features) if (df_res is not None and features) else None
    st.markdown("##### :material/table_chart: Bảng số liệu đi kèm biểu đồ")
    st.markdown("**So sánh Mô hình A và B theo từng thuật toán**")
    st.dataframe(individual_ab_summary(ml_res), hide_index=True, use_container_width=True)
    st.markdown("**Đóng góp từng biến và vị trí so với hai nhóm tham chiếu**")
    st.dataframe(individual_table(ml_res, ref), hide_index=True, use_container_width=True)
    if ref is None:
        st.caption("Chưa có bộ dữ liệu nghiên cứu trong phiên nên chưa so được với trung vị hai nhóm.")
