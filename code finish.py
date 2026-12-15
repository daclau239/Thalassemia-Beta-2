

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
    ths = np.unique(np.asarray(p))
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


def threshold_table(y, p_a, p_b, thresholds=(0.10, 0.20, 0.30, 0.40, 0.45, 0.50, 0.60, 0.70, 0.80)):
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
            for t in sorted(np.unique(p), reverse=True):
                r = rates(*confusion_at(y, p, t))
                if r["Sens"] >= tgt:
                    best = (t, r)
                    break
