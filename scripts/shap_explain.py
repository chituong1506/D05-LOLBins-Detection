"""shap_explain.py - SHAP cho Lop 2 (RandomForest). Chay trong thu muc scripts.
Cai: pip install shap matplotlib
Chay: python shap_explain.py   -> shap_summary.png, shap_bar.png, shap_values_test.csv"""
import numpy as np, pandas as pd, shap
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
from sklearn.ensemble import RandomForestClassifier
import train as T

df = pd.read_csv("dataset.csv"); df["y"] = (df["label"] != "benign").astype(int)
tr_idx, te_idx, _ = T.group_split(df, 0.3, 42)          # cung split voi train.py
tr, te = df.loc[tr_idx], df.loc[te_idx]
Xtr = T.build_feature_matrix(tr)
Xte = T.build_feature_matrix(te, train_columns=Xtr.columns).astype(float)
clf = RandomForestClassifier(n_estimators=200, class_weight="balanced", random_state=42).fit(Xtr, tr["y"])

sv = shap.TreeExplainer(clf).shap_values(Xte)
# Tuy phien ban shap: list [lop0, lop1] hoac mang (n, features, 2) -> lay lop 1 = malicious
sv = sv[1] if isinstance(sv, list) else (sv[:, :, 1] if sv.ndim == 3 else sv)

shap.summary_plot(sv, Xte, show=False, max_display=12); plt.tight_layout()
plt.savefig("shap_summary.png", dpi=200); plt.close()
shap.summary_plot(sv, Xte, plot_type="bar", show=False, max_display=12); plt.tight_layout()
plt.savefig("shap_bar.png", dpi=200); plt.close()

# Gia tri SHAP trung binh theo scenario (de viet nhan xet trong bao cao)
out = pd.DataFrame(sv, columns=Xte.columns, index=te.index); out["scenario_id"] = te["scenario_id"]
out.groupby("scenario_id").mean().round(3).T.to_csv("shap_values_test.csv")
print(out.groupby("scenario_id").mean().round(3).T.sort_values(by=list(out["scenario_id"].unique())[0], key=abs, ascending=False).head(8))
