"""ablation.py - Ablation cho 3 lop. Chay trong thu muc scripts (can dataset.csv,
rule_predictions.csv, chain_predictions.csv, train.py). Khong can chay lai detector."""
import pandas as pd
from sklearn.ensemble import RandomForestClassifier
import train as T

def metrics(y, p):
    tp=int(((y==1)&(p==1)).sum()); fp=int(((y==0)&(p==1)).sum())
    fn=int(((y==1)&(p==0)).sum()); tn=int(((y==0)&(p==0)).sum())
    pr=tp/(tp+fp) if tp+fp else 0; rc=tp/(tp+fn) if tp+fn else 0
    f1=2*pr*rc/(pr+rc) if pr+rc else 0; fpr=fp/(fp+tn) if fp+tn else 0
    return dict(TP=tp,FP=fp,FN=fn,TN=tn,P=round(pr,3),R=round(rc,3),F1=round(f1,3),FPR=round(fpr,3))

# ---------- A. Ablation tin hieu Lop 1 va Lop 3 (bo tung ly do, khong chay lai detector) ----------
def signal_ablation(df, reason_col, keywords, name):
    y=(df["label"]!="benign").astype(int)
    reasons=df[reason_col].fillna("").astype(str)
    rows=[("day du", (reasons!="").astype(int))]
    for k in keywords:
        kept=reasons.apply(lambda s: any(p.strip() and k not in p for p in s.split(";")))
        rows.append((f"bo '{k}'", kept.astype(int)))
    for k in keywords:  # chi giu mot tin hieu
        only=reasons.apply(lambda s: any(k in p for p in s.split(";")))
        rows.append((f"chi '{k}'", only.astype(int)))
    out=pd.DataFrame([dict(cau_hinh=n, **metrics(y,p)) for n,p in rows])
    print(f"\n=== Ablation {name} ===\n", out.to_string(index=False))
    return out

rule=pd.read_csv("rule_predictions.csv")
signal_ablation(rule,"rule_reason",
    ["urlcache","đổi tên","parent bất thường","decode","có URL","Program Files","case bất thường","powershell kèm URL"],"Lop 1")
chain=pd.read_csv("chain_predictions.csv")
signal_ablation(chain,"chain_reason",
    ["chuỗi 2 tầng","kết nối mạng","ghi file","tiến trình con"],"Lop 3")

# ---------- B. Ablation nhom dac trung Lop 2 (cung split theo scenario_id nhu train.py) ----------
df=pd.read_csv("dataset.csv"); df["y"]=(df["label"]!="benign").astype(int)
tr_idx,te_idx,_=T.group_split(df,0.3,42)
tr,te=df.loc[tr_idx],df.loc[te_idx]
GROUPS={
 "URL":["cmdline_has_url","cmdline_has_urlcache"],
 "do dai lenh":["cmdline_length","parent_cmdline_length"],
 "duong dan/dich":["cmdline_target_in_userwritable","path_is_system32","path_is_programfiles","path_is_userwritable","current_dir_is_lab_or_user"],
 "parent":["parent_is_standard","parent_name"],
 "doi ten/binary":["is_renamed","original_filename"],
 "tham so con":["cmdline_has_decode","cmdline_has_encode","cmdline_has_hashfile","cmdline_has_store"],
}
def run(drop_cols):
    Xtr=T.build_feature_matrix(tr); Xte=T.build_feature_matrix(te,train_columns=Xtr.columns)
    keep=[c for c in Xtr.columns if not any(c==d or c.startswith(d+"_") for d in drop_cols)]
    clf=RandomForestClassifier(n_estimators=200,class_weight="balanced",random_state=42).fit(Xtr[keep],tr["y"])
    return metrics(te["y"],pd.Series(clf.predict(Xte[keep]),index=te.index))
rows=[("day du",run([]))]
for g,cols in GROUPS.items(): rows.append((f"bo nhom {g}",run(cols)))
print("\n=== Ablation dac trung Lop 2 (test = scenario chua thay) ===\n",
      pd.DataFrame([dict(cau_hinh=n,**m) for n,m in rows]).to_string(index=False))
