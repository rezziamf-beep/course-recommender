import json
import joblib
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from sklearn.model_selection import train_test_split, GridSearchCV, StratifiedKFold
from sklearn.compose import ColumnTransformer
from sklearn.preprocessing import OneHotEncoder, StandardScaler
from sklearn.pipeline import Pipeline
from sklearn.ensemble import RandomForestClassifier
from sklearn.tree import DecisionTreeClassifier
from sklearn.linear_model import LogisticRegression
from sklearn.dummy import DummyClassifier
from sklearn.metrics import accuracy_score, f1_score, classification_report, confusion_matrix, ConfusionMatrixDisplay
from recommender import NUM, CAT, FEATURES

TARGET = "program_group"

# 1. Load and clean ---------------------------------------------------------
df = pd.read_csv("survey_data.csv")
n0 = len(df)
df = df.drop_duplicates().dropna(subset=FEATURES + [TARGET])
df = df[df["gwa"].between(60, 100) & df[["math_grade", "science_grade", "english_grade"]].apply(lambda c: c.between(60, 100)).all(axis=1)]
df = df[df[[c for c in NUM if c.startswith("riasec")]].apply(lambda c: c.between(1, 5)).all(axis=1)]
print(f"Rows: {n0} -> {len(df)} after cleaning")
print(df[TARGET].value_counts(), "\n")

# 2. Features/target; stratified 80/20 split BEFORE fitting any encoder -----
X, y = df[FEATURES], df[TARGET]
X_train, X_test, y_train, y_test = train_test_split(X, y, test_size=0.2, stratify=y, random_state=42)

def prep(scale):
    num = StandardScaler() if scale else "passthrough"
    return ColumnTransformer([("cat", OneHotEncoder(handle_unknown="ignore"), CAT), ("num", num, NUM)])

cv = StratifiedKFold(n_splits=5, shuffle=True, random_state=42)

# 3. Models: baselines + Random Forest (tuned on the training set only) ------
models = {}
models["Majority class"] = Pipeline([("prep", prep(False)), ("m", DummyClassifier(strategy="most_frequent"))]).fit(X_train, y_train)

dt = GridSearchCV(Pipeline([("prep", prep(False)), ("m", DecisionTreeClassifier(class_weight="balanced", random_state=42))]),
                  {"m__max_depth": [3, 5, 8, None], "m__min_samples_leaf": [1, 3, 5]}, cv=cv, scoring="f1_macro").fit(X_train, y_train)
models["Decision Tree"] = dt.best_estimator_

lr = GridSearchCV(Pipeline([("prep", prep(True)), ("m", LogisticRegression(max_iter=3000, class_weight="balanced"))]),
                  {"m__C": [0.1, 1, 10]}, cv=cv, scoring="f1_macro").fit(X_train, y_train)
models["Logistic Regression"] = lr.best_estimator_

rf = GridSearchCV(Pipeline([("prep", prep(False)), ("m", RandomForestClassifier(class_weight="balanced", random_state=42))]),
                  {"m__n_estimators": [100, 200, 300], "m__max_depth": [None, 8, 12], "m__min_samples_leaf": [1, 2, 4]},
                  cv=cv, scoring="f1_macro").fit(X_train, y_train)
models["Random Forest"] = rf.best_estimator_
print("Random Forest best settings:", rf.best_params_)
print(f"Random Forest 5-fold CV macro F1 (training set): {rf.best_score_:.3f}\n")

# 4. Evaluate on the held-out test set ---------------------------------------
def top3(model, X, y):
    proba = model.predict_proba(X)
    idx = np.argsort(-proba, axis=1)[:, :3]
    return float(np.mean([yt in model.classes_[i] for yt, i in zip(y, idx)]))

rows = []
for name, m in models.items():
    p = m.predict(X_test)
    rows.append({"Model": name, "Accuracy": accuracy_score(y_test, p),
                 "Macro F1": f1_score(y_test, p, average="macro", zero_division=0), "Top-3 accuracy": top3(m, X_test, y_test)})
res = pd.DataFrame(rows).round(3)
print(res.to_string(index=False), "\n")

best = models["Random Forest"]
pred = best.predict(X_test)
print(classification_report(y_test, pred, zero_division=0))

# 5. Charts ------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9, 8))
ConfusionMatrixDisplay(confusion_matrix(y_test, pred, labels=best.classes_), display_labels=best.classes_).plot(ax=ax, xticks_rotation=60, colorbar=False, cmap="Greens")
plt.tight_layout(); plt.savefig("confusion_matrix.png", dpi=150); plt.close()

names = best.named_steps["prep"].get_feature_names_out()
imps = best.named_steps["m"].feature_importances_
agg = {}
for n, v in zip(names, imps):
    key = "shs_strand" if n.startswith("cat__shs_strand") else n.split("__", 1)[1]
    agg[key] = agg.get(key, 0) + float(v)
with open("feature_importance.json", "w") as f:
    json.dump(agg, f)
order = sorted(agg, key=agg.get)
plt.figure(figsize=(7, 5)); plt.barh(order, [agg[k] for k in order], color="#9C6439")
plt.title("Random Forest feature importance"); plt.tight_layout(); plt.savefig("feature_importance.png", dpi=150); plt.close()

# 6. Save ------------------------------------------------------------------
joblib.dump(best, "course_model.joblib")
res.to_csv("model_comparison.csv", index=False)
print("Saved course_model.joblib, feature_importance.json, model_comparison.csv, and charts")
