import pandas as pd
from sklearn.ensemble import RandomForestClassifier
from sklearn.neighbors import KNeighborsClassifier
from sklearn.preprocessing import StandardScaler
from sklearn.pipeline import Pipeline
from sklearn.model_selection import train_test_split
from sklearn.metrics import classification_report, accuracy_score
import joblib
import os

# ── Excel file (supports both naming conventions) ───────────────────
for candidate in ["Data Sheet.xlsx", "Data_Sheet.xlsx"]:
    if os.path.exists(candidate):
        EXCEL_FILE = candidate
        break
else:
    raise FileNotFoundError("Could not find 'Data Sheet.xlsx' or 'Data_Sheet.xlsx'. "
                            "Place it in the same directory as this script.")

# ── Arduino CSV → Excel column layout (0-based iloc positions) ──────
#   col 0  = LED Number  (sparse, ffill)
#   col 1  = L_10 (mW/cm²)
#   col 2  = L_30 (mW/cm²)
#   col 3  = Slope
#   col 4  = Linearity
#   col 5  = Wavelength (Peak Lambda)
#   col 6  = Red (%)
#   col 7  = Green (%)
#   col 8  = Blue (%)
#   col 9  = Vf (V)
#   col 10 = rel_PCE (%)
#   col 11 = rel_EQE (%)
FEATURE_COLS  = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11]
FEATURE_NAMES = ['L10', 'L30', 'Slope', 'Linearity', 'Peak_Lambda',
                 'Red_pct', 'Green_pct', 'Blue_pct', 'Vf',
                 'rel_PCE', 'rel_EQE']

# ── Sheet name → class label mapping ────────────────────────────────
SHEET_MAPPING = {
    "Red Premium":   "Red Premium",
    "Red Standard":  "Red Standard",
    "Red Cheap":     "Red Cheap",
    "Blue Premium":  "Blue Premium",
    "Blue Standard": "Blue Standard",
    "Blue Cheap":    "Blue Cheap",
    "Green Premium": "Green Premium",
    "Green Standard":"Green Standard",
    "Green Cheap":   "Green Cheap",
}

all_data = []
print(f"Loading data from '{EXCEL_FILE}' ...\n")

for sheet_name, label in SHEET_MAPPING.items():
    try:
        df = pd.read_excel(EXCEL_FILE, sheet_name=sheet_name, header=None)
        df.iloc[:, 0] = df.iloc[:, 0].ffill()

        features = df.iloc[:, FEATURE_COLS].copy()
        features.columns = FEATURE_NAMES
        features = features.apply(pd.to_numeric, errors='coerce').dropna()
        features['Category'] = label
        all_data.append(features)
        print(f"  [{sheet_name}]  {len(features)} samples loaded.")

    except Exception as e:
        print(f"  WARNING: Could not process sheet '{sheet_name}'. Error: {e}")

# ── Also load any extra sheets added via the app (new LED classes) ──
xl = pd.ExcelFile(EXCEL_FILE)
extra_sheets = [s for s in xl.sheet_names if s not in SHEET_MAPPING]
for sheet_name in extra_sheets:
    try:
        df = pd.read_excel(EXCEL_FILE, sheet_name=sheet_name, header=None)
        df.iloc[:, 0] = df.iloc[:, 0].ffill()
        features = df.iloc[:, FEATURE_COLS].copy()
        features.columns = FEATURE_NAMES
        features = features.apply(pd.to_numeric, errors='coerce').dropna()
        features['Category'] = sheet_name
        all_data.append(features)
        print(f"  [{sheet_name}]  {len(features)} samples loaded.  (extra class)")
    except Exception as e:
        print(f"  WARNING: Could not process sheet '{sheet_name}'. Error: {e}")

if not all_data:
    raise RuntimeError("No valid data found. Check your Excel file structure.")

dataset = pd.concat(all_data, ignore_index=True)
print(f"\nTotal samples : {len(dataset)}")
print(f"Classes       : {sorted(dataset['Category'].unique())}")
print(f"\nClass distribution:\n{dataset['Category'].value_counts()}\n")

X = dataset[FEATURE_NAMES]
y = dataset['Category']

X_train, X_test, y_train, y_test = train_test_split(
    X, y, test_size=0.2, random_state=42, stratify=y
)

model_rf = RandomForestClassifier(
    n_estimators=200,
    min_samples_leaf=2,
    random_state=42,
    n_jobs=-1,
)
model_rf.fit(X_train, y_train)

# KNN — wrapped in a Pipeline with StandardScaler so scaling is automatic
model_knn = Pipeline([
    ("scaler", StandardScaler()),
    ("knn",    KNeighborsClassifier(n_neighbors=7, n_jobs=-1)),
])
model_knn.fit(X_train, y_train)

# ── Results ──────────────────────────────────────────────────────────
for name, model in [("Random Forest", model_rf), ("KNN (k=7)", model_knn)]:
    y_pred = model.predict(X_test)
    print(f"{'='*52}")
    print(f"  {name}")
    print(f"{'='*52}")
    print(f"Test Accuracy : {accuracy_score(y_test, y_pred) * 100:.2f}%\n")
    print(classification_report(y_test, y_pred))

# ── Feature importances (RF only) ────────────────────────────────────
importance = pd.Series(model_rf.feature_importances_, index=FEATURE_NAMES).sort_values(ascending=False)
print("Random Forest feature importances:")
for feat, imp in importance.items():
    print(f"  {feat:<14} {imp:.4f}")

# ── Save both models ─────────────────────────────────────────────────
joblib.dump(model_rf,  "led_rf_model.pkl")
joblib.dump(model_knn, "led_knn_model.pkl")
print("\nModels saved: 'led_rf_model.pkl'  'led_knn_model.pkl'")