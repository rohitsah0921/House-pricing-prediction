from flask import Flask, request, jsonify
import numpy as np
import pandas as pd
from sklearn.model_selection import train_test_split
from sklearn.pipeline import Pipeline
from sklearn.compose import ColumnTransformer
from sklearn.preprocessing import StandardScaler, OneHotEncoder
from sklearn.impute import SimpleImputer
from sklearn.ensemble import HistGradientBoostingRegressor
import os

app = Flask(__name__)

@app.after_request
def add_cors(response):
    response.headers["Access-Control-Allow-Origin"] = "*"
    response.headers["Access-Control-Allow-Headers"] = "Content-Type"
    response.headers["Access-Control-Allow-Methods"] = "GET, POST, OPTIONS"
    return response

model = None

def train_model():
    global model
    csv_path = os.path.join(os.path.dirname(__file__), "housing.csv")
    df = pd.read_csv(csv_path)
    TARGET_COL = "median_house_value"
    X = df.drop(columns=[TARGET_COL])
    y = df[TARGET_COL]
    num_features = ["longitude", "latitude", "housing_median_age",
                    "total_rooms", "total_bedrooms", "population",
                    "households", "median_income"]
    cat_features = ["ocean_proximity"]
    num_pipeline = Pipeline([
        ("imputer", SimpleImputer(strategy="median")),
        ("scaler", StandardScaler())
    ])
    cat_pipeline = Pipeline([
        ("encoder", OneHotEncoder(handle_unknown="ignore"))
    ])
    preprocessor = ColumnTransformer([
        ("num", num_pipeline, num_features),
        ("cat", cat_pipeline, cat_features)
    ])
    model = Pipeline([
        ("preprocessor", preprocessor),
        ("regressor", HistGradientBoostingRegressor(
            max_iter=300, learning_rate=0.05,
            max_depth=6, random_state=42
        ))
    ])
    X_train, _, y_train, _ = train_test_split(X, y, test_size=0.2, random_state=42)
    model.fit(X_train, y_train)
    print("Model trained successfully!")

@app.route("/predict", methods=["POST", "OPTIONS"])
def predict():
    if request.method == "OPTIONS":
        return "", 204
    try:
        data = request.get_json()
        input_df = pd.DataFrame([{
            "longitude": float(data["longitude"]),
            "latitude": float(data["latitude"]),
            "housing_median_age": float(data["housing_median_age"]),
            "total_rooms": float(data["total_rooms"]),
            "total_bedrooms": float(data["total_bedrooms"]) if data.get("total_bedrooms") else np.nan,
            "population": float(data["population"]),
            "households": float(data["households"]),
            "median_income": float(data["median_income"]),
            "ocean_proximity": str(data["ocean_proximity"])
        }])
        prediction = float(model.predict(input_df)[0])
        return jsonify({"prediction": round(prediction, 2), "status": "success"})
    except Exception as e:
        return jsonify({"error": str(e), "status": "error"}), 400

@app.route("/health", methods=["GET"])
def health():
    return jsonify({"status": "ok", "model_loaded": model is not None})

if __name__ == "__main__":
    train_model()
    app.run(debug=True, port=5000)
