from flask import Flask, request, jsonify, render_template
import tensorflow as tf
import numpy as np
from PIL import Image
import json
import os
import io

# =====================================
# Flask App
# =====================================
app = Flask(__name__)

# =====================================
# Base directory
# =====================================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# =====================================
# Confidence thresholds (FINAL)
# =====================================
INVALID_IMAGE_THRESHOLD = 40.0
LOW_CONFIDENCE_THRESHOLD = 55.0
HIGH_CONFIDENCE_THRESHOLD = 75.0

# =====================================
# Load class names
# =====================================
LABELS_PATH = os.path.join(BASE_DIR, "models", "labels.json")

with open(LABELS_PATH, "r") as f:
    class_names = json.load(f)["labels"]

# =====================================
# Load TensorFlow model
# =====================================
MODEL_PATH = os.path.join(BASE_DIR, "models", "retina_model.h5")

model = None

def load_model_once():
    global model
    if model is None:
        model = tf.keras.models.load_model(MODEL_PATH)
    return model

# =====================================
# Home route
# =====================================
@app.route("/")
def home():
    return render_template("index.html")

# =====================================
# Prediction API
# =====================================
@app.route("/predict", methods=["POST"])
def predict():
    if "file" not in request.files:
        return jsonify({"error": "No image uploaded"})

    file = request.files["file"]

    # -----------------------------
    # Image preprocessing
    # -----------------------------
    img = Image.open(io.BytesIO(file.read())).convert("RGB")
    img = img.resize((224, 224))

    img_array = np.array(img) / 255.0
    img_array = np.expand_dims(img_array, axis=0)

    # -----------------------------
    # Prediction
    # -----------------------------
    model = load_model_once()
    prediction = model.predict(img_array)

    class_index = int(np.argmax(prediction))
    confidence = float(np.max(prediction)) * 100

    # -----------------------------
    # Top-2 predictions
    # -----------------------------
    top2_indices = np.argsort(prediction[0])[-2:][::-1]

    top2_predictions = [
        {
            "label": class_names[i],
            "confidence": round(float(prediction[0][i]) * 100, 2)
        }
        for i in top2_indices
    ]

    # -----------------------------
    # Reject invalid images
    # -----------------------------
    if confidence < INVALID_IMAGE_THRESHOLD:
        return jsonify({
            "error": "Invalid image detected. Please upload a clear retinal fundus image."
        })

    # -----------------------------
    # Uncertain prediction
    # -----------------------------
    if confidence < LOW_CONFIDENCE_THRESHOLD:
        return jsonify({
            "prediction": "UNCERTAIN",
            "confidence": round(confidence, 2),
            "top_2_predictions": top2_predictions,
            "advice": "The system is not confident. Please consult an ophthalmologist."
        })

    # -----------------------------
    # Valid prediction
    # -----------------------------
    response = {
        "prediction": class_names[class_index],
        "confidence": round(confidence, 2),
        "top_2_predictions": top2_predictions
    }

    if confidence < HIGH_CONFIDENCE_THRESHOLD:
        response["advice"] = (
            "Moderate risk detected. Consult a doctor. "
            "Maintain a healthy diet rich in fruits, vegetables, and omega-3 fatty acids."
        )
    else:
        response["advice"] = (
            "High confidence prediction. Immediate consultation with an ophthalmologist is recommended. "
            "Support eye health with a balanced diet and proper nutrition."
        )

    return jsonify(response)

# =====================================
# Run locally
# =====================================
if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)
