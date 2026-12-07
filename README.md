# 👁️ Nutri Eye — AI-Powered Retinal Health Analysis

> **Nutri Eye** is a deep-learning platform that analyzes retinal fundus images to detect early signs of systemic health conditions, returning instant diagnostic feedback with confidence scoring and clinical recommendations.

---

## 📋 Table of Contents

- [Overview](#overview)
- [Features](#features)
- [Tech Stack](#tech-stack)
- [Project Structure](#project-structure)
- [Getting Started](#getting-started)
  - [Prerequisites](#prerequisites)
  - [Installation](#installation)
  - [Environment Variables](#environment-variables)
  - [Running Locally](#running-locally)
  - [Production Deployment](#production-deployment)
- [API Reference](#api-reference)
- [Detectable Conditions](#detectable-conditions)
- [Blockchain Integration](#blockchain-integration)
- [Contributing](#contributing)
- [License](#license)

---

## 🚀 Overview

Nutri Eye uses a custom-trained **Convolutional Neural Network (CNN)** built with TensorFlow / Keras to identify biomarkers in retinal fundus scans. The system:

- Validates uploaded images before performing inference
- Returns the **top-2 most likely diagnoses** along with confidence scores
- Applies a three-tier confidence thresholding strategy to avoid overconfident or misleading results
- Serves both a browser-based UI and a REST API for programmatic access
- Ships with optional **blockchain infrastructure** (Polygon / Ethereum) for tamper-proof medical record logging

---

## ✨ Features

| Feature | Description |
|---|---|
| **Multi-class classification** | Detects 5 retinal conditions: ACRIMA, Cataract, Diabetic Retinopathy, Glaucoma, Normal |
| **Confidence thresholding** | Rejects unclear images (< 40 %), flags uncertain predictions (40–55 %), and highlights high-risk results (> 75 %) |
| **Top-2 predictions** | Always returns the two most probable diagnoses with their scores |
| **Clinical guidance** | Dynamic advice tailored to the confidence level of each prediction |
| **RESTful API** | Simple `POST /predict` endpoint for integration with external tools |
| **Browser UI** | Single-page interface for drag-and-drop image upload and instant results |
| **Blockchain-ready** | Infrastructure for immutable medical record storage on the Polygon network |

---

## 🛠️ Tech Stack

| Layer | Technology |
|---|---|
| **Language** | Python 3.7+ |
| **Web Framework** | Flask |
| **Deep Learning** | TensorFlow / Keras |
| **Image Processing** | Pillow (PIL), NumPy |
| **Production Server** | Gunicorn |
| **Blockchain** | Web3.py (Polygon / Ethereum) |
| **Model Format** | HDF5 (`.h5`) |
| **Deployment** | Render |

---

## 📂 Project Structure

```
nutri-eye/
├── web_api.py              # Flask REST API — prediction logic & routing
├── blockchain_config.py    # Polygon / Web3 blockchain integration config
├── requirements.txt        # Python dependencies
├── models/
│   ├── retina_model.h5     # Pre-trained Keras CNN model (~13 MB)
│   ├── config.json         # Full model architecture definition
│   ├── labels.json         # Class-label mapping used during inference
│   └── BlockRecord.java    # Java data model for blockchain record storage
├── templates/
│   └── index.html          # Single-page browser UI
└── LICENSE
```

---

## 🏁 Getting Started

### Prerequisites

- Python **3.7** or later
- `pip` package manager
- At least **2 GB of free RAM** (TensorFlow requirement)
- *(Optional)* A CUDA-compatible GPU for faster inference

### Installation

```bash
# 1. Clone the repository
git clone https://github.com/nandanary4n/nutri-eye.git
cd nutri-eye

# 2. (Recommended) Create and activate a virtual environment
python -m venv venv
source venv/bin/activate        # macOS / Linux
# venv\Scripts\activate         # Windows

# 3. Install Python dependencies
pip install -r requirements.txt
```

### Environment Variables

Create a `.env` file in the project root (or export these variables in your shell) **only if you need the blockchain features**:

```env
# Polygon Amoy RPC URL (e.g. from Alchemy or Infura)
POLYGON_RPC_URL=your_polygon_amoy_rpc_endpoint

# Ethereum private key of the wallet that will sign transactions
PRIVATE_KEY=your_ethereum_private_key

# Address of the deployed smart contract
CONTRACT_ADDRESS=your_deployed_contract_address
```

> ⚠️ **Never commit your private key to version control.**

The core prediction API works without any environment variables.

### Running Locally

```bash
python web_api.py
```

The development server starts at **http://localhost:5000**.  
Open the URL in your browser, upload a retinal fundus image, and receive an instant diagnosis.

### Production Deployment

Use **Gunicorn** as the WSGI server:

```bash
gunicorn -w 4 -b 0.0.0.0:5000 web_api:app
```

On platforms like **Render**, set the following:

| Setting | Value |
|---|---|
| **Build Command** | `pip install -r requirements.txt` |
| **Start Command** | `gunicorn -w 4 -b 0.0.0.0:$PORT web_api:app` |

---

## 📡 API Reference

### `GET /`

Returns the browser UI.

| | |
|---|---|
| **Response** | `text/html` — single-page upload interface |

---

### `POST /predict`

Analyzes a retinal image and returns a diagnosis.

**Request**

| Field | Type | Description |
|---|---|---|
| `file` | `multipart/form-data` | Retinal fundus image (JPEG / PNG) |

**Successful response — high confidence**

```json
{
  "prediction": "DIABETIC_RETINOPATHY",
  "confidence": 87.5,
  "top_2_predictions": [
    { "label": "DIABETIC_RETINOPATHY", "confidence": 87.5 },
    { "label": "GLAUCOMA",             "confidence":  9.3 }
  ],
  "advice": "High confidence prediction. Immediate consultation with an ophthalmologist is recommended. Support eye health with a balanced diet and proper nutrition."
}
```

**Uncertain prediction (40 – 55 % confidence)**

```json
{
  "prediction": "UNCERTAIN",
  "confidence": 52.3,
  "top_2_predictions": [ "..." ],
  "advice": "The system is not confident. Please consult an ophthalmologist."
}
```

**Invalid / unclear image (< 40 % confidence)**

```json
{
  "error": "Invalid image detected. Please upload a clear retinal fundus image."
}
```

**No file provided**

```json
{
  "error": "No image uploaded"
}
```

---

## 🔬 Detectable Conditions

| Label | Condition |
|---|---|
| `ACRIMA` | Glaucoma (ACRIMA dataset label — a public fundus image benchmark) |
| `CATARACT` | Cataract |
| `DIABETIC_RETINOPATHY` | Diabetic Retinopathy |
| `GLAUCOMA` | Glaucoma |
| `NORMAL` | Healthy retina — no pathology detected |

### Confidence Thresholds

| Range | Outcome |
|---|---|
| < 40 % | Image rejected as invalid or unclear |
| 40 – 55 % | Prediction returned as `UNCERTAIN` |
| 55 – 75 % | Moderate-confidence result with cautionary advice |
| > 75 % | High-confidence result with urgent clinical guidance |

---

## ⛓️ Blockchain Integration

The project includes infrastructure (`blockchain_config.py`, `models/BlockRecord.java`) for logging diagnostic results as immutable records on the **Polygon Amoy** testnet. This feature is **not yet active** in the API but can be enabled by:

1. Deploying a smart contract on Polygon
2. Providing the required environment variables (`POLYGON_RPC_URL`, `PRIVATE_KEY`, `CONTRACT_ADDRESS`)
3. Calling `blockchain_config.py` functions after a successful prediction

---

## 🤝 Contributing

Contributions are welcome! To contribute:

1. Fork the repository
2. Create a feature branch: `git checkout -b feature/your-feature`
3. Commit your changes: `git commit -m "Add your feature"`
4. Push to your fork: `git push origin feature/your-feature`
5. Open a Pull Request

Please ensure your code follows the existing style and includes appropriate documentation.

---

## 📄 License

This project is licensed under the **MIT License** — see the [LICENSE](LICENSE) file for details.
