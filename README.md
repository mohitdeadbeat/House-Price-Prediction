# 🏠 House Price Predictor
### BharatCares Internship Project

**Student:** Dohare Mohit  
**Enrolment:** 2402031800048  
**Topic:** ML: House Price Prediction System

---

## 📁 Project Structure

```
house-price-predictor/
├── app.py                              # Streamlit dashboard (5 tabs)
├── house_price_data.xlsx               # Synthetic dataset (1,000 records)
├── generate_data.py                    # Script to regenerate the dataset
├── requirements.txt                    # Python dependencies
├── House_Price_Project_Brief_Dashboard.docx   # Project brief document
└── README.md                           # This file
```

---

## ⚙️ Setup Instructions

### 1. Prerequisites
- Python 3.9 or higher
- pip package manager

### 2. Create a Virtual Environment (recommended)

```bash
python -m venv venv
# Windows
venv\Scripts\activate
# macOS / Linux
source venv/bin/activate
```

### 3. Install Dependencies

```bash
pip install -r requirements.txt
```

### 4. Generate the Dataset

The dataset (`house_price_data.xlsx`) is already included. If you need to regenerate it:

```bash
python generate_data.py
```

---

## 🚀 Run the App

```bash
streamlit run app.py
```

The app will open automatically at **http://localhost:8501** in your browser.

---

## 📊 Dashboard Tabs

| Tab | Description |
|-----|-------------|
| 📊 Dashboard Overview | KPI cards, price distribution histogram, avg price by location |
| 🗂️ Dataset Explorer | Interactive filterable table, descriptive stats, missing values |
| 📈 Data Visualisation | Area vs Price scatter (OLS), box plot by location, correlation heatmap |
| 🤖 ML Models | Random Forest vs Linear Regression — MAE, RMSE, R² + scatter plots |
| 🔮 Predict Price | Interactive form → instant predicted price + interpretation |

---

## 📦 Dataset Details

| Column | Type | Description |
|--------|------|-------------|
| house_id | string | Unique identifier (H0001–H1000) |
| area_sqft | int | Property area in square feet |
| bedrooms | int | Number of bedrooms (1–5) |
| bathrooms | int | Number of bathrooms (1–5) |
| location | string | City (8 Indian cities) |
| age_years | int | Property age in years |
| parking | int | Parking spaces (0–2) |
| furnishing | string | Unfurnished / Semi-Furnished / Fully-Furnished |
| price | int | House price in INR |

---

## 🤖 ML Models Used

- **Random Forest Regressor** — ensemble of 120 decision trees (primary model)
- **Linear Regression** — baseline linear model

Both models are trained on 80% of the data and evaluated on the remaining 20%.

---

## 🛠️ Tech Stack

- **Streamlit** — interactive web dashboard
- **Pandas / NumPy** — data manipulation
- **Scikit-learn** — machine learning models
- **Plotly** — interactive charts
- **OpenPyXL** — Excel file handling
- **Statsmodels** — OLS trendline in scatter plot

---

## 📄 License

This project is developed as part of the BharatCares Internship Programme.
