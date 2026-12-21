"""
House Price Prediction System
BharatCares Internship Project
Student: Dohare Mohit | Enrolment: 2402031800048
"""

import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
from sklearn.ensemble import RandomForestRegressor
from sklearn.linear_model import LinearRegression
from sklearn.model_selection import train_test_split
from sklearn.preprocessing import LabelEncoder
from sklearn.metrics import mean_absolute_error, mean_squared_error, r2_score
import warnings

warnings.filterwarnings("ignore")

# ── Page config ──────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="House Price Predictor",
    page_icon="🏠",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── Sidebar ───────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("## 🏠 House Price Predictor")
    st.markdown("**BharatCares Internship Project**")
    st.markdown("---")
    st.markdown("**Student:** Dohare Mohit")
    st.markdown("**Enrolment:** 2402031800048")
    st.markdown("---")
    st.markdown("#### Navigation")
    st.caption("Use the tabs above to navigate between sections.")
    st.markdown("---")
    st.caption("© 2024 BharatCares Internship")

# ── Header ────────────────────────────────────────────────────────────────────
st.markdown("# 🏠 House Price Predictor")
st.markdown("##### BharatCares Internship Project")
st.markdown("---")

# ── Load Data ─────────────────────────────────────────────────────────────────
@st.cache_data
def load_data():
    try:
        df = pd.read_excel("house_price_data.xlsx")
    except FileNotFoundError:
        st.error("⚠️ house_price_data.xlsx not found. Run generate_data.py first.")
        st.stop()
    return df

df = load_data()

# ── Feature engineering / encoding ───────────────────────────────────────────
@st.cache_data
def prepare_features(df: pd.DataFrame):
    df2 = df.copy()
    le_loc = LabelEncoder()
    le_fur = LabelEncoder()
    df2["location_enc"] = le_loc.fit_transform(df2["location"])
    df2["furnishing_enc"] = le_fur.fit_transform(df2["furnishing"])
    features = ["area_sqft", "bedrooms", "bathrooms", "location_enc",
                "age_years", "parking", "furnishing_enc"]
    X = df2[features]
    y = df2["price"]
    return X, y, le_loc, le_fur, features

X, y, le_loc, le_fur, features = prepare_features(df)

# ── Train models ──────────────────────────────────────────────────────────────
@st.cache_resource
def train_models(X, y):
    X_tr, X_te, y_tr, y_te = train_test_split(X, y, test_size=0.2, random_state=42)
    rf = RandomForestRegressor(n_estimators=120, random_state=42, n_jobs=-1)
    rf.fit(X_tr, y_tr)
    lr = LinearRegression()
    lr.fit(X_tr, y_tr)
    return rf, lr, X_tr, X_te, y_tr, y_te

rf_model, lr_model, X_tr, X_te, y_tr, y_te = train_models(X, y)

def get_metrics(model, X_te, y_te):
    preds = model.predict(X_te)
    mae = mean_absolute_error(y_te, preds)
    rmse = np.sqrt(mean_squared_error(y_te, preds))
    r2 = r2_score(y_te, preds)
    return mae, rmse, r2, preds

# ── Tabs ──────────────────────────────────────────────────────────────────────
tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "📊 Dashboard Overview",
    "🗂️ Dataset Explorer",
    "📈 Data Visualisation",
    "🤖 ML Models",
    "🔮 Predict Price",
])

# ═══════════════════════════════════════════════════════════════════
# TAB 1 — Dashboard Overview
# ═══════════════════════════════════════════════════════════════════
with tab1:
    st.subheader("📊 Dashboard Overview")

    total_houses = len(df)
    avg_price = df["price"].mean()
    median_price = df["price"].median()
    avg_area = df["area_sqft"].mean()

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("🏘️ Total Houses", f"{total_houses:,}")
    c2.metric("💰 Avg Price", f"₹{avg_price/1e5:.2f} L")
    c3.metric("📍 Median Price", f"₹{median_price/1e5:.2f} L")
    c4.metric("📐 Avg Area", f"{avg_area:.0f} sqft")

    st.markdown("---")

    col_l, col_r = st.columns(2)

    with col_l:
        st.markdown("#### Price Distribution")
        fig_hist = px.histogram(
            df, x="price", nbins=50,
            labels={"price": "Price (₹)"},
            color_discrete_sequence=["#3b82f6"],
        )
        fig_hist.update_layout(
            margin=dict(t=30, b=30),
            xaxis_tickformat=".2s",
            yaxis_title="Count",
            showlegend=False,
        )
        st.plotly_chart(fig_hist, use_container_width=True)

    with col_r:
        st.markdown("#### Average Price by Location")
        loc_avg = (
            df.groupby("location")["price"]
            .mean()
            .reset_index()
            .sort_values("price", ascending=False)
        )
        fig_loc = px.bar(
            loc_avg, x="location", y="price",
            labels={"location": "Location", "price": "Avg Price (₹)"},
            color="price",
            color_continuous_scale="Blues",
        )
        fig_loc.update_layout(
            margin=dict(t=30, b=30),
            yaxis_tickformat=".2s",
            coloraxis_showscale=False,
        )
        st.plotly_chart(fig_loc, use_container_width=True)

# ═══════════════════════════════════════════════════════════════════
# TAB 2 — Dataset Explorer
# ═══════════════════════════════════════════════════════════════════
with tab2:
    st.subheader("🗂️ Dataset Explorer")

    st.markdown("#### Filter & Browse")
    locations_all = sorted(df["location"].unique().tolist())
    sel_locs = st.multiselect("Filter by Location", locations_all, default=locations_all)
    filtered_df = df[df["location"].isin(sel_locs)] if sel_locs else df

    st.dataframe(filtered_df.reset_index(drop=True), use_container_width=True, height=320)
    st.caption(f"Showing {len(filtered_df):,} of {len(df):,} records")

    st.markdown("---")
    col_a, col_b = st.columns(2)

    with col_a:
        st.markdown("#### Descriptive Statistics")
        st.dataframe(filtered_df.describe().round(2), use_container_width=True)

    with col_b:
        st.markdown("#### Missing Values")
        mv = filtered_df.isnull().sum().reset_index()
        mv.columns = ["Column", "Missing Count"]
        mv["Missing %"] = (mv["Missing Count"] / len(filtered_df) * 100).round(2)
        st.dataframe(mv, use_container_width=True)

# ═══════════════════════════════════════════════════════════════════
# TAB 3 — Data Visualisation
# ═══════════════════════════════════════════════════════════════════
with tab3:
    st.subheader("📈 Data Visualisation")

    # Scatter: Area vs Price with OLS trendline
    st.markdown("#### Area vs Price (with OLS Trendline)")
    fig_scatter = px.scatter(
        df, x="area_sqft", y="price",
        color="location",
        trendline="ols",
        labels={"area_sqft": "Area (sqft)", "price": "Price (₹)"},
        opacity=0.6,
    )
    fig_scatter.update_layout(yaxis_tickformat=".2s", margin=dict(t=30, b=30))
    st.plotly_chart(fig_scatter, use_container_width=True)

    col_v1, col_v2 = st.columns(2)

    with col_v1:
        st.markdown("#### Price by Location")
        fig_box = px.box(
            df, x="location", y="price",
            color="location",
            labels={"location": "Location", "price": "Price (₹)"},
        )
        fig_box.update_layout(
            yaxis_tickformat=".2s",
            margin=dict(t=30, b=30),
            showlegend=False,
        )
        st.plotly_chart(fig_box, use_container_width=True)

    with col_v2:
        st.markdown("#### Correlation Heatmap")
        num_cols = ["area_sqft", "bedrooms", "bathrooms", "age_years", "parking", "price"]
        corr = df[num_cols].corr().round(2)
        fig_heat = go.Figure(data=go.Heatmap(
            z=corr.values,
            x=corr.columns.tolist(),
            y=corr.columns.tolist(),
            colorscale="Blues",
            text=corr.values,
            texttemplate="%{text}",
            showscale=True,
        ))
        fig_heat.update_layout(margin=dict(t=30, b=30))
        st.plotly_chart(fig_heat, use_container_width=True)

# ═══════════════════════════════════════════════════════════════════
# TAB 4 — ML Models
# ═══════════════════════════════════════════════════════════════════
with tab4:
    st.subheader("🤖 ML Model Comparison")

    rf_mae, rf_rmse, rf_r2, rf_preds = get_metrics(rf_model, X_te, y_te)
    lr_mae, lr_rmse, lr_r2, lr_preds = get_metrics(lr_model, X_te, y_te)

    st.markdown("#### Performance Metrics")
    metrics_df = pd.DataFrame({
        "Model": ["Random Forest", "Linear Regression"],
        "MAE (₹)": [f"₹{rf_mae:,.0f}", f"₹{lr_mae:,.0f}"],
        "RMSE (₹)": [f"₹{rf_rmse:,.0f}", f"₹{lr_rmse:,.0f}"],
        "R² Score": [f"{rf_r2:.4f}", f"{lr_r2:.4f}"],
    })
    st.dataframe(metrics_df, use_container_width=True, hide_index=True)

    st.markdown("---")
    st.markdown("#### Actual vs Predicted — Random Forest")

    col_rf, col_lr = st.columns(2)

    with col_rf:
        st.markdown("**Random Forest**")
        fig_rf = px.scatter(
            x=y_te.values, y=rf_preds,
            labels={"x": "Actual Price (₹)", "y": "Predicted Price (₹)"},
            opacity=0.5,
            color_discrete_sequence=["#3b82f6"],
        )
        min_v = min(y_te.min(), rf_preds.min())
        max_v = max(y_te.max(), rf_preds.max())
        fig_rf.add_shape(type="line", x0=min_v, y0=min_v, x1=max_v, y1=max_v,
                         line=dict(color="red", dash="dash"))
        fig_rf.update_layout(margin=dict(t=30, b=30),
                             xaxis_tickformat=".2s", yaxis_tickformat=".2s")
        st.plotly_chart(fig_rf, use_container_width=True)
        st.caption(f"R² = {rf_r2:.4f} | MAE = ₹{rf_mae:,.0f}")

    with col_lr:
        st.markdown("**Linear Regression**")
        fig_lr = px.scatter(
            x=y_te.values, y=lr_preds,
            labels={"x": "Actual Price (₹)", "y": "Predicted Price (₹)"},
            opacity=0.5,
            color_discrete_sequence=["#f97316"],
        )
        fig_lr.add_shape(type="line", x0=min_v, y0=min_v, x1=max_v, y1=max_v,
                         line=dict(color="red", dash="dash"))
        fig_lr.update_layout(margin=dict(t=30, b=30),
                             xaxis_tickformat=".2s", yaxis_tickformat=".2s")
        st.plotly_chart(fig_lr, use_container_width=True)
        st.caption(f"R² = {lr_r2:.4f} | MAE = ₹{lr_mae:,.0f}")

    # Feature importances
    st.markdown("---")
    st.markdown("#### Feature Importances (Random Forest)")
    fi_df = pd.DataFrame({
        "Feature": ["Area (sqft)", "Bedrooms", "Bathrooms", "Location",
                    "Age (years)", "Parking", "Furnishing"],
        "Importance": rf_model.feature_importances_,
    }).sort_values("Importance", ascending=True)
    fig_fi = px.bar(fi_df, x="Importance", y="Feature", orientation="h",
                    color="Importance", color_continuous_scale="Blues")
    fig_fi.update_layout(margin=dict(t=30, b=30), coloraxis_showscale=False)
    st.plotly_chart(fig_fi, use_container_width=True)

# ═══════════════════════════════════════════════════════════════════
# TAB 5 — Predict Price
# ═══════════════════════════════════════════════════════════════════
with tab5:
    st.subheader("🔮 Predict House Price")
    st.markdown("Fill in the property details below to get an instant price prediction.")

    with st.form("predict_form"):
        pc1, pc2, pc3 = st.columns(3)

        with pc1:
            inp_area = st.number_input("Area (sqft)", min_value=200, max_value=10000,
                                       value=1200, step=50)
            inp_bedrooms = st.selectbox("Bedrooms", [1, 2, 3, 4, 5], index=2)
            inp_age = st.number_input("Property Age (years)", min_value=0, max_value=50,
                                      value=5, step=1)

        with pc2:
            inp_bathrooms = st.selectbox("Bathrooms", [1, 2, 3, 4, 5], index=1)
            inp_parking = st.selectbox("Parking Spaces", [0, 1, 2], index=1)
            inp_furnishing = st.selectbox("Furnishing",
                                          ["Unfurnished", "Semi-Furnished", "Fully-Furnished"],
                                          index=1)

        with pc3:
            inp_location = st.selectbox(
                "Location",
                sorted(df["location"].unique().tolist()),
                index=0,
            )

        submitted = st.form_submit_button("🔮 Predict Price", use_container_width=True)

    if submitted:
        loc_enc = le_loc.transform([inp_location])[0]
        fur_enc = le_fur.transform([inp_furnishing])[0]
        input_arr = np.array([[inp_area, inp_bedrooms, inp_bathrooms,
                                loc_enc, inp_age, inp_parking, fur_enc]])

        rf_pred = rf_model.predict(input_arr)[0]
        lr_pred = lr_model.predict(input_arr)[0]

        st.markdown("---")
        st.markdown("### 💡 Prediction Results")

        res1, res2 = st.columns(2)
        res1.metric("🌲 Random Forest Estimate", f"₹{rf_pred/1e5:.2f} Lakhs",
                    help="Based on 120 decision trees")
        res2.metric("📐 Linear Regression Estimate", f"₹{lr_pred/1e5:.2f} Lakhs",
                    help="Based on linear relationship")

        ensemble = (rf_pred + lr_pred) / 2
        st.success(f"**Recommended Estimate (Average): ₹{ensemble/1e5:.2f} Lakhs**")

        # Interpretation
        st.markdown("#### 📋 Interpretation")
        price_bracket = (
            "Budget" if ensemble < 3_000_000
            else "Mid-Range" if ensemble < 8_000_000
            else "Premium" if ensemble < 20_000_000
            else "Luxury"
        )
        st.info(
            f"This {inp_area} sqft, {inp_bedrooms}-bedroom property in **{inp_location}** "
            f"({inp_furnishing}, {inp_age} yr old) falls in the **{price_bracket}** segment.\n\n"
            f"- Random Forest: ₹{rf_pred/1e5:.2f} L  \n"
            f"- Linear Regression: ₹{lr_pred/1e5:.2f} L  \n"
            f"- Model Consensus: ₹{ensemble/1e5:.2f} L"
        )

        # Input summary
        with st.expander("🔍 Input Summary"):
            summary = pd.DataFrame({
                "Parameter": ["Area", "Bedrooms", "Bathrooms", "Location",
                               "Age", "Parking", "Furnishing"],
                "Value": [f"{inp_area} sqft", inp_bedrooms, inp_bathrooms,
                          inp_location, f"{inp_age} yrs", inp_parking, inp_furnishing],
            })
            st.dataframe(summary, use_container_width=True, hide_index=True)
