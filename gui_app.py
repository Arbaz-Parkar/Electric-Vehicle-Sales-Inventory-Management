# gui_app.py
import streamlit as st
import pandas as pd
import os
from main import (
    load_data, clean_data, create_pivots, implement_forecasting,
    export_forecasts_and_reorder_alerts, generate_charts, embed_charts_in_excel,
    check_missing_and_export_report
)

# ------------------ App Config ------------------
st.set_page_config(page_title="EV Sales & Inventory Manager", layout="wide")
st.title("⚡ EV Sales & Inventory Manager (India)")

cwd = os.path.dirname(__file__) or "."
dataset = os.path.join(cwd, "ev_dataset.xlsx")
report = os.path.join(cwd, "ev_analysis_report.xlsx")
charts_dir = os.path.join(cwd, "charts")
pivots_path = os.path.join(cwd, "ev_pivots.xlsx")

# ------------------ Sidebar Menu ------------------
menu = ["Overview", "Run Full Pipeline", "Search Vehicle", "View Charts", "Forecasts & Reorder"]
choice = st.sidebar.radio("📌 Menu", menu)

# ------------------ Main ------------------
if not os.path.exists(dataset):
    st.error(f"❌ Dataset not found at `{dataset}`.\n\nPlease upload **ev_dataset.xlsx** to the project folder.")
else:
    if choice == "Overview":
        st.header("🔍 Dataset Overview")
        raw = load_data(dataset)

        st.subheader("Sample Data")
        st.dataframe(raw.head(10), use_container_width=True)

        st.info(f"Dataset contains **{raw.shape[0]} rows** and **{raw.shape[1]} columns**")

        st.subheader("Available Columns")
        for col in raw.columns:
            st.markdown(f"- {col}")

        if st.button("Generate Missing Data Report"):
            path = check_missing_and_export_report(raw, out_dir=cwd)
            st.success(f"✅ Missing-data report generated: `{path}`")

    elif choice == "Run Full Pipeline":
        st.header("⚙️ Run Full 8-Step Pipeline")
        horizon = st.number_input("Forecast horizon (months)", min_value=1, max_value=24, value=6)

        if st.button("Run Analysis"):
            with st.spinner("Running pipeline... this may take some time"):
                try:
                    raw = load_data(dataset)
                    check_missing_and_export_report(raw, out_dir=cwd)
                    clean = clean_data(raw)
                    create_pivots(clean, pivots_path)
                    forecasts, metrics = implement_forecasting(clean, horizon=int(horizon))
                    report_path, reorder_df, inv_df = export_forecasts_and_reorder_alerts(
                        clean, forecasts, report, charts_dir
                    )
                    generate_charts(clean, forecasts, charts_dir)
                    embed_charts_in_excel(report_path, charts_dir)
                    st.success("✅ Pipeline completed successfully!")
                    
                    with st.expander("📊 Forecast Validation Metrics"):
                        st.dataframe(metrics.fillna("N/A"), use_container_width=True)

                    with st.expander("🚨 Top Reorder Alerts"):
                        st.dataframe(reorder_df.sort_values("Reorder_Qty", ascending=False).head(20), use_container_width=True)

                    st.subheader("📁 Outputs")
                    st.markdown(f"- Report: `{report_path}`")
                    st.markdown(f"- Charts folder: `{charts_dir}`")
                except Exception as e:
                    st.error(f"Pipeline failed: {e}")

    elif choice == "Search Vehicle":
        st.header("🔎 Search Vehicle by ID")
        vid = st.text_input("Enter Vehicle ID (e.g., EV1001):")
        if st.button("Search"):
            df = clean_data(load_data(dataset))
            result = df[df["Vehicle_ID"] == vid]
            if not result.empty:
                st.success("✅ Record found:")
                st.dataframe(result.T, use_container_width=True)
            else:
                st.warning("No record found with that Vehicle_ID.")

    elif choice == "View Charts":
        st.header("📈 Charts")
        if not os.path.exists(charts_dir) or not os.listdir(charts_dir):
            st.warning("No charts found. Run the pipeline first.")
        else:
            imgs = [f for f in sorted(os.listdir(charts_dir)) if f.endswith(".png")]
            if not imgs:
                st.warning("No charts found. Run the pipeline first.")
            else:
                cols = st.columns(2)
                for i, img in enumerate(imgs):
                    with cols[i % 2]:
                        st.image(os.path.join(charts_dir, img), caption=img, use_column_width=True)

    elif choice == "Forecasts & Reorder":
        st.header("📦 Forecasts & Reorder Alerts")
        if st.button("Load Latest Results"):
            forecasts_file = os.path.join(charts_dir, "model_forecasts.csv")
            reorder_file = os.path.join(charts_dir, "reorder_alerts.csv")
            if os.path.exists(forecasts_file) and os.path.exists(reorder_file):
                forecasts_df = pd.read_csv(forecasts_file)
                reorder_df = pd.read_csv(reorder_file)

                with st.expander("📊 Forecast Samples"):
                    st.dataframe(forecasts_df.head(50), use_container_width=True)

                with st.expander("🚨 Reorder Alerts"):
                    st.dataframe(reorder_df.sort_values("Reorder_Qty", ascending=False).head(50), use_container_width=True)

                flagged = reorder_df[reorder_df["Reorder_Flag"] == True]
                st.subheader("🔔 Recommendations")
                if flagged.empty:
                    st.info("No immediate reorder needed.")
                else:
                    for _, r in flagged.iterrows():
                        st.warning(
                            f"Order **{int(r['Reorder_Qty'])} units** of `{r['EV_Model']}` "
                            f"(Current: {r['Current_Stock']}, Desired: {r['Desired_Stock']})"
                        )
            else:
                st.warning("No forecast data available. Run the pipeline first.")
