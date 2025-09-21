# EV Sales & Inventory Forecasting (India)

## 📌 Overview
This project manages **electric vehicle sales data in India** with a complete 8-step pipeline:
1. Collect sales and inventory data  
2. Clean data and check missing entries (Excel report)  
3. Perform exploratory analysis with pivot tables  
4. Implement forecasting models in Python (ARIMA)  
5. Validate forecasts against past trends  
6. Export results and reorder alerts to Excel  
7. Create dashboards in Tableau using CSV exports  
8. Provide procurement & stock management recommendations  

The solution includes both:
- **Command-line pipeline** (`main.py`)
- **Interactive Streamlit GUI** (`gui_app.py`)

---

## ⚙️ Installation

1. Clone or download this project folder.  
2. Place your dataset as `ev_dataset.xlsx` in the project root.  
3. (Optional) Add an `inventory.csv` file if you want to use actual stock levels, with columns:
   ```
   EV_Model, Current_Stock
   Nexon EV, 120
   MG ZS EV, 85
   ...
   ```

4. Install dependencies:
   ```bash
   pip install -r requirements.txt
   ```

---

## ▶️ Usage

### Run the full pipeline (CLI)
```bash
python main.py
```
This generates:
- `ev_analysis_report.xlsx` → cleaned data, forecasts, reorder alerts  
- `charts/` folder → PNG charts + CSV exports (for Tableau)

### Run the GUI
```bash
streamlit run gui_app.py
```
Then open the local web app:
- **Overview** → preview dataset & missing-data report  
- **Run Full Pipeline** → execute all 8 steps  
- **Search Vehicle** → lookup by Vehicle_ID  
- **View Charts** → see auto-generated visualizations  
- **Forecasts & Reorder** → forecasts, metrics, reorder alerts  

---

## 📊 Tableau Integration
The pipeline exports ready-to-use CSVs into the `charts/` folder:
- `monthly_sales_tableau.csv` — historical sales by model & month  
- `model_forecasts.csv` — forecasted sales by model & period  
- `reorder_alerts.csv` — stock recommendations  

You can import these CSVs into Tableau and build dashboards:
- Forecast vs. actual sales  
- Stock vs. reorder alerts  
- Model performance by state/city  

---

## 📝 Example Outputs
- **Excel Reports**
  - Cleaned data
  - Pivot tables
  - Forecasts
  - Reorder alerts
- **Charts**
  - Top EV models bar chart
  - Price vs. range scatter
  - Forecast line plots (history + projections)

---

## ✅ Recommendations Example
```
Order 25 units of Nexon EV — Projected next month demand 150,
Current stock 110. Consider lead time and supplier capacity.
```

---

## 📂 Project Structure
```
project/
│── main.py                # Core pipeline (8 steps)
│── gui_app.py             # Streamlit GUI
│── ev_dataset.xlsx        # Input dataset
│── requirements.txt
│── README.md
│── charts/                # Auto-generated charts & CSVs
│── ev_analysis_report.xlsx # Final Excel report
```

---

## 👨‍💻 Author
Developed as a data cleaning, forecasting, and visualization project for **EV sales and inventory management in India**.
