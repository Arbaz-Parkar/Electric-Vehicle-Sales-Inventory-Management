# main.py
import os, warnings
import pandas as pd, numpy as np, matplotlib.pyplot as plt
from statsmodels.tsa.arima.model import ARIMA
from sklearn.metrics import mean_absolute_error
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage

warnings.filterwarnings("ignore")

# ------------------ STEP 1: LOAD ------------------
def load_data(path):
    return pd.read_excel(path)

def check_missing_and_export_report(df, out_dir, filename="missing_report.xlsx"):
    os.makedirs(out_dir, exist_ok=True)
    path = os.path.join(out_dir, filename)
    summary = pd.DataFrame([{
        "column": c,
        "dtype": str(df[c].dtype),
        "missing_count": df[c].isna().sum(),
        "missing_pct": round(df[c].isna().mean() * 100, 2)
    } for c in df.columns])
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        summary.to_excel(w, "missing_summary", index=False)
        df.head(50).to_excel(w, "sample_data", index=False)
    return path

# ------------------ STEP 2: CLEAN ------------------
def clean_data(df):
    if "Vehicle_ID" in df: df = df.drop_duplicates("Vehicle_ID")
    if "Purchase_Date" in df: df["Purchase_Date"] = pd.to_datetime(df["Purchase_Date"], errors="coerce")
    for col in df:
        if pd.api.types.is_numeric_dtype(df[col]):
            df[col] = df[col].fillna(df[col].median() or 0)
        elif pd.api.types.is_object_dtype(df[col]):
            df[col] = df[col].fillna("Unknown")
    if "Purchase_Date" in df:
        df["Purchase_Month"] = df["Purchase_Date"].dt.to_period("M")
        df["Purchase_Year"] = df["Purchase_Date"].dt.year
    return df

# ------------------ STEP 3: PIVOTS ------------------
def create_pivots(df, out_path):
    pivots = {}
    if {"EV_Model","Purchase_Month"} <= set(df):
        pivots["sales_by_model_month"] = df.groupby(["EV_Model","Purchase_Month"]).size().unstack(fill_value=0)
    if {"EV_Model","Price_INR"} <= set(df):
        pivots["avg_price_by_model"] = df.groupby("EV_Model")["Price_INR"].mean().round(2)
    if {"State","City"} <= set(df):
        pivots["count_by_state_city"] = df.groupby(["State","City"]).size().unstack(fill_value=0)
    with pd.ExcelWriter(out_path, engine="openpyxl") as w:
        for name,t in pivots.items():
            (t if isinstance(t,pd.DataFrame) else t.to_frame(name)).to_excel(w, sheet_name=name[:30])
    return out_path

def _monthly_series(df, model):
    s = df[df["EV_Model"]==model].groupby("Purchase_Month").size().sort_index()
    if s.empty: return None
    idx = pd.period_range(s.index.min(), s.index.max(), freq="M")
    return s.reindex(idx, fill_value=0).astype(float)

# ------------------ STEP 4: FORECAST ------------------
def implement_forecasting(df, horizon=6, order=(1,1,1)):
    forecasts, metrics = [], []
    for m in sorted(df["EV_Model"].dropna().unique()):
        s = _monthly_series(df, m)
        if s is None or len(s)<6:
            avg = s[-3:].mean() if s is not None and len(s)>=3 else (s.mean() if s is not None else 0)
            for p in pd.period_range(s.index.max()+1, periods=horizon, freq="M") if s is not None else []:
                forecasts.append({"EV_Model":m,"Period":str(p),"Forecast":avg,"Lower":0,"Upper":avg*1.2})
            metrics.append({"EV_Model":m,"MAE":None,"MAPE":None,"note":"naive"})
            continue
        test_n = min(3, len(s)//4)
        train, test = (s.iloc[:-test_n], s.iloc[-test_n:]) if test_n>0 else (s, pd.Series())
        try:
            model = ARIMA(train.values, order=order).fit()
            if not test.empty:
                pred = model.predict(start=len(train), end=len(train)+len(test)-1)
                mae = mean_absolute_error(test, pred)
                mape = np.mean(np.abs((test - pred)/(test+1e-9)))*100
                metrics.append({"EV_Model":m,"MAE":mae,"MAPE":mape,"note":"ARIMA"})
            else:
                metrics.append({"EV_Model":m,"MAE":None,"MAPE":None,"note":"ARIMA_no_test"})
            fc = model.get_forecast(horizon)
            conf = fc.conf_int(alpha=0.05)
            for i,p in enumerate(pd.period_range(s.index.max()+1, periods=horizon, freq="M")):
                forecasts.append({"EV_Model":m,"Period":str(p),
                                  "Forecast":max(0,fc.predicted_mean[i]),
                                  "Lower":max(0,conf.iloc[i,0] if conf.shape[1]>=1 else fc.predicted_mean[i]*0.8),
                                  "Upper":max(0,conf.iloc[i,1] if conf.shape[1]>=2 else fc.predicted_mean[i]*1.2)})
        except:
            avg = s[-3:].mean()
            for p in pd.period_range(s.index.max()+1, periods=horizon, freq="M"):
                forecasts.append({"EV_Model":m,"Period":str(p),"Forecast":avg,"Lower":0,"Upper":avg*1.2})
            metrics.append({"EV_Model":m,"MAE":None,"MAPE":None,"note":"error"})
    return pd.DataFrame(forecasts), pd.DataFrame(metrics)

# ------------------ STEP 5: EXPORT ------------------
def export_forecasts_and_reorder_alerts(clean, forecasts, out_xlsx, charts_dir, inventory=None, lead_time=1, safety=1.0):
    os.makedirs(charts_dir, exist_ok=True)
    if "Purchase_Month" in clean:
        clean.groupby(["Purchase_Month","EV_Model"]).size().reset_index(name="Sales").assign(Purchase_Month=lambda x:x["Purchase_Month"].astype(str)).to_csv(os.path.join(charts_dir,"monthly_sales_tableau.csv"), index=False)
    avg_sales={m:(s[-6:].mean() if len(s:=_monthly_series(clean,m))>=6 else (s.mean() if s is not None else 0)) for m in sorted(clean["EV_Model"].unique())}
    if inventory is None:
        inventory=pd.DataFrame([{"EV_Model":m,"Current_Stock":int(max(0,round(avg*2)))} for m,avg in avg_sales.items()])
    reorder=[]
    for m in sorted(forecasts["EV_Model"].unique()):
        fc=forecasts[forecasts["EV_Model"]==m].sort_values("Period")
        proj=fc.iloc[0]["Forecast"] if not fc.empty else avg_sales[m]
        cur=int(inventory.loc[inventory["EV_Model"]==m,"Current_Stock"].iloc[0]) if not inventory[inventory["EV_Model"]==m].empty else 0
        desired=proj*lead_time+safety*avg_sales[m]
        qty=max(0,int(round(desired-cur)))
        reorder.append({"EV_Model":m,"Avg_Monthly_Sales":avg_sales[m],"Projected_Next_Month":proj,
                        "Current_Stock":cur,"Desired_Stock":desired,"Reorder_Qty":qty,"Reorder_Flag":qty>0})
    reorder_df=pd.DataFrame(reorder)
    with pd.ExcelWriter(out_xlsx, engine="openpyxl") as w:
        clean.to_excel(w,"cleaned_data",index=False)
        forecasts.to_excel(w,"forecasts",index=False)
        reorder_df.to_excel(w,"reorder_alerts",index=False)
        inventory.to_excel(w,"inventory_snapshot",index=False)
    forecasts.to_csv(os.path.join(charts_dir,"model_forecasts.csv"),index=False)
    reorder_df.to_csv(os.path.join(charts_dir,"reorder_alerts.csv"),index=False)
    return out_xlsx,reorder_df,inventory

# ------------------ STEP 6: CHARTS ------------------
def generate_charts(clean, forecasts, charts_dir):
    os.makedirs(charts_dir, exist_ok=True)
    clean["EV_Model"].value_counts().nlargest(8).plot(kind="bar",title="Top EV Models",figsize=(8,4))
    plt.tight_layout(); plt.savefig(os.path.join(charts_dir,"bar_top_models.png")); plt.close()
    if {"Price_INR","Range_km"}<=set(clean):
        plt.scatter(clean["Price_INR"],clean["Range_km"],alpha=0.6)
        plt.xlabel("Price"); plt.ylabel("Range"); plt.title("Price vs Range")
        plt.tight_layout(); plt.savefig(os.path.join(charts_dir,"scatter_price_range.png")); plt.close()
    for m in clean["EV_Model"].value_counts().nlargest(3).index:
        s,fc=_monthly_series(clean,m),forecasts[forecasts["EV_Model"]==m].sort_values("Period")
        plt.figure(figsize=(8,4))
        if s is not None: plt.plot([str(p) for p in s.index],s.values,"-o",label="history")
        if not fc.empty: plt.plot(fc["Period"],fc["Forecast"],"--o",label="forecast"); plt.fill_between(fc["Period"],fc["Lower"],fc["Upper"],alpha=0.2)
        plt.title(f"Forecast: {m}"); plt.xticks(rotation=45); plt.legend(); plt.tight_layout()
        plt.savefig(os.path.join(charts_dir,f"forecast_{m.replace(' ','_')}.png")); plt.close()

def embed_charts_in_excel(report_path, charts_dir):
    try:
        wb=load_workbook(report_path); ws=wb.active; row=2
        for f in sorted(os.listdir(charts_dir)):
            if f.endswith(".png"): ws.add_image(XLImage(os.path.join(charts_dir,f)),f"A{row}"); row+=25
        wb.save(report_path)
    except: pass

def generate_procurement_recommendations(reorder_df):
    flagged=reorder_df[reorder_df["Reorder_Flag"]]
    return [f"Order {int(r.Reorder_Qty)} units of {r.EV_Model} — Projected {r.Projected_Next_Month}, Current {r.Current_Stock}." for _,r in flagged.iterrows()] or ["No immediate reorder needed."]

# ------------------ PIPELINE RUNNER ------------------
def run_full_pipeline(project_dir, dataset_filename="ev_dataset.xlsx", forecast_horizon=6):
    dataset=os.path.join(project_dir,dataset_filename)
    charts=os.path.join(project_dir,"charts")
    report=os.path.join(project_dir,"ev_analysis_report.xlsx")

    # Step 1 + Missing-data report
    raw=load_data(dataset)
    check_missing_and_export_report(raw,project_dir)

    # Step 2
    clean=clean_data(raw)

    # Step 3
    create_pivots(clean,os.path.join(project_dir,"ev_pivots.xlsx"))

    # Step 4
    forecasts,metrics=implement_forecasting(clean,horizon=forecast_horizon)

    # Step 5
    report_path,reorder,inv=export_forecasts_and_reorder_alerts(clean,forecasts,report,charts)

    # Step 6
    generate_charts(clean,forecasts,charts)
    embed_charts_in_excel(report_path,charts)

    recs=generate_procurement_recommendations(reorder)
    return {"report":report_path,"forecasts":forecasts,"metrics":metrics,"reorder":reorder,"inventory":inv,"recommendations":recs}

if __name__=="__main__":
    out=run_full_pipeline(os.path.dirname(__file__) or ".")
    print("Pipeline complete.")
    for k,v in out.items():
        print(k,"->",v.shape if isinstance(v,pd.DataFrame) else v)
