import io
import pandas as pd
from decimal import Decimal, ROUND_HALF_UP
import streamlit as st

st.set_page_config(page_title="Arrivals / Departures / Stayovers Calculator", layout="wide")

def round_half_up(x: float) -> int:
    return int(Decimal(str(x)).quantize(0, rounding=ROUND_HALF_UP))

def load_export(file) -> pd.DataFrame:
    try:
        df = pd.read_excel(file, sheet_name=0, header=1)
    except Exception:
        df = pd.read_excel(file, sheet_name=0, header=0)
    required = {"Arr.", "Dep.", "Sales category", "Rooms"}
    missing = required - set(df.columns)
    if missing:
        raise ValueError(f"Missing expected columns: {missing}")
    return df

def preprocess(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df["Arr."] = pd.to_datetime(df["Arr."], errors="coerce")
    df["Dep."] = pd.to_datetime(df["Dep."], errors="coerce")
    df = df.dropna(subset=["Arr.", "Dep.", "Rooms", "Sales category"])
    df["Rooms"] = pd.to_numeric(df["Rooms"], errors="coerce").fillna(0)
    df["ArrDate"] = df["Arr."].dt.date
    df["DepDate"] = df["Dep."].dt.date
    df["SalesLower"] = df["Sales category"].astype(str).str.strip().str.lower()
    df["IsBed"]  = df["SalesLower"].str.startswith("bed")
    df["Has4"]   = df["SalesLower"].str.contains("4", na=False)
    df["Has6"]   = df["SalesLower"].str.contains("6", na=False)
    df["IsBed4"] = df["IsBed"] & df["Has4"]
    df["IsBed6"] = df["IsBed"] & df["Has6"]
    df["NumStart"] = df["SalesLower"].str.match(r"^\d", na=False)
    df["ExactPrivate"] = df["SalesLower"].isin({
        "double room for single use (p01d)",
        "twin room (p02t)",
        "triple room (p03t)",
        "quad room (p04t)",
    })
    return df

def arrivals_per_day(df: pd.DataFrame) -> pd.DataFrame:
    non_bed = df.loc[~df["IsBed"]].groupby("ArrDate")["Rooms"].sum()
    bed_adj = (df.loc[df["IsBed"]].groupby("ArrDate")["Rooms"].sum())/5
    out = pd.concat([non_bed, bed_adj], axis=1).fillna(0.0)
    out.columns = ["NonBed", "BedAdj_1per5"]
    out["Total_Arrivals"] = out["NonBed"] + out["BedAdj_1per5"]
    return out.reset_index().sort_values("ArrDate")

def departures_v1(df: pd.DataFrame) -> pd.DataFrame:
    step1 = df.loc[df["ExactPrivate"]].groupby("DepDate")["Rooms"].sum()
    step2_raw = df.loc[df["IsBed4"]].groupby("DepDate")["Rooms"].sum()
    step2 = (step2_raw/4).apply(lambda x: int(Decimal(str(x)).to_integral_value(rounding="ROUND_CEILING")))
    out = pd.concat([step1, step2], axis=1).fillna(0.0)
    out.columns = ["ExactPrivate", "Bed4_div4_ROUNDUP"]
    out["Total_Departures_v1"] = out["ExactPrivate"] + out["Bed4_div4_ROUNDUP"]
    return out.reset_index().sort_values("DepDate")

def departures_v2(df: pd.DataFrame) -> pd.DataFrame:
    step1 = df.loc[df["NumStart"]].groupby("DepDate")["Rooms"].sum()
    step2_raw = df.loc[df["IsBed6"]].groupby("DepDate")["Rooms"].sum()
    step2 = (step2_raw/6).apply(lambda x: int(Decimal(str(x)).to_integral_value(rounding="ROUND_CEILING")))
    out = pd.concat([step1, step2], axis=1).fillna(0.0)
    out.columns = ["NumStart", "Bed6_div6_ROUNDUP"]
    out["Total_Departures_v2"] = out["NumStart"] + out["Bed6_div6_ROUNDUP"]
    return out.reset_index().sort_values("DepDate")

def stayovers_per_day(df: pd.DataFrame) -> pd.DataFrame:
    start = df["ArrDate"].min()
    end   = df["DepDate"].max()
    days = pd.date_range(start=start, end=end, freq="D").date
    recs = []
    dsub = df[["ArrDate","DepDate","IsBed4","IsBed6","Rooms"]].copy()
    for D in days:
        inhouse = (dsub["ArrDate"] < D) & (dsub["DepDate"] > D)
        if not inhouse.any():
            continue
        sub = dsub.loc[inhouse]
        bed4 = sub.loc[sub["IsBed4"], "Rooms"].sum() / 4.0
        bed6 = sub.loc[sub["IsBed6"], "Rooms"].sum() / 6.0
        bed4_r = max(1, round_half_up(bed4))
        bed6_r = max(1, round_half_up(bed6))
        total  = max(1, bed4_r + bed6_r)
        recs.append((D, bed4_r, bed6_r, total))
    out = pd.DataFrame(recs, columns=["Date","Stayover_Bed4","Stayover_Bed6","Total_Stayover"])
    return out.sort_values("Date")

def build_output_excel(arrivals, dep1, dep2, stayovers) -> bytes:
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        arrivals.to_excel(writer, index=False, sheet_name="Arrivals")
        dep1.to_excel(writer, index=False, sheet_name="Departures_v1")
        dep2.to_excel(writer, index=False, sheet_name="Departures_v2")
        stayovers.to_excel(writer, index=False, sheet_name="Stayovers")
    buffer.seek(0)
    return buffer.getvalue()

st.title("Arrivals / Departures / Stayovers")

uploaded = st.file_uploader("Upload export (.xlsx) with columns Arr., Dep., Sales category, Rooms", type=["xlsx"])
if uploaded:
    try:
        df_raw = load_export(uploaded)
        df = preprocess(df_raw)

        col1, col2 = st.columns(2)
        with col1:
            st.subheader("Arrivals per day")
            arrivals = arrivals_per_day(df)
            st.dataframe(arrivals, use_container_width=True, hide_index=True)
        with col2:
            st.subheader("Departures per day (v1)")
            dep1 = departures_v1(df)
            st.dataframe(dep1, use_container_width=True, hide_index=True)

        col3, col4 = st.columns(2)
        with col3:
            st.subheader("Departures per day (v2)")
            dep2 = departures_v2(df)
            st.dataframe(dep2, use_container_width=True, hide_index=True)
        with col4:
            st.subheader("Stayovers per day")
            stayovers = stayovers_per_day(df)
            st.dataframe(stayovers, use_container_width=True, hide_index=True)

        out_bytes = build_output_excel(arrivals, dep1, dep2, stayovers)
        st.download_button("Download Excel results", data=out_bytes,
                           file_name="arrivals_departures_stayovers_results.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    except Exception as e:
        st.error(f"Error: {e}")
else:
    st.info("Upload your Excel export to begin.")
