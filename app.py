import datetime as dt
import io
import pandas as pd
import streamlit as st
from pymongo import MongoClient

st.set_page_config(page_title="Artwork Production Tracker", layout="wide")

DAY_HOURS = 8.0
LEAVE_TYPES = ["Personal Leave", "Office Holiday", "Optional Holiday"]

RATES = {
    ("Redraw A", "Very Simple"): 0.1,
    ("Redraw A", "Simple"): 0.2,
    ("Redraw A", "Medium"): 0.4,
    ("Redraw A", "Complex"): 1.0,
    ("Redraw B", "Very Simple"): 0.0,
    ("Redraw B", "Simple"): 0.0,
    ("Redraw B", "Medium"): 0.0,
    ("Redraw B", "Complex"): 0.0,
    ("Relable", "Simple"): 0.0,
    ("Relable", "Medium"): 0.0,
    ("Revises", "Simple"): 0.0,
    ("Revises", "Medium"): 0.0,
    ("Prepress", "Conversion"): 0.0,
    ("Asset Tracker", "Upload"): 0.0,
}


@st.cache_resource
def get_collection():
    uri = st.secrets.get("MONGO_URI", "")
    if not uri:
        return None
    client = MongoClient(uri, serverSelectionTimeoutMS=5000)
    db_name = st.secrets.get("MONGO_DB", "artwork_tracker")
    return client[db_name]["production_entries"]


col = get_collection()

st.title("Artwork Production Tracker (Streamlit + MongoDB Test)")

if col is None:
    st.error("`MONGO_URI` is not set yet. Add it in Streamlit Cloud under **App Settings → Secrets** (or `.streamlit/secrets.toml` locally).")
    st.stop()

# Quick ping check
try:
    col.database.client.admin.command("ping")
except Exception as exc:
    st.error(f"Could not connect to MongoDB Atlas: {exc}")
    st.stop()

with st.sidebar:
    st.header("Session")
    user_name = st.text_input("Team Member Name", value="Performer 1")
    role = st.selectbox("View Mode", ["Member", "Admin"])

tab_entry, tab_logs = st.tabs(["Production Entry", "Entries & Export"])

with tab_entry:
    st.subheader("Log Daily Production")
    with st.form("entry_form", clear_on_submit=False):
        c1, c2, c3 = st.columns(3)
        day = c1.date_input("Date", value=dt.date.today()).isoformat()
        client_name = c2.text_input("Client", placeholder="e.g. Pearson / Hodder")
        project_name = c3.text_input("Project / Title", placeholder="e.g. Chapter 2 Art")

        on_leave = st.checkbox("On leave (no production)")
        leave_type = st.selectbox("Leave Type", LEAVE_TYPES) if on_leave else ""

        c4, c5, c6 = st.columns(3)
        process_grp = c4.selectbox("Process", sorted({k[0] for k in RATES}))
        complexities = [k[1] for k in RATES if k[0] == process_grp]
        complexity = c5.selectbox("Complexity", complexities)
        units = c6.number_input("Units", min_value=0.0, step=1.0, value=1.0)

        remark = st.text_input("Remarks (optional)", max_chars=500)
        submitted = st.form_submit_button("Save Entry to MongoDB")

    if submitted:
        rate = 0.0 if on_leave else RATES.get((process_grp, complexity), 0.0)
        hours = 0.0 if on_leave else round(units * rate, 2)
        prod_pct = round((hours / DAY_HOURS) * 100, 1)

        doc = {
            "user_name": user_name.strip() or "Unknown",
            "role": role,
            "day": day,
            "client": "" if on_leave else client_name.strip(),
            "project": leave_type if on_leave else project_name.strip(),
            "leave": bool(on_leave),
            "process": "" if on_leave else f"{process_grp} - {complexity}",
            "units": 0.0 if on_leave else float(units),
            "hours": hours,
            "prod_pct": prod_pct,
            "remark": remark.strip(),
            "created_at": dt.datetime.utcnow().isoformat(),
        }
        col.insert_one(doc)
        st.success("Saved production entry to MongoDB Atlas.")

with tab_logs:
    st.subheader("Saved Production Entries")
    docs = list(col.find({}, {"_id": 0}).sort([("day", -1), ("created_at", -1)]).limit(200))
    if not docs:
        st.info("No entries found yet. Submit one in the **Production Entry** tab.")
    else:
        df = pd.DataFrame(docs)
        if role == "Member" and user_name.strip():
            mine = df[df["user_name"] == user_name.strip()]
            st.dataframe(mine if not mine.empty else df, use_container_width=True)
        else:
            st.dataframe(df, use_container_width=True)

        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name="Entries")
        buf.seek(0)
        st.download_button(
            label="Download Excel (.xlsx)",
            data=buf,
            file_name="production_entries_test.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
