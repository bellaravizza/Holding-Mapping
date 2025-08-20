
import streamlit as st
import pandas as pd
from io import BytesIO

st.set_page_config(page_title="Excel Mapping Tool", layout="wide")
st.title("🔄 Excel-Mapping-Tool")

st.markdown("Dieses Tool konvertiert eine Eingabedatei automatisch in das gewünschte Zieldateiformat.")

uploaded_file = st.file_uploader("📥 Lade die Eingabedatei hoch (.xlsx)", type=["xlsx"])

if uploaded_file:
    try:
        excel = pd.ExcelFile(uploaded_file)
        sheet = excel.sheet_names[0]
        df_raw = excel.parse(sheet, header=None, skiprows=3)

        df_raw.columns = ["Depot Bank", "ISIN", "Fund Name", "Datum", "Anzahl Units", "Unused1", "Unused2", "Unused3"]
        df_clean = df_raw[["ISIN", "Fund Name", "Anzahl Units", "Datum"]].dropna()

        df_clean = df_clean.rename(columns={
            "ISIN": "isin",
            "Fund Name": "fund_name",
            "Anzahl Units": "units",
            "Datum": "month_end"
        })

        df_clean["currency"] = "EUR"
        df_clean["month_end"] = pd.to_datetime(df_clean["month_end"]).dt.date
        df_clean = df_clean[["isin", "fund_name", "units", "currency", "month_end"]]

        st.success("✅ Datei erfolgreich konvertiert!")
        st.dataframe(df_clean)

        output = BytesIO()
        with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
            df_clean.to_excel(writer, index=False, sheet_name="Mapped")

        st.download_button("📥 Download der konvertierten Datei", data=output.getvalue(),
                           file_name="mapped_output.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    except Exception as e:
        st.error(f"❌ Fehler beim Verarbeiten der Datei: {e}")
else:
    st.info("Bitte lade eine Datei hoch, um das Mapping zu starten.")
