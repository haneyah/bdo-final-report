import streamlit as st
import pandas as pd
from io import BytesIO
from datetime import date

st.set_page_config(page_title="BDO INSURANCE FINAL CALL OUT", page_icon="📊", layout="centered") 
st.title("BDO INSURANCE")
st.markdown("""
# 🏦 Final Call Out Report

Generate **Weekly Reports** and **Whole Remarks Reports**
from your uploaded Excel file.

---
""")
with st.container(border=True):
    st.subheader("📁 Upload File")
    uploaded_file = st.file_uploader(
        "Choose your Excel file",
        type=["xlsx"]
    )

st.divider()
st.subheader("Final")

whole_start = st.date_input( "Final", value=None, key="whole_start" )
whole_end = st.date_input( "", value=None, key="whole_end" )

st.subheader("Weekly")

c1, c2 = st.columns(2)
with c1:
    w1s = st.date_input("Week 1", value=None, key="w1s")
    w2s = st.date_input("Week 2", value=None, key="w2s")
    w3s = st.date_input("Week 3", value=None, key="w3s")
    w4s = st.date_input("Week 4", value=None, key="w4s")
    w5s = st.date_input("Week 5", value=None, key="w5s")
    w6s = st.date_input("Week 6", value=None, key="w6s")
with c2:
    w1e = st.date_input("", value=None, key="w1e")
    w2e = st.date_input("", value=None, key="w2e")
    w3e = st.date_input("", value=None, key="w3e")
    w4e = st.date_input("", value=None, key="w4e")
    w5e = st.date_input("", value=None, key="w5e")
    w6e = st.date_input("", value=None, key="w6e")

week_ranges = {}

if w1s and w1e: week_ranges["Week 1"] = (pd.Timestamp(w1s).normalize(),pd.Timestamp(w1e).normalize())
if w2s and w2e: week_ranges["Week 2"] = (pd.Timestamp(w2s).normalize(),pd.Timestamp(w2e).normalize())
if w3s and w3e: week_ranges["Week 3"] = (pd.Timestamp(w3s).normalize(),pd.Timestamp(w3e).normalize())
if w4s and w4e: week_ranges["Week 4"] = (pd.Timestamp(w4s).normalize(),pd.Timestamp(w4e).normalize())
if w5s and w5e: week_ranges["Week 5"] = (pd.Timestamp(w5s).normalize(),pd.Timestamp(w5e).normalize())
if w6s and w6e: week_ranges["Week 6"] = (pd.Timestamp(w6s).normalize(),pd.Timestamp(w6e).normalize())

if uploaded_file and st.button("🚀 Generate Weekly Report"):
    
    try:

        with st.spinner("Generating Report...."):

             df = pd.read_excel(uploaded_file)

        account_col = "Account No."
        date_col = "Date"
        time_col = "Time"
        remark_col = "Remark"

        required = [account_col, date_col, time_col, remark_col]
        missing = [c for c in required if c not in df.columns]
        if missing:
            st.error("Missing required columns: " + ", ".join(missing))
            st.stop()

        df[date_col] = pd.to_datetime(df[date_col], errors="coerce").dt.normalize()
        df[time_col] = pd.to_datetime(df[time_col].astype(str), errors="coerce")

        df = df.sort_values([account_col, date_col, time_col])

        def assign_week(d):
            if pd.isna(d):
                return None
            d=pd.Timestamp(d).normalize()
            for wk, (start, end) in week_ranges.items():
                if start <= d <= end:
                    return wk
            return None

        df["Week"] = df[date_col].apply(assign_week)

        rows = []
        for acct, grp in df.groupby(account_col, sort=False):
            row = {account_col: acct}
            for wk in week_ranges:
                sub = grp[grp["Week"] == wk]
                parts = []
                for _, r in sub.iterrows():
                    rem = str(r[remark_col]).strip()
                    if rem and rem.lower() != "nan":
                        parts.append(f"{r[date_col].strftime('%m.%d.%Y')} {rem}")
                row[wk] = " | ".join(parts)
            rows.append(row)

        result = pd.DataFrame(rows)
        st.success("Weekly Report Generated Successfully!")
        st.snow()
        st.dataframe(result, use_container_width=True)

        buf = BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as writer:
            result.to_excel(writer, index=False)
        st.download_button(
            "⬇ Download Excel",
            data=buf.getvalue(),
            file_name="Weekly_Remarks_Output.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    except Exception as e:
      st.exception(e)

# ==========================================
# WHOLE REMARKS
# ==========================================

if uploaded_file and st.button("📄 Generate Whole Remarks"):

    try:

        with st.spinner("Generating Report...."):

             df = pd.read_excel(uploaded_file)

        # ----------------------------------
        # COLUMN NAMES
        # ----------------------------------

        account_col = "Account No."
        date_col = "Date"
        time_col = "Time"
        remark_col = "Remark"
        status_col = "Status"
        remark_by_col = "Remark By"

        # ----------------------------------
        # CHECK REQUIRED COLUMNS
        # ----------------------------------

        required = [
            account_col,
            date_col,
            time_col,
            remark_col,
            status_col,
            remark_by_col
        ]

        missing = [
            c for c in required
            if c not in df.columns
        ]

        if missing:
            st.error(
                "Missing columns: "
                + ", ".join(missing)
            )
            st.stop()

        # ----------------------------------
        # CLEAN DATE/TIME
        # ----------------------------------

        df[date_col] = pd.to_datetime(
            df[date_col],
            errors="coerce"
        ).dt.normalize()

        df[time_col] = pd.to_datetime(
            df[time_col].astype(str),
            errors="coerce"
        )

        df = df.sort_values(
            by=[
                account_col,
                date_col,
                time_col
            ]
        )

        # ----------------------------------
        # FILTER DATE
        # ----------------------------------

        if whole_start and whole_end:

            start = pd.Timestamp(whole_start).normalize()
            end = pd.Timestamp(whole_end).normalize()

            df = df[
                (df[date_col].dt.normalize()>= start)
                &
                (df[date_col].dt.normalize()<= end)
            ]


# ----------------------------------
# STATUS MAPPING
# ----------------------------------

        status_mapping = {

    "BP - PLAN OF PAYMENT": "UNCONTACTED W/ CONTACT",
    "POSITIVE - LEAVE MESSAGE": "UNCONTACTED W/ CONTACT",
    "POSITIVE - RNA": "UNCONTACTED W/ CONTACT",
    "POSITIVE - KOR": "UNCONTACTED W/ CONTACT",
    "BP": "UNCONTACTED W/ CONTACT",
    "BUSY": "UNCONTACTED W/ CONTACT",
    "DROPPED": "UNCONTACTED W/ CONTACT",
    "RNA": "UNCONTACTED W/ CONTACT",
    "VM": "UNCONTACTED W/ CONTACT",
    "NEGATIVE - KOR": "UNCONTACTED W/ CONTACT",
    "NEGATIVE - NOT RINGING": "UNCONTACTED W/ CONTACT",
    "NEGATIVE - NIS": "UNCONTACTED W/ CONTACT",
    "NEGATIVE - CANNOT BE REACH": "UNCONTACTED W/ CONTACT",
    "NEGATIVE - VOICEMAIL": "UNCONTACTED W/ CONTACT",
    "NEGATIVE - DTC": "UNCONTACTED W/ CONTACT",

    "JUNK": "UNCONTACTED W/OUT CONTACT",
    "NEGATIVE - NO ACTIVE NUMBER": "UNCONTACTED W/OUT CONTACT",
    "NEGATIVE - WRONG NUMBER": "UNCONTACTED W/OUT CONTACT",
    "NEGATIVE - NO LONGER CONNECTED": "UNCONTACTED W/OUT CONTACT",

    "POSITIVE CONTACT - CLAIM PAID": "LEFT MESSAGE",
    "POSITIVE CONTACT - DROPPED THE PHONE": "LEFT MESSAGE",
    "POSITIVE CONTACT - UNDERNEGO": "LEFT MESSAGE",
    "POSITIVE CONTACT - CLAIMING FULLY PAID": "LEFT MESSAGE",
    "POSITIVE CONTACT - TFIP": "LEFT MESSAGE",
    "DO NOT CALL - CLIENT REQUEST": "LEFT MESSAGE",
    "DO NOT CALL - PENDING COMPLAINT": "LEFT MESSAGE",
    "POSITIVE CONTACT - CLAIMING OWN INSURANCE": "LEFT MESSAGE",
    "SCHEDULE.CALLBACK - CALLBACK": "LEFT MESSAGE",
    "POSITIVE CONTACT - UNDER MEDICATION": "LEFT MESSAGE",
    "POSITIVE CONTACT - ASSUMED PROPERTY": "LEFT MESSAGE",
    "POSITIVE CONTACT - KOR_HINDING_NIS": "LEFT MESSAGE",
    "POSITIVE CONTACT - NO INTENTION OF PAYING": "LEFT MESSAGE",

    "PTP - FOLLOW UP": "PTP",
    "PTP - FOLLOW UP RNA": "PTP",
    "PTP - FULL PAYMENT": "PTP",
    "PTP - PARTIAL PAYMENT": "PTP",

    "PAYMENT - PLAN OF PAYMENT": "PAID FOR RECON",
    "PAYMENT - FULL PAYMENT": "PAID FOR RECON",
    "PAYMENT - PARTIAL PAYMENT": "PAID FOR RECON"

}

        # ----------------------------------
        # AGENT MAP
        # ----------------------------------

        agent_mapping = {

            "JBRECOTE":
                "Julieta Recote",
                
            "HPDALUDADO":
                "Julieta Recote",   

            "MMALAYAS":
                "Mary Joy Malayas",

            "EARGUILLES":
                "Edgar Jr. Arguilles",

            "EGMALAPAJO":
                "Efren Malapajo Jr.",

            "MCONTADO":
                "Micah Contado",

            "SPMADRID":
                "SP Madrid",

            "ANORA":
                "Axzel Nora",

            "EBENITO":
                "Ella Marie Benito",

            "SYSTEM":
                "Julieta Recote"

        }

        output = []

        # ----------------------------------
        # LOOP PER ACCOUNT
        # ----------------------------------

        for acct, grp in df.groupby(
            account_col,
            sort=False
        ):

            grp = grp.sort_values(
                by=[
                    date_col,
                    time_col
                ]
            )

            # ------------------------------
            # MERGE REMARKS
            # ------------------------------

            remarks = []

            for _, r in grp.iterrows():

                rem = str(
                    r[remark_col]
                ).strip()

                if (
                    rem == ""
                    or rem.lower() == "nan"
                ):
                    continue

                remarks.append(

                    f"{r[date_col].strftime('%m.%d.%Y')} {rem}"

                )

            # ------------------------------
            # PAYMENT ALWAYS WINS
            # ------------------------------

            payment_rows = grp[
            grp[status_col]
            .astype(str)
            .str.upper()
            .str.startswith("PAYMENT")
            ]

            if len(payment_rows) > 0:

                final_row = payment_rows.iloc[-1]
            else:
                final_row =grp.iloc[-1]

           
            raw_status = str(
                final_row[status_col]
          ).strip().upper()
            
            final_status = status_mapping.get(
                  raw_status,
                  raw_status
)



            # ------------------------------
            # AGENT
            # ------------------------------

            raw_agent = str(
                final_row[remark_by_col]
            ).strip().upper()

            final_agent = agent_mapping.get(
                raw_agent,
                raw_agent
            )

            output.append({

                "Account No.": acct,

                "Status": final_status,

                "Agent": final_agent,

                "Whole Remarks": " | ".join(
                    remarks
                )

            })

        # ----------------------------------
        # OUTPUT
        # ----------------------------------

        result = pd.DataFrame(output)

        st.success(
            "Whole Remarks Generated!"
        )
        st.snow()

        st.dataframe(
            result,
            use_container_width=True
        )

        buffer = BytesIO()

        with pd.ExcelWriter(
            buffer,
            engine="openpyxl"
        ) as writer:

            result.to_excel(
                writer,
                index=False
            )

        st.download_button(

            "⬇ Download Whole Remarks",

            data=buffer.getvalue(),

            file_name="Whole_Remarks.xlsx",

            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

        )

    except Exception as e:

        st.exception(e)
