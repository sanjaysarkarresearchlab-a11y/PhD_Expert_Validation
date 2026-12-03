
import os, io, json, sqlite3
from datetime import datetime
from pathlib import Path

import pandas as pd
import streamlit as st
import plotly.express as px
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle

APP_TITLE = "PhD Expert Validation System"
DB_PATH = os.getenv("DB_PATH", "/var/data/expert_validation.db")
if not Path(DB_PATH).parent.exists():
    Path(DB_PATH).parent.mkdir(parents=True, exist_ok=True)

# ------------------------- Database -------------------------
def db():
    con = sqlite3.connect(DB_PATH, check_same_thread=False)
    con.execute("""CREATE TABLE IF NOT EXISTS items (
        item_id TEXT PRIMARY KEY, construct TEXT, dimension TEXT, item_text TEXT,
        active INTEGER DEFAULT 1
    )""")
    con.execute("""CREATE TABLE IF NOT EXISTS responses (
        id INTEGER PRIMARY KEY AUTOINCREMENT, submitted_at TEXT, expert_name TEXT,
        expert_email TEXT, consent INTEGER, item_id TEXT, relevance INTEGER,
        essentiality INTEGER, clarity INTEGER, comment TEXT
    )""")
    con.commit()
    return con

con = db()


# Seed the seven illustrative Data Privacy & Security Trust items on first launch.
# The administrator can replace these examples with the approved full instrument.
_seed_items = [
    ("PS1", "AI Trust", "Data Privacy & Security Trust", "I trust AI to safeguard my personal information when I use it for research."),
    ("PS2", "AI Trust", "Data Privacy & Security Trust", "I trust AI to keep my unpublished research findings confidential."),
    ("PS3", "AI Trust", "Data Privacy & Security Trust", "I trust AI to prevent unauthorized individuals from accessing my research information."),
    ("PS4", "AI Trust", "Data Privacy & Security Trust", "I trust AI to use my research information only for the purposes I have permitted."),
    ("PS5", "AI Trust", "Data Privacy & Security Trust", "I trust AI to respect my preferences regarding how long my research information is retained."),
    ("PS6", "AI Trust", "Data Privacy & Security Trust", "I trust AI to delete my research information when I request its removal."),
    ("PS7", "AI Trust", "Data Privacy & Security Trust", "I trust AI to obtain my permission before sharing my research information with external organizations.")
]
if con.execute("SELECT COUNT(*) FROM items WHERE active=1").fetchone()[0] == 0:
    con.executemany(
        "INSERT OR REPLACE INTO items(item_id,construct,dimension,item_text,active) VALUES(?,?,?,?,1)",
        _seed_items
    )
    con.commit()


# ------------------------- Calculations -------------------------
def pc_chance(n, ne):
    # Probability of chance agreement for a dichotomous relevant/not-relevant classification.
    from math import comb
    return comb(n, ne) * (0.5 ** n)

def cvr_value(n, essential):
    return (essential - n / 2) / (n / 2) if n else None

def aiken_v(values, scale_min=1, scale_max=4):
    n = len(values)
    if not n:
        return None
    return sum(v - scale_min for v in values) / (n * (scale_max - 1))

def calculate_item(group):
    # Only submitted responses for this item are counted; missing responses are not imputed.
    rel = group["relevance"].dropna().astype(int).tolist()
    ess = group["essentiality"].dropna().astype(int).tolist()
    clarity = group["clarity"].dropna().astype(int).tolist()
    n = len(rel)
    ne_rel = sum(v >= 3 for v in rel)
    icvi = ne_rel / n if n else None
    pc = pc_chance(n, ne_rel) if n else None
    kappa = (icvi - pc) / (1 - pc) if n and pc != 1 else (1.0 if n and icvi == 1 else None)
    n_essential = sum(v == 3 for v in ess)
    cvr = cvr_value(len(ess), n_essential) if ess else None
    av = aiken_v(rel, 1, 4)
    return {
        "N relevance": n, "Relevant experts (3 or 4)": ne_rel, "I-CVI": icvi,
        "Chance agreement (Pc)": pc, "Modified Kappa (K*)": kappa,
        "N essentiality": len(ess), "Essential experts": n_essential, "CVR": cvr,
        "Aiken's V": av,
        "Mean clarity (1-4)": sum(clarity)/len(clarity) if clarity else None
    }

def build_results():
    items = pd.read_sql_query("SELECT * FROM items WHERE active=1 ORDER BY construct, dimension, item_id", con)
    resp = pd.read_sql_query("SELECT * FROM responses", con)
    if items.empty:
        return items, pd.DataFrame(), resp
    rows = []
    for _, item in items.iterrows():
        g = resp[resp.item_id == item.item_id]
        stats = calculate_item(g) if not g.empty else calculate_item(pd.DataFrame(columns=["relevance","essentiality","clarity"]))
        rows.append({**item.to_dict(), **stats})
    results = pd.DataFrame(rows)
    return items, results, resp

def scale_summary(results):
    if results.empty:
        return {}
    valid_i = results["I-CVI"].dropna()
    # S-CVI/UA uses items with unanimous agreement among the experts who rated each item.
    ua = []
    for _, r in results.iterrows():
        n = r.get("N relevance", 0)
        ne = r.get("Relevant experts (3 or 4)", 0)
        if n:
            ua.append(1 if ne == n else 0)
    return {
        "Items": len(results),
        "Items with responses": int(results["I-CVI"].notna().sum()),
        "S-CVI/Ave": float(valid_i.mean()) if len(valid_i) else None,
        "S-CVI/UA": float(sum(ua)/len(ua)) if ua else None,
        "Experts (unique emails/names)": None
    }

# ------------------------- Export -------------------------
def excel_bytes(results, responses, summary):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        results.to_excel(writer, index=False, sheet_name="Item_Validity")
        responses.to_excel(writer, index=False, sheet_name="Raw_Responses")
        pd.DataFrame([summary]).to_excel(writer, index=False, sheet_name="Scale_Summary")
        for ws in writer.book.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for col in ws.columns:
                max_len = max((len(str(c.value or "")) for c in col), default=10)
                ws.column_dimensions[col[0].column_letter].width = min(max(max_len + 2, 12), 48)
    out.seek(0)
    return out.getvalue()

def pdf_bytes(results, summary):
    out = io.BytesIO()
    doc = SimpleDocTemplate(out, pagesize=landscape(A4), rightMargin=28, leftMargin=28, topMargin=28, bottomMargin=28)
    styles = getSampleStyleSheet()
    story = [Paragraph("PhD Expert Validation Report", styles["Title"]),
             Paragraph(f"Generated: {datetime.now().strftime('%d %B %Y, %H:%M')}", styles["Normal"]), Spacer(1, 12)]
    sdata = [["Scale-level statistic", "Value"]]
    for k in ["Items", "Items with responses", "S-CVI/Ave", "S-CVI/UA"]:
        v = summary.get(k)
        sdata.append([k, f"{v:.3f}" if isinstance(v, float) else str(v if v is not None else "—")])
    stbl = Table(sdata, colWidths=[220, 130])
    stbl.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#243b53")),
                              ("TEXTCOLOR",(0,0),(-1,0),colors.white),("GRID",(0,0),(-1,-1),.4,colors.grey),
                              ("PADDING",(0,0),(-1,-1),6)]))
    story += [stbl, Spacer(1, 14), Paragraph("Item-level results", styles["Heading2"])]
    cols = ["Item ID","Construct","Dimension","N relevance","I-CVI","CVR","Aiken's V","K*"]
    data = [cols]
    for _, r in results.iterrows():
        def fmt(x):
            return f"{x:.3f}" if isinstance(x, (float,)) and pd.notna(x) else (str(x) if pd.notna(x) else "—")
        data.append([str(r.get("item_id","")), str(r.get("construct",""))[:22], str(r.get("dimension",""))[:22],
                     fmt(r.get("N relevance")), fmt(r.get("I-CVI")), fmt(r.get("CVR")),
                     fmt(r.get("Aiken's V")), fmt(r.get("Modified Kappa (K*)"))])
    tbl = Table(data, repeatRows=1, colWidths=[65,110,110,65,55,55,65,55])
    tbl.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#243b53")),
                             ("TEXTCOLOR",(0,0),(-1,0),colors.white),("GRID",(0,0),(-1,-1),.35,colors.grey),
                             ("FONTSIZE",(0,0),(-1,-1),7),("PADDING",(0,0),(-1,-1),4)]))
    story += [tbl, Spacer(1, 10),
              Paragraph("Interpretation note: Statistics are descriptive evidence from the submitted expert panel. CVR critical values depend on panel size and the selected reference; do not automatically retain or delete items based on a universal cutoff. Review expert comments and methodological guidance before making decisions.", styles["Italic"])]
    doc.build(story)
    out.seek(0)
    return out.getvalue()

# ------------------------- Interface -------------------------
st.set_page_config(page_title=APP_TITLE, page_icon="📚", layout="wide")
st.title("📚 PhD Expert Validation System")
st.caption("Online expert review • Content validity statistics • Excel and PDF reporting")

items, results, responses = build_results()
n_experts = responses[["expert_email","expert_name"]].fillna("").apply(lambda x: "|".join(x), axis=1).nunique() if not responses.empty else 0
c1,c2,c3,c4 = st.columns(4)
c1.metric("Instrument items", len(items))
c2.metric("Submitted item ratings", len(responses))
c3.metric("Experts represented", n_experts)
c4.metric("Constructs", items.construct.nunique() if not items.empty else 0)

tab_expert, tab_dashboard, tab_admin, tab_method = st.tabs(["Expert evaluation", "Results dashboard", "Administrator", "Methodology"])

with tab_expert:
    st.subheader("Expert evaluation form")
    st.info("Example instrument preloaded: AI Trust → Data Privacy & Security Trust (PS1–PS7). This is a demonstration item set; replace it with your complete approved instrument before formal data collection.")
    if items.empty:
        st.warning("The researcher has not uploaded the instrument items yet. Please return after the administrator loads the item bank.")
    else:
        with st.form("expert_form"):
            name = st.text_input("Expert name (optional)")
            email = st.text_input("Email (optional)")
            consent = st.checkbox("I agree to provide expert feedback for this academic instrument validation.")
            st.markdown("**Rating instructions**")
            st.write("Relevance: 1 = Not relevant, 2 = Somewhat relevant, 3 = Quite relevant, 4 = Highly relevant.")
            st.write("Essentiality: 1 = Not essential, 2 = Useful but not essential, 3 = Essential.")
            st.write("Clarity: 1 = Not clear, 2 = Needs major revision, 3 = Clear with minor revision, 4 = Very clear.")
            answers = {}
            for construct, cgroup in items.groupby("construct", sort=False):
                st.markdown(f"### {construct}")
                for dimension, dgroup in cgroup.groupby("dimension", sort=False):
                    st.markdown(f"**{dimension}**")
                    for _, item in dgroup.iterrows():
                        st.markdown(f"**{item.item_id}.** {item.item_text}")
                        a,b,c = st.columns(3)
                        with a:
                            rel = st.selectbox("Relevance", [1,2,3,4], index=3, key=f"r_{item.item_id}",
                                               format_func=lambda x: {1:"1 – Not relevant",2:"2 – Somewhat relevant",3:"3 – Quite relevant",4:"4 – Highly relevant"}[x])
                        with b:
                            ess = st.selectbox("Essentiality", [1,2,3], index=2, key=f"e_{item.item_id}",
                                               format_func=lambda x: {1:"1 – Not essential",2:"2 – Useful, not essential",3:"3 – Essential"}[x])
                        with c:
                            cla = st.selectbox("Clarity", [1,2,3,4], index=3, key=f"c_{item.item_id}",
                                               format_func=lambda x: {1:"1 – Not clear",2:"2 – Major revision",3:"3 – Minor revision",4:"4 – Very clear"}[x])
                        comment = st.text_area("Comments / suggested revision (optional)", key=f"m_{item.item_id}", height=68)
                        answers[item.item_id] = (rel,ess,cla,comment)
            submitted = st.form_submit_button("Submit expert evaluation", type="primary", use_container_width=True)
        if submitted:
            if not consent:
                st.error("Please provide consent before submitting.")
            elif not answers:
                st.error("No instrument items are available.")
            else:
                stamp = datetime.now().isoformat(timespec="seconds")
                cur = con.cursor()
                for iid, vals in answers.items():
                    cur.execute("""INSERT INTO responses(submitted_at,expert_name,expert_email,consent,item_id,relevance,essentiality,clarity,comment)
                                   VALUES(?,?,?,?,?,?,?,?,?)""",
                                (stamp,name.strip(),email.strip(),1,iid,*vals))
                con.commit()
                st.success("Thank you. Your expert evaluation has been submitted.")
                st.info("A submission receipt has not been emailed. The administrator can view submitted responses in the dashboard.")

with tab_dashboard:
    st.subheader("Content validity dashboard")
    dashboard_password = st.text_input("Administrator password to view results", type="password", key="dashboard_password")
    if dashboard_password != os.getenv("ADMIN_PASSWORD", "change-this-admin-password"):
        st.info("Results are restricted to the researcher/administrator. Experts can submit evaluations in the Expert evaluation tab.")
    else:
        items, results, responses = build_results()
        if results.empty:
            st.info("Dashboard results will appear after instrument items and expert responses are added.")
        else:
            summary = scale_summary(results)
            a,b,c = st.columns(3)
            a.metric("S-CVI/Ave", f"{summary['S-CVI/Ave']:.3f}" if summary["S-CVI/Ave"] is not None else "—")
            b.metric("S-CVI/UA", f"{summary['S-CVI/UA']:.3f}" if summary["S-CVI/UA"] is not None else "—")
            c.metric("Items with responses", f"{summary['Items with responses']} / {summary['Items']}")
            st.caption("Dashboard values update from stored responses. S-CVI/Ave and S-CVI/UA are calculated across items with at least one relevance rating.")
            view = results.copy()
            for col in ["I-CVI","CVR","Aiken's V","Modified Kappa (K*)"]:
                view[col] = pd.to_numeric(
    view[col], errors="coerce"
).round(3)
            st.dataframe(view[["item_id","construct","dimension","I-CVI","CVR","Aiken's V","Modified Kappa (K*)","Mean clarity (1-4)"]], use_container_width=True)
            chart = results.dropna(subset=["I-CVI"])
            if not chart.empty:
                fig = px.bar(chart, x="item_id", y="I-CVI", color="construct", title="Item-level I-CVI")
                fig.update_layout(yaxis_range=[0,1.05])
                st.plotly_chart(fig, use_container_width=True)
            st.download_button("Download Excel report", excel_bytes(results,responses,summary),
                               file_name="phd_expert_validation_report.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            st.download_button("Download PDF report", pdf_bytes(results,summary),
                               file_name="phd_expert_validation_report.pdf", mime="application/pdf")
            st.download_button("Download raw responses (CSV)", responses.to_csv(index=False).encode("utf-8"),
                               file_name="expert_raw_responses.csv", mime="text/csv")
with tab_admin:
    st.subheader("Administrator – instrument management")
    password = st.text_input("Administrator password", type="password")
    expected = os.getenv("ADMIN_PASSWORD", "change-this-admin-password")
    if password == expected:
        st.success("Administrator access enabled.")
        st.warning("Change the default ADMIN_PASSWORD environment variable before publishing. Open access applies to expert submissions, not administration.")
        st.markdown("**Upload instrument items**")
        st.write("CSV columns required: item_id, construct, dimension, item_text. Download the sample template below.")
        template = pd.DataFrame([
            ["AC1","AI Capabilities","AI Literature Intelligence Capability","I can use AI tools to identify relevant scholarly literature."],
            ["AT1","AI Trust","Epistemic Trust","I trust AI to provide factually correct information for my research."],
            ["AR1","AI Readiness","Sample dimension","Replace this sample with your approved measurement item."],
            ["HAI1","Human–AI Hybrid Research Competency","Sample dimension","Replace this sample with your approved measurement item."]
        ], columns=["item_id","construct","dimension","item_text"])
        st.download_button("Download CSV item template", template.to_csv(index=False).encode("utf-8"),
                           file_name="instrument_items_template.csv", mime="text/csv")
        upload = st.file_uploader("Upload completed instrument CSV", type=["csv"])
        if upload is not None:
            try:
                incoming = pd.read_csv(upload).fillna("")
                required = {"item_id","construct","dimension","item_text"}
                if not required.issubset(incoming.columns):
                    st.error("CSV must contain: item_id, construct, dimension, item_text.")
                elif incoming.item_id.duplicated().any():
                    st.error("Each item_id must be unique.")
                else:
                    st.dataframe(incoming, use_container_width=True)
                    if st.button("Replace active instrument with uploaded CSV", type="primary"):
                        con.execute("UPDATE items SET active=0")
                        for _, r in incoming.iterrows():
                            con.execute("""INSERT OR REPLACE INTO items(item_id,construct,dimension,item_text,active)
                                           VALUES(?,?,?,?,1)""",
                                        (str(r.item_id),str(r.construct),str(r.dimension),str(r.item_text)))
                        con.commit()
                        st.success("Instrument item bank updated.")
                        st.rerun()
            except Exception as e:
                st.error(f"Could not read CSV: {e}")
        st.markdown("**Current active items**")
        st.dataframe(items, use_container_width=True)
        st.markdown("**Data management**")
        if st.button("Download full database backup (CSV files)"):
            st.download_button("Download responses CSV", responses.to_csv(index=False).encode("utf-8"),
                               file_name="backup_responses.csv", mime="text/csv")
    elif password:
        st.error("Incorrect administrator password.")

with tab_method:
    st.subheader("Statistical definitions and interpretation")
    st.markdown("""
**I-CVI:** Number of experts rating relevance as 3 or 4 divided by the number of experts who rated the item.

**S-CVI/Ave:** Mean of item-level CVIs across items with responses.

**S-CVI/UA:** Proportion of rated items receiving unanimous relevant ratings.

**CVR (Lawshe):** `(Ne - N/2) / (N/2)`, where `Ne` is the number selecting “Essential” and `N` is the number providing an essentiality rating.

**Aiken's V:** `Σ(r - lo) / [n(c - 1)]`, calculated from the 4-point relevance ratings. Here `lo=1` and `c=4`.

**Modified Kappa:** `(I-CVI - Pc) / (1 - Pc)`, with `Pc = combination(N, A) × 0.5^N`, where `A` is the number of experts rating the item as relevant.

**Important:** CVR critical values vary by expert-panel size and reference convention. The application reports the CVR coefficient but does not automatically label an item valid/invalid using one universal cutoff. Statistical evidence should be interpreted alongside expert comments, the panel size, and the study's pre-specified decision rules.
    """)
    st.warning("This application is a configurable starter implementation. Validate its calculations against hand-worked examples and your research supervisor's approved protocol before collecting formal expert data.")
st.divider()
st.caption("Research instrument validation workspace • Keep a secure backup of the database and exported responses.")
