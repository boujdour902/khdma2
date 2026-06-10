import streamlit as st
import pandas as pd
from pptx import Presentation
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Alignment, Border, Side
import io
from datetime import datetime, date

st.set_page_config(page_title="HSE Report → JAM Excel", page_icon="🦺", layout="wide")

# ── CSS ──────────────────────────────────────────────────────────────────────
st.markdown("""
<style>
.obs-card {
    background: #f8f9fa;
    border-radius: 10px;
    padding: 16px 20px;
    margin-bottom: 18px;
    border-left: 5px solid #1a73e8;
}
.obs-card.eor { border-left-color: #34a853; }
.obs-header { font-weight: 700; font-size: 1.05rem; margin-bottom: 8px; }
.auto-badge {
    background:#e8f0fe; color:#1a73e8;
    border-radius:4px; padding:1px 7px;
    font-size:0.75rem; font-weight:600;
}
.auto-badge.eor { background:#e6f4ea; color:#34a853; }
</style>
""", unsafe_allow_html=True)

# ── helpers ──────────────────────────────────────────────────────────────────
def get_text(shape):
    try:
        return shape.text_frame.text.strip()
    except:
        return ""

def parse_table(shape):
    data = {}
    try:
        for row in shape.table.rows:
            cells = [c.text_frame.text.strip() for c in row.cells]
            if len(cells) >= 2 and cells[0]:
                data[cells[0]] = cells[1] if len(cells) > 1 else ""
    except:
        pass
    return data

def extract_observations(pptx_bytes):
    prs = Presentation(io.BytesIO(pptx_bytes))
    observations = []
    for slide_num, slide in enumerate(prs.slides, 1):
        texts = [get_text(s) for s in slide.shapes if s.has_text_frame]
        full_text = "\n".join(texts)
        is_sor = "Safety Observation Report (SOR)" in full_text
        is_eor = "Environment Observation Report (EOR)" in full_text
        if not (is_sor or is_eor):
            continue
        obs = {
            "Slide": slide_num, "Type": "SOR" if is_sor else "EOR",
            "Description": "", "Action Plan": "", "Observer": "",
            "Contractor": "", "Event Typology": "", "Observation date": "",
            "Positive/Negative": "", "Sub-type": "", "Area": "",
            "Status": "", "Criticality": "",
        }
        for shape in slide.shapes:
            if shape.has_table:
                for k, v in parse_table(shape).items():
                    kl = k.lower()
                    if "observer" in kl:            obs["Observer"] = v or obs["Observer"]
                    elif "contractor" in kl:        obs["Contractor"] = v or obs["Contractor"]
                    elif "typology" in kl:          obs["Event Typology"] = v or obs["Event Typology"]
                    elif "date" in kl:              obs["Observation date"] = v or obs["Observation date"]
                    elif "positive" in kl or "sor/eor" in kl: obs["Positive/Negative"] = v or obs["Positive/Negative"]
                    elif "sub-type" in kl:          obs["Sub-type"] = v or obs["Sub-type"]
                    elif "area" in kl:              obs["Area"] = v or obs["Area"]
                    elif "status" in kl:            obs["Status"] = v or obs["Status"]
                    elif "criticality" in kl:       obs["Criticality"] = v or obs["Criticality"]
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            t = shape.text_frame.text.strip()
            if "Description of the safety observation" in t or "Description of the environment observation" in t:
                lines = [l.strip() for l in t.split("\n") if l.strip()]
                obs["Description"] = " ".join([l for l in lines if "Description of" not in l and "Preventive" not in l])
            elif "Preventive/Corrective" in t:
                lines = [l.strip() for l in t.split("\n") if l.strip()]
                obs["Action Plan"] = " ".join([l for l in lines if "Preventive" not in l and "Action Plan" not in l])
        observations.append(obs)
    return observations

def fill_jam_excel(observations, extra_data, template_bytes):
    wb = load_workbook(io.BytesIO(template_bytes))
    ws = wb["Suivi des actions amél Juin 26"]
    header_row = None
    for row in ws.iter_rows():
        for cell in row:
            if cell.value and "Numéro" in str(cell.value):
                header_row = cell.row
                break
        if header_row:
            break
    if not header_row:
        header_row = 9
    data_start = header_row + 1
    col_map = {
        "Numéro":1,"Date":2,"Source de détection":3,"DESCRIPTION":4,
        "Type d'anomalie":5,"Zone":6,"Activités concernées":7,
        "Corrections":8,"Analyse des causes":9,"ACTIONS CORRECTIVES":10,
        "RESPONSABLE":11,"DELAI":12,"STATUT":13,
        "Critere d'évaluation effiaccité":14,"Evaluation efficacité":15,
        "Respon Vérfi Efficacité":16,"COMMENTAIRES":17,
    }
    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    sor_fill = PatternFill("solid", fgColor="DDEEFF")
    eor_fill = PatternFill("solid", fgColor="DDFFDD")
    today = datetime.today().strftime("%d/%m/%Y")

    for i, obs in enumerate(observations):
        ex = extra_data[i]
        row = data_start + i
        delai_val = ex.get("Délai", "")
        if hasattr(delai_val, "strftime"):
            delai_val = delai_val.strftime("%d/%m/%Y")
        row_data = {
            "Numéro": i + 1,
            "Date": obs.get("Observation date") or today,
            "Source de détection": obs.get("Type", "SOR"),
            "DESCRIPTION": obs.get("Description", ""),
            "Type d'anomalie": obs.get("Event Typology") or obs.get("Sub-type", ""),
            "Zone": obs.get("Area", ""),
            "Activités concernées": ex.get("Activités concernées", ""),
            "Corrections": ex.get("Corrections", ""),
            "Analyse des causes": ex.get("Analyse des causes", ""),
            "ACTIONS CORRECTIVES": obs.get("Action Plan", ""),
            "RESPONSABLE": obs.get("Observer", ""),
            "DELAI": delai_val,
            "STATUT": obs.get("Status") or ex.get("Statut", "En cours"),
            "Critere d'évaluation effiaccité": ex.get("Critère d'évaluation", ""),
            "Evaluation efficacité": ex.get("Evaluation efficacité", ""),
            "Respon Vérfi Efficacité": ex.get("Responsable vérification", obs.get("Contractor", "")),
            "COMMENTAIRES": ex.get("Commentaires", f"Criticité: {obs.get('Criticality','-')} | {obs.get('Positive/Negative','')}"),
        }
        fill = sor_fill if obs.get("Type") == "SOR" else eor_fill
        for col_name, col_idx in col_map.items():
            cell = ws.cell(row=row, column=col_idx)
            cell.value = row_data.get(col_name, "")
            cell.border = border
            cell.alignment = Alignment(wrap_text=True, vertical="center")
            cell.fill = fill
        ws.row_dimensions[row].height = 45

    for row in ws.iter_rows():
        for cell in row:
            if cell.value and "DATE DU JOUR" in str(cell.value):
                ws.cell(row=cell.row, column=cell.column + 2).value = today

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out

# ── INIT SESSION STATE ────────────────────────────────────────────────────────
if "observations" not in st.session_state:
    st.session_state.observations = []
if "xlsx_bytes" not in st.session_state:
    st.session_state.xlsx_bytes = None
if "step" not in st.session_state:
    st.session_state.step = 1  # 1=upload, 2=complete, 3=done

# ── HEADER ───────────────────────────────────────────────────────────────────
st.title("🦺 HSE Report Extractor")
st.markdown("**PPTX HSE → تكملة الخانات الناقصة → Excel JAM جاهز**")

# progress bar
steps = ["📂 رفع الملفات", "✏️ تكملة الخانات", "⬇️ تنزيل Excel"]
cols = st.columns(3)
for i, (col, label) in enumerate(zip(cols, steps)):
    step_num = i + 1
    if st.session_state.step > step_num:
        col.success(f"✅ {label}")
    elif st.session_state.step == step_num:
        col.info(f"👉 {label}")
    else:
        col.markdown(f"<div style='color:#aaa'>⬜ {label}</div>", unsafe_allow_html=True)

st.divider()

# ══════════════════════════════════════════════════════════════════════════════
# STEP 1 — UPLOAD
# ══════════════════════════════════════════════════════════════════════════════
if st.session_state.step == 1:
    col1, col2 = st.columns(2)
    with col1:
        st.subheader("📊 ملف PowerPoint HSE")
        pptx_file = st.file_uploader("ارفع ملف PPTX المعبأ", type=["pptx"])
    with col2:
        st.subheader("📋 قالب Excel JAM")
        xlsx_file = st.file_uploader("ارفع ملف JAM Template", type=["xlsx"])

    if pptx_file and xlsx_file:
        if st.button("🔍 استخراج الملاحظات", type="primary", use_container_width=True):
            with st.spinner("جاري قراءة PPTX..."):
                obs = extract_observations(pptx_file.read())
            if not obs:
                st.error("⚠️ ما لقينا أي SOR أو EOR. تأكد من الملف.")
            else:
                st.session_state.observations = obs
                st.session_state.xlsx_bytes = xlsx_file.read()
                st.session_state.step = 2
                st.rerun()
    else:
        st.info("⬆️ ارفع الملفين للمتابعة")

# ══════════════════════════════════════════════════════════════════════════════
# STEP 2 — COMPLETE MISSING FIELDS
# ══════════════════════════════════════════════════════════════════════════════
elif st.session_state.step == 2:
    observations = st.session_state.observations
    st.success(f"✅ تم استخراج **{len(observations)} ملاحظة** — أكمل الخانات الناقصة لكل واحدة:")
    st.markdown("🔵 **SOR** = Safety | 🟢 **EOR** = Environment | 🤖 = مستخرج تلقائياً | ✏️ = يحتاج تكملة")
    st.divider()

    extra_data = []

    for i, obs in enumerate(observations):
        is_sor = obs["Type"] == "SOR"
        card_class = "obs-card" if is_sor else "obs-card eor"
        badge_class = "auto-badge" if is_sor else "auto-badge eor"
        icon = "🔵" if is_sor else "🟢"

        st.markdown(f"""
        <div class="{card_class}">
            <div class="obs-header">{icon} {obs['Type']} #{i+1} — Slide {obs['Slide']}</div>
        </div>
        """, unsafe_allow_html=True)

        # auto-filled info (read-only display)
        c1, c2, c3 = st.columns(3)
        c1.markdown(f"🤖 **Observer:** `{obs['Observer'] or '—'}`")
        c2.markdown(f"🤖 **Date:** `{obs['Observation date'] or '—'}`")
        c3.markdown(f"🤖 **Area:** `{obs['Area'] or '—'}`")

        c1b, c2b = st.columns([2,1])
        c1b.markdown(f"🤖 **Description:** {obs['Description'] or '*(فارغ)*'}")
        c2b.markdown(f"🤖 **Statut:** `{obs['Status'] or '—'}`")

        st.markdown("✏️ **الخانات التي تحتاج تكملة:**")

        col_a, col_b = st.columns(2)
        with col_a:
            activites = st.text_input(f"Activités concernées", key=f"act_{i}", placeholder="النشاط المعني بالملاحظة...")
            corrections = st.text_area(f"Corrections immédiates", key=f"cor_{i}", height=80, placeholder="ما تم تصحيحه فوراً...")
            analyse = st.text_area(f"Analyse des causes", key=f"ana_{i}", height=80, placeholder="سبب المشكلة...")
        with col_b:
            delai = st.date_input(f"Délai de clôture", key=f"del_{i}", value=None, min_value=date.today())
            critere = st.text_input(f"Critère d'évaluation efficacité", key=f"crit_{i}", placeholder="كيف نعرف أن الحل نجح؟")
            resp_verif = st.text_input(f"Responsable vérification efficacité", key=f"rv_{i}", value=obs.get("Contractor",""), placeholder="من يتحقق من الإجراء؟")
            commentaires = st.text_input(f"Commentaires", key=f"com_{i}", placeholder="ملاحظات إضافية...")

        extra_data.append({
            "Activités concernées": activites,
            "Corrections": corrections,
            "Analyse des causes": analyse,
            "Délai": delai,
            "Critère d'évaluation": critere,
            "Responsable vérification": resp_verif,
            "Commentaires": commentaires,
        })
        st.divider()

    # store extra and generate
    col_back, col_gen = st.columns([1, 3])
    with col_back:
        if st.button("⬅️ رجوع", use_container_width=True):
            st.session_state.step = 1
            st.rerun()
    with col_gen:
        if st.button("📊 توليد Excel JAM", type="primary", use_container_width=True):
            with st.spinner("جاري تعبئة Excel..."):
                excel_out = fill_jam_excel(observations, extra_data, st.session_state.xlsx_bytes)
            st.session_state.excel_out = excel_out.getvalue()
            st.session_state.step = 3
            st.rerun()

# ══════════════════════════════════════════════════════════════════════════════
# STEP 3 — DOWNLOAD
# ══════════════════════════════════════════════════════════════════════════════
elif st.session_state.step == 3:
    st.balloons()
    st.success("🎉 ملف Excel JAM جاهز!")

    obs = st.session_state.observations
    c1, c2, c3 = st.columns(3)
    c1.metric("إجمالي الملاحظات", len(obs))
    c2.metric("SOR", sum(1 for o in obs if o["Type"] == "SOR"))
    c3.metric("EOR", sum(1 for o in obs if o["Type"] == "EOR"))

    st.divider()
    st.download_button(
        label="⬇️ تنزيل JAM Excel المعبأ",
        data=st.session_state.excel_out,
        file_name=f"JAM_HSE_{datetime.today().strftime('%Y%m%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )

    st.divider()
    if st.button("🔄 تقرير جديد", use_container_width=True):
        st.session_state.step = 1
        st.session_state.observations = []
        st.session_state.xlsx_bytes = None
        st.rerun()

st.divider()
st.caption("🦺 HSE Report Extractor | مجاني — Streamlit Cloud")
