import streamlit as st
import pdfplumber
import re
import os
import tempfile
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins

# =========================================================
#  CONFIGURATION DE LA PAGE
# =========================================================
st.set_page_config(page_title="Caisse 4 - Dispro", page_icon="🧾", layout="wide")
st.title("🧾 Feuille de caisse — Dispro Irrigation (Caisse 4)")
st.caption("Déposez vos PDF de factures et d'avoirs. Le fichier Excel est généré automatiquement.")

# =========================================================
#  EXTRACTION (identique à votre script validé)
# =========================================================
def parse_amount(s):
    s = s.replace('\u202f', '').replace('\u00a0', '')
    s = s.replace(' ', '').replace('€', '').replace(',', '.')
    try: return float(s)
    except ValueError: return 0.0

def detect_mode(text):
    t = text.upper()
    if "CARTE BANCAIRE" in t: return "CB"
    if "AU COMPTANT LE" in t: return "COMPTANT"
    if "ESPECES" in t: return "ESPECES"
    if "CHEQUE" in t or "VIREMENT" in t: return "CHEQUE"
    return "A CLASSER"

def extract_reference(text):
    lines = [l.strip() for l in text.split('\n')]
    for idx, line in enumerate(lines):
        m = re.search(r'R[ée]f[ée]rence\s*:\s*(.+)$', line, re.IGNORECASE)
        if m:
            val = m.group(1).strip()
            if val and not val.startswith(('Code client', 'Tél', 'Vous avez', 'Graveson', 'Référence')):
                return val
            for j in range(idx + 1, min(idx + 3, len(lines))):
                nxt = lines[j].strip()
                if not nxt: continue
                if nxt.startswith(('Code client', 'Tél', 'Vous avez', 'Graveson', 'FACTURE', 'AVOIR')):
                    break
                return nxt
    return ""

def extract_fields(text):
    d = {}
    m = re.search(r'AVOIR\s*N°\s*(G?[A-Z]*\s*\d+)', text, re.I)
    if m:
        d['type'] = 'AVOIR'; d['numero'] = m.group(1).replace(' ', '')
    else:
        m = re.search(r'FACTURE\s*N°\s*(GFC\s*\d+)', text)
        if not m: return None
        d['type'] = 'FACTURE'; d['numero'] = m.group(1).replace(' ', '')

    m = re.search(r'Graveson,\s*le\s*(\d{2})/(\d{2})/(\d{2})', text)
    d['date'] = f"20{m.group(3)}-{m.group(2)}-{m.group(1)}" if m else ''

    m = re.search(r'Code client\s*:\s*([A-Z0-9]+)', text)
    d['client'] = m.group(1).strip() if m else ''

    if d['client'].upper() == "CAISSEDISPRO":
        ref = extract_reference(text)
        d['client'] = f"CAISSE DISPRO / {ref}" if ref else "CAISSE DISPRO"

    m = re.search(
        r'(?:Total\s*TTC|Net\s*à\s*(?:payer|votre\s*crédit))[^\d\-]*(-?[\d\s\u202f]+,\d{2})\s*€',
        text
    )
    d['ttc'] = parse_amount(m.group(1)) if m else 0.0
    d['mode'] = detect_mode(text)
    return d

def scan_uploaded_files(uploaded_files):
    docs = {}
    for uploaded_file in uploaded_files:
        try:
            with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp:
                tmp.write(uploaded_file.getvalue())
                tmp_path = tmp.name
            with pdfplumber.open(tmp_path) as pdf:
                for page in pdf.pages:
                    d = extract_fields(page.extract_text() or '')
                    if not d: continue
                    no = d['numero']
                    if no not in docs:
                        docs[no] = dict(d)
                        docs[no]['fichier'] = uploaded_file.name
                    else:
                        for k in ('date', 'client'):
                            if not docs[no].get(k) and d.get(k):
                                docs[no][k] = d[k]
                        if d.get('ttc') and not docs[no].get('ttc'):
                            docs[no]['ttc'] = d['ttc']
            os.unlink(tmp_path)
        except Exception as e:
            st.warning(f"Erreur sur {uploaded_file.name} : {e}")
    return list(docs.values())

# =========================================================
#  GÉNÉRATION EXCEL (identique à votre script validé)
# =========================================================
def build_excel(rows):
    wb = Workbook()
    ws = wb.active
    ws.title = "Import"

    f_titre = Font(name="Calibri", size=15, bold=True, color="FFFFFF")
    f_section = Font(name="Calibri", size=12, bold=True)
    f_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    f_tot_lbl = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    f_tot_val = Font(name="Calibri", size=11, bold=True)
    f_tot_gen_lbl = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    f_tot_gen_val = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
    f_data = Font(name="Calibri", size=11)

    fill_bleu = PatternFill("solid", fgColor="305496")
    fill_gris = PatternFill("solid", fgColor="D9E1F2")
    fill_tot = PatternFill("solid", fgColor="FFF2CC")
    fill_gen_lbl = PatternFill("solid", fgColor="305496")
    fill_gen_val = PatternFill("solid", fgColor="1F3864")

    center = Alignment(horizontal="center", vertical="center")
    right = Alignment(horizontal="right", vertical="center")
    thin = Side(style="thin", color="808080")
    medium = Side(style="medium", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    border_gen = Border(left=medium, right=medium, top=medium, bottom=medium)

    ordre_modes = {"CB": 0, "ESPECES": 1, "CHEQUE": 2, "COMPTANT": 3, "A CLASSER": 4}
    rows.sort(key=lambda r: (
        ordre_modes.get((r['mode'] or '').upper(), 5),
        r['date'] or '',
        r['numero'] or ''
    ))

    date_aff = datetime.now().strftime("%d/%m/%Y")

    ws.merge_cells("A1:F1")
    ws["A1"] = f"DISPRO-IRRIGATION — CAISSE 4 — {date_aff}"
    ws["A1"].font = f_titre; ws["A1"].fill = fill_bleu; ws["A1"].alignment = center
    ws.row_dimensions[1].height = 26

    ws.merge_cells("A2:F2")
    ws["A2"] = "Client CAISSEDISPRO = 'CAISSE DISPRO / Référence'. Les totaux se recalculent automatiquement."
    ws["A2"].font = Font(name="Calibri", size=9, italic=True)
    ws.row_dimensions[2].height = 16

    ws.merge_cells("A4:F4")
    ws["A4"] = f"TOTAL PAR MODE DE RÈGLEMENT — {date_aff}"
    ws["A4"].font = f_section; ws["A4"].fill = fill_gris; ws["A4"].alignment = center
    ws.row_dimensions[4].height = 20

    modes = ["CB", "ESPECES", "CHEQUE", "COMPTANT", "A CLASSER"]
    ws["A5"] = "Mode →"
    ws["A5"].font = f_tot_lbl; ws["A5"].fill = fill_bleu; ws["A5"].alignment = center; ws["A5"].border = border
    for i, m in enumerate(modes, start=2):
        c = ws.cell(row=5, column=i, value=m)
        c.font = f_tot_lbl; c.fill = fill_bleu; c.alignment = center; c.border = border

    ws["A6"] = "Montant"
    ws["A6"].font = f_tot_val; ws["A6"].alignment = center; ws["A6"].border = border; ws["A6"].fill = fill_gris
    for i, m in enumerate(modes, start=2):
        c = ws.cell(row=6, column=i)
        c.value = f'=SUMIF($E$14:$E$5000,{get_column_letter(i)}$5,$F$14:$F$5000)'
        c.font = f_tot_val; c.alignment = right; c.border = border
        c.number_format = '#,##0.00 €'; c.fill = fill_tot

    ws.merge_cells("A7:D7")
    ws["A7"] = "TOTAL GÉNÉRAL"
    ws["A7"].font = f_tot_gen_lbl; ws["A7"].fill = fill_gen_lbl; ws["A7"].alignment = right; ws["A7"].border = border_gen
    for col in range(2, 5):
        ws.cell(row=7, column=col).fill = fill_gen_lbl
        ws.cell(row=7, column=col).border = border_gen
    ws.cell(row=7, column=5).fill = fill_gen_lbl
    ws.cell(row=7, column=5).border = border_gen
    c_f7 = ws.cell(row=7, column=6, value="=SUM(B6:F6)")
    c_f7.font = f_tot_gen_val; c_f7.fill = fill_gen_val; c_f7.alignment = right
    c_f7.border = border_gen; c_f7.number_format = '#,##0.00 €'

    ws.row_dimensions[5].height = 18
    ws.row_dimensions[6].height = 22
    ws.row_dimensions[7].height = 24

    headers = ["Date", "Type", "N° pièce", "Client", "Mode règlement", "Montant TTC (€)"]
    for col, h in enumerate(headers, start=1):
        c = ws.cell(row=13, column=col, value=h)
        c.font = f_header; c.fill = fill_bleu; c.alignment = center; c.border = border
    ws.row_dimensions[13].height = 24

    for r_idx, r in enumerate(rows, start=14):
        values = [r['date'], r['type'], r['numero'], r['client'], (r['mode'] or '').upper(), r['ttc']]
        for c_idx, val in enumerate(values, start=1):
            c = ws.cell(row=r_idx, column=c_idx, value=val)
            c.font = f_data; c.border = border
            if c_idx in (1, 2, 5): c.alignment = center
            elif c_idx == 6: c.number_format = '#,##0.00 €'; c.alignment = right
        ws.row_dimensions[r_idx].height = 20

    last_row = 13 + len(rows)
    widths = [11, 9, 14, 30, 14, 14]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.auto_filter.ref = f"A13:F{last_row}"
    ws.freeze_panes = "A14"

    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins = PageMargins(left=0.4, right=0.4, top=0.5, bottom=0.5, header=0.2, footer=0.2)
    ws.print_area = f"A1:F{last_row}"

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.calcMode = "auto"
    return wb

# =========================================================
#  INTERFACE STREAMLIT
# =========================================================
uploaded_files = st.file_uploader(
    "Déposez vos PDF de factures et d'avoirs",
    type=["pdf"],
    accept_multiple_files=True,
    help="Sélectionnez plusieurs PDF en même temps (Ctrl + clic ou glisser-déposer)."
)

if uploaded_files:
    st.info(f"{len(uploaded_files)} fichier(s) PDF sélectionné(s).")

    if st.button("🔄 Générer la feuille de caisse", type="primary"):
        with st.spinner("Lecture des PDF en cours..."):
            rows = scan_uploaded_files(uploaded_files)

        if not rows:
            st.error("Aucun document reconnu dans les PDF fournis.")
        else:
            st.success(f"{len(rows)} document(s) extrait(s).")
            wb = build_excel(rows)

            # Aperçu à l'écran
            st.subheader("Aperçu du tableau")
            preview = [
                {
                    "Date": r['date'],
                    "Type": r['type'],
                    "N° pièce": r['numero'],
                    "Client": r['client'],
                    "Mode": (r['mode'] or '').upper(),
                    "Montant TTC": f"{r['ttc']:.2f} €"
                }
                for r in rows
            ]
            st.dataframe(preview, use_container_width=True)

            # Téléchargement
            with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
                wb.save(tmp.name)
                with open(tmp.name, "rb") as f:
                    st.download_button(
                        label="💾 Télécharger Import_Caisse.xlsx",
                        data=f.read(),
                        file_name=f"Import_Caisse_{date_caisse_affichage().replace('/', '.')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary"
                    )
                os.unlink(tmp.name)
else:
    st.info("Aucun fichier sélectionné. Déposez vos PDF ci-dessus pour commencer.")
