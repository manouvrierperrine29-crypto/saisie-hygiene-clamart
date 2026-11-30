import streamlit as st
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import io
import json
import base64
from datetime import date
from PIL import Image

def safe_float(val, default=0.0):
    try:
        if val is None: return default
        return float(val)
    except (ValueError, TypeError):
        return default

def safe_int(val, default=0):
    try:
        if val is None: return default
        return int(float(val))
    except (ValueError, TypeError):
        return default

# -----------------------------------------------------------------------------
# Configuration de la page Streamlit pour tablette / mobile
# -----------------------------------------------------------------------------
st.set_page_config(
    page_title="Saisie Terrain - Hygiène & Salubrité (Ville de Clamart)",
    page_icon="🏛️",
    layout="wide",
    initial_sidebar_state="expanded"
)

# -----------------------------------------------------------------------------
# Style CSS Institutionnel & Épuré (Bleu Marine #003366 & Gris Clair #F8F9FA)
# -----------------------------------------------------------------------------
st.markdown("""
    <style>
    html, body, [class*="css"] {
        font-family: 'Segoe UI', Roboto, Helvetica, Arial, sans-serif;
    }
    .clamart-header {
        background: linear-gradient(135deg, #003366 0%, #002244 100%);
        color: white;
        padding: 20px 25px;
        border-radius: 12px;
        box-shadow: 0 4px 12px rgba(0,0,0,0.08);
        margin-bottom: 25px;
        display: flex;
        align-items: center;
        justify-content: space-between;
    }
    .clamart-title {
        font-size: 1.6rem;
        font-weight: 700;
        margin: 0;
        color: #FFFFFF;
        letter-spacing: 0.5px;
    }
    .clamart-subtitle {
        font-size: 0.95rem;
        color: #D1E3F8;
        margin-top: 4px;
        font-weight: 400;
    }
    .clamart-badge {
        background-color: rgba(255, 255, 255, 0.15);
        border: 1px solid rgba(255, 255, 255, 0.3);
        padding: 6px 14px;
        border-radius: 20px;
        font-size: 0.85rem;
        font-weight: 600;
        color: #F0F6FF;
    }
    .card-box {
        background-color: #FFFFFF;
        border-radius: 10px;
        padding: 20px;
        border: 1px solid #E2E8F0;
        border-left: 5px solid #003366;
        box-shadow: 0 2px 6px rgba(0,0,0,0.03);
        margin-bottom: 20px;
    }
    .card-title {
        color: #003366;
        font-size: 1.15rem;
        font-weight: 700;
        margin-bottom: 12px;
        display: flex;
        align-items: center;
        gap: 8px;
    }
    .stButton>button {
        width: 100%;
        height: 3.2rem;
        font-weight: 600;
        font-size: 1.05rem;
        border-radius: 8px;
        background-color: #003366;
        color: white;
        border: none;
        transition: all 0.2s ease;
        box-shadow: 0 2px 4px rgba(0,51,102,0.2);
    }
    .stButton>button:hover {
        background-color: #002244;
        color: white;
        transform: translateY(-1px);
        box-shadow: 0 4px 8px rgba(0,51,102,0.3);
    }
    .stTabs [data-baseweb="tab-list"] {
        gap: 8px;
        background-color: #F1F5F9;
        padding: 8px;
        border-radius: 10px;
    }
    .stTabs [data-baseweb="tab"] {
        height: 45px;
        border-radius: 6px;
        font-weight: 600;
        font-size: 0.95rem;
        color: #475569;
        background-color: transparent;
        border: none;
        padding: 0 16px;
    }
    .stTabs [aria-selected="true"] {
        background-color: #003366 !important;
        color: #FFFFFF !important;
        box-shadow: 0 2px 6px rgba(0,51,102,0.25);
    }
    .stTextInput input, .stSelectbox select, .stTextArea textarea, .stNumberInput input {
        border-radius: 6px !important;
        border: 1px solid #CBD5E1 !important;
        font-size: 0.98rem !important;
    }
    .stTextInput input:focus, .stTextArea textarea:focus {
        border-color: #003366 !important;
        box-shadow: 0 0 0 2px rgba(0,51,102,0.15) !important;
    }
    </style>
""", unsafe_allow_html=True)

# -----------------------------------------------------------------------------
# Bandeau En-Tête Officiel
# -----------------------------------------------------------------------------
st.markdown("""
    <div class="clamart-header">
        <div>
            <div class="clamart-title">🏛️ Ville de Clamart — Hygiène & Salubrité</div>
            <div class="clamart-subtitle">Direction Hygiène, Sécurité et Santé au Travail — Application Saisie Terrain (v10 Pro)</div>
        </div>
        <div class="clamart-badge">
            Inspection Habitat
        </div>
    </div>
""", unsafe_allow_html=True)

# -----------------------------------------------------------------------------
# Textes et Paragraphes Règlementaires Fixes (DHSST)
# -----------------------------------------------------------------------------
PARAGRAPHES_FINAUX_IMMUABLES = """Les prescriptions à la charge du bailleur devront être engagées dans les meilleurs délais et réalisées dans un délai maximal de deux mois à compter de la notification du présent rapport.

À l'issue de ce délai de deux mois, une nouvelle visite de contrôle sera réalisée par la Direction de l'Hygiène, de la Sécurité et de la Santé au Travail (HSST) de la Ville afin de vérifier la bonne exécution des prescriptions et le rétablissement de conditions conformes aux exigences de salubrité.

En l'absence d'actions engagées ou en cas de mesures insuffisantes ne permettant pas la résolution effective des désordres constatés, il sera procédé à la mise en œuvre des dispositions réglementaires en vigueur, conformément aux textes applicables."""

AVIS_SANITAIRE_TYPE_HUMIDITE = "Présence de désordres d’humidité majeurs consécutifs à des infiltrations d'eau, caractérisés par le développement de moisissures, la saturation des supports et la dégradation des revêtements / risque de prolifération de micro-organismes pathogènes, d'atteinte à la santé des occupants et de risque électrique potentiel."
AVIS_SANITAIRE_TYPE_ELECTRICITE = "Installation électrique présentant une vétusté avancée et un risque de sécurité immédiat pour les occupants."
AVIS_SANITAIRE_TYPE_VENTILATION = "Défaut majeur de ventilation et d'aération entraînant un confinement de l'air ambiant et une dégradation sanitaire du logement."
AVIS_SANITAIRE_TYPE_CONFORME = "Absence de désordre sanitaire majeur constaté le jour de la visite."

CONTEXTE_TYPE_PLAINTE = "Saisine de la Ville de Clamart par le plaignant suite à un signalement de désordres d'insalubrité (humidité et dégradations dans le logement)."
CONTEXTE_TYPE_CONTRE_VISITE = "Contre-visite de contrôle suite à l'expiration du délai d'exécution des prescriptions notifiées lors de la précédente inspection."
CONTEXTE_TYPE_SIGNALEMENT = "Visite d'inspection effectuée dans le cadre de la protection de la santé publique suite aux signalements des occupants."

PRESETS = {
    "Vierge": {
        "contexte": CONTEXTE_TYPE_PLAINTE,
        "avis_sanitaire": "",
        "conclusion_specifique": "",
        "mandataire": "S.O.",
        "coord_mandataire": "S.O."
    },
    "Humidité & Moisissures (Modèle Officiel DHSST)": {
        "type_logement": "Collectif",
        "typologie": "T3",
        "surface_mesuree": 52.0,
        "surface_declaree": 55.0,
        "hauteur_plafond": 2.50,
        "eclairage_naturel": "Moyen",
        "chauffage": "Gaz collectif",
        "loyer": 750,
        "mode_paiement": "Virement",
        "nb_occupants": 4,
        "nb_enfants": 2,
        "contexte": CONTEXTE_TYPE_PLAINTE,
        "avis_sanitaire": AVIS_SANITAIRE_TYPE_HUMIDITE,
        "mandataire": "S.O.",
        "coord_mandataire": "S.O.",
        "obs_cuisine": "Absence totale de bouche d'extraction / de sortie d'air vicié haute, ne permettant pas le renouvellement permanent de l'air ambiant conformément aux normes d'aération.",
        "obs_sejour": "Présence de grilles d'entrée d'air neuf en partie haute des menuiseries extérieures, propres, non obturées et fonctionnelles, assurant l'amenée d'air neuf réglementaire conformément au principe de balayage de l'air.",
        "obs_wc": "Absence de système d'extraction d'air vicié (VMC) pour assurer le renouvellement permanent d'air de la pièce. Traces de moisissures en partie basse sur les parois.",
        "obs_sdb": "Dispositif d'aération présent et fonctionnel. Traces de moisissures constatées sur les joints du bac à douche et au plafond.",
        "obs_ch1": "Grilles d'entrée d'air neuf propres et non obturées. Présence généralisée de moisissures ainsi que des traces d'humidité sur les parois murales et au plafond.",
        "obs_ch2": "Traces de moisissures et d'humidité localisées en partie haute du placard encastré et au plafond. Saturation d'humidité des parois (mesurée à l'humidimètre).",
        "prescriptions_proprio": "• Procéder à l'identification et à la suppression des causes d'humidité à l'origine du développement de moisissures (infiltrations, ponts thermiques, fuites...), puis assurer la remise en état complète des parois et revêtements dégradés dans l'ensemble des pièces concernées.\n• Mettre en place un dispositif d'extraction d'air vicié garantissant le débit d'extraction minimal réglementaire afin d'assurer l'aération et le renouvellement d'air permanent du logement.",
        "prescriptions_locataire": "• Assurer l'aération quotidienne des pièces (au minimum 10 minutes par jour) et maintenir le logement propre et entretenu.\n• Veiller au nettoyage régulier et à la non-obturation des grilles d'entrée d'air neuf situées sur les menuiseries extérieures et des bouches d'aération, sans encombrer les parties hautes afin de permettre la circulation d'air.",
        "conclusion_specifique": "La présence de moisissures observée dans le logement est susceptible de porter atteinte à la santé des occupants. Il appartient au bailleur de faire procéder aux investigations nécessaires afin d'identifier et de supprimer les causes de ces désordres, puis de mettre en œuvre les mesures appropriées pour y remédier durablement, ainsi qu'à la remise en état des surfaces dégradées."
    },
    "Électricité vétuste & Risque de sécurité": {
        "type_logement": "Collectif",
        "typologie": "T2",
        "surface_mesuree": 38.0,
        "surface_declaree": 40.0,
        "hauteur_plafond": 2.40,
        "eclairage_naturel": "Satisfaisant",
        "chauffage": "Électricité",
        "loyer": 680,
        "mode_paiement": "Chèque",
        "nb_occupants": 2,
        "nb_enfants": 0,
        "contexte": CONTEXTE_TYPE_SIGNALEMENT,
        "avis_sanitaire": AVIS_SANITAIRE_TYPE_ELECTRICITE,
        "mandataire": "S.O.",
        "coord_mandataire": "S.O.",
        "obs_sejour": "Tags: Électricité vétuste/dangereuse. Prises de courant descellées du mur avec fils apparents.",
        "obs_cuisine": "Tags: Électricité vétuste/dangereuse. Absence de prise de terre à proximité du point d'eau.",
        "prescriptions_proprio": "• Remise aux normes de l'installation électrique\n• Remplacement des prises descellées et pose de disjoncteurs différentiels 30mA",
        "prescriptions_locataire": "• Dégagement des rallonges électriques inutilisées",
        "conclusion_specifique": "L'installation électrique présente un risque immédiat pour la sécurité des occupants, nécessitant une mise en conformité complète par le propriétaire dans les meilleurs délais."
    }
}

# -----------------------------------------------------------------------------
# Gestion des Modèles & Brouillons JSON (Barre Latérale)
# -----------------------------------------------------------------------------
with st.sidebar:
    st.markdown("### ⚙️ Modèles & Brouillons")
    preset_choice = st.selectbox("Charger un modèle prédéfini :", list(PRESETS.keys()))
    
    st.markdown("---")
    st.markdown("### 🖼️ Logo En-tête Word")
    uploaded_logo = st.file_uploader("Logo Officiel Ville de Clamart (.png, .jpg)", type=["png", "jpg", "jpeg"], key="header_logo_uploader")
    logo_bytes_to_use = None
    if uploaded_logo is not None:
        logo_bytes_to_use = uploaded_logo.getvalue()
        st.success("✅ Logo personnalisé chargé pour l'en-tête !")
    else:
        st.caption("ℹ️ Vous pouvez importer le fichier image du logo de la Ville de Clamart ici.")

    st.markdown("---")
    uploaded_json = st.file_uploader("📥 Importer un brouillon (.json)", type=["json"])
    if uploaded_json is not None:
        try:
            imported_data = json.load(uploaded_json)
            st.session_state['data_imported'] = imported_data
            st.success("✅ Brouillon restauré avec succès !")
        except Exception as e:
            st.error(f"Erreur de lecture du JSON : {e}")

# Fonctions XML Word pour mise en page professionnelle (Bordures & Ombres)
def set_cell_background(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), fill_hex)
    shd.set(qn('w:val'), 'clear')
    tcPr.append(shd)

def set_cell_margins(cell, top=100, bottom=100, left=150, right=150):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def set_cell_border(cell, **kwargs):
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for b_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        if b_name in kwargs:
            edge = OxmlElement(f'w:{b_name}')
            edge.set(qn('w:val'), kwargs[b_name].get('val', 'single'))
            edge.set(qn('w:sz'), str(kwargs[b_name].get('sz', '4')))
            edge.set(qn('w:space'), '0')
            edge.set(qn('w:color'), kwargs[b_name].get('color', 'auto'))
            tcBorders.append(edge)
    tcPr.append(tcBorders)

def add_heading_styled(doc, text, level=1):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    
    r = p.add_run(text)
    r.bold = True
    r.font.name = 'Arial'
    
    if level == 1:
        r.font.size = Pt(12)
        r.font.color.rgb = RGBColor(0x00, 0x33, 0x66) # Bleu Marine Clamart
    elif level == 2:
        r.font.size = Pt(11)
        r.font.color.rgb = RGBColor(0x00, 0x56, 0xB3) # Bleu Moyen
    return p

# -----------------------------------------------------------------------------
# Générateur du Rapport Word Officiel (.docx) Pro & Carré
# -----------------------------------------------------------------------------
def create_docx_report(data, photos_list, pieces_dict, logo_bytes=None):
    doc = docx.Document()
    
    # Marges standardisées 2 cm partout
    for section in doc.sections:
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.8)
        section.right_margin = Inches(0.8)
        
        # En-tête de page discret
        header = section.header
        p_hdr = header.paragraphs[0]
        p_hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        # Insertion du logo dans l'en-tête s'il est fourni
        if logo_bytes:
            try:
                r_img = p_hdr.add_run()
                r_img.add_picture(io.BytesIO(logo_bytes), height=Inches(0.45))
                r_img.add_text("   ")
            except Exception as logo_err:
                pass
        r_h = p_hdr.add_run("Ville de Clamart — DHSST | Rapport d'inspection salubrité")
        r_h.font.name = 'Arial'
        r_h.font.size = Pt(8.5)
        r_h.font.color.rgb = RGBColor(0x88, 0x88, 0x88)
        
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Arial'
    font.size = Pt(10)
    font.color.rgb = RGBColor(0x22, 0x22, 0x22)

    # Date à droite
    p_header = doc.add_paragraph()
    p_header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r_hdr = p_header.add_run(f"Clamart, le {data.get('date_visite_str', date.today().strftime('%d/%m/%Y'))}")
    r_hdr.bold = True
    r_hdr.font.size = Pt(10)

    # Service émetteur
    p_service = doc.add_paragraph()
    r_srv = p_service.add_run("VILLE DE CLAMART\nDirection Hygiène, Sécurité et Santé au Travail\nService Hygiène de l'Habitat")
    r_srv.bold = True
    r_srv.font.color.rgb = RGBColor(0x00, 0x33, 0x66)
    r_srv.font.size = Pt(10.5)

    # Titre Principal Encadré
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(10)
    p_title.paragraph_format.space_after = Pt(15)
    r_title = p_title.add_run("RAPPORT DE VISITE D'HYGIÈNE ET DE SALUBRITÉ DE L'HABITAT")
    r_title.bold = True
    r_title.font.size = Pt(13)
    r_title.font.color.rgb = RGBColor(0x00, 0x33, 0x66)

    # -------------------------------------------------------------------------
    # 1. TABLEAU ÉLÉMENTS D'IDENTIFICATION
    # -------------------------------------------------------------------------
    add_heading_styled(doc, "1. ÉLÉMENTS D'IDENTIFICATION & SAISINE", level=1)
    
    table_id = doc.add_table(rows=5, cols=2)
    table_id.alignment = WD_TABLE_ALIGNMENT.CENTER
    table_id.autofit = False
    col_widths = [Inches(3.5), Inches(3.5)]
    
    hdr_cells = table_id.rows[0].cells
    hdr_cells[0].merge(hdr_cells[1])
    hdr_cells[0].text = "IDENTIFICATION DE L'INSPECTION"
    set_cell_background(hdr_cells[0], "003366")
    set_cell_margins(hdr_cells[0], top=120, bottom=120, left=150, right=150)
    p_h = hdr_cells[0].paragraphs[0]
    p_h.runs[0].font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    p_h.runs[0].font.bold = True
    p_h.runs[0].font.size = Pt(10)
    
    ref_txt = data.get('ref_rapport', 'S.O.')
    date_v_txt = data.get('date_visite_str', 'S.O.')
    adresse_txt = data.get('adresse', 'S.O.') or 'S.O.'
    cadastre_txt = data.get('cadastre', 'S.O.') or 'S.O.'
    proprio_txt = f"{data.get('proprietaire', 'S.O.')}\nCoord. : {data.get('coord_proprio', 'S.O.')}"
    mandat_txt = f"{data.get('mandataire', 'S.O.')}\nCoord. : {data.get('coord_mandataire', 'S.O.')}"
    plaignant_txt = data.get('plaignants', 'S.O.') or 'S.O.'
    saisine_txt = data.get('date_saisine', 'S.O.') or 'S.O.'
    
    row_data = [
        [f"Référence du rapport : {ref_txt}", f"Date de visite : {date_v_txt}"],
        [f"Adresse du logement : {adresse_txt}", f"Réf. cadastrale / Année : {cadastre_txt}"],
        [f"Propriétaire(s) :\n{proprio_txt}", f"Mandataire / Gestionnaire :\n{mandat_txt}"],
        [f"Plaignant(s) / Saisine :\n{plaignant_txt}", f"Date saisine Ville : {saisine_txt}"]
    ]
    
    for i, row in enumerate(row_data):
        cells = table_id.rows[i+1].cells
        for j in range(2):
            cells[j].text = row[j]
            cells[j].width = col_widths[j]
            set_cell_margins(cells[j], top=100, bottom=100, left=120, right=120)
            set_cell_background(cells[j], "F8F9FA" if i % 2 == 0 else "FFFFFF")
            set_cell_border(cells[j], 
                             top={'val': 'single', 'sz': '4', 'color': 'E2E8F0'},
                             bottom={'val': 'single', 'sz': '4', 'color': 'E2E8F0'},
                             left={'val': 'single', 'sz': '4', 'color': 'E2E8F0'},
                             right={'val': 'single', 'sz': '4', 'color': 'E2E8F0'})
            
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    # -------------------------------------------------------------------------
    # 2. CONTEXTE DE L'INTERVENTION / MOTIF DE SAISINE
    # -------------------------------------------------------------------------
    add_heading_styled(doc, "2. CONTEXTE DE L'INTERVENTION", level=1)
    
    table_ctx = doc.add_table(rows=1, cols=1)
    table_ctx.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_ctx = table_ctx.rows[0].cells[0]
    c_ctx.width = Inches(7.0)
    set_cell_background(c_ctx, "F1F5F9")
    set_cell_margins(c_ctx, top=120, bottom=120, left=150, right=150)
    set_cell_border(c_ctx, left={'val': 'single', 'sz': '18', 'color': '003366'})
    
    p_ctx = c_ctx.paragraphs[0]
    r_ctx_title = p_ctx.add_run("Motif de l&rsquo;intervention et contexte de la visite :\n")
    r_ctx_title.bold = True
    r_ctx_title.font.color.rgb = RGBColor(0x00, 0x33, 0x66)
    p_ctx.add_run(data.get("contexte", CONTEXTE_TYPE_PLAINTE))
    
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    # -------------------------------------------------------------------------
    # 3. DESCRIPTIF DU LOGEMENT
    # -------------------------------------------------------------------------
    add_heading_styled(doc, "3. CARACTÉRISTIQUES DU LOGEMENT", level=1)

    table_desc = doc.add_table(rows=6, cols=2)
    table_desc.alignment = WD_TABLE_ALIGNMENT.CENTER
    table_desc.autofit = False
    
    surf_m_val = safe_float(data.get('surface_mesuree', 0))
    surf_m = f"{surf_m_val} m²" if surf_m_val > 0 else "S.O. / Non mesurée"
    
    surf_d_val = safe_float(data.get('surface_declaree', 0))
    surf_d = f"{surf_d_val} m²" if surf_d_val > 0 else "S.O."
    
    hsp_val = safe_float(data.get('hauteur_plafond', 0))
    hsp_txt = f"{hsp_val} m" if hsp_val > 0 else "S.O."
    
    loyer_val = safe_int(data.get('loyer', 0))
    loyer_txt = f"{loyer_val} € ({data.get('mode_paiement', 'S.O.')})" if loyer_val > 0 else "S.O."
    
    desc_rows = [
        [f"Type de logement : {data.get('type_logement', 'S.O.')}", f"Typologie : {data.get('typologie', 'S.O.')}"],
        [f"Surface mesurée : {surf_m}", f"Surface déclarée : {surf_d}"],
        [f"Hauteur sous plafond : {hsp_txt}", f"Éclairage naturel : {data.get('eclairage_naturel', 'S.O.')}"],
        [f"Type de chauffage : {data.get('chauffage', 'S.O.')}", f"Date d'entrée : {data.get('date_entree', 'S.O.') or 'S.O.'}"],
        [f"Loyer + charges : {loyer_txt}", f"Occupants : {data.get('nb_occupants', 'S.O.')} (dont {data.get('nb_enfants', '0')} enfant(s))"],
        [f"Personnes présentes :\n{data.get('personnes_presentes', 'S.O.')}", f"Conditions de visite : {data.get('conditions_visite', 'Normales')}"]
    ]
    
    for i, row in enumerate(desc_rows):
        cells = table_desc.rows[i].cells
        for j in range(2):
            cells[j].text = row[j]
            cells[j].width = col_widths[j]
            set_cell_margins(cells[j], top=80, bottom=80, left=120, right=120)
            set_cell_background(cells[j], "FAFAFA")
            set_cell_border(cells[j], 
                             top={'val': 'single', 'sz': '4', 'color': 'E2E8F0'},
                             bottom={'val': 'single', 'sz': '4', 'color': 'E2E8F0'},
                             left={'val': 'single', 'sz': '4', 'color': 'E2E8F0'},
                             right={'val': 'single', 'sz': '4', 'color': 'E2E8F0'})

    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    # -------------------------------------------------------------------------
    # 4. OBSERVATIONS PAR PIÈCE
    # -------------------------------------------------------------------------
    add_heading_styled(doc, "4. CONSTATS & OBSERVATIONS PAR PIÈCE", level=1)

    valid_pieces = [(k, v) for k, v in pieces_dict.items() if v and str(v).strip()]
    if valid_pieces:
        table_obs = doc.add_table(rows=len(valid_pieces), cols=2)
        table_obs.alignment = WD_TABLE_ALIGNMENT.CENTER
        table_obs.autofit = False
        
        for i, (nom_piece, obs_text) in enumerate(valid_pieces):
            row_cells = table_obs.rows[i].cells
            row_cells[0].width = Inches(2.2)
            row_cells[1].width = Inches(4.8)
            
            row_cells[0].text = nom_piece
            row_cells[1].text = str(obs_text)
            
            set_cell_background(row_cells[0], "F8F9FA")
            set_cell_background(row_cells[1], "FFFFFF")
            
            p_pname = row_cells[0].paragraphs[0]
            if p_pname.runs:
                p_pname.runs[0].font.bold = True
                p_pname.runs[0].font.color.rgb = RGBColor(0x00, 0x33, 0x66)
                p_pname.runs[0].font.size = Pt(9.5)
                
            for j in range(2):
                set_cell_margins(row_cells[j], top=90, bottom=90, left=120, right=120)
                set_cell_border(row_cells[j], 
                                 top={'val': 'single', 'sz': '4', 'color': 'CBD5E1'},
                                 bottom={'val': 'single', 'sz': '4', 'color': 'CBD5E1'},
                                 left={'val': 'single', 'sz': '4', 'color': 'CBD5E1'},
                                 right={'val': 'single', 'sz': '4', 'color': 'CBD5E1'})
    else:
        p_empty = doc.add_paragraph("Aucune observation particulière enregistrée par pièce.")
        p_empty.runs[0].font.italic = True

    doc.add_paragraph().paragraph_format.space_after = Pt(6)

    # -------------------------------------------------------------------------
    # 5. AVIS SANITAIRE (ENCADRÉ DÉDIÉ SÉPARÉ)
    # -------------------------------------------------------------------------
    add_heading_styled(doc, "5. AVIS SANITAIRE DU SERVICE", level=1)

    table_avis = doc.add_table(rows=1, cols=1)
    table_avis.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_avis = table_avis.rows[0].cells[0]
    c_avis.width = Inches(7.0)
    set_cell_background(c_avis, "F1F5F9") # Fond gris/bleu clair institutionnel conforme DHSST
    set_cell_margins(c_avis, top=140, bottom=140, left=160, right=160)
    set_cell_border(c_avis, 
                     top={'val': 'single', 'sz': '4', 'color': 'CBD5E1'},
                     bottom={'val': 'single', 'sz': '4', 'color': 'CBD5E1'},
                     left={'val': 'single', 'sz': '18', 'color': '003366'},
                     right={'val': 'single', 'sz': '4', 'color': 'CBD5E1'})

    p_av = c_avis.paragraphs[0]
    r_av_t = p_av.add_run("ÉVALUATION DES RISQUES POUR LA SANTÉ ET LA SÉCURITÉ :\n")
    r_av_t.bold = True
    r_av_t.font.size = Pt(10.5)
    r_av_t.font.size = Pt(10)
    r_av_t.font.color.rgb = RGBColor(0x00, 0x33, 0x66)
    
    avis_text = data.get("avis_sanitaire", "").strip()
    if not avis_text:
        avis_text = AVIS_SANITAIRE_TYPE_HUMIDITE
    p_av.add_run(avis_text)

    doc.add_paragraph().paragraph_format.space_after = Pt(6)

    # -------------------------------------------------------------------------
    # 6. PRESCRIPTIONS (PROPRIÉTAIRE / LOCATAIRE)
    # -------------------------------------------------------------------------
    add_heading_styled(doc, "6. PRESCRIPTIONS ET MESURES CORRECTIVES", level=1)

    table_presc = doc.add_table(rows=2, cols=1)
    table_presc.alignment = WD_TABLE_ALIGNMENT.CENTER
    
    cell_prop = table_presc.rows[0].cells[0]
    cell_prop.width = Inches(7.0)
    set_cell_background(cell_prop, "FDF2E9")
    set_cell_margins(cell_prop, top=120, bottom=120, left=140, right=140)
    set_cell_border(cell_prop, left={'val': 'single', 'sz': '18', 'color': 'D97706'})
    
    p1 = cell_prop.paragraphs[0]
    r1 = p1.add_run("🔨 Prescriptions à la charge du PROPRIÉTAIRE / BAILLEUR :\n")
    r1.bold = True
    r1.font.color.rgb = RGBColor(0x7C, 0x2D, 0x12)
    p1.add_run(data.get("prescriptions_proprio", "Néant"))

    cell_loc = table_presc.rows[1].cells[0]
    cell_loc.width = Inches(7.0)
    set_cell_background(cell_loc, "EBF5FB")
    set_cell_margins(cell_loc, top=120, bottom=120, left=140, right=140)
    set_cell_border(cell_loc, left={'val': 'single', 'sz': '18', 'color': '0056B3'})
    
    p2 = cell_loc.paragraphs[0]
    r2 = p2.add_run("🧹 Prescriptions à la charge du LOCATAIRE / OCCUPANT :\n")
    r2.bold = True
    r2.font.color.rgb = RGBColor(0x1E, 0x3A, 0x8A)
    p2.add_run(data.get("prescriptions_locataire", "Néant"))

    doc.add_paragraph().paragraph_format.space_after = Pt(6)

    # -------------------------------------------------------------------------
    # 7. CONCLUSION GLOBALE (1er paragraphe spécifique + 3 paragraphes immuables)
    # -------------------------------------------------------------------------
    add_heading_styled(doc, "7. CONCLUSION GLOBALE & SUITES RÈGLEMENTAIRES", level=1)

    table_ccl = doc.add_table(rows=1, cols=1)
    table_ccl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_ccl = table_ccl.rows[0].cells[0]
    c_ccl.width = Inches(7.0)
    set_cell_background(c_ccl, "F1F5F9")
    set_cell_margins(c_ccl, top=120, bottom=120, left=150, right=150)
    set_cell_border(c_ccl, 
                     top={'val': 'single', 'sz': '4', 'color': 'CBD5E1'},
                     bottom={'val': 'single', 'sz': '4', 'color': 'CBD5E1'},
                     left={'val': 'single', 'sz': '18', 'color': '003366'},
                     right={'val': 'single', 'sz': '4', 'color': 'CBD5E1'})

    p_ccl = c_ccl.paragraphs[0]
    ccl_spec = data.get("conclusion_specifique", "").strip()
    if ccl_spec:
        r_cs = p_ccl.add_run(ccl_spec + "\n\n")
        r_cs.bold = True
        r_cs.font.color.rgb = RGBColor(0x00, 0x33, 0x66)
    p_ccl.add_run(PARAGRAPHES_FINAUX_IMMUABLES)

    doc.add_paragraph().paragraph_format.space_after = Pt(4)
    # 8. ANNEXE PHOTOGRAPHIQUE (GRILLE COMPACTE 2x2)
    # -------------------------------------------------------------------------
    if photos_list:
        doc.add_page_break()
        p_photo_title = doc.add_paragraph()
        r_pt = p_photo_title.add_run("ANNEXE PHOTOGRAPHIQUE DE LA VISITE")
        r_pt.bold = True
        r_pt.font.size = Pt(13)
        r_pt.font.color.rgb = RGBColor(0x00, 0x33, 0x66)
        p_photo_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_photo_title.paragraph_format.space_after = Pt(15)

        num_photos = len(photos_list)
        num_rows = (num_photos + 1) // 2
        table_photos = doc.add_table(rows=num_rows, cols=2)
        table_photos.alignment = WD_TABLE_ALIGNMENT.CENTER
        table_photos.autofit = False

        col_widths_p = [Inches(3.4), Inches(3.4)]

        for idx, photo_item in enumerate(photos_list, start=1):
            if len(photo_item) == 3:
                img_bytes, room_name, caption = photo_item
            else:
                img_bytes, caption = photo_item
                room_name = "Général"

            row_idx = (idx - 1) // 2
            col_idx = (idx - 1) % 2
            cell = table_photos.rows[row_idx].cells[col_idx]
            cell.width = col_widths_p[col_idx]
            set_cell_margins(cell, top=60, bottom=60, left=60, right=60)
            set_cell_border(cell, 
                             top={'val': 'single', 'sz': '4', 'color': 'E2E8F0'},
                             bottom={'val': 'single', 'sz': '4', 'color': 'E2E8F0'},
                             left={'val': 'single', 'sz': '4', 'color': 'E2E8F0'},
                             right={'val': 'single', 'sz': '4', 'color': 'E2E8F0'})

            p_img = cell.paragraphs[0]
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.space_before = Pt(4)
            p_img.paragraph_format.space_after = Pt(2)

            try:
                p_img.add_run().add_picture(io.BytesIO(img_bytes), width=Inches(3.0))
                
                p_cap = cell.add_paragraph()
                p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_cap.paragraph_format.space_after = Pt(8)
                
                r_room = p_cap.add_run(f"📍 {room_name}\n")
                r_room.bold = True
                r_room.font.size = Pt(9.5)
                r_room.font.color.rgb = RGBColor(0x00, 0x33, 0x66)
                
                r_cap = p_cap.add_run(f"Photo {idx} : {caption if caption else 'Observation terrain'}")
                r_cap.font.italic = True
                r_cap.font.size = Pt(8.5)
                r_cap.font.color.rgb = RGBColor(0x55, 0x55, 0x55)
            except Exception as img_err:
                st.warning(f"Note photo {idx} : {img_err}")

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

# -----------------------------------------------------------------------------
# Récupération des Données Initiales
# -----------------------------------------------------------------------------
init_data = PRESETS.get(preset_choice, {})
if 'data_imported' in st.session_state:
    init_data = st.session_state['data_imported']

# -----------------------------------------------------------------------------
# Navigation par Onglets Tactiles
# -----------------------------------------------------------------------------
tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs([
    "📋 1. Identification & Contexte", 
    "🏠 2. Logement & Pièces", 
    "🔍 3. Constats / Pièces", 
    "📸 4. Photos Terrain",
    "⚖️ 5. Avis & Prescriptions",
    "📥 6. Exporter Word"
])

data = {}

with tab1:
    st.markdown('<div class="card-box"><div class="card-title">📋 Identification, Saisine & Contexte de l&rsquo;intervention</div>', unsafe_allow_html=True)
    col1, col2 = st.columns(2)
    with col1:
        data['ref_rapport'] = st.text_input("Référence du Rapport", value=init_data.get('ref_rapport', "REP-2026-001"))
        data['date_visite_str'] = st.date_input("Date de la visite", date.today()).strftime("%d/%m/%Y")
        data['adresse'] = st.text_input("Adresse du logement", value=init_data.get('adresse', ''), placeholder="Ex: 12 Rue de Paris, 92140 Clamart")
        data['cadastre'] = st.text_input("Réf. Cadastrale / Année (Optionnel)", value=init_data.get('cadastre', ''), placeholder="Ex: AX 104 - 1972 ou S.O.")
    with col2:
        data['proprietaire'] = st.text_input("Nom & Prénom Propriétaire(s)", value=init_data.get('proprietaire', ''))
        data['coord_proprio'] = st.text_input("Coordonnées Propriétaire", value=init_data.get('coord_proprio', ''))
        
        col_m1, col_m2 = st.columns([3, 1])
        with col_m1:
            data['mandataire'] = st.text_input("Nom Mandataire (Gestionnaire/Syndic)", value=init_data.get('mandataire', 'S.O.'))
        with col_m2:
            if st.button("Mettre S.O.", key="btn_so_mandat"):
                data['mandataire'] = "S.O."
                
        data['coord_mandataire'] = st.text_input("Coordonnées Mandataire", value=init_data.get('coord_mandataire', 'S.O.'))
        data['plaignants'] = st.text_input("Nom & Prénom Plaignant(s)", value=init_data.get('plaignants', ''))
        data['date_saisine'] = st.text_input("Date saisine de la Ville", value=init_data.get('date_saisine', ''), placeholder="Ex: 10/10/2026")

    st.markdown("---")
    st.markdown("##### 📍 Contexte de l&rsquo;intervention / Motif de saisine")
    quick_ctx = st.selectbox("Formules types de contexte :", [
        "Personnalisé / Libellé ci-dessous",
        CONTEXTE_TYPE_PLAINTE,
        CONTEXTE_TYPE_CONTRE_VISITE,
        CONTEXTE_TYPE_SIGNALEMENT
    ])
    val_ctx = init_data.get('contexte', CONTEXTE_TYPE_PLAINTE)
    if quick_ctx != "Personnalisé / Libellé ci-dessous":
        val_ctx = quick_ctx
    data['contexte'] = st.text_area("Préciser le contexte / motif de l&rsquo;intervention :", value=val_ctx, height=85)
    
    st.markdown('</div>', unsafe_allow_html=True)

with tab2:
    st.markdown('<div class="card-box"><div class="card-title">🏠 Caractéristiques du Logement & Personnes Présentes</div>', unsafe_allow_html=True)
    col1, col2 = st.columns(2)
    with col1:
        data['type_logement'] = st.radio("Type de logement", ["Collectif", "Individuel", "S.O."], index=0 if init_data.get('type_logement') == "Collectif" else 1, horizontal=True)
        data['typologie'] = st.selectbox("Typologie du logement", ["T1", "T2", "T3", "T4", "T5", "T6", "Autre", "S.O."], index=["T1", "T2", "T3", "T4", "T5", "T6", "Autre", "S.O."].index(init_data.get('typologie', 'T3')))
        
        data['surface_mesuree'] = st.number_input("Surface mesurée (m²) [0 = S.O.]", min_value=0.0, value=safe_float(init_data.get('surface_mesuree', 45.0), 45.0), step=0.5)
        data['surface_declaree'] = st.number_input("Surface déclarée (m²) [0 = S.O.]", min_value=0.0, value=safe_float(init_data.get('surface_declaree', 48.0), 48.0), step=0.5)
        data['hauteur_plafond'] = st.number_input("Hauteur sous plafond (m) [0 = S.O.]", min_value=0.0, value=safe_float(init_data.get('hauteur_plafond', 2.50), 2.50), step=0.05)
        
        opts_eclairage = ["Insuffisant", "Moyen", "Satisfaisant", "Bon", "S.O."]
        idx_ecl = opts_eclairage.index(init_data.get('eclairage_naturel', 'Satisfaisant')) if init_data.get('eclairage_naturel') in opts_eclairage else 2
        data['eclairage_naturel'] = st.select_slider("Éclairage naturel", options=opts_eclairage, value=opts_eclairage[idx_ecl])
    with col2:
        opts_chauff = ["Gaz individuel", "Gaz collectif", "Électricité", "Fioul / Autres", "S.O."]
        idx_ch = opts_chauff.index(init_data.get('chauffage', 'Gaz individuel')) if init_data.get('chauffage') in opts_chauff else 0
        data['chauffage'] = st.selectbox("Type de chauffage", opts_chauff, index=idx_ch)
        
        data['date_entree'] = st.text_input("Date d'entrée dans le logement", value=init_data.get('date_entree', ''), placeholder="Ex: 01/05/2022 ou S.O.")
        data['loyer'] = st.number_input("Loyer mensuel charges comprises (€) [0 = S.O.]", min_value=0, value=safe_int(init_data.get('loyer', 750), 750))
        data['mode_paiement'] = st.selectbox("Mode de paiement", ["Virement", "Chèque", "Prélèvement", "Espèces", "CAF direct", "S.O."])
        data['nb_occupants'] = st.number_input("Nombre total d'occupants", min_value=1, value=max(1, safe_int(init_data.get('nb_occupants', 3), 3)))
        data['nb_enfants'] = st.number_input("Nombre d'enfants", min_value=0, value=max(0, safe_int(init_data.get('nb_enfants', 1), 1)))
        
        st.markdown("---")
        st.markdown("##### 👥 Personnes présentes lors de la visite (1 personne par ligne dans le rapport)")
        st.caption("Sélectionnez les agents et précisez le nom du locataire / occupant présent :")
        
        col_agent1, col_agent2 = st.columns(2)
        with col_agent1:
            chk_barry = st.checkbox("BARRY Mamadou (Technicien Hygiène & Sécurité)", value=True)
        with col_agent2:
            chk_manouvrier = st.checkbox("MANOUVRIER Perrine (Contrôleuse Hygiène)", value=False)
            
        nom_loc_def = data.get('plaignants', '').strip()
        val_loc_init = nom_loc_def if nom_loc_def else ""
        loc_present_input = st.text_input("Nom du locataire / occupant présent (remplace 'Occupant') :", value=init_data.get('autre_present', val_loc_init), placeholder="Ex: BENOLIEL Arnaud (Locataire)")
        
        agents_list = []
        if chk_barry:
            agents_list.append("BARRY Mamadou (Technicien Hygiène et Sécurité)")
        if chk_manouvrier:
            agents_list.append("MANOUVRIER Perrine (Contrôleuse Hygiène Communale)")
        if loc_present_input and loc_present_input.strip():
            agents_list.append(loc_present_input.strip())
            
        data['personnes_presentes'] = "\n".join(agents_list)
        st.caption("📌 **Liste enregistrée (saut de ligne à l'impression) :**\n" + "\n".join([f"• {p}" for p in agents_list]))
        
        data['conditions_visite'] = st.selectbox("Conditions de visite", ["Normales", "Accès partiel", "Accès refusé", "Contestées", "S.O."])

    st.markdown("---")
    st.subheader("🚪 Configuration dynamique des pièces du logement")
    
    typo_bedrooms_map = {
        "T1": 0, "T2": 1, "T3": 2, "T4": 3, "T5": 4, "T6": 5, "Autre": 1, "S.O.": 1
    }
    nb_chambres_auto = typo_bedrooms_map.get(data['typologie'], 1)
    
    st.info(f"💡 **Détection typologie ({data['typologie']}) :** {nb_chambres_auto} chambre(s) générée(s) automatiquement + pièces de base (Cuisine, Séjour, WC, Salle de bain).")
    
    col_p1, col_p2 = st.columns(2)
    with col_p1:
        data['nb_chambres'] = st.number_input("Nombre de chambres à inspecter", min_value=0, max_value=10, value=max(0, safe_int(init_data.get('nb_chambres', nb_chambres_auto), nb_chambres_auto)))
        
    with col_p2:
        extra_options_preset = ["Buanderie", "Cave", "Garage", "Cellier", "Dressing", "Balcon / Terrasse", "Combles", "Entrée / Couloir", "Débarras", "Mezzanine"]
        data['extra_pieces_selected'] = st.multiselect(
            "➕ Ajouter des pièces annexes (sélection rapide) :",
            options=extra_options_preset,
            default=init_data.get('extra_pieces_selected', [])
        )
    
    custom_piece_input = st.text_input("✍️ Ajouter une autre pièce personnalisée (ex: Véranda, Atelier, Chaufferie...)", value="", placeholder="Tapez le nom de la pièce et appuyez sur Entrée")
    if 'custom_pieces_list' not in st.session_state:
        st.session_state['custom_pieces_list'] = init_data.get('custom_pieces_list', [])
        
    if custom_piece_input and custom_piece_input.strip() not in st.session_state['custom_pieces_list']:
        st.session_state['custom_pieces_list'].append(custom_piece_input.strip())
        st.success(f"Pièce '{custom_piece_input.strip()}' ajoutée !")

    if st.session_state['custom_pieces_list']:
        st.caption(f"📌 Pièces personnalisées ajoutées : {', '.join(st.session_state['custom_pieces_list'])}")
        if st.button("🗑️ Réinitialiser les pièces personnalisées"):
            st.session_state['custom_pieces_list'] = []
            st.rerun()

    data['custom_pieces_list'] = st.session_state['custom_pieces_list']
    st.markdown('</div>', unsafe_allow_html=True)

# -----------------------------------------------------------------------------
# Construction de la Liste Complète Dynamique des Pièces
# -----------------------------------------------------------------------------
active_pieces = [
    ("cuisine", "Cuisine"),
    ("sejour", "Séjour"),
    ("wc", "WC"),
    ("sdb", "Salle de bain")
]

for ch_idx in range(1, int(data.get('nb_chambres', 1)) + 1):
    active_pieces.append((f"ch{ch_idx}", f"Chambre {ch_idx}"))

for ext_p in data['extra_pieces_selected']:
    slug_ext = ext_p.lower().replace(" ", "_").replace("/", "_")
    active_pieces.append((f"ext_{slug_ext}", ext_p))

for cust_p in data['custom_pieces_list']:
    slug_cust = cust_p.lower().replace(" ", "_").replace("/", "_")
    active_pieces.append((f"cust_{slug_cust}", cust_p))

with tab3:
    st.markdown('<div class="card-box"><div class="card-title">🔍 Constats & Observations par pièce</div>', unsafe_allow_html=True)
    st.info(f"💡 **{len(active_pieces)} pièce(s) active(s)** détectée(s) pour cette inspection. Cochez les désordres fréquents pour pré-remplir les synthèses.")
    
    def render_piece_section(key_prefix, piece_name):
        st.markdown(f"##### 🚪 {piece_name}")
        quick_tags = st.multiselect(
            f"Désordres récurrents : {piece_name}",
            ["Humidité / Infiltrations", "Traces de moisissures", "Ventilation défectueuse/obstruée", "Problème d'étanchéité fenêtre", "Électricité vétuste/dangereuse", "Revêtement détérioré", "Manque de chauffage"],
            key=f"tags_{key_prefix}"
        )
        base_obs = init_data.get(f"obs_{key_prefix}", "")
        if quick_tags:
            tag_str = f"Tags: {', '.join(quick_tags)}. "
            if tag_str not in base_obs:
                base_obs = tag_str + base_obs
        txt_obs = st.text_area(f"Observations détaillées - {piece_name}", value=base_obs, key=f"txt_{key_prefix}", height=95)
        return txt_obs

    pieces_observations_dict = {}
    
    for key_prefix, piece_name in active_pieces:
        obs_val = render_piece_section(key_prefix, piece_name)
        data[f"obs_{key_prefix}"] = obs_val
        if obs_val and obs_val.strip():
            pieces_observations_dict[piece_name] = obs_val

    st.markdown("##### 📝 Autres pièces / Remarques d'ensemble")
    obs_autres = st.text_area("Remarques complémentaires d'ensemble", value=init_data.get('obs_autres', ''), height=80)
    data['obs_autres'] = obs_autres
    if obs_autres and obs_autres.strip():
        pieces_observations_dict["Autres / Remarques complémentaires"] = obs_autres

    st.markdown('</div>', unsafe_allow_html=True)

with tab4:
    st.markdown('<div class="card-box"><div class="card-title">📸 Photos Terrain & Annexe Photographique</div>', unsafe_allow_html=True)
    st.caption("Prenez des clichés avec l'appareil photo de la tablette ou joignez des fichiers images, puis associez chaque photo à sa pièce.")
    
    room_options = [piece_name for _, piece_name in active_pieces] + ["Général / Logement"]
    
    col_cam, col_upload = st.columns(2)
    photos_captured = []
    
    with col_cam:
        st.markdown("##### 📷 Caméra en direct")
        camera_photo = st.camera_input("Prendre une photo")
        if camera_photo:
            room_cam = st.selectbox("Pièce concernée (Caméra)", room_options, index=0, key="room_cam_sel")
            cap_cam = st.text_input("Légende / Observation photo", value="Constat terrain", key="cap_cam_txt")
            photos_captured.append((camera_photo.getvalue(), room_cam, cap_cam))
            st.image(camera_photo, caption=f"Aperçu caméra [{room_cam}] : {cap_cam}", width=280)

    with col_upload:
        st.markdown("##### 🖼️ Fichiers images")
        uploaded_files = st.file_uploader("Sélectionner une ou plusieurs photos", type=["jpg", "jpeg", "png"], accept_multiple_files=True)
        if uploaded_files:
            for idx, file in enumerate(uploaded_files):
                st.markdown(f"**Photo {idx+1} : {file.name}**")
                col_img_up, col_meta_up = st.columns([1, 2])
                with col_img_up:
                    st.image(file, width=140)
                with col_meta_up:
                    room_file = st.selectbox(f"Pièce pour {file.name}", room_options, index=0, key=f"room_file_{idx}")
                    cap_file = st.text_input(f"Légende / Observation", value=f"Photo - {file.name}", key=f"cap_file_{idx}")
                    photos_captured.append((file.getvalue(), room_file, cap_file))
                st.markdown("---")
    st.markdown('</div>', unsafe_allow_html=True)

with tab5:
    st.markdown('<div class="card-box"><div class="card-title">⚖️ Avis Sanitaire, Prescriptions & Conclusion</div>', unsafe_allow_html=True)
    
    st.markdown("### ☣️ 1. Avis Sanitaire (Encadré dédié dans le rapport)")
    quick_avis = st.selectbox("Préréglages d'avis sanitaire :", [
        "Personnalisé / Libellé ci-dessous",
        AVIS_SANITAIRE_TYPE_HUMIDITE,
        AVIS_SANITAIRE_TYPE_ELECTRICITE,
        AVIS_SANITAIRE_TYPE_VENTILATION,
        AVIS_SANITAIRE_TYPE_CONFORME
    ])
    val_avis = init_data.get('avis_sanitaire', AVIS_SANITAIRE_TYPE_HUMIDITE)
    if quick_avis != "Personnalisé / Libellé ci-dessous":
        val_avis = quick_avis
    data['avis_sanitaire'] = st.text_area("Formulation de l'Avis Sanitaire du Service :", value=val_avis, height=110)
    
    st.markdown("---")
    st.markdown("### 🔨 2. Prescriptions")
    col1, col2 = st.columns(2)
    with col1:
        st.markdown("##### À charge du PROPRIÉTAIRE / BAILLEUR")
        quick_prop = st.multiselect(
            "Prescriptions types (Propriétaire)",
            ["Remise en état du système de ventilation (VMC/Grilles)", "Traitement des infiltrations d'eau en façade/toiture", "Remise aux normes de l'installation électrique", "Changement du corps de chauffe / Radiateurs", "Réparation de la plomberie et fuites sous évier"]
        )
        base_p = init_data.get("prescriptions_proprio", "")
        if quick_prop:
            base_p += "\n• " + "\n• ".join(quick_prop)
        data['prescriptions_proprio'] = st.text_area("Prescriptions propriétaire détaillées", value=base_p, height=130)
        
    with col2:
        st.markdown("##### À charge du LOCATAIRE / OCCUPANT")
        quick_loc = st.multiselect(
            "Prescriptions types (Locataire)",
            ["Nettoyage et désinfection des moisissures", "Aération régulière du logement (2x10min/jour)", "Entretien et désobstruction des bouches d'aération", "Dégagement des encombrants dans le logement"]
        )
        base_l = init_data.get("prescriptions_locataire", "")
        if quick_loc:
            base_l += "\n• " + "\n• ".join(quick_loc)
        data['prescriptions_locataire'] = st.text_area("Prescriptions locataire détaillées", value=base_l, height=130)

    st.markdown("---")
    st.markdown("### 📜 3. Conclusion du Rapport")
    st.info("ℹ️ **Information :** Les 3 derniers paragraphes réglementaires de la conclusion (délai de 2 mois, contre-visite HSST et suites juridiques) sont **immuables et automatiquement insérés** en fin de document Word. Vous pouvez saisir ci-dessous un 1er paragraphe spécifique au cas si nécessaire.")
    
    data['conclusion_specifique'] = st.text_area("Paragraphe de synthèse spécifique (Optionnel) :", value=init_data.get("conclusion_specifique", ""), height=90, placeholder="Ex: La présence de moisissures observée dans le logement est susceptible de porter atteinte à la santé des occupants...")

    st.markdown('</div>', unsafe_allow_html=True)

with tab6:
    st.markdown('<div class="card-box"><div class="card-title">📥 Génération & Exports Officiels</div>', unsafe_allow_html=True)
    
    col_exp1, col_exp2 = st.columns(2)
    
    with col_exp1:
        st.markdown("### 📄 Rapport Word Officiel (.docx)")
        if photos_captured:
            st.success(f"📸 **{len(photos_captured)} photo(s)** prêtes à être intégrées dans l'annexe photographique en grille 2x2.")
            
        docx_buffer = create_docx_report(data, photos_captured, pieces_observations_dict, logo_bytes=logo_bytes_to_use)
        raw_ref = str(data.get('ref_rapport', 'Saisie'))
        clean_ref = "".join(c for c in raw_ref if c.isalnum() or c in ('-', '_')).strip()
        if not clean_ref:
            clean_ref = "Saisie"
        file_name_docx = f"Rapport_Hygiene_{clean_ref}.docx"
        
        st.download_button(
            label="📥 Télécharger le Rapport Officiel (.docx)",
            data=docx_buffer.getvalue(),
            file_name=file_name_docx,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )
        
    with col_exp2:
        st.markdown("### 💾 Sauvegarde du Brouillon (.json)")
        st.caption("Générez le fichier JSON pour reprendre la saisie ultérieurement ou la sauvegarder.")
        
        export_payload = data.copy()
        export_payload['pieces_observations_dict'] = pieces_observations_dict
        
        json_str = json.dumps(export_payload, ensure_ascii=False, indent=2)
        json_bytes = json_str.encode('utf-8')
        file_name_json = f"Brouillon_{clean_ref}.json"
        
        st.download_button(
            label="💾 Exporter le Brouillon (.json)",
            data=json_bytes,
            file_name=file_name_json,
            mime="application/json"
        )
    st.markdown('</div>', unsafe_allow_html=True)

st.markdown("---")
st.caption("Ville de Clamart — Direction Hygiène, Sécurité et Santé au Travail | Application officielle développée pour les inspecteurs de l&rsquo;habitat.")

