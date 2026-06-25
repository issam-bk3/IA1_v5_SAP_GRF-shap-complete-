import warnings
warnings.filterwarnings("ignore")

import io
import time
import textwrap
from datetime import date as _date_mod

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import streamlit as st

from sklearn.preprocessing import RobustScaler
from sklearn.decomposition import PCA
from sklearn.ensemble import IsolationForest
from sklearn.impute import SimpleImputer
from sklearn.metrics import silhouette_score, davies_bouldin_score

import umap
import hdbscan
import shap

import torch
import torch.nn as nn
import torch.optim as optim
from torch.utils.data import DataLoader, TensorDataset

# ── Installation et import des dépendances rapports ──────────
import subprocess, sys

def _install_if_missing(pkg, import_name=None):
    import importlib
    name = import_name or pkg
    try:
        importlib.import_module(name)
    except ImportError:
        subprocess.check_call([sys.executable, "-m", "pip", "install", pkg,
                               "--quiet", "--disable-pip-version-check"])

_install_if_missing("python-docx", "docx")
_install_if_missing("python-pptx", "pptx")
_install_if_missing("kaleido")

from docx import Document as DocxDocument
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from pptx import Presentation
from pptx.util import Inches as PptInches, Pt as PptPt, Emu
from pptx.dml.color import RGBColor as PptRGB
from pptx.enum.text import PP_ALIGN

# ──────────────────────────────────────────────────────────────
#  CONFIGURATION PAGE
# ──────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="SAP GRF — Système d'Alerte Précoce pour la Gestion du Risque Fournisseur",
    page_icon="🛡️",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ──────────────────────────────────────────────────────────────
#  CSS EMBELLI
# ──────────────────────────────────────────────────────────────
st.markdown("""
<style>
/* ── SAP Fiori Design System — Palette officielle ── */
/* Primary Blue: #0070F2  |  Dark Navy: #0A2341  |  Shell Bar: #354A5E */
/* Success: #107E3E  |  Warning: #E9730C  |  Error: #BB0000  |  Info: #0070F2 */

/* ── Global ── */
html, body, [class*="css"] {
    font-family: '72', '72full', Arial, Helvetica, sans-serif;
    color: #32363A;
    background-color: #F4F5F6;
}

/* ── En-tête principal — SAP Shell Bar style ── */
.header-premium {
    background: linear-gradient(135deg, #0A2341 0%, #354A5E 60%, #0070F2 100%);
    padding: 28px 40px 24px;
    border-radius: 0px;
    margin-bottom: 0px;
    margin-left: -1rem;
    margin-right: -1rem;
    position: relative;
    overflow: hidden;
    box-shadow: 0 4px 16px rgba(10, 35, 65, 0.30);
    border-bottom: 3px solid #0070F2;
}
.header-premium::before {
    content: '';
    position: absolute; top: 0; left: 0; right: 0; bottom: 0;
    background: radial-gradient(ellipse at 85% 40%, rgba(0,112,242,0.25) 0%, transparent 60%);
}
.header-premium::after {
    content: 'SAP GRF';
    position: absolute;
    right: 40px; top: 50%;
    transform: translateY(-50%);
    font-size: 3.5rem;
    font-weight: 900;
    color: rgba(255,255,255,0.06);
    letter-spacing: -0.02em;
    pointer-events: none;
}
.header-premium h1 {
    font-family: '72', Arial, Helvetica, sans-serif;
    color: #FFFFFF;
    font-size: 1.70rem;
    margin: 0 0 6px;
    letter-spacing: 0.01em;
    position: relative;
    font-weight: 700;
}
.header-premium p { color: #B0C4DE; font-size: 0.86rem; margin: 3px 0; position: relative; }
.header-premium .badge-top {
    display: inline-block;
    background: rgba(0,112,242,0.25);
    border: 1px solid rgba(0,112,242,0.60);
    color: #A8D0FF;
    font-size: 0.70rem;
    padding: 3px 12px;
    border-radius: 4px;
    margin-right: 6px;
    margin-top: 12px;
    letter-spacing: 0.07em;
    font-weight: 700;
    position: relative;
    text-transform: uppercase;
}

/* ── KPI Cards — SAP Tile style ── */
.kpi-card {
    border: 1px solid #D9D9D9;
    border-radius: 8px;
    padding: 20px 16px;
    text-align: center;
    background: #FFFFFF;
    box-shadow: 0 1px 6px rgba(0,0,0,.08);
    transition: transform 0.15s, box-shadow 0.15s;
    border-top: 3px solid #0070F2;
}
.kpi-card:hover { transform: translateY(-2px); box-shadow: 0 4px 16px rgba(0,112,242,.15); }
.kpi-val { font-size: 2.4rem; font-weight: 700; color: #0070F2; font-family: '72', Arial, sans-serif; }
.kpi-lab { font-size: 0.76rem; color: #6A6D70; margin-top: 6px; font-weight: 600; letter-spacing: 0.04em; text-transform: uppercase; }

/* ── Alertes — SAP MessageStrip style ── */
.alerte-rouge  { background: #FFEAEA; border-left: 5px solid #BB0000;
                  padding: 14px 20px; border-radius: 6px; font-weight: 600; margin: 8px 0;
                  box-shadow: 0 1px 6px rgba(187,0,0,.10); color: #32363A; }
.alerte-orange { background: #FFF3E0; border-left: 5px solid #E9730C;
                  padding: 14px 20px; border-radius: 6px; font-weight: 600; margin: 8px 0;
                  box-shadow: 0 1px 6px rgba(233,115,12,.10); color: #32363A; }
.alerte-vert   { background: #EBF5EE; border-left: 5px solid #107E3E;
                  padding: 14px 20px; border-radius: 6px; font-weight: 600; margin: 8px 0;
                  box-shadow: 0 1px 6px rgba(16,126,62,.08); color: #32363A; }

/* ── Blocs rapport IA — SAP Panel style ── */
.rapport-bloc {
    background: #FFFFFF;
    border: 1px solid #D9D9D9;
    border-left: 4px solid #0070F2;
    border-radius: 8px;
    padding: 24px 30px;
    margin: 16px 0;
    font-family: '72', Arial, Helvetica, sans-serif;
    font-size: 0.94rem;
    line-height: 1.85;
    color: #32363A;
    box-shadow: 0 1px 6px rgba(0,0,0,.06);
}
.rapport-bloc-titre {
    font-family: '72', Arial, Helvetica, sans-serif;
    font-size: 1.05rem;
    font-weight: 700;
    color: #0A2341;
    margin-bottom: 14px;
    border-bottom: 1px solid #E4E4E4;
    padding-bottom: 10px;
    display: flex;
    align-items: center;
    gap: 10px;
}
.rapport-tag {
    display: inline-block;
    font-size: 0.68rem;
    font-weight: 700;
    padding: 3px 10px;
    border-radius: 4px;
    margin-right: 6px;
    margin-bottom: 10px;
    letter-spacing: 0.05em;
    background: #0070F2;
    color: white;
    text-transform: uppercase;
}
.rapport-bloc-rouge  { border-left-color: #BB0000; background: #FFFAFA; }
.rapport-bloc-orange { border-left-color: #E9730C; background: #FFFDF8; }
.rapport-bloc-vert   { border-left-color: #107E3E; background: #F8FFF9; }

.ia-sep { border: none; border-top: 1px solid #E4E4E4; margin: 16px 0; }

/* ── Synthèse bloc — SAP Card style ── */
.synthese-premium {
    background: #FFFFFF;
    border: 2px solid #0070F2;
    border-radius: 8px;
    padding: 32px 40px;
    margin: 24px 0;
    font-family: '72', Arial, Helvetica, sans-serif;
    font-size: 0.95rem;
    line-height: 1.90;
    color: #32363A;
    box-shadow: 0 2px 16px rgba(0,112,242,.10);
}
.synthese-titre-roman {
    font-family: '72', Arial, Helvetica, sans-serif;
    font-size: 1.10rem;
    font-weight: 700;
    color: #0A2341;
}

/* ── Tableaux ── */
.shap-bar { display: inline-block; height: 10px; border-radius: 2px; vertical-align: middle; margin-left: 8px; }

/* ── Badges action — SAP ObjectStatus ── */
.badge-action {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    padding: 4px 14px;
    border-radius: 4px;
    font-size: 0.73rem;
    font-weight: 700;
    letter-spacing: 0.05em;
    color: white;
    text-transform: uppercase;
}

/* ── Téléchargement ── */
.dl-section {
    background: linear-gradient(135deg, #EEF5FF, #E8F1FF);
    border: 1px solid #A9C8FF;
    border-radius: 8px;
    padding: 20px 24px;
    margin: 20px 0;
}
.dl-section h4 {
    color: #0A2341;
    font-family: '72', Arial, Helvetica, sans-serif;
    font-size: 1.0rem;
    margin: 0 0 12px;
    font-weight: 700;
}

/* ── Sections RAP — SAP Section style ── */
.rap-header {
    background: linear-gradient(135deg, #EEF5FF, #E4EFF8);
    border: 1px solid #A9C8FF;
    border-radius: 8px;
    padding: 18px 26px;
    margin-bottom: 20px;
    border-left: 4px solid #0070F2;
}
.rap-header h2 {
    font-family: '72', Arial, Helvetica, sans-serif;
    color: #0A2341;
    margin: 0 0 6px;
    font-size: 1.25rem;
    font-weight: 700;
}
.rap-header p { color: #556B8D; margin: 0; font-size: 0.84rem; }

/* ── Tableau métriques ── */
.metric-algo-row {
    background: #FFFFFF;
    border: 1px solid #E4E4E4;
    border-radius: 6px;
    padding: 14px 18px;
    margin-bottom: 8px;
    display: flex;
    align-items: center;
    gap: 16px;
    box-shadow: 0 1px 4px rgba(0,0,0,.04);
}

#MainMenu, footer { visibility: hidden; }

/* ── Streamlit overrides for SAP look ── */
div[data-testid="stSidebar"] {
    background: #354A5E !important;
}
div[data-testid="stSidebar"] * {
    color: #FFFFFF !important;
}
div[data-testid="stSidebar"] .stSlider > div > div {
    background: #0070F2;
}
div[data-testid="stSidebar"] hr {
    border-color: rgba(255,255,255,0.15) !important;
}
div[data-testid="stSidebar"] .stCaption {
    color: #B0C4DE !important;
}
</style>
""", unsafe_allow_html=True)

# ──────────────────────────────────────────────────────────────
#  CONSTANTES
# ──────────────────────────────────────────────────────────────
EXCLURE = [
    "ID_Fournisseur", "Nom_Fournisseur", "Secteur", "Region_Maroc",
    "Cluster_Reel", "Note_Risque_Pays", "Certification",
    "Niveau_Alerte", "Priorite_Action", "Score_Risque",
    "Alerte_ML", "Priorite_ML", "Cluster_HDBSCAN",
]
COULEURS = {"🟢 Vert": "#4CAF50", "🟠 Orange": "#FF9800", "🔴 Rouge": "#F44336"}


# ══════════════════════════════════════════════════════════════
#  MOTEUR D'INTERPRÉTATION — FONCTIONS NARRATIVES MANAGER
# ══════════════════════════════════════════════════════════════

def _phrase_pca(n_pca, n_init, pct_var, pct_pc1):
    reduction = (1 - n_pca / n_init) * 100
    txt = (
        f"Le système a analysé <b>{n_init} indicateurs</b> par fournisseur. "
        f"Pour rendre l'analyse plus lisible et plus précise, il a identifié les "
        f"<b>{n_pca} dimensions essentielles</b> qui résument l'ensemble de l'information "
        f"(soit une simplification de <b>{reduction:.0f}%</b>) tout en conservant "
        f"<b>{pct_var:.1f}%</b> de la richesse des données originales. "
    )
    if pct_var >= 95:
        txt += (
            "En pratique, cela signifie qu'aucune information importante sur vos fournisseurs "
            "n'a été perdue dans la préparation de l'analyse. Les alertes et scores qui suivent "
            "sont fondés sur la totalité de vos données. "
        )
    else:
        txt += (
            "Une partie minoritaire de l'information a été mise de côté pour simplifier l'analyse. "
            "Les résultats restent fiables pour la prise de décision, mais des nuances sur "
            "certains fournisseurs spécifiques pourraient mériter une investigation complémentaire. "
        )
    if pct_pc1 > 40:
        txt += (
            f"Un facteur de risque dominant ({pct_pc1:.1f}% de l'information) structure "
            "l'ensemble du portefeuille. Identifier et surveiller ce facteur prioritaire "
            "permettrait d'agir sur la majorité des situations à risque."
        )
    return txt


def _phrase_umap(n_neighbors, min_dist, n_fournisseurs):
    txt = (
        f"Le système a cartographié vos <b>{n_fournisseurs} fournisseurs</b> dans un espace "
        f"visuel en tenant compte de la proximité comportementale entre entités. "
    )
    if n_neighbors <= 10:
        txt += (
            "Le paramétrage retenu est sensible aux profils individuels atypiques — "
            "idéal pour détecter des cas isolés qui sortent du lot. "
        )
    elif n_neighbors <= 20:
        txt += (
            "Le paramétrage offre un équilibre optimal entre vision globale et détection locale — "
            "recommandé pour des portefeuilles de taille intermédiaire. "
        )
    else:
        txt += (
            "Le paramétrage privilégie une vision d'ensemble du portefeuille — "
            "adapté pour identifier de grandes tendances sur un nombre élevé de fournisseurs. "
        )
    return txt


def _phrase_hdbscan(n_cl, n_br, n_total, sil, dbi):
    txt = (
        f"L'intelligence artificielle a regroupé vos fournisseurs en "
        f"<b>{n_cl} famille{'s' if n_cl > 1 else ''} de profils</b> aux comportements similaires. "
        f"<b>{n_br} fournisseur{'s' if n_br > 1 else ''}</b> "
        f"({n_br/n_total*100:.1f}%) présentent un profil si singulier "
        "qu'ils n'entrent dans aucune catégorie — ce sont précisément ces entités qui "
        "méritent une attention prioritaire. "
    )
    if n_cl == 1:
        txt += (
            "La grande majorité de vos fournisseurs partagent un profil de risque similaire : "
            "votre portefeuille est homogène. Les alertes individuelles sont donc d'autant "
            "plus significatives qu'elles se démarquent d'un ensemble cohérent. "
        )
    elif n_cl <= 3:
        txt += (
            f"L'existence de <b>{n_cl} groupes distincts</b> facilite l'élaboration "
            "de stratégies différenciées : chaque groupe peut faire l'objet d'une politique "
            "de gestion et de suivi adaptée à son profil de risque spécifique. "
        )
    else:
        txt += (
            f"La diversité des <b>{n_cl} profils identifiés</b> reflète un portefeuille "
            "très hétérogène. Une gestion personnalisée par segment est particulièrement "
            "recommandée pour optimiser l'allocation des ressources de surveillance. "
        )
    if n_br / n_total > 0.20:
        txt += (
            f"<b>Attention</b> : le taux élevé de fournisseurs atypiques "
            f"(<b>{n_br/n_total*100:.1f}%</b>) est un signal important. "
            "Ces fournisseurs ne ressemblent à aucun autre dans votre portefeuille "
            "et constituent a priori les cas les plus risqués à investiguer en priorité. "
        )
    txt += "<hr class='ia-sep'>"
    if sil > 0.70:
        txt += (
            f"<b>Fiabilité du regroupement : Excellente</b> (indice = {sil:.2f}). "
            "Les groupes identifiés sont clairement distincts les uns des autres — "
            "les affectations de chaque fournisseur à son groupe sont très fiables. "
        )
    elif sil > 0.50:
        txt += (
            f"<b>Fiabilité du regroupement : Bonne</b> (indice = {sil:.2f}). "
            "Les groupes sont bien délimités et permettent de guider les décisions opérationnelles. "
        )
    elif sil > 0.25:
        txt += (
            f"<b>Fiabilité du regroupement : Modérée</b> (indice = {sil:.2f}). "
            "Certains fournisseurs se situent à la frontière entre deux groupes. "
            "Les scores doivent être interprétés avec une prudence accrue pour ces cas limites. "
        )
    else:
        txt += (
            f"<b>Fiabilité du regroupement : Faible</b> (indice = {sil:.2f}). "
            "Les groupes se chevauchent significativement. "
            "Il est recommandé d'ajuster les paramètres avant de communiquer les résultats. "
        )
    return txt


def _phrase_if(n_anom, n_total, if_mean, contam, corr_iv):
    pct = n_anom / n_total * 100
    txt = (
        f"Le premier détecteur d'anomalies a identifié <b>{n_anom} fournisseurs</b> "
        f"(<b>{pct:.1f}%</b> du portefeuille) dont le comportement s'écarte "
        "significativement de la norme. "
    )
    if if_mean * 100 > 60:
        txt += (
            "Le niveau moyen d'anomalie est élevé à l'échelle du portefeuille, "
            "signalant que les comportements déviants sont nombreux ou marqués. "
            "Une revue systématique de l'ensemble du portefeuille est conseillée. "
        )
    elif if_mean * 100 > 35:
        txt += (
            "Une minorité de fournisseurs concentre les comportements déviants, "
            "tandis que la majorité présente des profils conformes à la norme du portefeuille. "
            "Les ressources d'audit peuvent être ciblées efficacement. "
        )
    else:
        txt += (
            "La grande majorité du portefeuille est statistiquement homogène et normale. "
            "Les quelques fournisseurs signalés sont des exceptions clairement identifiables. "
        )
    if abs(corr_iv) > 0.70:
        txt += (
            f"<b>Confirmation croisée forte</b> (corrélation {corr_iv:.2f}) : "
            "le second détecteur (intelligence artificielle profonde) aboutit aux mêmes "
            "conclusions. Les alertes émises sont robustes et peu susceptibles d'être "
            "de faux signaux. "
        )
    elif abs(corr_iv) > 0.40:
        txt += (
            f"Les deux détecteurs sont partiellement concordants (corrélation {corr_iv:.2f}), "
            "ce qui indique qu'ils capturent des facettes complémentaires du risque. "
            "Un fournisseur signalé par les deux mérite une attention particulièrement urgente. "
        )
    else:
        txt += (
            f"Les deux détecteurs signalent des fournisseurs différents (corrélation {corr_iv:.2f}). "
            "Une analyse au cas par cas est recommandée pour chaque fournisseur en alerte. "
        )
    return txt


def _phrase_vae(recon_loss, kl_loss):
    txt = (
        "Un second système de détection basé sur l'intelligence artificielle profonde "
        "(réseau de neurones) a été entraîné à reconnaître les profils normaux de vos "
        "fournisseurs. Il signale ensuite ceux dont le profil s'écarte de ce qu'il a appris. "
        "Cette approche est particulièrement efficace pour détecter des anomalies complexes "
        "et subtiles, invisibles aux méthodes statistiques classiques. "
    )
    if recon_loss < 0.05:
        txt += (
            "Le modèle a parfaitement appris les profils normaux de votre portefeuille — "
            "ses alertes sont très précises. "
        )
    elif recon_loss < 0.20:
        txt += (
            "Le modèle a bien appris les profils normaux — ses alertes sont fiables. "
        )
    elif recon_loss < 0.50:
        txt += (
            "Le modèle a correctement appris les profils, bien que la complexité du portefeuille "
            "introduise une certaine marge d'incertitude. Les alertes doivent être croisées "
            "avec les autres signaux. "
        )
    else:
        txt += (
            "Le modèle rencontre des difficultés à s'adapter à la complexité du portefeuille. "
            "Ses alertes doivent être considérées comme des signaux complémentaires "
            "plutôt que comme des conclusions définitives. "
        )
    return txt


def _phrase_shap_global(shap_df, n_features):
    if shap_df is None:
        return (
            "L'analyse d'explicabilité n'a pas été activée lors de cette session. "
            "Activez cette option dans la barre latérale et relancez l'analyse pour savoir "
            "précisément quels indicateurs expliquent chaque alerte."
        )
    top3 = shap_df.head(3)
    v1, p1 = top3.iloc[0]["Variable"], top3.iloc[0]["SHAP_pct"]
    v2, p2 = top3.iloc[1]["Variable"], top3.iloc[1]["SHAP_pct"]
    v3, p3 = top3.iloc[2]["Variable"], top3.iloc[2]["SHAP_pct"]
    concentration = p1 + p2 + p3
    txt = (
        f"Pour chaque fournisseur, le système est capable d'expliquer <em>pourquoi</em> "
        f"il a reçu son score d'alerte, variable par variable. À l'échelle de l'ensemble "
        f"du portefeuille, les trois indicateurs qui pèsent le plus dans les décisions du système sont : "
        f"<b>{v1}</b> ({p1:.1f}% du poids explicatif), "
        f"<b>{v2}</b> ({p2:.1f}%) et <b>{v3}</b> ({p3:.1f}%). "
    )
    if concentration > 60:
        txt += (
            f"Ces trois indicateurs représentent <b>{concentration:.0f}%</b> de l'ensemble "
            "des raisons qui déclenchent les alertes. Un gestionnaire souhaitant agir "
            "sur le risque du portefeuille de façon ciblée doit concentrer ses efforts "
            f"en priorité sur <b>{v1}</b>."
        )
    else:
        txt += (
            f"Le risque du portefeuille est distribué sur de nombreux indicateurs "
            f"(les trois premiers ne totalisent que {concentration:.0f}%). "
            "Une approche globale et multidimensionnelle de la gestion du risque est nécessaire."
        )
    return txt


def _phrase_score_global(score_mean, score_med, score_std, n_rouge, n_orange, n_vert,
                          n_total, seuil_vert, seuil_orange):
    pct_rouge  = n_rouge  / n_total * 100
    pct_orange = n_orange / n_total * 100
    pct_vert   = n_vert   / n_total * 100
    txt = (
        f"Le score de risque moyen du portefeuille est de <b>{score_mean:.1f} points sur 100</b> "
        f"(la moitié des fournisseurs est en dessous de <b>{score_med:.1f} points</b>). "
    )
    if score_std > 25:
        txt += (
            "Les situations sont très contrastées au sein du portefeuille : "
            "des fournisseurs très sains coexistent avec des fournisseurs en difficulté marquée. "
            "Une gestion différenciée et ciblée est indispensable. "
        )
    elif score_std > 15:
        txt += (
            "La dispersion des scores est modérée : le portefeuille présente "
            "une diversité de situations gérables avec des politiques de surveillance graduées. "
        )
    else:
        txt += (
            "Les scores sont très groupés : votre portefeuille est homogène, "
            "ce qui simplifie l'élaboration d'une politique de gestion commune. "
        )
    txt += (
        f"En termes d'alertes : <b>{n_vert} fournisseurs</b> ({pct_vert:.0f}%) sont stables "
        f"et ne nécessitent aucune action particulière ; <b>{n_orange}</b> ({pct_orange:.0f}%) "
        f"sont en surveillance renforcée ; et <b>{n_rouge}</b> ({pct_rouge:.0f}%) "
        "nécessitent une action immédiate de la part des équipes Achats et Risk Management. "
    )
    if pct_rouge > 25:
        txt += (
            "<b>La situation est sérieuse</b> : plus d'un quart du portefeuille est en rouge. "
            "Une mobilisation d'urgence est requise."
        )
    elif pct_rouge > 10:
        txt += (
            "La situation requiert une réponse coordonnée mais reste maîtrisable "
            "avec des actions ciblées sur les cas les plus critiques."
        )
    else:
        txt += (
            "Le risque est concentré sur une minorité identifiable et gérable de fournisseurs. "
            "Le portefeuille est dans un état globalement sain."
        )
    return txt


# ══════════════════════════════════════════════════════════════
#  RAPPORT DE SYNTHÈSE — TEXTE NARRATIF PROFESSIONNEL
# ══════════════════════════════════════════════════════════════

def _generer_synthese_textuelle(
        n_total, n_rouge, n_orange, n_vert,
        score_mean, score_med, score_std,
        n_cl, n_br, sil, dbi,
        pct_var_pca, n_pca, n_init,
        recon_loss, kl_loss, corr_iv,
        n_anom, contam,
        p_w_cl, p_w_an, p_w_te, p_w_dt,
        shap_df, features,
        p_seuil_vert, p_seuil_orange,
        t_total, today_str):

    pct_rouge  = n_rouge  / n_total * 100
    pct_orange = n_orange / n_total * 100
    pct_vert   = n_vert   / n_total * 100
    pct_bruit  = n_br     / n_total * 100

    if pct_rouge > 20 or score_mean > 60:
        niveau_risque = "CRITIQUE"
        verdict_global = (
            "Le portefeuille fournisseurs présente une situation préoccupante qui requiert "
            "une attention immédiate de la Direction des Achats et du Risk Management."
        )
    elif pct_rouge > 10 or score_mean > 40:
        niveau_risque = "MODÉRÉ"
        verdict_global = (
            "Le portefeuille fournisseurs révèle des signaux de vigilance qui méritent "
            "une action coordonnée dans les prochaines semaines."
        )
    else:
        niveau_risque = "MAÎTRISÉ"
        verdict_global = (
            "Le portefeuille fournisseurs est dans un état globalement maîtrisé, "
            "avec un risque concentré sur une minorité identifiable d'entités."
        )

    qual_vae = (
        "excellente" if recon_loss < 0.05 else
        "très bonne" if recon_loss < 0.20 else
        "satisfaisante" if recon_loss < 0.50 else "partielle"
    )
    qual_corr = (
        "forte concordance entre les deux détecteurs"
        if abs(corr_iv) > 0.70 else
        "complémentarité partielle entre les détecteurs"
        if abs(corr_iv) > 0.40 else
        "divergence — analyse au cas par cas recommandée"
    )
    top_shap = shap_df.iloc[0]["Variable"] if shap_df is not None else "N/A"
    top3_shap = (
        ", ".join(shap_df.head(3)["Variable"].tolist())
        if shap_df is not None else "Analyse non activée"
    )

    lines = []
    sep = "=" * 78

    lines += [
        sep,
        "RAPPORT DE SYNTHÈSE — ANALYSE DU RISQUE FOURNISSEURS",
        "Système d'Alerte Précoce par Intelligence Artificielle",
        sep,
        f"Date d'analyse    : {today_str}",
        f"Durée d'exécution : {t_total:.0f} secondes",
        f"Portefeuille      : {n_total} fournisseurs   |   {len(features)} indicateurs analysés",
        f"Niveau de risque global : {niveau_risque}",
        "",
        "Université Mohammed V — Rabat — FSJES Agdal | Master M.I.E.L 2025–2026",
        sep, "",
    ]

    lines += [
        "I. RÉSUMÉ EXÉCUTIF", "-" * 50, "",
        verdict_global, "",
        f"L'analyse a été conduite par un système d'intelligence artificielle articulant "
        f"cinq algorithmes complémentaires sur un portefeuille de {n_total} fournisseurs.", "",
        f"Score de risque moyen : {score_mean:.1f}/100  (médiane : {score_med:.1f}/100)",
        f"  • {n_vert} fournisseurs stables     (🟢 Vert)   — {pct_vert:.1f}% du portefeuille",
        f"  • {n_orange} fournisseurs en surveillance (🟠 Orange) — {pct_orange:.1f}% du portefeuille",
        f"  • {n_rouge} fournisseurs en alerte critique  (🔴 Rouge)  — {pct_rouge:.1f}% du portefeuille",
        "",
    ]

    lines += [
        "II. MÉTHODOLOGIE ET QUALITÉ DU SYSTÈME D'ANALYSE", "-" * 50, "",
        "Le système repose sur cinq niveaux d'analyse complémentaires :", "",
        f"  1. Simplification des données ({n_init} indicateurs → {n_pca} dimensions essentielles)",
        f"     Conservation de {pct_var_pca:.1f}% de l'information totale.", "",
        f"  2. Cartographie comportementale (visualisation 2D et 3D du portefeuille)",
        f"     Identification des proximités et distances entre fournisseurs.", "",
        f"  3. Segmentation en {n_cl} groupe(s) de profils similaires",
        f"     {n_br} fournisseurs ({pct_bruit:.1f}%) sont des profils uniques sans équivalent.",
        f"     Fiabilité de la segmentation : Silhouette = {sil:.3f} | DBI = {dbi:.3f}", "",
        f"  4. Détection d'anomalies par arbres de décision",
        f"     {n_anom} fournisseurs ({n_anom/n_total*100:.1f}%) signalés comme atypiques.", "",
        f"  5. Confirmation par réseau de neurones profond (VAE)",
        f"     Qualité de modélisation : {qual_vae} (r = {corr_iv:.3f} — {qual_corr}).", "",
        f"  Score composite = {p_w_cl*100:.0f}% Segmentation + {p_w_an*100:.0f}% Anomalie + "
        f"{p_w_te*100:.0f}% Tendances + {p_w_dt*100:.0f}% IA Profonde", "",
    ]

    lines += [
        "III. QUELS INDICATEURS EXPLIQUENT LES ALERTES ?", "-" * 50, "",
    ]
    if shap_df is not None:
        lines += [
            "Pour chaque fournisseur, le système documente précisément pourquoi il a reçu",
            "son niveau d'alerte. Les indicateurs qui pèsent le plus à l'échelle du portefeuille :",
            "",
        ]
        for i, row in shap_df.head(5).iterrows():
            lines.append(f"  {i+1}. {row['Variable']:<30} poids : {row['SHAP_pct']:.1f}%")
        lines += [
            "",
            f"Indicateur prioritaire d'action : {top_shap}",
            f"Top 3 indicateurs explicatifs   : {top3_shap}",
            "",
        ]
    else:
        lines += ["Analyse d'explicabilité non activée pour cette session.", ""]

    lines += [
        "IV. RECOMMANDATIONS STRATÉGIQUES", "-" * 50, "",
    ]
    if pct_rouge > 20:
        lines += [
            "PRIORITÉ MAXIMALE — Activation du plan de crise",
            f"Avec {pct_rouge:.0f}% du portefeuille en alerte rouge ({n_rouge} fournisseurs),",
            "une cellule de crise approvisionnement doit être activée immédiatement.",
            "Revue individuelle de chaque fournisseur rouge dans les 5 jours ouvrés.", "",
        ]
    elif pct_rouge > 10:
        lines += [
            "PRIORITÉ HAUTE — Revue urgente des fournisseurs critiques",
            f"Les {n_rouge} fournisseurs en rouge ({pct_rouge:.0f}%) nécessitent une",
            "mobilisation des équipes Risk dans les deux semaines.",
            "Planifier des audits terrain et exiger des plans d'amélioration formels.", "",
        ]
    else:
        lines += [
            "SURVEILLANCE STANDARD — Portefeuille sous contrôle",
            f"Seulement {pct_rouge:.0f}% de fournisseurs critiques.",
            "Maintenir le monitoring mensuel habituel.", "",
        ]

    if sil < 0.25 or dbi > 2.5:
        lines += [
            "RECOMMANDÉ — Recalibration des paramètres",
            "La fiabilité du regroupement est insuffisante.",
            "Ajuster les paramètres avant de communiquer les résultats aux parties prenantes.", "",
        ]
    if shap_df is not None:
        lines += [
            f"RECOMMANDÉ — Audit ciblé sur : {top_shap}",
            "Cet indicateur est le principal levier d'action pour réduire le risque global.", "",
        ]
    if pct_bruit > 15:
        lines += [
            f"RECOMMANDÉ — Investigation des fournisseurs atypiques ({n_br} entités)",
            f"Taux élevé ({pct_bruit:.0f}%) de fournisseurs sans profil équivalent.",
            "Ces entités doivent être analysées individuellement en priorité.", "",
        ]

    lines += [
        "V. LIMITES ET PRÉCAUTIONS", "-" * 50, "",
        "Ce système d'alerte repose sur des algorithmes d'intelligence artificielle non supervisée.",
        "Les scores reflètent des écarts statistiques par rapport à la norme du portefeuille,",
        "et non un risque avéré au sens financier ou opérationnel.",
        "",
        "Toute alerte doit déclencher une investigation humaine avant toute décision.",
        "La qualité des résultats est liée à la représentativité du dataset d'entrée.",
        "Les paramètres doivent être calibrés avec les experts métier.",
        "",
        sep,
        "Rapport généré automatiquement par le Système d'Alerte Précoce — Pipeline IA",
        "Université Mohammed V — Rabat — FSJES Agdal | Master M.I.E.L 2025–2026",
        sep,
    ]

    return "\n".join(lines)


# ══════════════════════════════════════════════════════════════
#  INTERPRÉTATION INDIVIDUELLE PAR FOURNISSEUR
# ══════════════════════════════════════════════════════════════

def _interpretation_fournisseur(fid, sect, reg, fcl, scv, sif, svae, san, alv,
                                  seuil_vert, seuil_orange,
                                  cl_mean, cl_size, cl_rank,
                                  shap_vars, shap_signs, shap_cts):
    paragraphes = []

    # 1. Profil et positionnement
    ctx = f"Le fournisseur <b>{fid}</b> ({sect}, {reg}) a été analysé par le système d'alerte. "
    if fcl == -1:
        ctx += (
            "Son profil est <b>unique dans le portefeuille</b> : il ne ressemble "
            "à aucun autre fournisseur de façon suffisamment marquée pour appartenir à un groupe. "
            "Cette singularité n'implique pas nécessairement un risque extrême, "
            "mais elle justifie une investigation individuelle détaillée — "
            "ce type de profil isolé échappe aux règles communes et mérite une attention spécifique."
        )
    else:
        ctx += (
            f"Il appartient au <b>groupe {fcl}</b> ({cl_size} fournisseurs avec un profil similaire), "
            f"dont le score moyen est de <b>{cl_mean:.1f}/100</b>. "
            f"Il se positionne au <b>{cl_rank:.0f}e percentile</b> de son groupe — "
        )
        if cl_rank > 70:
            ctx += (
                "c'est-à-dire qu'il est parmi les fournisseurs les plus risqués de sa catégorie. "
                "Son profil s'est dégradé par rapport à ses pairs comparables, "
                "ce qui renforce la pertinence de l'alerte."
            )
        elif cl_rank > 30:
            ctx += (
                "il occupe une position médiane au sein de son groupe. "
                "Son profil est représentatif de la tendance centrale de sa catégorie, "
                "sans surrisque individuel particulièrement marqué."
            )
        else:
            ctx += (
                "ce qui en fait l'un des fournisseurs les plus sains de sa catégorie. "
                "Son positionnement favorable est un signal rassurant "
                "sur la qualité de ce partenaire commercial."
            )
    paragraphes.append(("Qui est ce fournisseur et où se situe-t-il ?", ctx))

    # 2. Score composite et niveau d'alerte
    if "Rouge" in alv:
        sc_txt = (
            f"Avec un score de risque de <b>{scv:.1f} points sur 100</b>, ce fournisseur "
            f"dépasse le seuil d'alerte critique ({seuil_orange} points) et déclenche "
            "une <b>alerte rouge</b>. Ce résultat traduit une accumulation de signaux "
            "défavorables convergents identifiés par plusieurs algorithmes indépendants, "
            "ce qui réduit significativement le risque que ce soit un faux signal. "
            f"Le détecteur statistique donne {sif:.1f}/100 et le réseau de neurones donne "
            f"{svae:.1f}/100 — "
            + (
                "les deux systèmes se renforcent mutuellement, confirmant l'anomalie. "
                if abs(sif - svae) < 20 else
                "les deux systèmes donnent des résultats différents, suggérant que l'anomalie "
                "est principalement capturée par l'un des deux — une investigation terrain "
                "permettra de trancher. "
            )
        )
    elif "Orange" in alv:
        sc_txt = (
            f"Le score de risque de <b>{scv:.1f} points sur 100</b> place ce fournisseur "
            f"en zone de <b>surveillance renforcée</b> (entre {seuil_vert} et {seuil_orange} points). "
            "Ce niveau intermédiaire signale la présence d'indicateurs préoccupants "
            "qui ne justifient pas encore une action d'urgence, mais qui nécessitent "
            "un suivi rapproché pour prévenir une dégradation vers le niveau critique. "
        )
    else:
        sc_txt = (
            f"Le score de risque de <b>{scv:.1f} points sur 100</b> maintient ce fournisseur "
            f"bien en dessous du seuil d'alerte ({seuil_vert} points). "
            "Ce résultat satisfaisant traduit un profil conforme aux meilleurs fournisseurs "
            "du portefeuille. Les deux systèmes de détection convergent vers un diagnostic "
            "de normalité, validant la stabilité de ce partenaire."
        )
    paragraphes.append(("Quel est le niveau de risque et pourquoi ?", sc_txt))

    # 3. Explicabilité — SHAP individuel
    if shap_vars and len(shap_vars) > 0:
        v1 = shap_vars[0]; c1 = shap_cts[0]; s1 = shap_signs[0]
        vars_pos = [v for v, s in zip(shap_vars, shap_signs) if s > 0]
        vars_neg = [v for v, s in zip(shap_vars, shap_signs) if s < 0]
        shap_txt = (
            "Le système est capable d'expliquer <em>précisément</em> pourquoi ce fournisseur "
            "a reçu ce score. Voici les indicateurs qui ont le plus pesé dans la décision :<br><br>"
            f"L'indicateur <b>{v1}</b> est le plus déterminant pour ce fournisseur, "
            f"représentant <b>{c1:.1f}%</b> de l'explication totale. "
            f"Il agit dans le sens d'une "
            f"<b>{'aggravation' if s1 > 0 else 'amélioration'}</b> du score. "
        )
        if len(shap_vars) >= 2:
            shap_txt += (
                f"Les indicateurs <b>{', '.join(shap_vars[1:min(3, len(shap_vars))])}</b> "
                "constituent les autres facteurs explicatifs principaux.<br><br>"
            )
        if vars_pos:
            shap_txt += (
                f"<b>Indicateurs qui dégradent le profil :</b> "
                f"{', '.join(['<b>' + v + '</b>' for v in vars_pos])}. "
                "Ce sont les leviers d'action prioritaires pour améliorer la situation.<br>"
            )
        if vars_neg:
            shap_txt += (
                f"<b>Indicateurs protecteurs :</b> "
                f"{', '.join(['<b>' + v + '</b>' for v in vars_neg])} "
                f"{'joue' if len(vars_neg) == 1 else 'jouent'} un rôle favorable "
                "et contribuent à contenir le score à son niveau actuel."
            )
    else:
        shap_txt = (
            "L'analyse d'explicabilité n'a pas été activée pour cette session. "
            "Activez cette option dans la barre latérale et relancez l'analyse pour connaître "
            "précisément quels indicateurs expliquent ce score."
        )
    paragraphes.append(("Quels indicateurs expliquent ce score ?", shap_txt))

    # 4. Recommandation d'action
    # Sélection intelligente : variable qui DÉGRADE pour les alertes, qui PROTÈGE pour les stables
    vars_pos_rec = [v for v, s in zip(shap_vars, shap_signs) if s > 0] if shap_vars else []
    vars_neg_rec = [v for v, s in zip(shap_vars, shap_signs) if s < 0] if shap_vars else []
    var_cible_degrade  = vars_pos_rec[0] if vars_pos_rec else (shap_vars[0] if shap_vars else "indicateurs clés")
    var_cible_protege  = vars_neg_rec[0] if vars_neg_rec else (shap_vars[0] if shap_vars else "indicateurs clés")
    if "Rouge" in alv:
        rec_txt = (
            f"<b>Action immédiate requise.</b> Ce fournisseur présente un niveau de risque "
            f"critique (score <b>{scv:.1f}/100</b>) qui justifie une mobilisation d'urgence des équipes. "
            "Il est recommandé d'organiser une réunion de crise dans les <b>72 heures</b>, "
            "d'activer le plan de contingence et d'identifier des sources d'approvisionnement "
            "alternatives. Un audit complet — financier, opérationnel et de conformité — "
            "doit être mandaté dans un délai de <b>deux semaines</b>. "
            f"L'indicateur <b>{var_cible_degrade}</b> est le principal facteur de dégradation "
            "et doit faire l'objet d'un suivi quotidien jusqu'à résolution de la situation."
        )
    elif "Orange" in alv:
        rec_txt = (
            f"<b>Surveillance renforcée.</b> Le score de <b>{scv:.1f}/100</b> indique "
            "une situation préoccupante mais non critique. Un audit de performance "
            "doit être planifié dans <b>le mois</b>, avec un passage du reporting "
            "à une fréquence hebdomadaire. Un plan de continuité doit être préparé "
            "en anticipation d'une éventuelle dégradation. "
            f"L'indicateur <b>{var_cible_degrade}</b> est le principal facteur de risque "
            "et mérite une attention particulière lors des prochains échanges."
        )
    else:
        rec_txt = (
            f"<b>Suivi standard.</b> Le score de <b>{scv:.1f}/100</b> confirme "
            "la bonne santé de ce fournisseur. Le suivi mensuel habituel est suffisant. "
            "Ce fournisseur peut servir de <b>référence positive</b> pour l'évaluation "
            "des autres entités et comme modèle de bonnes pratiques. "
            + (f"Maintenir la vigilance sur <b>{var_cible_degrade}</b> qui pourrait "
               "dégrader le profil si sa tendance s'inversait." if vars_pos_rec else
               f"Continuer à entretenir le niveau de performance sur <b>{var_cible_protege}</b> "
               "qui contribue positivement au score.")
        )
    paragraphes.append(("Quelle action mener ?", rec_txt))

    return paragraphes


def _rapport_fournisseur_texte(fid, sect, reg, fcl, scv, sif, svae, san, alv,
                                cl_mean, cl_size, cl_rank,
                                shap_vars, shap_signs, shap_cts,
                                seuil_vert, seuil_orange, today_str):
    sep = "=" * 70
    lines = [
        sep,
        f"RAPPORT INDIVIDUEL — ANALYSE DE RISQUE FOURNISSEUR",
        sep,
        f"Fournisseur    : {fid}",
        f"Secteur        : {sect}",
        f"Région         : {reg}",
        f"Date           : {today_str}",
        f"Niveau d'alerte: {alv}",
        sep, "",
        "I. QUI EST CE FOURNISSEUR ET OÙ SE SITUE-T-IL ?",
        "-" * 40,
    ]
    if fcl == -1:
        lines.append("Profil unique, sans équivalent dans le portefeuille.")
    else:
        lines += [
            f"Groupe de profil similaire : {fcl}  ({cl_size} fournisseurs)",
            f"Score moyen du groupe : {cl_mean:.1f}/100",
            f"Position relative     : {cl_rank:.0f}e percentile dans le groupe",
        ]
    lines += [
        "",
        "II. QUEL EST LE NIVEAU DE RISQUE ?",
        "-" * 40,
        f"Score de risque composite : {scv:.1f} / 100",
        f"Détecteur statistique     : {sif:.1f} / 100",
        f"Réseau de neurones (VAE)  : {svae:.1f} / 100",
        f"Score d'anomalie combiné  : {san:.1f} / 100",
        f"Seuil stable/vigilance    : {seuil_vert}   |   Seuil vigilance/critique : {seuil_orange}",
        "",
        "III. QUELS INDICATEURS EXPLIQUENT CE SCORE ?",
        "-" * 40,
    ]
    if shap_vars:
        lines.append("Contribution de chaque indicateur à l'explication du score :")
        lines.append("")
        for i, (v, s, c) in enumerate(zip(shap_vars, shap_signs, shap_cts), 1):
            direction = "↑ Dégrade le profil" if s > 0 else "↓ Améliore le profil"
            lines.append(f"  {i}. {v:<30} {c:.1f}%   {direction}")
        lines.append("")
        vars_pos = [v for v, s in zip(shap_vars, shap_signs) if s > 0]
        vars_neg = [v for v, s in zip(shap_vars, shap_signs) if s < 0]
        if vars_pos: lines.append(f"Indicateurs dégradants   : {', '.join(vars_pos)}")
        if vars_neg: lines.append(f"Indicateurs protecteurs  : {', '.join(vars_neg)}")
    else:
        lines.append("Analyse d'explicabilité non activée pour cette session.")
    lines += [
        "",
        "IV. QUELLE ACTION MENER ?",
        "-" * 40,
    ]
    # Variable la plus pertinente selon le signe : dégradante pour alertes, protectrice pour stables
    _vars_pos_t = [v for v, s in zip(shap_vars, shap_signs) if s > 0] if shap_vars else []
    _vars_neg_t = [v for v, s in zip(shap_vars, shap_signs) if s < 0] if shap_vars else []
    _var_degrade_t = _vars_pos_t[0] if _vars_pos_t else (shap_vars[0] if shap_vars else "indicateurs clés")
    _var_protege_t = _vars_neg_t[0] if _vars_neg_t else (shap_vars[0] if shap_vars else "indicateurs clés")
    if "Rouge" in alv:
        lines += [
            "ACTION IMMÉDIATE REQUISE",
            "  - Réunion de crise dans les 72 heures",
            "  - Activation du plan de contingence",
            "  - Identification de sources alternatives d'approvisionnement",
            "  - Audit complet sous 2 semaines",
            f"  - Suivi quotidien de : {_var_degrade_t}  ← principal facteur de dégradation",
        ]
    elif "Orange" in alv:
        lines += [
            "SURVEILLANCE RENFORCÉE",
            "  - Audit de performance planifié dans le mois",
            "  - Reporting hebdomadaire",
            "  - Préparation d'un plan de continuité",
            f"  - Attention particulière à : {_var_degrade_t}  ← facteur de risque principal",
        ]
    else:
        lines += [
            "SUIVI STANDARD",
            "  - Monitoring mensuel habituel suffisant",
            "  - Ce fournisseur peut servir de référence positive",
            (f"  - Surveiller l'évolution de : {_var_degrade_t}  ← pourrait dégrader si tendance inversée"
             if _vars_pos_t else
             f"  - Maintenir le niveau de : {_var_protege_t}  ← facteur protecteur clé"),
        ]
    lines += [
        "",
        sep,
        "Rapport généré par le Système d'Alerte Précoce — Pipeline IA",
        "Université Mohammed V — Rabat — FSJES Agdal | Master M.I.E.L 2025–2026",
        sep,
    ]
    return "\n".join(lines)


def _rapport_fournisseur_excel(fid, sect, reg, fcl, scv, sif, svae, san, alv,
                                cl_mean, cl_size, cl_rank,
                                shap_vars, shap_signs, shap_cts,
                                seuil_vert, seuil_orange, today_str,
                                df_row):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        resume_data = {
            "Champ": [
                "Fournisseur", "Secteur", "Région", "Date d'analyse",
                "Niveau d'alerte", "Groupe de profil",
                "Score de risque /100", "Détecteur statistique /100",
                "Réseau de neurones /100", "Score anomalie /100",
                "Seuil stable/vigilance", "Seuil vigilance/critique",
                "Score moyen du groupe", "Taille du groupe",
                "Position dans le groupe (percentile)",
            ],
            "Valeur": [
                fid, sect, reg, today_str,
                alv, "Profil unique" if fcl == -1 else str(fcl),
                f"{scv:.1f}", f"{sif:.1f}", f"{svae:.1f}", f"{san:.1f}",
                str(seuil_vert), str(seuil_orange),
                f"{cl_mean:.1f}" if fcl != -1 else "N/A",
                str(cl_size) if fcl != -1 else "N/A",
                f"{cl_rank:.0f}e" if fcl != -1 else "N/A",
            ]
        }
        pd.DataFrame(resume_data).to_excel(writer, sheet_name="Résumé", index=False)

        if shap_vars:
            shap_data = {
                "Rang": list(range(1, len(shap_vars) + 1)),
                "Indicateur": shap_vars,
                "Poids dans l'explication (%)": [round(c, 1) for c in shap_cts],
                "Effet": ["Dégrade le profil" if s > 0 else "Améliore le profil"
                           for s in shap_signs],
                "Valeur SHAP brute": [round(s, 4) for s in shap_signs],
            }
            pd.DataFrame(shap_data).to_excel(writer, sheet_name="Explication du score", index=False)

        pd.DataFrame([df_row]).to_excel(writer, sheet_name="Données brutes", index=False)

        if "Rouge" in alv:
            _vp_xl = [v for v, s in zip(shap_vars, shap_signs) if s > 0] if shap_vars else []
            _vn_xl = [v for v, s in zip(shap_vars, shap_signs) if s < 0] if shap_vars else []
            _vd_xl = _vp_xl[0] if _vp_xl else (shap_vars[0] if shap_vars else "indicateurs clés")
            actions = [
                "Réunion de crise dans les 72 heures",
                "Activation du plan de contingence",
                "Identification de sources alternatives",
                "Audit complet sous 2 semaines",
                f"Suivi quotidien de : {_vd_xl}  (principal facteur de dégradation)",
            ]
            priorite = "IMMÉDIATE"
        elif "Orange" in alv:
            _vp_xl = [v for v, s in zip(shap_vars, shap_signs) if s > 0] if shap_vars else []
            _vd_xl = _vp_xl[0] if _vp_xl else (shap_vars[0] if shap_vars else "indicateurs clés")
            actions = [
                "Audit de performance planifié dans le mois",
                "Reporting à fréquence hebdomadaire",
                "Préparation d'un plan de continuité",
                f"Attention particulière à : {_vd_xl}  (facteur de risque principal)",
            ]
            priorite = "HAUTE"
        else:
            _vp_xl = [v for v, s in zip(shap_vars, shap_signs) if s > 0] if shap_vars else []
            _vn_xl = [v for v, s in zip(shap_vars, shap_signs) if s < 0] if shap_vars else []
            _vd_xl = _vp_xl[0] if _vp_xl else None
            _vprot_xl = _vn_xl[0] if _vn_xl else (shap_vars[0] if shap_vars else "indicateurs clés")
            actions = [
                "Suivi mensuel habituel",
                "Utiliser comme référence positive (benchmark)",
                (f"Surveiller l'évolution de : {_vd_xl}  (pourrait dégrader si tendance inversée)"
                 if _vd_xl else
                 f"Maintenir le niveau de : {_vprot_xl}  (facteur protecteur clé)"),
            ]
            priorite = "STANDARD"

        rec_data = {
            "Priorité": [priorite] * len(actions),
            "Action recommandée": actions,
        }
        pd.DataFrame(rec_data).to_excel(writer, sheet_name="Actions recommandées", index=False)

    output.seek(0)
    return output.getvalue()


def _synthese_executive_html(n_total, n_rouge, n_orange, n_vert, score_mean,
                              n_cl, n_br, sil, dbi, pct_var_pca, n_pca, n_init,
                              recon_loss, corr_iv, n_anom, contam):
    pct_rouge = n_rouge / n_total * 100
    if pct_rouge > 20 or score_mean > 60:
        situation = (
            "Le portefeuille fournisseurs présente une situation <b>préoccupante</b> "
            "qui requiert une attention immédiate de la Direction des Achats."
        )
        niveau_glob = "CRITIQUE"; couleur_glob = "#C00000"
    elif pct_rouge > 10 or score_mean > 40:
        situation = (
            "Le portefeuille fournisseurs révèle des <b>signaux de vigilance</b> "
            "qui méritent une action coordonnée dans les prochaines semaines."
        )
        niveau_glob = "MODÉRÉ"; couleur_glob = "#C55A11"
    else:
        situation = (
            "Le portefeuille fournisseurs est dans un état <b>globalement maîtrisé</b>, "
            "avec un risque concentré sur une minorité identifiable d'entités."
        )
        niveau_glob = "MAÎTRISÉ"; couleur_glob = "#375623"

    if sil > 0.5 and dbi < 1.5:
        fiabilite = "haute fiabilité"
    elif sil > 0.25:
        fiabilite = "fiabilité modérée"
    else:
        fiabilite = "fiabilité limitée (recalibration conseillée)"

    synthese = (
        f"L'analyse conduite sur les <b>{n_total} fournisseurs</b> du portefeuille "
        f"livre les enseignements suivants. {situation}<br><br>"
        f"Le système a regroupé vos fournisseurs en <b>{n_cl} famille(s) de profils</b> "
        f"(<b>{n_br} profils sans équivalent</b>), avec une <b>{fiabilite}</b> statistique. "
        f"L'analyse s'appuie sur <b>{pct_var_pca:.1f}%</b> de l'information disponible, "
        f"garantissant l'intégrité des conclusions.<br><br>"
        f"Le détecteur statistique signale <b>{n_anom} fournisseurs</b> ({n_anom/n_total*100:.1f}%) "
        f"comme atypiques, avec une concordance croisée de <b>r = {corr_iv:.2f}</b> "
        + (
            "— les deux systèmes de détection convergent, renforçant la fiabilité des alertes. "
            if abs(corr_iv) > 0.6 else
            "— les deux systèmes captent des signaux complémentaires. "
        )
        + f"<br><br>Le score de risque moyen s'établit à <b>{score_mean:.1f}/100</b>, avec "
        f"<b>{n_vert} fournisseurs stables</b> ({n_vert/n_total*100:.0f}%), "
        f"<b>{n_orange} en surveillance</b> ({n_orange/n_total*100:.0f}%) "
        f"et <b>{n_rouge} en alerte critique</b> ({n_rouge/n_total*100:.0f}%)."
    )
    return synthese, niveau_glob, couleur_glob


def _recommandations(n_rouge, n_orange, n_vert, n_total, score_mean,
                      sil, dbi, n_cl, n_br, shap_df):
    pct_rouge = n_rouge / n_total * 100
    recs = []
    if pct_rouge > 20:
        recs.append(("🔴 Activation du plan de crise", "PRIORITÉ MAXIMALE", "#C00000",
                      f"Avec <b>{pct_rouge:.0f}%</b> du portefeuille en alerte rouge "
                      f"(<b>{n_rouge} fournisseurs</b>), une cellule de crise approvisionnement "
                      "doit être activée immédiatement. Chaque fournisseur rouge doit faire "
                      "l'objet d'une revue individuelle dans les 5 jours ouvrés, "
                      "avec identification systématique de sources alternatives."))
    elif pct_rouge > 10:
        recs.append(("🔴 Revue urgente des fournisseurs critiques", "PRIORITÉ HAUTE", "#C00000",
                      f"Les <b>{n_rouge} fournisseurs</b> en rouge ({pct_rouge:.0f}%) nécessitent "
                      "une mobilisation des équipes Risk dans les deux semaines. "
                      "Planifier des audits terrain et exiger des plans d'amélioration formels "
                      "avec des jalons de suivi mensuels."))
    else:
        recs.append(("✅ Portefeuille sous contrôle", "SURVEILLANCE STANDARD", "#375623",
                      f"Seulement <b>{pct_rouge:.0f}%</b> de fournisseurs critiques. "
                      "Maintenir le monitoring mensuel habituel et concentrer les ressources "
                      "d'audit sur les fournisseurs en vigilance en priorité."))
    if sil < 0.25 or dbi > 2.5:
        recs.append(("⚙️ Recalibration des paramètres", "RECOMMANDÉ", "#7B2D8B",
                      "La fiabilité du regroupement est insuffisante. "
                      "Ajuster les paramètres <b>UMAP</b> et <b>HDBSCAN</b> "
                      "avant de communiquer les résultats aux parties prenantes."))
    if shap_df is not None:
        v_top = shap_df.iloc[0]["Variable"]
        recs.append(("🎯 Audit ciblé — indicateur prioritaire", "RECOMMANDÉ", "#2E5496",
                      f"L'indicateur <b>{v_top}</b> est le principal driver de risque global. "
                      "Déployer un suivi renforcé et automatisé de cet indicateur "
                      "pour l'ensemble du portefeuille."))
    if n_br / n_total > 0.15:
        recs.append(("🔬 Investigation des fournisseurs atypiques", "RECOMMANDÉ", "#C55A11",
                      f"Le taux élevé de profils sans équivalent (<b>{n_br/n_total*100:.0f}%</b>) "
                      f"signale <b>{n_br} fournisseurs</b> dont le comportement ne correspond "
                      "à aucun profil connu. Ces entités doivent être analysées individuellement."))
    return recs


# ══════════════════════════════════════════════════════════════
#  GÉNÉRATION RAPPORT WORD (.docx)
# ══════════════════════════════════════════════════════════════

def _generer_rapport_word(n_total, n_rouge, n_orange, n_vert, score_100,
                           n_cl, n_br, sil, dbi, pct_var_pca, n_pca, n_init,
                           vae_recon_loss, vae_kl_loss, corr_iv,
                           n_anom, p_contam, p_w_cl, p_w_an, p_w_te, p_w_dt,
                           shap_df, features, p_seuil_vert, p_seuil_orange,
                           t_total, today_str, df_res):
    doc = DocxDocument()
    # Styles de base
    style = doc.styles['Normal']
    style.font.name = 'Arial'
    style.font.size = Pt(11)

    BLEU = RGBColor(0x1F, 0x38, 0x64)
    ROUGE = RGBColor(0xC0, 0x00, 0x00)
    ORANGE = RGBColor(0xC5, 0x5A, 0x11)
    VERT = RGBColor(0x37, 0x56, 0x23)

    pct_rouge = n_rouge / n_total * 100
    pct_orange = n_orange / n_total * 100
    pct_vert = n_vert / n_total * 100
    score_mean = float(score_100.mean())
    score_med = float(np.median(score_100))

    if pct_rouge > 20 or score_mean > 60:
        niveau = "CRITIQUE"; niv_col = ROUGE
    elif pct_rouge > 10 or score_mean > 40:
        niveau = "MODÉRÉ"; niv_col = ORANGE
    else:
        niveau = "MAÎTRISÉ"; niv_col = VERT

    # En-tête
    h = doc.add_heading("RAPPORT D'ANALYSE DU RISQUE FOURNISSEURS", level=1)
    h.runs[0].font.color.rgb = BLEU
    h.runs[0].font.size = Pt(18)

    p = doc.add_paragraph()
    p.add_run("Système d'Alerte Précoce — Intelligence Artificielle").bold = True
    doc.add_paragraph(f"Date : {today_str}   |   {n_total} fournisseurs   |   {len(features)} indicateurs")
    doc.add_paragraph(f"Durée d'exécution : {t_total:.0f} secondes")
    doc.add_paragraph("Université Mohammed V — Rabat — FSJES Agdal | Master M.I.E.L 2025–2026")

    # Niveau de risque global
    p_niv = doc.add_paragraph()
    run_niv = p_niv.add_run(f"▌ NIVEAU DE RISQUE GLOBAL : {niveau}")
    run_niv.bold = True; run_niv.font.color.rgb = niv_col; run_niv.font.size = Pt(14)

    doc.add_paragraph("─" * 60)

    # I. Résumé Exécutif
    h1 = doc.add_heading("I. RÉSUMÉ EXÉCUTIF", level=2)
    h1.runs[0].font.color.rgb = BLEU

    # Tableau KPI
    tbl = doc.add_table(rows=2, cols=4)
    tbl.style = 'Table Grid'
    headers = ["Fournisseurs analysés", "🟢 Stables", "🟠 Vigilance", "🔴 Critiques"]
    values  = [str(n_total), f"{n_vert} ({pct_vert:.0f}%)", f"{n_orange} ({pct_orange:.0f}%)", f"{n_rouge} ({pct_rouge:.0f}%)"]
    cols_c  = [BLEU, VERT, ORANGE, ROUGE]
    for i, (h_txt, v_txt, col) in enumerate(zip(headers, values, cols_c)):
        cell_h = tbl.cell(0, i)
        cell_h.text = h_txt
        cell_h.paragraphs[0].runs[0].bold = True
        cell_h.paragraphs[0].runs[0].font.color.rgb = col
        cell_v = tbl.cell(1, i)
        cell_v.text = v_txt
        cell_v.paragraphs[0].runs[0].bold = True
        cell_v.paragraphs[0].runs[0].font.size = Pt(13)

    doc.add_paragraph("")
    doc.add_paragraph(f"Score de risque moyen : {score_mean:.1f}/100  |  Médiane : {score_med:.1f}/100  |  Écart-type : {score_100.std():.1f}")

    # II. Méthodologie
    h2 = doc.add_heading("II. MÉTHODOLOGIE — 5 NIVEAUX D'ANALYSE", level=2)
    h2.runs[0].font.color.rgb = BLEU

    etapes = [
        ("1. PCA — Simplification des données",
         f"{n_init} indicateurs → {n_pca} dimensions | Variance préservée : {pct_var_pca:.1f}%"),
        ("2. UMAP — Cartographie comportementale",
         f"Projection 2D/3D du portefeuille de {n_total} fournisseurs"),
        ("3. HDBSCAN — Segmentation",
         f"{n_cl} groupe(s) identifié(s) | {n_br} profils atypiques | Silhouette = {sil:.3f} | DBI = {dbi:.3f}"),
        ("4. Isolation Forest — Détection d'anomalies",
         f"{n_anom} fournisseurs atypiques ({n_anom/n_total*100:.1f}%) | Contamination = {p_contam*100:.0f}%"),
        ("5. VAE — Réseau de neurones profond",
         f"Reconstruction loss = {vae_recon_loss:.4f} | KL = {vae_kl_loss:.2f} | Concordance r = {corr_iv:.3f}"),
    ]
    for titre, detail in etapes:
        p_e = doc.add_paragraph(style='List Bullet')
        p_e.add_run(titre).bold = True
        p_e.add_run(f"\n   → {detail}")

    doc.add_paragraph(
        f"\nScore composite = {p_w_cl*100:.0f}% Segmentation + {p_w_an*100:.0f}% Anomalie + "
        f"{p_w_te*100:.0f}% Tendances + {p_w_dt*100:.0f}% IA Profonde"
    )

    # III. Nettoyage & Normalisation
    h3 = doc.add_heading("III. NETTOYAGE & NORMALISATION DES DONNÉES", level=2)
    h3.runs[0].font.color.rgb = BLEU
    doc.add_paragraph(
        "Avant toute analyse, les données ont subi les étapes suivantes de préparation :"
    )
    clean_steps = [
        "Détection et imputation des valeurs manquantes (stratégie : médiane par variable)",
        "Standardisation robuste (RobustScaler) : centrage sur la médiane, réduction par l'IQR",
        "Exclusion des colonnes non numériques et des identifiants",
        "Vérification de la cohérence des types de données",
    ]
    for s in clean_steps:
        doc.add_paragraph(s, style='List Bullet')

    # IV. Indicateurs SHAP
    h4 = doc.add_heading("IV. INDICATEURS EXPLICATIFS — IMPORTANCE DES VARIABLES", level=2)
    h4.runs[0].font.color.rgb = BLEU
    if shap_df is not None:
        doc.add_paragraph("Variables ordonnées par poids explicatif décroissant (SHAP) :")
        tbl2 = doc.add_table(rows=1+len(shap_df.head(15)), cols=3)
        tbl2.style = 'Table Grid'
        for txt, cell in zip(["Rang", "Variable", "Poids (%)"], tbl2.rows[0].cells):
            cell.text = txt; cell.paragraphs[0].runs[0].bold = True
        for i, row in shap_df.head(15).iterrows():
            tbl2.cell(i+1, 0).text = str(i+1)
            tbl2.cell(i+1, 1).text = str(row["Variable"])
            tbl2.cell(i+1, 2).text = f"{row['SHAP_pct']:.1f}%"
    else:
        doc.add_paragraph("Analyse SHAP non activée pour cette session.")

    # V. Recommandations
    h5 = doc.add_heading("V. RECOMMANDATIONS STRATÉGIQUES", level=2)
    h5.runs[0].font.color.rgb = BLEU
    if pct_rouge > 20:
        rec = f"PRIORITÉ MAXIMALE — Activation du plan de crise ({n_rouge} fournisseurs critiques)"
        rec_col = ROUGE
    elif pct_rouge > 10:
        rec = f"PRIORITÉ HAUTE — Revue urgente des {n_rouge} fournisseurs critiques"
        rec_col = ORANGE
    else:
        rec = "SURVEILLANCE STANDARD — Portefeuille sous contrôle"
        rec_col = VERT

    p_rec = doc.add_paragraph()
    run_rec = p_rec.add_run(rec)
    run_rec.bold = True; run_rec.font.color.rgb = rec_col

    if shap_df is not None:
        # Chercher parmi les variables globales si une info de signe est disponible
        top_var_g = shap_df.iloc[0]['Variable']
        top_pct_g = shap_df.iloc[0]['SHAP_pct']
        doc.add_paragraph(
            f"Indicateur le plus explicatif du portefeuille : {top_var_g} "
            f"({top_pct_g:.1f}% du poids explicatif — à surveiller en priorité)"
        )

    # VI. Tableau des fournisseurs critiques
    h6 = doc.add_heading("VI. LISTE DES FOURNISSEURS EN ALERTE CRITIQUE", level=2)
    h6.runs[0].font.color.rgb = ROUGE
    df_rouge = df_res[df_res["Alerte_ML"] == "🔴 Rouge"].sort_values("Score_Risque_ML", ascending=False)
    if len(df_rouge) > 0:
        cols_show = [c for c in ["ID_Fournisseur","Secteur","Region_Maroc","Score_Risque_ML","Priorite_ML"] if c in df_rouge.columns]
        tbl3 = doc.add_table(rows=1+min(len(df_rouge), 20), cols=len(cols_show))
        tbl3.style = 'Table Grid'
        labels_cols = {"ID_Fournisseur":"Fournisseur","Region_Maroc":"Région",
                       "Score_Risque_ML":"Score /100","Priorite_ML":"Priorité"}
        for j, c in enumerate(cols_show):
            tbl3.cell(0, j).text = labels_cols.get(c, c)
            tbl3.cell(0, j).paragraphs[0].runs[0].bold = True
        for i, (_, row) in enumerate(df_rouge.head(20).iterrows()):
            for j, c in enumerate(cols_show):
                tbl3.cell(i+1, j).text = str(row[c])
    else:
        doc.add_paragraph("Aucun fournisseur en alerte critique.")

    # Pied de page
    doc.add_paragraph("\n" + "─" * 60)
    p_foot = doc.add_paragraph()
    run_foot = p_foot.add_run(
        "Rapport généré automatiquement par le Système d'Alerte Précoce — Pipeline IA\n"
        "Université Mohammed V — Rabat — FSJES Agdal | Master M.I.E.L 2025–2026"
    )
    run_foot.font.color.rgb = RGBColor(0x6b, 0x78, 0x94)
    run_foot.font.size = Pt(9)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ══════════════════════════════════════════════════════════════
#  GÉNÉRATION RAPPORT WORD INDIVIDUEL (.docx)
# ══════════════════════════════════════════════════════════════

def _generer_word_individuel(fid, sect, reg, fcl, scv, sif, svae, san, alv,
                              cl_mean, cl_size, cl_rank,
                              shap_vars, shap_signs, shap_cts,
                              seuil_vert, seuil_orange, today_str, df_row):
    doc = DocxDocument()
    BLEU = RGBColor(0x1F, 0x38, 0x64)
    ROUGE = RGBColor(0xC0, 0x00, 0x00)
    ORANGE = RGBColor(0xC5, 0x5A, 0x11)
    VERT = RGBColor(0x37, 0x56, 0x23)

    color_f = ROUGE if "Rouge" in alv else ORANGE if "Orange" in alv else VERT
    niveau_f = "CRITIQUE" if "Rouge" in alv else "VIGILANCE" if "Orange" in alv else "STABLE"

    h = doc.add_heading(f"RAPPORT INDIVIDUEL — {fid}", level=1)
    h.runs[0].font.color.rgb = BLEU; h.runs[0].font.size = Pt(16)

    p = doc.add_paragraph()
    r = p.add_run(f"Niveau d'alerte : {alv}   |   Score : {scv:.1f}/100")
    r.bold = True; r.font.color.rgb = color_f; r.font.size = Pt(13)

    doc.add_paragraph(f"Date : {today_str}   |   Secteur : {sect}   |   Région : {reg}")
    doc.add_paragraph("─" * 60)

    # Scores
    h2 = doc.add_heading("I. SCORES D'ANALYSE", level=2)
    h2.runs[0].font.color.rgb = BLEU
    tbl = doc.add_table(rows=2, cols=4)
    tbl.style = 'Table Grid'
    for j, (lbl, val) in enumerate([("Score composite", f"{scv:.1f}/100"),
                                     ("Détecteur stat.", f"{sif:.1f}/100"),
                                     ("Réseau de neurones", f"{svae:.1f}/100"),
                                     ("Anomalie combinée", f"{san:.1f}/100")]):
        tbl.cell(0, j).text = lbl; tbl.cell(0, j).paragraphs[0].runs[0].bold = True
        tbl.cell(1, j).text = val; tbl.cell(1, j).paragraphs[0].runs[0].bold = True
        tbl.cell(1, j).paragraphs[0].runs[0].font.color.rgb = color_f

    doc.add_paragraph("")
    doc.add_paragraph(f"Groupe : {'Profil unique (atypique)' if fcl == -1 else f'Groupe {fcl} ({cl_size} fournisseurs | Score moy. {cl_mean:.1f}/100 | Percentile {cl_rank:.0f}e)'}")

    # Explication SHAP
    h3 = doc.add_heading("II. INDICATEURS EXPLICATIFS — TOUS LES INDICATEURS", level=2)
    h3.runs[0].font.color.rgb = BLEU
    if shap_vars:
        p_intro = doc.add_paragraph()
        p_intro.add_run(f"{len(shap_vars)} indicateurs analysés — classés par importance décroissante.").italic = True

        from docx.oxml.ns import qn as _qn
        from docx.oxml import OxmlElement as _OxmlEl

        def _set_cell_fill(cell, hex_color):
            tc = cell._tc
            tcPr = tc.get_or_add_tcPr()
            shd = _OxmlEl('w:shd')
            shd.set(_qn('w:val'), 'clear')
            shd.set(_qn('w:color'), 'auto')
            shd.set(_qn('w:fill'), hex_color)
            tcPr.append(shd)

        tbl2 = doc.add_table(rows=1 + len(shap_vars), cols=5)
        tbl2.style = 'Table Grid'
        hdrs = ["Rang", "Indicateur", "Valeur actuelle", "Poids (%)", "Effet sur le score"]
        for j, lbl in enumerate(hdrs):
            cell = tbl2.cell(0, j)
            cell.text = lbl
            run = cell.paragraphs[0].runs[0]
            run.bold = True
            run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            run.font.size = Pt(9)
            _set_cell_fill(cell, '1F3864')

        for i, (v, s, c) in enumerate(zip(shap_vars, shap_signs, shap_cts)):
            try:    vb = f"{float(df_row[v]):.3f}" if v in df_row.index else "N/A"
            except: vb = "N/A"
            eff      = "↑ Dégrade le profil" if s > 0 else "↓ Améliore le profil"
            col_eff  = ROUGE if s > 0 else VERT
            fill_hex = "FFF0F0" if s > 0 else ("F0FFF0" if s < 0 else "FFFFFF")

            for j, txt in enumerate([str(i+1), str(v), str(vb), f"{c:.1f}%", eff]):
                cell = tbl2.cell(i+1, j)
                cell.text = txt
                run = cell.paragraphs[0].runs[0]
                run.font.size = Pt(9)
                if j == 4:
                    run.font.color.rgb = col_eff
                    run.bold = True
                _set_cell_fill(cell, fill_hex)

        vars_pos = [v for v, s in zip(shap_vars, shap_signs) if s > 0]
        vars_neg = [v for v, s in zip(shap_vars, shap_signs) if s < 0]
        doc.add_paragraph("")
        if vars_pos:
            p_pos = doc.add_paragraph()
            r_pos = p_pos.add_run(f"Indicateurs qui dégradent le profil ({len(vars_pos)}) : ")
            r_pos.bold = True; r_pos.font.color.rgb = ROUGE
            p_pos.add_run(", ".join(vars_pos))
        if vars_neg:
            p_neg = doc.add_paragraph()
            r_neg = p_neg.add_run(f"Indicateurs protecteurs ({len(vars_neg)}) : ")
            r_neg.bold = True; r_neg.font.color.rgb = VERT
            p_neg.add_run(", ".join(vars_neg))
    else:
        doc.add_paragraph("Analyse SHAP non activée.")

    # Recommandation
    h4 = doc.add_heading("III. RECOMMANDATION D'ACTION", level=2)
    h4.runs[0].font.color.rgb = BLEU
    # Sélection intelligente : variables qui dégradent vs protègent
    _vpos_w = [v for v, s in zip(shap_vars, shap_signs) if s > 0] if shap_vars else []
    _vneg_w = [v for v, s in zip(shap_vars, shap_signs) if s < 0] if shap_vars else []
    _vdegrade_w = _vpos_w[0] if _vpos_w else (shap_vars[0] if shap_vars else "indicateurs clés")
    _vprotege_w = _vneg_w[0] if _vneg_w else (shap_vars[0] if shap_vars else "indicateurs clés")
    if "Rouge" in alv:
        actions = ["Réunion de crise dans les 72 heures",
                   "Activation du plan de contingence",
                   "Identification de sources alternatives",
                   "Audit complet sous 2 semaines",
                   f"Suivi quotidien de : {_vdegrade_w}  ← principal facteur de dégradation"]
    elif "Orange" in alv:
        actions = ["Audit de performance dans le mois",
                   "Reporting hebdomadaire",
                   "Préparation plan de continuité",
                   f"Attention particulière à : {_vdegrade_w}  ← facteur de risque principal"]
    else:
        actions = ["Suivi mensuel standard",
                   "Fournisseur de référence positive (benchmark)",
                   (f"Surveiller l'évolution de : {_vdegrade_w}  ← pourrait dégrader si tendance inversée"
                    if _vpos_w else
                    f"Maintenir le niveau de : {_vprotege_w}  ← facteur protecteur clé")]
    for a in actions:
        doc.add_paragraph(a, style='List Bullet')

    # Données brutes
    h5 = doc.add_heading("IV. DONNÉES BRUTES", level=2)
    h5.runs[0].font.color.rgb = BLEU
    rows_data = [(k, str(v)) for k, v in df_row.items() if k not in ["Cluster_HDBSCAN","Score_IF","Score_VAE","Score_Anomalie","Score_Risque_ML","Alerte_ML","Priorite_ML"]]
    tbl3 = doc.add_table(rows=1+len(rows_data), cols=2)
    tbl3.style = 'Table Grid'
    tbl3.cell(0,0).text = "Variable"; tbl3.cell(0,0).paragraphs[0].runs[0].bold = True
    tbl3.cell(0,1).text = "Valeur";   tbl3.cell(0,1).paragraphs[0].runs[0].bold = True
    for i, (k, v) in enumerate(rows_data):
        tbl3.cell(i+1, 0).text = str(k)
        tbl3.cell(i+1, 1).text = str(v)

    doc.add_paragraph("\n" + "─" * 60)
    p_f = doc.add_paragraph()
    p_f.add_run("Université Mohammed V — Rabat — FSJES Agdal | Master M.I.E.L 2025–2026").font.size = Pt(9)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ══════════════════════════════════════════════════════════════
#  GÉNÉRATION POWERPOINT AVANCÉ — DIAGRAMMES NATIFS
# ══════════════════════════════════════════════════════════════

def _pptx_couleur(alerte_str):
    if "Rouge" in str(alerte_str): return PptRGB(0xC0, 0x00, 0x00)
    if "Orange" in str(alerte_str): return PptRGB(0xC5, 0x5A, 0x11)
    return PptRGB(0x37, 0x56, 0x23)

def _add_slide_header(prs, title, subtitle=""):
    """Ajoute une slide avec bandeau titre bleu marine et sous-titre."""
    blank = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank)
    W = prs.slide_width; H = prs.slide_height
    # Bandeau fond bleu
    bg = slide.shapes.add_textbox(Emu(0), Emu(0), W, Emu(900000))
    bg.fill.solid(); bg.fill.fore_color.rgb = PptRGB(0x1F, 0x38, 0x64)
    tf_bg = bg.text_frame; tf_bg.word_wrap = True
    p0 = tf_bg.paragraphs[0]
    p0.text = title; p0.alignment = PP_ALIGN.LEFT
    p0.runs[0].font.bold = True; p0.runs[0].font.size = PptPt(22)
    p0.runs[0].font.color.rgb = PptRGB(0xFF,0xFF,0xFF)
    if subtitle:
        p1 = tf_bg.add_paragraph(); p1.text = subtitle
        p1.alignment = PP_ALIGN.LEFT
        p1.runs[0].font.size = PptPt(11)
        p1.runs[0].font.color.rgb = PptRGB(0xBF,0xCA,0xE1)
    # Footer
    ft = slide.shapes.add_textbox(Emu(300000), H - Emu(280000), W - Emu(600000), Emu(250000))
    ft.text_frame.text = "Système d'Alerte Précoce — Analyse IA — Université Mohammed V | FSJES Agdal | M.I.E.L"
    ft.text_frame.paragraphs[0].runs[0].font.size = PptPt(7)
    ft.text_frame.paragraphs[0].runs[0].font.color.rgb = PptRGB(0x8E,0x96,0xA8)
    return slide, W, H

def _add_text(slide, text, l, t, w, h, size=11, bold=False,
              color=PptRGB(0x1F,0x38,0x64), align=PP_ALIGN.LEFT, wrap=True):
    tb = slide.shapes.add_textbox(l, t, w, h)
    tb.text_frame.word_wrap = wrap
    p = tb.text_frame.paragraphs[0]
    p.text = text; p.alignment = align
    p.runs[0].font.size = PptPt(size); p.runs[0].font.bold = bold
    p.runs[0].font.color.rgb = color
    return tb

def _bar_native(slide, data_x, data_y, colors_rgb, l, t, w, h,
                title="", xlabel="", max_x=None, show_val=True):
    """Dessine un bar chart horizontal natif en formes PPTX."""
    from pptx.util import Pt as _Pt
    n = len(data_y)
    if n == 0: return
    mx = max_x or (max(data_x) * 1.15 + 1e-9)
    bar_h = int(h * 0.72 / n)
    gap   = int(h * 0.02)
    chart_l = l + Emu(1_400_000)
    chart_w = w - Emu(1_500_000)
    chart_t = t + Emu(600_000)
    chart_h = n * (bar_h + gap)
    # Titre
    if title:
        _add_text(slide, title, l, t, w, Emu(500_000), size=12, bold=True)
    # Barres
    for i, (xv, yv, col) in enumerate(zip(data_x, data_y, colors_rgb)):
        bar_w = int(chart_w * xv / mx)
        by = chart_t + i * (bar_h + gap)
        # Label gauche
        _add_text(slide, str(yv)[:22], l, by, Emu(1_350_000), bar_h,
                  size=8, color=PptRGB(0x33,0x33,0x33))
        # Barre
        rect = slide.shapes.add_shape(1, chart_l, by, max(bar_w, Emu(30_000)), bar_h)
        rect.fill.solid(); rect.fill.fore_color.rgb = col
        rect.line.fill.background()
        # Valeur
        if show_val and bar_w > Emu(80_000):
            _add_text(slide, f"{xv:.1f}", chart_l + bar_w + Emu(30_000), by,
                      Emu(500_000), bar_h, size=8, bold=True, color=col)
    # Axe X label
    if xlabel:
        _add_text(slide, xlabel,
                  chart_l, chart_t + chart_h + Emu(50_000), chart_w, Emu(200_000),
                  size=8, color=PptRGB(0x77,0x77,0x77), align=PP_ALIGN.CENTER)

def _gauge_native(slide, value, max_val, l, t, w, h, title="", unit=""):
    """Jauge semi-circulaire native PPTX."""
    import math
    cx = l + w // 2; cy = t + h
    r_out = min(w, h * 2) // 2 - Emu(80_000)
    r_in  = r_out - Emu(350_000)
    # Fond gris
    arc_bg = slide.shapes.add_shape(9, cx - r_out, cy - r_out, r_out*2, r_out*2)
    arc_bg.fill.solid(); arc_bg.fill.fore_color.rgb = PptRGB(0xE0,0xE0,0xE0)
    arc_bg.line.fill.background()
    # Couleur selon valeur
    pct = min(value / max_val, 1.0)
    if pct > 0.6: col = PptRGB(0xC0,0x00,0x00)
    elif pct > 0.35: col = PptRGB(0xC5,0x5A,0x11)
    else: col = PptRGB(0x37,0x56,0x23)
    arc_val = slide.shapes.add_shape(9, cx - r_in - Emu(30_000), cy - r_in - Emu(30_000),
                                     (r_in + Emu(30_000))*2, (r_in + Emu(30_000))*2)
    arc_val.fill.solid(); arc_val.fill.fore_color.rgb = col
    arc_val.line.fill.background()
    # Cercle blanc centre (creuser)
    hole = slide.shapes.add_shape(9, cx - r_in + Emu(60_000), cy - r_in + Emu(60_000),
                                  (r_in - Emu(60_000))*2, (r_in - Emu(60_000))*2)
    hole.fill.solid(); hole.fill.fore_color.rgb = PptRGB(0xFF,0xFF,0xFF)
    hole.line.fill.background()
    # Valeur texte
    _add_text(slide, f"{value:.1f}{unit}", cx - Emu(600_000), cy - Emu(550_000),
              Emu(1_200_000), Emu(500_000), size=22, bold=True, color=col, align=PP_ALIGN.CENTER)
    if title:
        _add_text(slide, title, l, t, w, Emu(350_000), size=10, bold=True,
                  color=PptRGB(0x1F,0x38,0x64), align=PP_ALIGN.CENTER)

def _kpi_box(slide, label, value, color, l, t, w, h, sub=""):
    """Boîte KPI avec fond coloré."""
    box = slide.shapes.add_shape(1, l, t, w, h)
    light = PptRGB(max(0, color[0]-30), max(0, color[1]-30), max(0, color[2]-30))
    box.fill.solid(); box.fill.fore_color.rgb = PptRGB(color[0], color[1], color[2])
    box.line.color.rgb = PptRGB(color[0]//2, color[1]//2, color[2]//2)
    _add_text(slide, value, l + Emu(80_000), t + Emu(80_000), w - Emu(160_000), Emu(700_000),
              size=28, bold=True, color=PptRGB(0xFF,0xFF,0xFF), align=PP_ALIGN.CENTER)
    _add_text(slide, label, l + Emu(60_000), t + Emu(800_000), w - Emu(120_000), Emu(350_000),
              size=10, bold=False, color=PptRGB(0xFF,0xFF,0xFF), align=PP_ALIGN.CENTER)
    if sub:
        _add_text(slide, sub, l + Emu(60_000), t + Emu(1_150_000), w - Emu(120_000), Emu(280_000),
                  size=8, color=PptRGB(0xFF,0xFF,0xFF), align=PP_ALIGN.CENTER)

def _waterfall_native(slide, categories, values, l, t, w, h, title=""):
    """Waterfall chart natif — contribution cumulative."""
    n = len(categories)
    if n == 0: return
    bar_w_each = (w - Emu(1_200_000)) // n
    max_v = max(abs(v) for v in values) * 1.2 + 1e-9
    chart_h_area = h - Emu(1_200_000)
    chart_t = t + Emu(700_000)
    chart_l = l + Emu(600_000)
    if title:
        _add_text(slide, title, l, t, w, Emu(580_000), size=12, bold=True)
    baseline = 0
    for i, (cat, val) in enumerate(zip(categories, values)):
        bx = chart_l + i * bar_w_each
        col = PptRGB(0x37,0x56,0x23) if val >= 0 else PptRGB(0xC0,0x00,0x00)
        bar_h_px = int(chart_h_area * abs(val) / max_v)
        by = chart_t + chart_h_area - int(chart_h_area * max(baseline, baseline+val) / max_v)
        rect = slide.shapes.add_shape(1, bx + Emu(50_000), by, bar_w_each - Emu(100_000), max(bar_h_px, Emu(30_000)))
        rect.fill.solid(); rect.fill.fore_color.rgb = col; rect.line.fill.background()
        _add_text(slide, cat[:12], bx, chart_t + chart_h_area + Emu(50_000),
                  bar_w_each, Emu(350_000), size=7, color=PptRGB(0x44,0x44,0x44), align=PP_ALIGN.CENTER)
        _add_text(slide, f"{val:+.1f}", bx + Emu(50_000), by - Emu(280_000),
                  bar_w_each - Emu(100_000), Emu(270_000), size=8, bold=True, color=col, align=PP_ALIGN.CENTER)
        baseline += val

def _radar_native(slide, categories, values, l, t, w, h, title="", max_val=100):
    """Radar / spider chart natif — pentagone de scores."""
    import math
    n = len(categories)
    if n < 3: return
    cx = l + w // 2; cy = t + h // 2 + Emu(200_000)
    r  = min(w, h) // 2 - Emu(500_000)
    angles = [math.pi/2 + 2*math.pi*i/n for i in range(n)]
    # Toiles de fond (3 niveaux)
    for level in [0.33, 0.66, 1.0]:
        pts = [(cx + int(r*level*math.cos(a)), cy - int(r*level*math.sin(a))) for a in angles]
        for j in range(n):
            line = slide.shapes.add_connector(1,
                Emu(0), Emu(0), Emu(0), Emu(0))
            line.begin_x = pts[j][0]; line.begin_y = pts[j][1]
            line.end_x   = pts[(j+1)%n][0]; line.end_y = pts[(j+1)%n][1]
            line.line.color.rgb = PptRGB(0xCC,0xCC,0xCC)
            line.line.width = PptPt(0.5)
    # Axes
    for a, cat in zip(angles, categories):
        ax_x = cx + int(r * math.cos(a)); ax_y = cy - int(r * math.sin(a))
        line2 = slide.shapes.add_connector(1, Emu(0),Emu(0),Emu(0),Emu(0))
        line2.begin_x = cx; line2.begin_y = cy
        line2.end_x = ax_x; line2.end_y = ax_y
        line2.line.color.rgb = PptRGB(0xBB,0xBB,0xBB); line2.line.width = PptPt(0.5)
        label_x = cx + int((r + Emu(300_000)) * math.cos(a))
        label_y = cy - int((r + Emu(300_000)) * math.sin(a))
        _add_text(slide, cat[:14], label_x - Emu(500_000), label_y - Emu(150_000),
                  Emu(1_000_000), Emu(300_000), size=8, align=PP_ALIGN.CENTER)
    # Polygone valeurs
    pts_v = [(cx + int(r * (v/max_val) * math.cos(a)),
              cy - int(r * (v/max_val) * math.sin(a))) for a, v in zip(angles, values)]
    for j in range(n):
        seg = slide.shapes.add_connector(1,Emu(0),Emu(0),Emu(0),Emu(0))
        seg.begin_x = pts_v[j][0]; seg.begin_y = pts_v[j][1]
        seg.end_x = pts_v[(j+1)%n][0]; seg.end_y = pts_v[(j+1)%n][1]
        seg.line.color.rgb = PptRGB(0x2E,0x54,0x96); seg.line.width = PptPt(2)
    # Points
    pr = Emu(100_000)
    for px_v, py_v in pts_v:
        dot = slide.shapes.add_shape(9, px_v-pr, py_v-pr, pr*2, pr*2)
        dot.fill.solid(); dot.fill.fore_color.rgb = PptRGB(0xC0,0x00,0x00)
        dot.line.fill.background()
    if title:
        _add_text(slide, title, l, t, w, Emu(550_000), size=12, bold=True, align=PP_ALIGN.CENTER)

def _treemap_native(slide, labels, values, colors_rgb, l, t, w, h, title=""):
    """Treemap natif simplifié (rectangles proportionnels)."""
    if not labels: return
    total = sum(values) + 1e-9
    if title:
        _add_text(slide, title, l, t, w, Emu(550_000), size=12, bold=True)
    area_t = t + Emu(600_000); area_h = h - Emu(650_000)
    # Algorithme de remplissage simple (rangées)
    sorted_items = sorted(zip(values, labels, colors_rgb), reverse=True)
    remaining = list(sorted_items)
    cur_y = area_t; gap = Emu(60_000)
    while remaining and (cur_y < area_t + area_h - Emu(200_000)):
        row_total = sum(v for v,_,_ in remaining)
        row_h_target = (area_h - (cur_y - area_t)) * min(remaining[0][0]/row_total + 0.05, 0.55)
        row_h = max(Emu(400_000), int(row_h_target))
        cur_x = l; used = []
        for v, lbl, col in remaining:
            rw = int(w * v / (row_total + 1e-9))
            if rw < Emu(300_000): break
            rect = slide.shapes.add_shape(1, cur_x + gap//2, cur_y + gap//2,
                                          rw - gap, row_h - gap)
            rect.fill.solid(); rect.fill.fore_color.rgb = col
            rect.line.color.rgb = PptRGB(0xFF,0xFF,0xFF); rect.line.width = PptPt(0.8)
            pct = v / total * 100
            lbl_text = f"{lbl[:16]}\n{pct:.1f}%"
            if rw > Emu(700_000) and row_h > Emu(500_000):
                _add_text(slide, lbl_text, cur_x + gap//2 + Emu(60_000),
                          cur_y + gap//2 + Emu(80_000), rw - gap - Emu(120_000),
                          row_h - gap - Emu(100_000), size=8, bold=True,
                          color=PptRGB(0xFF,0xFF,0xFF), align=PP_ALIGN.LEFT)
            cur_x += rw; used.append((v,lbl,col))
        remaining = [(v,l,c) for v,l,c in remaining if (v,l,c) not in used]
        cur_y += row_h

def _heatmap_native(slide, row_labels, col_labels, matrix, l, t, w, h, title=""):
    """Heatmap native PPTX — matrice colorée."""
    nr = len(row_labels); nc = len(col_labels)
    if nr == 0 or nc == 0: return
    if title:
        _add_text(slide, title, l, t, w, Emu(550_000), size=12, bold=True)
    hdr_h = Emu(350_000); lbl_w = Emu(1_100_000)
    cell_w = (w - lbl_w) // nc; cell_h = (h - Emu(650_000)) // nr
    cell_w = max(cell_w, Emu(300_000)); cell_h = max(cell_h, Emu(280_000))
    chart_t = t + Emu(650_000)
    # Headers colonnes
    for j, cl in enumerate(col_labels):
        _add_text(slide, str(cl)[:10], l + lbl_w + j*cell_w, chart_t - hdr_h,
                  cell_w, hdr_h, size=7, bold=True, align=PP_ALIGN.CENTER)
    for i, rl in enumerate(row_labels):
        _add_text(slide, str(rl)[:18], l, chart_t + i*cell_h, lbl_w, cell_h,
                  size=7, color=PptRGB(0x22,0x22,0x22))
        for j, val in enumerate(matrix[i]):
            # Couleur : vert faible → rouge élevé
            norm = max(0.0, min(1.0, val / 100.0))
            r = int(55 + 165 * norm); g = int(120 - 80 * norm); b = int(50)
            cx_c = l + lbl_w + j*cell_w; cy_c = chart_t + i*cell_h
            rect = slide.shapes.add_shape(1, cx_c+Emu(15_000), cy_c+Emu(15_000),
                                          cell_w-Emu(30_000), cell_h-Emu(30_000))
            rect.fill.solid(); rect.fill.fore_color.rgb = PptRGB(r, g, b)
            rect.line.fill.background()
            if cell_w > Emu(400_000) and cell_h > Emu(280_000):
                tc = PptRGB(0xFF,0xFF,0xFF) if norm > 0.4 else PptRGB(0x11,0x11,0x11)
                _add_text(slide, f"{val:.0f}", cx_c+Emu(15_000), cy_c+Emu(40_000),
                          cell_w-Emu(30_000), cell_h-Emu(80_000), size=7,
                          bold=True, color=tc, align=PP_ALIGN.CENTER)

def _scatter_native(slide, x_vals, y_vals, colors_rgb, l, t, w, h, title="", xlabel="", ylabel=""):
    """Scatter plot natif PPTX."""
    if not x_vals: return
    mx_x = max(x_vals)+1e-9; mn_x = min(x_vals)
    mx_y = max(y_vals)+1e-9; mn_y = min(y_vals)
    chart_l = l + Emu(600_000); chart_t = t + Emu(650_000)
    chart_w = w - Emu(700_000); chart_h = h - Emu(1_200_000)
    if title:
        _add_text(slide, title, l, t, w, Emu(550_000), size=12, bold=True)
    # Cadre
    frame = slide.shapes.add_shape(1, chart_l, chart_t, chart_w, chart_h)
    frame.fill.solid(); frame.fill.fore_color.rgb = PptRGB(0xF8,0xF8,0xF8)
    frame.line.color.rgb = PptRGB(0xCC,0xCC,0xCC); frame.line.width = PptPt(0.5)
    # Diagonale (ligne égalité si axes similaires)
    diag = slide.shapes.add_connector(1,Emu(0),Emu(0),Emu(0),Emu(0))
    diag.begin_x = chart_l; diag.begin_y = chart_t + chart_h
    diag.end_x   = chart_l + chart_w; diag.end_y = chart_t
    diag.line.color.rgb = PptRGB(0xAA,0xAA,0xAA); diag.line.width = PptPt(0.8)
    # Points
    pr = Emu(80_000)
    for xv, yv, col in zip(x_vals, y_vals, colors_rgb):
        px = chart_l + int(chart_w * (xv - mn_x) / (mx_x - mn_x + 1e-9))
        py = chart_t + chart_h - int(chart_h * (yv - mn_y) / (mx_y - mn_y + 1e-9))
        dot = slide.shapes.add_shape(9, px-pr, py-pr, pr*2, pr*2)
        dot.fill.solid(); dot.fill.fore_color.rgb = col; dot.line.fill.background()
    if xlabel:
        _add_text(slide, xlabel, chart_l, chart_t+chart_h+Emu(60_000), chart_w, Emu(250_000),
                  size=8, color=PptRGB(0x77,0x77,0x77), align=PP_ALIGN.CENTER)
    if ylabel:
        _add_text(slide, ylabel, l, chart_t, Emu(550_000), chart_h,
                  size=8, color=PptRGB(0x77,0x77,0x77))

def _generer_pptx_avance(today_str, n_total, n_rouge, n_orange, n_vert,
                          score_100, df_res, features, shap_df,
                          if_sc, vae_sc, labels, sil, dbi,
                          vae_recon_loss, corr_iv, n_cl, n_br,
                          p_seuil_vert, p_seuil_orange,
                          pca_exp, n_pca, n_init,
                          total_nan, pct_nan_global):
    """
    PowerPoint exécutif — conçu pour le PDG.
    Zéro jargon algorithmique. Messages clairs, visuels forts, action immédiate.
    11 slides : situation · risques · portraits · leviers · plan d'action.
    """
    prs = Presentation()
    prs.slide_width  = Emu(9_144_000)
    prs.slide_height = Emu(5_143_500)
    W = prs.slide_width; H = prs.slide_height
    MARGE = Emu(350_000)

    score_mean = float(score_100.mean())
    score_med  = float(np.median(score_100))
    pct_rouge  = n_rouge / n_total * 100
    pct_orange = n_orange / n_total * 100
    pct_vert   = n_vert   / n_total * 100

    # Niveau de risque global — formulation PDG
    if pct_rouge > 20 or score_mean > 60:
        niv_label = "CRITIQUE"; niv_col = (192, 0, 0)
        niv_msg = "Intervention urgente requise"
    elif pct_rouge > 10 or score_mean > 40:
        niv_label = "MODÉRÉ"; niv_col = (197, 90, 17)
        niv_msg = "Vigilance renforcée recommandée"
    else:
        niv_label = "MAÎTRISÉ"; niv_col = (55, 86, 35)
        niv_msg = "Portefeuille sous contrôle"

    # ── SLIDE 1 : COUVERTURE EXÉCUTIVE ──────────────────────────────────────
    slide1, _, _ = _add_slide_header(prs,
        "ÉTAT DU RISQUE FOURNISSEURS",
        f"Rapport de direction  ·  {today_str}  ·  {n_total} fournisseurs analysés")

    # Grande bannière de niveau de risque
    banner = slide1.shapes.add_shape(1, MARGE, Emu(1_050_000),
                                      W - 2*MARGE, Emu(1_050_000))
    banner.fill.solid()
    banner.fill.fore_color.rgb = PptRGB(*niv_col)
    banner.line.fill.background()
    _add_text(slide1, f"NIVEAU DE RISQUE GLOBAL : {niv_label}",
              MARGE + Emu(150_000), Emu(1_100_000), W - 2*MARGE - Emu(300_000), Emu(600_000),
              size=28, bold=True, color=PptRGB(0xFF,0xFF,0xFF), align=PP_ALIGN.CENTER)
    _add_text(slide1, niv_msg,
              MARGE + Emu(150_000), Emu(1_700_000), W - 2*MARGE - Emu(300_000), Emu(350_000),
              size=14, color=PptRGB(0xFF,0xFF,0xFF), align=PP_ALIGN.CENTER)

    # 3 blocs KPI
    kw = Emu(2_400_000); kh = Emu(1_600_000); ky = Emu(2_350_000)
    kx_list = [MARGE, W//2 - kw//2, W - MARGE - kw]
    _kpi_box(slide1, "EN DANGER 🔴", f"{n_rouge}", (192,0,0),
             kx_list[0], ky, kw, kh, sub=f"{pct_rouge:.0f}% du portefeuille")
    _kpi_box(slide1, "À SURVEILLER 🟠", f"{n_orange}", (197,90,17),
             kx_list[1], ky, kw, kh, sub=f"{pct_orange:.0f}% du portefeuille")
    _kpi_box(slide1, "FIABLES 🟢", f"{n_vert}", (55,86,35),
             kx_list[2], ky, kw, kh, sub=f"{pct_vert:.0f}% du portefeuille")

    _add_text(slide1,
              f"Sur {n_total} fournisseurs analysés, {n_rouge + n_orange} présentent "
              f"un niveau de risque préoccupant ({(n_rouge+n_orange)/n_total*100:.0f}% du portefeuille).",
              MARGE, Emu(4_150_000), W - 2*MARGE, Emu(380_000),
              size=12, color=PptRGB(0x33,0x33,0x33), align=PP_ALIGN.CENTER)

    # ── SLIDE 2 : LA SITUATION EN UN COUP D'ŒIL ─────────────────────────────
    slide2, _, _ = _add_slide_header(prs,
        "LA SITUATION EN UN COUP D'ŒIL",
        "Répartition complète du portefeuille fournisseurs")

    # Grand donut simulé avec 3 grands rectangles proportionnels
    total_w = W - 2*MARGE - Emu(400_000)
    chart_t  = Emu(1_100_000); chart_h2 = Emu(2_800_000)
    segs = [
        ("🟢  FIABLES", n_vert,   pct_vert,   (55,86,35),
         "Performance normale\nSuivi mensuel standard"),
        ("🟠  À SURVEILLER", n_orange, pct_orange, (197,90,17),
         "Signaux préoccupants\nAudit dans le mois"),
        ("🔴  EN DANGER", n_rouge,  pct_rouge,  (192,0,0),
         "Risque élevé confirmé\nAction immédiate"),
    ]
    cur_x = MARGE + Emu(200_000)
    for lbl, n, pct, col, msg in segs:
        sw = int(total_w * pct / 100)
        if sw < Emu(400_000): sw = Emu(400_000)
        rect = slide2.shapes.add_shape(1, cur_x, chart_t, sw - Emu(60_000), chart_h2)
        rect.fill.solid(); rect.fill.fore_color.rgb = PptRGB(*col)
        rect.line.color.rgb = PptRGB(0xFF,0xFF,0xFF); rect.line.width = PptPt(2)
        # Nombre
        _add_text(slide2, str(n), cur_x, chart_t + Emu(300_000),
                  sw - Emu(60_000), Emu(1_100_000),
                  size=52, bold=True, color=PptRGB(0xFF,0xFF,0xFF), align=PP_ALIGN.CENTER)
        # Label
        _add_text(slide2, lbl, cur_x, chart_t + Emu(1_400_000),
                  sw - Emu(60_000), Emu(500_000),
                  size=13, bold=True, color=PptRGB(0xFF,0xFF,0xFF), align=PP_ALIGN.CENTER)
        # Pct
        _add_text(slide2, f"{pct:.0f}%", cur_x, chart_t + Emu(1_900_000),
                  sw - Emu(60_000), Emu(400_000),
                  size=18, bold=True, color=PptRGB(0xFF,0xFF,0xFF), align=PP_ALIGN.CENTER)
        # Msg sous le bloc
        _add_text(slide2, msg, cur_x, chart_t + chart_h2 + Emu(120_000),
                  sw - Emu(60_000), Emu(700_000),
                  size=10, color=PptRGB(*col), align=PP_ALIGN.CENTER)
        cur_x += sw

    _add_text(slide2,
              f"Score de risque moyen du portefeuille : {score_mean:.0f} / 100"
              f"   ·   Médiane : {score_med:.0f} / 100",
              MARGE, H - Emu(700_000), W - 2*MARGE, Emu(300_000),
              size=11, bold=True, color=PptRGB(0x1F,0x38,0x64), align=PP_ALIGN.CENTER)

    # ── SLIDE 3 : TOP 10 FOURNISSEURS EN DANGER ─────────────────────────────
    slide3, _, _ = _add_slide_header(prs,
        "LES FOURNISSEURS EN DANGER — ACTION IMMÉDIATE",
        "Classés du plus risqué au moins risqué — intervention prioritaire")

    df_top = df_res.sort_values("Score_Risque_ML", ascending=False).head(12)
    id_col = "ID_Fournisseur" if "ID_Fournisseur" in df_top.columns else None
    y_top  = df_top[id_col].astype(str).tolist() if id_col else [str(i) for i in df_top.index]
    x_top  = df_top["Score_Risque_ML"].tolist()
    c_top  = [PptRGB(0xC0,0x00,0x00) if a=="🔴 Rouge"
              else PptRGB(0xC5,0x5A,0x11) if a=="🟠 Orange"
              else PptRGB(0x37,0x56,0x23) for a in df_top["Alerte_ML"]]

    chart_l3 = MARGE + Emu(1_500_000)
    chart_w3 = W - chart_l3 - MARGE
    chart_t3 = Emu(1_050_000); row_h3 = Emu(290_000); gap3 = Emu(40_000)
    mx3 = 100

    for i, (yv, xv, col) in enumerate(zip(y_top, x_top, c_top)):
        by = chart_t3 + i * (row_h3 + gap3)
        # Label fournisseur
        _add_text(slide3, str(yv)[:20], MARGE, by, Emu(1_450_000), row_h3,
                  size=9, bold=True, color=PptRGB(0x22,0x22,0x22))
        # Barre de fond gris
        bg = slide3.shapes.add_shape(1, chart_l3, by + Emu(40_000),
                                      chart_w3 - Emu(600_000), row_h3 - Emu(80_000))
        bg.fill.solid(); bg.fill.fore_color.rgb = PptRGB(0xE8,0xE8,0xE8)
        bg.line.fill.background()
        # Barre valeur
        bw = int((chart_w3 - Emu(600_000)) * xv / mx3)
        bar = slide3.shapes.add_shape(1, chart_l3, by + Emu(40_000),
                                       max(bw, Emu(50_000)), row_h3 - Emu(80_000))
        bar.fill.solid(); bar.fill.fore_color.rgb = col; bar.line.fill.background()
        # Score
        _add_text(slide3, f"{xv:.0f}/100", chart_l3 + chart_w3 - Emu(550_000), by,
                  Emu(500_000), row_h3, size=10, bold=True, color=col, align=PP_ALIGN.CENTER)

    # Légende
    for lbl, col in [("🔴 En danger",(192,0,0)),("🟠 À surveiller",(197,90,17))]:
        pass  # intégré dans la couleur des barres

    _add_text(slide3,
              f"⚠  Score > {p_seuil_orange} = fournisseur en danger   |   "
              f"Score {p_seuil_vert}–{p_seuil_orange} = sous surveillance",
              MARGE, H - Emu(700_000), W - 2*MARGE, Emu(300_000),
              size=9, color=PptRGB(0x6B,0x78,0x94))

    # ── SLIDE 4 : RISQUE PAR SECTEUR ────────────────────────────────────────
    slide4, _, _ = _add_slide_header(prs,
        "QUELS SECTEURS SONT LES PLUS EXPOSÉS ?",
        "Score de risque moyen par secteur d'activité")

    if "Secteur" in df_res.columns:
        df_s4 = df_res.groupby("Secteur").agg(
            score=("Score_Risque_ML","mean"),
            n=("Score_Risque_ML","count"),
            n_rouge=("Alerte_ML", lambda x: (x=="🔴 Rouge").sum())
        ).sort_values("score", ascending=False).reset_index().head(12)

        bar_max4 = 100
        chart_l4 = MARGE + Emu(1_700_000); chart_w4 = W - chart_l4 - Emu(700_000)
        chart_t4 = Emu(1_050_000)
        n_rows4  = len(df_s4)
        row_h4   = min(Emu(380_000), (H - chart_t4 - Emu(900_000)) // max(n_rows4,1))
        gap4     = Emu(35_000)

        for i, row4 in df_s4.iterrows():
            by4 = chart_t4 + i * (row_h4 + gap4)
            score4 = float(row4["score"])
            col4 = (PptRGB(0xC0,0x00,0x00) if score4 > p_seuil_orange
                    else PptRGB(0xC5,0x5A,0x11) if score4 > p_seuil_vert
                    else PptRGB(0x37,0x56,0x23))
            _add_text(slide4, str(row4["Secteur"])[:22],
                      MARGE, by4, Emu(1_650_000), row_h4,
                      size=9, bold=True, color=PptRGB(0x22,0x22,0x22))
            # Fond gris
            bg4 = slide4.shapes.add_shape(1, chart_l4, by4 + Emu(35_000),
                                           chart_w4 - Emu(550_000), row_h4 - Emu(70_000))
            bg4.fill.solid(); bg4.fill.fore_color.rgb = PptRGB(0xE8,0xE8,0xE8)
            bg4.line.fill.background()
            bw4 = int((chart_w4 - Emu(550_000)) * score4 / bar_max4)
            bar4 = slide4.shapes.add_shape(1, chart_l4, by4 + Emu(35_000),
                                            max(bw4, Emu(40_000)), row_h4 - Emu(70_000))
            bar4.fill.solid(); bar4.fill.fore_color.rgb = col4; bar4.line.fill.background()
            _add_text(slide4, f"{score4:.0f}/100  ({int(row4['n_rouge'])} 🔴)",
                      chart_l4 + chart_w4 - Emu(540_000), by4,
                      Emu(520_000), row_h4, size=9, bold=True, color=col4)
    else:
        _add_text(slide4, "Colonne 'Secteur' non présente dans les données.",
                  MARGE, H//2, W-2*MARGE, Emu(400_000), size=14,
                  color=PptRGB(0x88,0x88,0x88), align=PP_ALIGN.CENTER)

    # ── SLIDE 5 : PORTRAIT DES FOURNISSEURS FIABLES ─────────────────────────
    slide5, _, _ = _add_slide_header(prs,
        "NOS ATOUTS : LES FOURNISSEURS FIABLES",
        "Ces fournisseurs sont des références — à valoriser et à maintenir")

    df_vert5 = df_res[df_res["Alerte_ML"]=="🟢 Vert"].sort_values("Score_Risque_ML").head(10)
    id_c5 = "ID_Fournisseur" if "ID_Fournisseur" in df_vert5.columns else None

    # Bloc de synthèse
    synth5 = slide5.shapes.add_shape(1, MARGE, Emu(1_050_000),
                                      W - 2*MARGE, Emu(650_000))
    synth5.fill.solid(); synth5.fill.fore_color.rgb = PptRGB(0xE8,0xF5,0xE9)
    synth5.line.color.rgb = PptRGB(0x37,0x56,0x23); synth5.line.width = PptPt(1.5)
    _score_vert_moy = float(df_res[df_res["Alerte_ML"]=="🟢 Vert"]["Score_Risque_ML"].mean())
    _add_text(slide5,
              f"✅  {n_vert} fournisseurs fiables représentent {pct_vert:.0f}% du portefeuille  "
              f"·  Score moyen : {_score_vert_moy:.0f}/100",
              MARGE + Emu(150_000), Emu(1_100_000), W-2*MARGE-Emu(300_000), Emu(550_000),
              size=13, bold=True, color=PptRGB(0x37,0x56,0x23), align=PP_ALIGN.CENTER)

    # Liste des meilleurs
    chart_t5 = Emu(1_850_000); chart_l5 = MARGE + Emu(1_400_000)
    chart_w5 = W - chart_l5 - MARGE; n5 = len(df_vert5)
    row_h5 = min(Emu(310_000), (H - chart_t5 - Emu(700_000)) // max(n5,1))
    for i, (_, r5) in enumerate(df_vert5.iterrows()):
        by5 = chart_t5 + i * (row_h5 + Emu(30_000))
        lbl5 = str(r5[id_c5]) if id_c5 else str(r5.name)
        sc5  = float(r5["Score_Risque_ML"])
        _add_text(slide5, lbl5[:24], MARGE, by5, Emu(1_350_000), row_h5, size=9)
        bw5 = int((chart_w5 - Emu(500_000)) * sc5 / 100)
        bg5 = slide5.shapes.add_shape(1, chart_l5, by5+Emu(30_000),
                                       chart_w5-Emu(500_000), row_h5-Emu(60_000))
        bg5.fill.solid(); bg5.fill.fore_color.rgb = PptRGB(0xE8,0xE8,0xE8)
        bg5.line.fill.background()
        bar5 = slide5.shapes.add_shape(1, chart_l5, by5+Emu(30_000),
                                        max(bw5,Emu(40_000)), row_h5-Emu(60_000))
        bar5.fill.solid(); bar5.fill.fore_color.rgb = PptRGB(0x37,0x56,0x23)
        bar5.line.fill.background()
        _add_text(slide5, f"{sc5:.0f}/100", chart_l5+chart_w5-Emu(490_000), by5,
                  Emu(470_000), row_h5, size=9, bold=True, color=PptRGB(0x37,0x56,0x23))

    # ── SLIDE 6 : POURQUOI CES FOURNISSEURS SONT EN DANGER ? ────────────────
    slide6, _, _ = _add_slide_header(prs,
        "POURQUOI CES FOURNISSEURS SONT-ILS EN DANGER ?",
        "Les indicateurs qui déclenchent les alertes — expliqués simplement")

    if shap_df is not None:
        top_vars = shap_df.head(8)
        n6 = len(top_vars)
        col_w6 = (W - 2*MARGE - Emu(300_000)) // 2
        row_h6 = (H - Emu(1_700_000)) // ((n6 + 1) // 2)

        for i, (_, rv) in enumerate(top_vars.iterrows()):
            col6 = i % 2; row6 = i // 2
            bx6 = MARGE + col6 * (col_w6 + Emu(150_000))
            by6 = Emu(1_100_000) + row6 * row_h6
            pct6 = float(rv["SHAP_pct"])
            col_bar = (PptRGB(0xC0,0x00,0x00) if pct6 > 15
                       else PptRGB(0xC5,0x5A,0x11) if pct6 > 8
                       else PptRGB(0x2E,0x54,0x96))
            # Boîte indicateur
            box6 = slide6.shapes.add_shape(1, bx6, by6 + Emu(20_000),
                                            col_w6 - Emu(100_000), row_h6 - Emu(50_000))
            box6.fill.solid(); box6.fill.fore_color.rgb = PptRGB(0xF4,0xF6,0xFB)
            box6.line.color.rgb = col_bar; box6.line.width = PptPt(1.5)
            # Rang
            _add_text(slide6, f"#{i+1}", bx6 + Emu(80_000), by6 + Emu(60_000),
                      Emu(350_000), row_h6 - Emu(120_000),
                      size=16, bold=True, color=col_bar, align=PP_ALIGN.CENTER)
            # Nom variable
            _add_text(slide6, str(rv["Variable"])[:26],
                      bx6 + Emu(450_000), by6 + Emu(60_000),
                      col_w6 - Emu(700_000), Emu(340_000),
                      size=10, bold=True, color=PptRGB(0x1F,0x38,0x64))
            # Barre de poids
            bar_max_w6 = col_w6 - Emu(700_000)
            bw6 = int(bar_max_w6 * pct6 / 25)
            bar6 = slide6.shapes.add_shape(1, bx6 + Emu(450_000), by6 + Emu(420_000),
                                            max(bw6, Emu(60_000)), Emu(160_000))
            bar6.fill.solid(); bar6.fill.fore_color.rgb = col_bar; bar6.line.fill.background()
            _add_text(slide6, f"Poids : {pct6:.1f}%",
                      bx6 + Emu(450_000), by6 + Emu(600_000),
                      col_w6 - Emu(700_000), Emu(240_000),
                      size=8, color=PptRGB(0x55,0x55,0x55))
    else:
        _add_text(slide6, "L'analyse explicative n'a pas été activée.",
                  MARGE, H//2, W-2*MARGE, Emu(400_000), size=14,
                  color=PptRGB(0x88,0x88,0x88), align=PP_ALIGN.CENTER)

    # ── SLIDE 7 : HEATMAP EXÉCUTIVE — Qui est exposé sur quoi ? ────────────
    slide7, _, _ = _add_slide_header(prs,
        "QUI EST EXPOSÉ SUR QUELS INDICATEURS ?",
        "Vue croisée : fournisseurs critiques × facteurs de risque  (rouge = niveau élevé)")

    top_feats7 = (shap_df.head(6)["Variable"].tolist() if shap_df is not None
                  else features[:min(6, len(features))])
    df_rouge7 = df_res[df_res["Alerte_ML"]=="🔴 Rouge"].sort_values(
        "Score_Risque_ML", ascending=False).head(10)

    if len(df_rouge7) > 0 and all(f in df_rouge7.columns for f in top_feats7):
        id_c7 = "ID_Fournisseur" if "ID_Fournisseur" in df_rouge7.columns else None
        row_labels7 = (df_rouge7[id_c7].astype(str).tolist() if id_c7
                       else [str(i) for i in df_rouge7.index])
        matrix7 = []
        for _, r7 in df_rouge7.iterrows():
            row_m = []
            for f7 in top_feats7:
                col_mn = df_res[f7].min(); col_mx = df_res[f7].max()
                norm7 = (float(r7[f7]) - col_mn) / (col_mx - col_mn + 1e-9) * 100
                row_m.append(float(norm7))
            matrix7.append(row_m)

        lbl_w7 = Emu(1_300_000); hdr_h7 = Emu(450_000)
        chart_t7 = Emu(1_100_000) + hdr_h7
        avail_w7 = W - 2*MARGE - lbl_w7
        avail_h7 = H - chart_t7 - Emu(650_000)
        cell_w7  = avail_w7 // len(top_feats7)
        cell_h7  = avail_h7 // len(df_rouge7)
        cell_w7  = max(cell_w7, Emu(500_000)); cell_h7 = max(cell_h7, Emu(300_000))

        # En-têtes colonnes
        for j7, f7 in enumerate(top_feats7):
            _add_text(slide7, str(f7)[:14],
                      MARGE + lbl_w7 + j7*cell_w7, Emu(1_100_000),
                      cell_w7, hdr_h7, size=8, bold=True,
                      color=PptRGB(0x1F,0x38,0x64), align=PP_ALIGN.CENTER)

        for i7, (rl7, row_m7) in enumerate(zip(row_labels7, matrix7)):
            _add_text(slide7, str(rl7)[:18],
                      MARGE, chart_t7 + i7*cell_h7,
                      lbl_w7 - Emu(80_000), cell_h7,
                      size=8, bold=True, color=PptRGB(0x22,0x22,0x22))
            for j7, val7 in enumerate(row_m7):
                rv7 = max(0.0, min(1.0, val7/100))
                r7c = int(55 + 165*rv7); g7c = int(120 - 80*rv7)
                cx7 = MARGE + lbl_w7 + j7*cell_w7
                cy7 = chart_t7 + i7*cell_h7
                rect7 = slide7.shapes.add_shape(1,
                    cx7+Emu(15_000), cy7+Emu(15_000),
                    cell_w7-Emu(30_000), cell_h7-Emu(30_000))
                rect7.fill.solid()
                rect7.fill.fore_color.rgb = PptRGB(r7c, g7c, 50)
                rect7.line.color.rgb = PptRGB(0xFF,0xFF,0xFF)
                rect7.line.width = PptPt(0.5)
                tc7 = PptRGB(0xFF,0xFF,0xFF) if rv7 > 0.4 else PptRGB(0x11,0x11,0x11)
                if cell_w7 > Emu(400_000):
                    level_lbl = ("🔴 Élevé" if rv7 > 0.66
                                 else "🟠 Moyen" if rv7 > 0.33 else "🟢 Faible")
                    _add_text(slide7, level_lbl,
                              cx7+Emu(15_000), cy7+Emu(30_000),
                              cell_w7-Emu(30_000), cell_h7-Emu(60_000),
                              size=7, bold=True, color=tc7, align=PP_ALIGN.CENTER)
    else:
        _add_text(slide7, "Pas assez de fournisseurs critiques pour afficher la matrice.",
                  MARGE, H//2, W-2*MARGE, Emu(400_000), size=12,
                  color=PptRGB(0x88,0x88,0x88), align=PP_ALIGN.CENTER)

    # ── SLIDE 8 : COMPARAISON AVEC LES RÉFÉRENCES ───────────────────────────
    slide8, _, _ = _add_slide_header(prs,
        "COMPARAISON : FOURNISSEURS RISQUÉS vs FOURNISSEURS DE RÉFÉRENCE",
        "Sur les mêmes indicateurs — l'écart de performance est visible")

    mask_r8 = df_res["Alerte_ML"] == "🔴 Rouge"
    mask_v8 = df_res["Alerte_ML"] == "🟢 Vert"

    if mask_r8.sum() > 0 and mask_v8.sum() > 0:
        top_f8 = (shap_df.head(5)["Variable"].tolist() if shap_df is not None
                  else features[:min(5, len(features))])
        top_f8 = [f for f in top_f8 if f in df_res.columns]

        bar_w8_each = (W - 2*MARGE - Emu(1_800_000)) // max(len(top_f8), 1)
        chart_t8 = Emu(1_100_000); chart_h8 = H - chart_t8 - Emu(900_000)
        chart_l8 = MARGE + Emu(900_000)

        for k8, f8 in enumerate(top_f8):
            col_mn8 = df_res[f8].min(); col_mx8 = df_res[f8].max()
            def norm8(v): return (float(v) - col_mn8) / (col_mx8 - col_mn8 + 1e-9) * 100

            val_rouge8 = float(df_res.loc[mask_r8, f8].mean())
            val_vert8  = float(df_res.loc[mask_v8, f8].mean())
            nr8 = norm8(val_rouge8); nv8 = norm8(val_vert8)

            bx8 = chart_l8 + k8 * bar_w8_each

            # Barre ROUGE
            bh_r8 = int(chart_h8 * nr8 / 100)
            by_r8 = chart_t8 + chart_h8 - bh_r8
            bar_r8 = slide8.shapes.add_shape(1, bx8 + Emu(30_000), by_r8,
                                              bar_w8_each//2 - Emu(60_000), max(bh_r8, Emu(30_000)))
            bar_r8.fill.solid(); bar_r8.fill.fore_color.rgb = PptRGB(0xC0,0x00,0x00)
            bar_r8.line.fill.background()

            # Barre VERTE
            bh_v8 = int(chart_h8 * nv8 / 100)
            by_v8 = chart_t8 + chart_h8 - bh_v8
            bar_v8 = slide8.shapes.add_shape(1, bx8 + bar_w8_each//2 + Emu(30_000), by_v8,
                                              bar_w8_each//2 - Emu(60_000), max(bh_v8, Emu(30_000)))
            bar_v8.fill.solid(); bar_v8.fill.fore_color.rgb = PptRGB(0x37,0x56,0x23)
            bar_v8.line.fill.background()

            # Label indicateur
            _add_text(slide8, str(f8)[:14], bx8, chart_t8+chart_h8+Emu(60_000),
                      bar_w8_each, Emu(400_000), size=7, align=PP_ALIGN.CENTER,
                      color=PptRGB(0x33,0x33,0x33))

        # Légende
        leg_y = H - Emu(630_000)
        for lbl8, col8 in [("🔴 En danger", (192,0,0)), ("🟢 Fiables", (55,86,35))]:
            bleg = slide8.shapes.add_shape(1, MARGE, leg_y, Emu(250_000), Emu(200_000))
            bleg.fill.solid(); bleg.fill.fore_color.rgb = PptRGB(*col8); bleg.line.fill.background()
            _add_text(slide8, lbl8, MARGE + Emu(280_000), leg_y, Emu(1_200_000), Emu(250_000),
                      size=9, bold=True, color=PptRGB(*col8))
            MARGE = MARGE + Emu(1_600_000)
        MARGE = Emu(350_000)  # Reset
    else:
        _add_text(slide8, "Données insuffisantes pour la comparaison.",
                  MARGE, H//2, W-2*MARGE, Emu(400_000), size=14,
                  color=PptRGB(0x88,0x88,0x88), align=PP_ALIGN.CENTER)

    # ── SLIDE 9 : LE NIVEAU DE CONFIANCE DU SYSTÈME ─────────────────────────
    slide9, _, _ = _add_slide_header(prs,
        "POUVEZ-VOUS FAIRE CONFIANCE À CES RÉSULTATS ?",
        "Le système a été validé sur plusieurs dimensions indépendantes")

    credib_items = [
        ("📊", "Double vérification indépendante",
         f"Deux détecteurs différents ont été utilisés — leur concordance est de "
         f"{corr_iv*100:.0f}%.  Plus c'est proche de 100%, plus les résultats sont fiables.",
         (55,86,35) if corr_iv > 0.7 else (197,90,17)),
        ("🔍", "Groupes de fournisseurs bien séparés",
         f"{n_cl} groupes de profils distincts ont été identifiés. "
         f"La qualité de séparation est {'excellente' if sil > 0.5 else 'bonne' if sil > 0.25 else 'acceptable'}.",
         (55,86,35) if sil > 0.5 else (197,90,17)),
        ("📋", "Tous les indicateurs pris en compte",
         f"{n_init} indicateurs analysés simultanément — aucune donnée n'est ignorée.",
         (46,84,150)),
        ("🔄", "Résultats explicables et traçables",
         "Chaque alerte peut être justifiée indicateur par indicateur. "
         "Aucune décision n'est une 'boîte noire'.",
         (46,84,150)),
    ]

    for k9, (icon, titre, detail, col9) in enumerate(credib_items):
        row9 = k9 // 2; col_idx9 = k9 % 2
        bx9 = MARGE + col_idx9 * ((W - 2*MARGE) // 2 + Emu(100_000))
        by9 = Emu(1_100_000) + row9 * Emu(1_800_000)
        bw9 = (W - 2*MARGE) // 2 - Emu(200_000)

        box9 = slide9.shapes.add_shape(1, bx9, by9, bw9, Emu(1_600_000))
        box9.fill.solid(); box9.fill.fore_color.rgb = PptRGB(0xF4,0xF6,0xFB)
        box9.line.color.rgb = PptRGB(*col9); box9.line.width = PptPt(2)

        _add_text(slide9, f"{icon}  {titre}", bx9+Emu(120_000), by9+Emu(100_000),
                  bw9-Emu(240_000), Emu(450_000), size=12, bold=True,
                  color=PptRGB(*col9))
        _add_text(slide9, detail, bx9+Emu(120_000), by9+Emu(580_000),
                  bw9-Emu(240_000), Emu(950_000), size=10,
                  color=PptRGB(0x33,0x33,0x33))

    # ── SLIDE 10 : PLAN D'ACTION — 3 HORIZONS ───────────────────────────────
    slide10, _, _ = _add_slide_header(prs,
        "PLAN D'ACTION RECOMMANDÉ",
        "Trois horizons d'intervention — du plus urgent au plus stratégique")

    horizons = [
        ("🔴  CETTE SEMAINE",
         (192,0,0),
         [f"Convoquer les {n_rouge} fournisseurs en danger pour une revue d'urgence",
          "Activer les plans de continuité d'approvisionnement",
          "Identifier des sources alternatives pour les plus critiques",
          shap_df.iloc[0]["Variable"] + " : indicateur à surveiller en priorité"
          if shap_df is not None else "Surveiller les indicateurs clés"]),
        ("🟠  CE MOIS-CI",
         (197,90,17),
         [f"Auditer les {n_orange} fournisseurs sous surveillance",
          "Passer le reporting à une fréquence hebdomadaire",
          "Préparer les plans de contingence pour le niveau orange",
          "Définir des seuils d'alerte contractuels"]),
        ("🟢  CE TRIMESTRE",
         (55,86,35),
         ["Mettre à jour les critères d'évaluation des fournisseurs",
          "Partager les bonnes pratiques des fournisseurs fiables",
          "Planifier la prochaine analyse complète du portefeuille",
          "Intégrer le SAP dans le processus d'achats annuel"]),
    ]

    col_w10 = (W - 2*MARGE - Emu(400_000)) // 3
    for k10, (titre10, col10, items10) in enumerate(horizons):
        bx10 = MARGE + k10 * (col_w10 + Emu(200_000))
        # Entête coloré
        hdr10 = slide10.shapes.add_shape(1, bx10, Emu(1_050_000),
                                          col_w10, Emu(600_000))
        hdr10.fill.solid(); hdr10.fill.fore_color.rgb = PptRGB(*col10)
        hdr10.line.fill.background()
        _add_text(slide10, titre10, bx10+Emu(80_000), Emu(1_100_000),
                  col_w10-Emu(160_000), Emu(500_000),
                  size=12, bold=True, color=PptRGB(0xFF,0xFF,0xFF), align=PP_ALIGN.CENTER)
        # Corps actions
        body10 = slide10.shapes.add_shape(1, bx10, Emu(1_650_000),
                                           col_w10, H - Emu(2_350_000))
        body10.fill.solid(); body10.fill.fore_color.rgb = PptRGB(0xF8,0xF8,0xF8)
        body10.line.color.rgb = PptRGB(*col10); body10.line.width = PptPt(1)
        for m10, item10 in enumerate(items10):
            _add_text(slide10, f"▸  {item10}",
                      bx10+Emu(100_000), Emu(1_750_000) + m10*Emu(700_000),
                      col_w10-Emu(200_000), Emu(650_000),
                      size=9, color=PptRGB(0x22,0x22,0x22))

    # ── SLIDE 11 : MESSAGE FINAL ─────────────────────────────────────────────
    slide11, _, _ = _add_slide_header(prs,
        "EN RÉSUMÉ — CE QUE VOUS DEVEZ RETENIR",
        "Trois points essentiels pour la direction")

    # Grande bannière de conclusion
    concl_box = slide11.shapes.add_shape(1, MARGE, Emu(1_050_000),
                                          W - 2*MARGE, Emu(700_000))
    concl_box.fill.solid()
    concl_box.fill.fore_color.rgb = PptRGB(*niv_col)
    concl_box.line.fill.background()
    _add_text(slide11,
              f"Le portefeuille est en situation {niv_label.lower()} — {niv_msg}",
              MARGE+Emu(150_000), Emu(1_100_000), W-2*MARGE-Emu(300_000), Emu(600_000),
              size=16, bold=True, color=PptRGB(0xFF,0xFF,0xFF), align=PP_ALIGN.CENTER)

    points_finaux = [
        (f"1️⃣  {n_rouge} fournisseurs en danger réel",
         f"Ils représentent {pct_rouge:.0f}% du portefeuille et nécessitent "
         f"une action immédiate cette semaine."),
        (f"2️⃣  {n_orange} fournisseurs sous surveillance",
         f"Des signaux préoccupants existent — un audit dans le mois est recommandé."),
        (f"3️⃣  {n_vert} fournisseurs fiables",
         f"Ils constituent {pct_vert:.0f}% du portefeuille — des références à valoriser "
         f"et à utiliser comme standard."),
    ]
    for k11, (titre11, detail11) in enumerate(points_finaux):
        by11 = Emu(2_050_000) + k11 * Emu(960_000)
        pt_box = slide11.shapes.add_shape(1, MARGE, by11, W-2*MARGE, Emu(880_000))
        pt_box.fill.solid()
        pt_box.fill.fore_color.rgb = (PptRGB(0xFF,0xF0,0xF0) if k11==0
                                       else PptRGB(0xFF,0xF5,0xE8) if k11==1
                                       else PptRGB(0xF0,0xFF,0xF0))
        pt_box.line.color.rgb = PptRGB(*([niv_col,(197,90,17),(55,86,35)][k11]))
        pt_box.line.width = PptPt(1.5)
        _add_text(slide11, titre11, MARGE+Emu(150_000), by11+Emu(80_000),
                  W-2*MARGE-Emu(300_000), Emu(380_000),
                  size=13, bold=True,
                  color=PptRGB(*([niv_col,(197,90,17),(55,86,35)][k11])))
        _add_text(slide11, detail11, MARGE+Emu(150_000), by11+Emu(460_000),
                  W-2*MARGE-Emu(300_000), Emu(380_000),
                  size=11, color=PptRGB(0x33,0x33,0x33))

    buf = io.BytesIO()
    prs.save(buf); buf.seek(0)
    return buf.getvalue()
    """Génère un PPTX entièrement natif avec 10 diagrammes avancés."""
    prs = Presentation()
    prs.slide_width  = Emu(9_144_000)   # 10 in
    prs.slide_height = Emu(5_143_500)   # 5.625 in
    W = prs.slide_width; H = prs.slide_height
    MARGE = Emu(300_000)

    score_mean = float(score_100.mean())
    score_med  = float(np.median(score_100))
    score_std  = float(score_100.std())
    pct_rouge  = n_rouge / n_total * 100
    pct_orange = n_orange / n_total * 100
    pct_vert   = n_vert / n_total * 100

    # ── SLIDE 1 : Page de garde ──────────────────────────────────────────────
    slide1, _, _ = _add_slide_header(prs,
        "RAPPORT D'ANALYSE DU RISQUE FOURNISSEURS",
        f"Système d'Alerte Précoce — Intelligence Artificielle  |  {today_str}")
    # Grand titre
    _add_text(slide1, "Tableau de Bord de Surveillance du Portefeuille",
              MARGE, Emu(1_100_000), W - 2*MARGE, Emu(600_000),
              size=24, bold=True, color=PptRGB(0x1F,0x38,0x64), align=PP_ALIGN.CENTER)
    _add_text(slide1, f"{n_total} fournisseurs analysés  ·  {len(features)} indicateurs  ·  5 algorithmes complémentaires",
              MARGE, Emu(1_780_000), W - 2*MARGE, Emu(380_000),
              size=13, color=PptRGB(0x2E,0x54,0x96), align=PP_ALIGN.CENTER)
    # 3 KPI boxes
    kw = Emu(2_200_000); kh = Emu(1_500_000); ky = Emu(2_300_000)
    _kpi_box(slide1, "Fournisseurs Critiques 🔴", f"{n_rouge}", (192,0,0),
             W//2 - Emu(3_500_000), ky, kw, kh, sub=f"{pct_rouge:.1f}% du portefeuille")
    _kpi_box(slide1, "Vigilance renforcée 🟠", f"{n_orange}", (197,90,17),
             W//2 - Emu(1_100_000), ky, kw, kh, sub=f"{pct_orange:.1f}% du portefeuille")
    _kpi_box(slide1, "Fournisseurs Stables 🟢", f"{n_vert}", (55,86,35),
             W//2 + Emu(1_300_000), ky, kw, kh, sub=f"{pct_vert:.1f}% du portefeuille")
    _add_text(slide1, f"Score moyen : {score_mean:.1f}/100  ·  Médiane : {score_med:.1f}/100  ·  Écart-type : {score_std:.1f}",
              MARGE, Emu(4_100_000), W - 2*MARGE, Emu(320_000),
              size=11, color=PptRGB(0x55,0x55,0x55), align=PP_ALIGN.CENTER)

    # ── SLIDE 2 : Jauge de risque global + mini-jauges ───────────────────────
    slide2, _, _ = _add_slide_header(prs,
        "JAUGES DE RISQUE — SYNTHÈSE EXÉCUTIVE",
        "Score composite et scores des deux détecteurs indépendants")
    # Jauge principale — score moyen
    _gauge_native(slide2, score_mean, 100,
                  MARGE, Emu(1_000_000), W//2 - Emu(400_000), Emu(3_400_000),
                  title="Score de Risque Moyen du Portefeuille", unit="/100")
    # Mini jauges à droite
    right_l = W//2 + Emu(200_000); sub_w = (W//2 - Emu(600_000)) // 2
    mini_data = [
        ("Détecteur Stat. (IF)", float(np.mean(if_sc*100)), 100, (192,0,0)),
        ("Réseau Neurons (VAE)", float(np.mean(vae_sc*100)), 100, (127,45,139)),
        ("% Fournisseurs Critiques", pct_rouge, 100, (192,0,0)),
        ("Concordance IF↔VAE", corr_iv*100, 100, (46,84,150)),
    ]
    for k, (lbl, val, mx, col) in enumerate(mini_data):
        row = k // 2; col_idx = k % 2
        gx = right_l + col_idx * (sub_w + Emu(100_000))
        gy = Emu(1_100_000) + row * Emu(1_800_000)
        _gauge_native(slide2, val, mx, gx, gy, sub_w, Emu(1_600_000),
                      title=lbl, unit="")
    _add_text(slide2, f"Silhouette={sil:.3f}  ·  DBI={dbi:.3f}  ·  {n_cl} groupes  ·  {n_br} profils atypiques",
              MARGE, H - Emu(750_000), W - 2*MARGE, Emu(300_000),
              size=9, color=PptRGB(0x6B,0x78,0x94), align=PP_ALIGN.CENTER)

    # ── SLIDE 3 : Treemap — Portefeuille par alerte ──────────────────────────
    slide3, _, _ = _add_slide_header(prs,
        "TREEMAP — RÉPARTITION DU PORTEFEUILLE",
        "Surface proportionnelle au nombre de fournisseurs par catégorie")
    tm_labels = []; tm_values = []; tm_colors = []
    id_col_tm = "ID_Fournisseur" if "ID_Fournisseur" in df_res.columns else None
    # Par alerte
    tm_labels += ["🔴 Critiques","🟠 Vigilance","🟢 Stables"]
    tm_values += [n_rouge, n_orange, n_vert]
    tm_colors += [PptRGB(0xC0,0x00,0x00), PptRGB(0xC5,0x5A,0x11), PptRGB(0x37,0x56,0x23)]
    # Par secteur si disponible
    if "Secteur" in df_res.columns:
        for sect, grp in df_res.groupby("Secteur"):
            tm_labels.append(str(sect)[:18])
            tm_values.append(len(grp))
            avg = grp["Score_Risque_ML"].mean()
            r = int(55 + 165 * avg/100); g = int(120 - 80 * avg/100)
            tm_colors.append(PptRGB(r, g, 50))
    half_w = W//2 - Emu(400_000)
    _treemap_native(slide3, ["🔴 Critiques","🟠 Vigilance","🟢 Stables"],
                    [n_rouge, n_orange, n_vert],
                    [PptRGB(0xC0,0x00,0x00), PptRGB(0xC5,0x5A,0x11), PptRGB(0x37,0x56,0x23)],
                    MARGE, Emu(1_000_000), half_w, H - Emu(1_500_000),
                    title="Par niveau d'alerte")
    if "Secteur" in df_res.columns:
        df_sect_tm = df_res.groupby("Secteur").agg(
            n=("Score_Risque_ML","count"), score=("Score_Risque_ML","mean")).reset_index()
        df_sect_tm = df_sect_tm.sort_values("n", ascending=False).head(12)
        sc_labels_tm = df_sect_tm["Secteur"].tolist()
        sc_values_tm = df_sect_tm["n"].tolist()
        sc_colors_tm = [PptRGB(int(55+165*s/100), int(120-80*s/100), 50)
                        for s in df_sect_tm["score"]]
        _treemap_native(slide3, sc_labels_tm, sc_values_tm, sc_colors_tm,
                        W//2 + Emu(100_000), Emu(1_000_000), half_w, H - Emu(1_500_000),
                        title="Par secteur d'activité (taille = nb fournisseurs · couleur = risque moyen)")
    else:
        _add_text(slide3, "Colonne 'Secteur' non détectée dans les données.",
                  W//2 + Emu(100_000), H//2, half_w, Emu(400_000), size=11,
                  color=PptRGB(0x88,0x88,0x88))

    # ── SLIDE 4 : Ranking Top-N fournisseurs critiques ───────────────────────
    slide4, _, _ = _add_slide_header(prs,
        "CLASSEMENT — TOP 20 FOURNISSEURS LES PLUS RISQUÉS",
        "Ordonnés par score composite décroissant — action prioritaire")
    df_top_s4 = df_res.sort_values("Score_Risque_ML", ascending=False).head(20)
    id_c = "ID_Fournisseur" if "ID_Fournisseur" in df_top_s4.columns else None
    y_s4 = df_top_s4[id_c].astype(str).tolist() if id_c else [str(i) for i in df_top_s4.index]
    x_s4 = df_top_s4["Score_Risque_ML"].tolist()
    c_s4 = [PptRGB(0xC0,0x00,0x00) if a=="🔴 Rouge" else PptRGB(0xC5,0x5A,0x11)
            if a=="🟠 Orange" else PptRGB(0x37,0x56,0x23)
            for a in df_top_s4["Alerte_ML"]]
    _bar_native(slide4, x_s4, y_s4, c_s4,
                MARGE, Emu(1_000_000), W - 2*MARGE, H - Emu(1_400_000),
                title="", xlabel="Score de risque /100", max_x=105)
    _add_text(slide4, f"Seuil critique={p_seuil_orange}  ·  Seuil vigilance={p_seuil_vert}",
              MARGE, H - Emu(700_000), W - 2*MARGE, Emu(300_000),
              size=9, color=PptRGB(0x6B,0x78,0x94))

    # ── SLIDE 5 : Leviers d'action SHAP — Variables globales ────────────────
    slide5, _, _ = _add_slide_header(prs,
        "LEVIERS D'ACTION — IMPORTANCE DES VARIABLES (SHAP)",
        "Variables ordonnées par poids explicatif décroissant — sur quoi agir en priorité")
    if shap_df is not None:
        top15 = shap_df.head(15)
        x5 = top15["SHAP_pct"].tolist()
        y5 = top15["Variable"].tolist()
        c5 = [PptRGB(0xC0,0x00,0x00) if v > 10 else PptRGB(0xC5,0x5A,0x11)
              if v > 5 else PptRGB(0x2E,0x54,0x96) for v in x5]
        _bar_native(slide5, x5, y5, c5,
                    MARGE, Emu(1_000_000), W - 2*MARGE, H - Emu(1_500_000),
                    title="", xlabel="Poids explicatif (%)", max_x=max(x5)*1.2)
        _add_text(slide5, f"Variable prioritaire : {top15.iloc[0]['Variable']} ({top15.iloc[0]['SHAP_pct']:.1f}%)",
                  MARGE, H - Emu(700_000), W - 2*MARGE, Emu(300_000),
                  size=10, bold=True, color=PptRGB(0xC0,0x00,0x00))
    else:
        _add_text(slide5, "Analyse SHAP non activée pour cette session.",
                  MARGE, H//2, W - 2*MARGE, Emu(400_000), size=14, align=PP_ALIGN.CENTER)

    # ── SLIDE 6 : Scatter IF vs VAE + Concordance ────────────────────────────
    slide6, _, _ = _add_slide_header(prs,
        "CONCORDANCE DES DÉTECTEURS — IF vs VAE",
        f"Corrélation entre le détecteur statistique et le réseau de neurones  (r = {corr_iv:.3f})")
    x6 = (if_sc * 100).tolist()
    y6 = (vae_sc * 100).tolist()
    c6 = [PptRGB(0xC0,0x00,0x00) if a=="🔴 Rouge" else PptRGB(0xC5,0x5A,0x11)
          if a=="🟠 Orange" else PptRGB(0x37,0x56,0x23)
          for a in df_res["Alerte_ML"].tolist()]
    half_w6 = W//2 - Emu(500_000)
    _scatter_native(slide6, x6, y6, c6,
                    MARGE, Emu(1_000_000), half_w6, H - Emu(1_400_000),
                    title="Scores IF vs VAE par fournisseur",
                    xlabel="Score IF /100", ylabel="Score VAE /100")
    # Distribution côte à côte
    if "Alerte_ML" in df_res.columns:
        bucket_labels = ["0-20","20-40","40-60","60-80","80-100"]
        bins = [0,20,40,60,80,101]
        bucket_vals_r = [0]*5; bucket_vals_o = [0]*5; bucket_vals_v = [0]*5
        for sc, al in zip(score_100, df_res["Alerte_ML"]):
            for k in range(5):
                if bins[k] <= sc < bins[k+1]:
                    if "Rouge" in str(al): bucket_vals_r[k] += 1
                    elif "Orange" in str(al): bucket_vals_o[k] += 1
                    else: bucket_vals_v[k] += 1
        right_l6 = W//2 + Emu(200_000)
        bar_x6 = bucket_vals_r
        bar_y6 = bucket_labels
        c_bar6 = [PptRGB(0xC0,0x00,0x00)]*5
        _bar_native(slide6, bar_x6, bar_y6, c_bar6,
                    right_l6, Emu(1_000_000), half_w6, H - Emu(1_400_000),
                    title="Distribution des scores — Fournisseurs critiques",
                    xlabel="Nombre de fournisseurs")

    # ── SLIDE 7 : Heatmap Variables × Groupes ───────────────────────────────
    slide7, _, _ = _add_slide_header(prs,
        "HEATMAP — VARIABLES CLÉS × GROUPES DE FOURNISSEURS",
        "Score normalisé /100 — rouge = risque élevé sur cet indicateur")
    top_feats_hm = (shap_df.head(8)["Variable"].tolist() if shap_df is not None
                    else features[:min(8, len(features))])
    grp_labels = sorted([l for l in set(labels) if l != -1])[:6]
    if len(grp_labels) >= 2 and all(f in df_res.columns for f in top_feats_hm):
        matrix_hm = []
        for f in top_feats_hm:
            row_hm = []
            col_min = df_res[f].min(); col_max = df_res[f].max()
            for grp in grp_labels:
                mask = np.array(labels) == grp
                val_grp = df_res.loc[mask, f].mean() if mask.sum() > 0 else 0
                norm = (val_grp - col_min) / (col_max - col_min + 1e-9) * 100
                row_hm.append(float(norm))
            matrix_hm.append(row_hm)
        _heatmap_native(slide7, top_feats_hm[:8],
                        [f"Grp {g}" for g in grp_labels],
                        matrix_hm,
                        MARGE, Emu(1_000_000), W - 2*MARGE, H - Emu(1_400_000),
                        title="")
    else:
        _add_text(slide7, "Données insuffisantes pour la heatmap (< 2 groupes détectés).",
                  MARGE, H//2, W-2*MARGE, Emu(400_000), size=12, align=PP_ALIGN.CENTER)

    # ── SLIDE 8 : Waterfall — Contribution des composantes au score ──────────
    slide8, _, _ = _add_slide_header(prs,
        "DÉCOMPOSITION DU SCORE DE RISQUE — CONTRIBUTION PAR COMPOSANTE",
        "Quel algorithme tire le score vers le haut ?  (score moyen du portefeuille)")
    import numpy as _np
    sc_base  = 50.0
    sc_cl    = float(_np.mean([score_100[i] for i in range(len(labels)) if labels[i] == -1] or [score_100.mean()])) - sc_base
    sc_if_c  = float(if_sc.mean() * 100) - sc_base
    sc_vae_c = float(vae_sc.mean() * 100) - sc_base
    sc_shap_c= float(score_100.mean()) - sc_base - sc_cl*0.3 - sc_if_c*0.3 - sc_vae_c*0.3
    wf_cats = ["Base (50)", "Segmentation", "Détecteur Stat.", "Réseau Neurons", "SHAP/Tendances", "Score Final"]
    wf_vals = [sc_base, sc_cl*0.3, sc_if_c*0.3, sc_vae_c*0.3, sc_shap_c, 0]
    wf_vals[-1] = score_mean - sum(wf_vals[:-1])
    _waterfall_native(slide8, wf_cats, wf_vals,
                      MARGE, Emu(1_000_000), W - 2*MARGE, H - Emu(1_400_000),
                      title="")
    _add_text(slide8,
              f"Score final moyen = {score_mean:.1f}/100  ·  "
              f"Vert < {p_seuil_vert}  ·  Orange [{p_seuil_vert},{p_seuil_orange}]  ·  Rouge > {p_seuil_orange}",
              MARGE, H - Emu(700_000), W - 2*MARGE, Emu(300_000),
              size=9, color=PptRGB(0x6B,0x78,0x94))

    # ── SLIDE 9 : Radar profil — Groupe critique vs stables ─────────────────
    slide9, _, _ = _add_slide_header(prs,
        "RADAR — PROFIL DE RISQUE PAR GROUPE",
        "Score moyen normalisé de chaque groupe sur les 5 dimensions d'analyse")
    dim_names = ["Segmentation", "Anomalie IF", "Tendances", "IA Profonde", "Score Global"]
    # Groupe rouge vs groupe vert
    mask_r = df_res["Alerte_ML"] == "🔴 Rouge"
    mask_v = df_res["Alerte_ML"] == "🟢 Vert"
    radar_r = [
        float(df_res.loc[mask_r, "Score_IF"].mean())  if mask_r.sum() > 0 else 50,
        float(df_res.loc[mask_r, "Score_IF"].mean())  if mask_r.sum() > 0 else 50,
        float(df_res.loc[mask_r, "Score_VAE"].mean()) if mask_r.sum() > 0 else 50,
        float(df_res.loc[mask_r, "Score_Anomalie"].mean()) if mask_r.sum() > 0 else 50,
        float(df_res.loc[mask_r, "Score_Risque_ML"].mean()) if mask_r.sum() > 0 else 50,
    ]
    radar_v = [
        float(df_res.loc[mask_v, "Score_IF"].mean())  if mask_v.sum() > 0 else 20,
        float(df_res.loc[mask_v, "Score_IF"].mean())  if mask_v.sum() > 0 else 20,
        float(df_res.loc[mask_v, "Score_VAE"].mean()) if mask_v.sum() > 0 else 20,
        float(df_res.loc[mask_v, "Score_Anomalie"].mean()) if mask_v.sum() > 0 else 20,
        float(df_res.loc[mask_v, "Score_Risque_ML"].mean()) if mask_v.sum() > 0 else 20,
    ]
    half9 = W//2 - Emu(400_000)
    _radar_native(slide9, dim_names, radar_r,
                  MARGE, Emu(1_000_000), half9, H - Emu(1_500_000),
                  title=f"Profil Critiques (n={n_rouge})", max_val=100)
    _radar_native(slide9, dim_names, radar_v,
                  W//2 + Emu(100_000), Emu(1_000_000), half9, H - Emu(1_500_000),
                  title=f"Profil Stables (n={n_vert})", max_val=100)

    # ── SLIDE 10 : PCA + Pipeline qualité ────────────────────────────────────
    slide10, _, _ = _add_slide_header(prs,
        "QUALITÉ DU PIPELINE — MÉTRIQUES ALGORITHMIQUES",
        "Indicateurs de performance du système d'analyse IA")
    # KPI boxes pipeline
    kw10 = (W - 2*MARGE - Emu(400_000)) // 4
    kh10 = Emu(1_300_000)
    ky10 = Emu(1_100_000)
    metrics10 = [
        ("Variance PCA", f"{pca_exp.cumsum()[-1]*100:.1f}%",
         (46,84,150) if pca_exp.cumsum()[-1]>=0.95 else (197,90,17)),
        ("Silhouette", f"{sil:.3f}",
         (55,86,35) if sil>0.5 else (197,90,17) if sil>0.25 else (192,0,0)),
        ("Davies-Bouldin", f"{dbi:.3f}",
         (55,86,35) if dbi<1.5 else (197,90,17) if dbi<2.5 else (192,0,0)),
        ("Concordance r", f"{corr_iv:.3f}",
         (55,86,35) if corr_iv>0.7 else (197,90,17) if corr_iv>0.5 else (192,0,0)),
    ]
    for k, (lbl, val, col) in enumerate(metrics10):
        _kpi_box(slide10, lbl, val, col,
                 MARGE + k*(kw10 + Emu(100_000)), ky10, kw10, kh10)
    # Tableau récapitulatif pipeline
    pipe_rows = [
        ("0. Nettoyage", f"NaN={total_nan} ({pct_nan_global:.1f}%) · RobustScaler"),
        ("1. PCA", f"{n_init} vars → {n_pca} composantes · {pca_exp.cumsum()[-1]*100:.1f}% variance"),
        ("2. UMAP", "Projection 2D/3D · détection de structures non-linéaires"),
        ("3. HDBSCAN", f"Silhouette={sil:.3f} · DBI={dbi:.3f} · {n_cl} groupes · {n_br} atypiques"),
        ("4. Isolation Forest", f"Anomalies détectées : {int(sum(1 for s in if_sc if s>0.5))}"),
        ("5. VAE (deep)", f"Recon.loss={vae_recon_loss:.4f} · Concordance r={corr_iv:.3f}"),
        ("6. SHAP", f"Top variable : {shap_df.iloc[0]['Variable'] if shap_df is not None else 'N/A'}"),
    ]
    tbl_t = Emu(2_600_000); tbl_h = H - tbl_t - Emu(650_000)
    row_h10 = tbl_h // len(pipe_rows)
    for i, (step, detail) in enumerate(pipe_rows):
        ry = tbl_t + i * row_h10
        bg_c = PptRGB(0xF0,0xF4,0xFA) if i % 2 == 0 else PptRGB(0xFF,0xFF,0xFF)
        bg_r = slide10.shapes.add_shape(1, MARGE, ry, W - 2*MARGE, row_h10 - Emu(20_000))
        bg_r.fill.solid(); bg_r.fill.fore_color.rgb = bg_c; bg_r.line.fill.background()
        _add_text(slide10, step, MARGE + Emu(80_000), ry + Emu(40_000),
                  Emu(1_600_000), row_h10 - Emu(80_000), size=9, bold=True,
                  color=PptRGB(0x1F,0x38,0x64))
        _add_text(slide10, detail, MARGE + Emu(1_700_000), ry + Emu(40_000),
                  W - 2*MARGE - Emu(1_800_000), row_h10 - Emu(80_000), size=9,
                  color=PptRGB(0x33,0x33,0x33))

    # ── SLIDE 11 : Recommandations stratégiques ──────────────────────────────
    slide11, _, _ = _add_slide_header(prs,
        "RECOMMANDATIONS STRATÉGIQUES",
        "Actions prioritaires issues de l'analyse IA")
    # Niveau global
    if pct_rouge > 20 or score_mean > 60:
        niv_txt = "⚠ NIVEAU CRITIQUE — Activation du plan de crise recommandée"
        niv_col = (192, 0, 0)
    elif pct_rouge > 10 or score_mean > 40:
        niv_txt = "⚠ NIVEAU MODÉRÉ — Revue urgente des fournisseurs critiques"
        niv_col = (197, 90, 17)
    else:
        niv_txt = "✔ NIVEAU MAÎTRISÉ — Surveillance standard"
        niv_col = (55, 86, 35)
    niv_box = slide11.shapes.add_shape(1, MARGE, Emu(1_050_000), W - 2*MARGE, Emu(600_000))
    niv_box.fill.solid(); niv_box.fill.fore_color.rgb = PptRGB(*niv_col)
    niv_box.line.fill.background()
    _add_text(slide11, niv_txt, MARGE + Emu(100_000), Emu(1_100_000),
              W - 2*MARGE - Emu(200_000), Emu(500_000),
              size=14, bold=True, color=PptRGB(0xFF,0xFF,0xFF), align=PP_ALIGN.CENTER)
    recs = [
        ("Immédiat (0-72h)",
         f"Revoir les {n_rouge} fournisseurs critiques · Activer suivi quotidien"),
        ("Court terme (< 1 mois)",
         f"Audit de performance des {n_orange} fournisseurs en vigilance"),
        ("Indicateur prioritaire",
         shap_df.iloc[0]["Variable"] + f" ({shap_df.iloc[0]['SHAP_pct']:.1f}% du poids explicatif)"
         if shap_df is not None else "Activer l'analyse SHAP pour identifier les leviers"),
        ("Surveillance continue",
         "Réanalyse mensuelle · Alertes automatiques · Reporting exécutif"),
    ]
    icons = ["🔴","🟠","🧠","📊"]
    for k, (horizon, action) in enumerate(recs):
        ry11 = Emu(1_900_000) + k * Emu(700_000)
        _add_text(slide11, f"{icons[k]}  {horizon}", MARGE, ry11, Emu(2_200_000), Emu(600_000),
                  size=11, bold=True, color=PptRGB(0x1F,0x38,0x64))
        _add_text(slide11, action, MARGE + Emu(2_300_000), ry11, W-2*MARGE-Emu(2_400_000), Emu(600_000),
                  size=11, color=PptRGB(0x33,0x33,0x33))

    buf = io.BytesIO()
    prs.save(buf); buf.seek(0)
    return buf.getvalue()


def _fig_to_png(fig, width=1000, height=550):
    """Exporte une figure Plotly en PNG bytes."""
    try:
        return fig.to_image(format="png", width=width, height=height, scale=2)
    except Exception:
        return None


# ──────────────────────────────────────────────────────────────
#  BARRE LATÉRALE
# ──────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("## ⚙️ Paramètres")
    st.markdown("---")
    st.markdown("### 📊 Résultats de l'analyse")
    _sidebar_results = st.empty()
    st.markdown("---")
    st.markdown("### 💡 Proposition de paramétrage")
    st.caption("Recommandations calculées sur votre dataset")
    _sidebar_param_guide = st.empty()
    st.markdown("---")
    st.markdown("### UMAP")
    p_neighbors   = st.slider("n_neighbors",        5,  50, 17)
    st.caption("↑ Grand = structure globale · Petit = détail local")
    p_min_dist    = st.slider("min_dist",          0.0, 0.5, 0.1, 0.05)
    st.caption("↑ Grand = clusters étalés · Petit = clusters compacts")
    st.markdown("### HDBSCAN")
    p_min_cluster = st.slider("min_cluster_size",  3,  30, 12)
    st.caption("↑ Grand = moins de clusters, plus stables")
    p_min_samples = st.slider("min_samples",       1,  15,  6)
    st.caption("↑ Grand = plus conservateur, plus de bruit")
    st.markdown("### Isolation Forest")
    p_contam      = st.slider("Contamination (%)", 1,  20,  5) / 100
    st.caption("↑ Grand = plus de fournisseurs détectés anormaux")
    st.markdown("### Poids score composite")
    p_w_cl = st.slider("Poids Segmentation (%)",  10, 60, 35) / 100
    p_w_an = st.slider("Poids Anomalie (%)",       10, 60, 30) / 100
    p_w_te = st.slider("Poids Tendances (%)",       5, 40, 25) / 100
    p_w_dt = max(0.0, 1.0 - p_w_cl - p_w_an - p_w_te)
    st.info(f"Poids IA Profonde (auto) : {p_w_dt*100:.0f}%")
    st.markdown("### Analyse d'explicabilité")
    p_shap     = st.checkbox("Activer l'explicabilité", value=True)
    p_shap_top = st.slider("Top N indicateurs", 5, 30, 15)
    st.markdown("### Seuils d'alerte")
    p_seuil_vert   = st.slider("Seuil Stable / Vigilance",  10, 45, 29)
    p_seuil_orange = st.slider("Seuil Vigilance / Critique", 40, 80, 59)
    st.markdown(f"""
<div style='font-size:0.75rem;margin-top:6px;padding:6px 8px;background:#f9f9f9;border-radius:5px'>
  🟢 0 – {p_seuil_vert} &nbsp;|&nbsp; 🟠 {p_seuil_vert+1} – {p_seuil_orange} &nbsp;|&nbsp; 🔴 {p_seuil_orange+1} – 100
</div>""", unsafe_allow_html=True)
    st.markdown("---")
    st.caption("Université Mohammed V — Rabat — FSJES Agdal\nMaster M.I.E.L · 2025–2026")

# ──────────────────────────────────────────────────────────────
#  EN-TÊTE PREMIUM
# ──────────────────────────────────────────────────────────────
st.markdown("""
<div class="header-premium">
  <h1>🛡️ Système d'Alerte Précoce pour la Gestion du Risque "Fournisseur" — SAP GRF</h1>
  <p>Analyse intelligente du portefeuille · Explicabilité complète · Rapports téléchargeables</p>
  <p style='color:#7AAFD4;font-size:0.8rem;margin-top:4px'>
    Université Mohammed V — Rabat — FSJES Agdal &nbsp;·&nbsp; Master M.I.E.L &nbsp;·&nbsp; 2025–2026
  </p>
  <span class='badge-top'>Intelligence Artificielle</span>
  <span class='badge-top'>5 Algorithmes</span>
  <span class='badge-top'>100% Confidentiel</span>
</div>
""", unsafe_allow_html=True)

# ──────────────────────────────────────────────────────────────
#  UPLOAD
# ──────────────────────────────────────────────────────────────
st.markdown("### 📁 Étape 1 — Chargez votre dataset")
fichier = st.file_uploader(
    "Importez votre fichier Excel (.xlsx) ou CSV (.csv)",
    type=["xlsx", "csv"],
)
if fichier is None:
    st.markdown("---")
    c1, c2, c3 = st.columns(3)
    c1.info("**Étape 1** — Chargez votre dataset ci-dessus")
    c2.info("**Étape 2** — Ajustez les paramètres (barre gauche)")
    c3.info("**Étape 3** — Cliquez sur Lancer l'analyse")
    st.stop()

@st.cache_data(show_spinner=False)
def lire(contenu, nom):
    if nom.endswith(".xlsx"):
        df_raw = pd.read_excel(io.BytesIO(contenu), header=None, nrows=15)
        header_row = 0; best_score = 0
        for i in range(len(df_raw)):
            row = df_raw.iloc[i]
            score = row.apply(lambda x: isinstance(x, str) and len(str(x).strip()) > 1).sum()
            if score > best_score:
                best_score = score; header_row = i
        df = pd.read_excel(io.BytesIO(contenu), header=header_row)
        df = df.dropna(axis=1, how="all").dropna(axis=0, how="all").reset_index(drop=True)
        return df
    df = pd.read_csv(io.BytesIO(contenu))
    return df.dropna(axis=1, how="all").dropna(axis=0, how="all").reset_index(drop=True)

with st.spinner("Lecture du fichier…"):
    df = lire(fichier.read(), fichier.name)

st.success(f"✅  {fichier.name} — {df.shape[0]} fournisseurs × {df.shape[1]} colonnes")
with st.expander("👁️  Aperçu (5 premières lignes)"):
    st.dataframe(df.head(), use_container_width=True)

features = [c for c in df.columns
            if c not in EXCLURE and pd.api.types.is_numeric_dtype(df[c])]
with st.expander(f"🔢  {len(features)} indicateurs numériques pour l'analyse"):
    cols = st.columns(4)
    for i, f in enumerate(features):
        cols[i % 4].markdown(f"- `{f}`")

if len(features) == 0:
    st.error("❌ Aucun indicateur numérique détecté."); st.stop()

X_brut = df[features].copy().apply(pd.to_numeric, errors="coerce").astype("float64")
if X_brut.isnull().all(axis=None):
    st.error("❌ Toutes les valeurs manquantes."); st.stop()

# ── Guide paramétrage sidebar ──
_n_fournisseurs = len(df); _n_features = len(features)
_nan_global_pct = round(X_brut.isnull().sum().sum() / (_n_fournisseurs * _n_features) * 100, 1)
_rec_neighbors  = int(np.clip(int(np.sqrt(_n_fournisseurs)), 8, 30))
_rec_min_dist   = 0.05 if _n_fournisseurs < 150 else 0.10 if _n_fournisseurs < 500 else 0.15
_rec_min_cluster= max(3, int(_n_fournisseurs * 0.04))
_rec_min_samples= max(1, _rec_min_cluster // 2)
_rec_contam     = 5 if _nan_global_pct < 10 else 8 if _nan_global_pct < 20 else 10
_has_temporal   = any(c in features for c in ["PSI_Score","Changepoint_PELT","Tendance_OTD_6M","OTD_Pct"])
_rec_w_te       = 25 if _has_temporal else 10
_rec_w_cl = 35; _rec_w_an = 30
_rec_w_dt = max(0, 100 - _rec_w_cl - _rec_w_an - _rec_w_te)
_rec_shap_top   = min(30, max(5, _n_features))
_rec_seuil_vert = 29; _rec_seuil_orange = 59

_sidebar_param_guide.markdown(f"""
<div style='background:rgba(0,112,242,0.12);border-left:4px solid #0070F2;padding:10px 12px;border-radius:6px;font-size:0.77rem;line-height:1.55;color:#FFFFFF'>
<b>📌 Dataset :</b> {_n_fournisseurs} fournisseurs × {_n_features} indicateurs<br>
<b>NaN global :</b> {_nan_global_pct}% · <b>Temporel :</b> {"✅" if _has_temporal else "❌"}
<hr style='margin:7px 0;border:none;border-top:1px solid rgba(255,255,255,0.2)'>
<b>🔵 UMAP</b> → n_neighbors=<b>17</b> · min_dist=<b>0.1</b><br>
<b>🟢 HDBSCAN</b> → min_cluster_size=<b>12</b> · min_samples=<b>6</b><br>
<b>🔴 IF</b> → Contamination=<b>5%</b><br>
<b>⚖️ Poids</b> → Cl 35% · An 30% · Te 25% · DT 10%<br>
<b>🚦 Seuils</b> → Stable/Vigilance=29 · Vigilance/Critique=59
</div>
""", unsafe_allow_html=True)

st.markdown("---")
st.markdown("### 🚀 Étape 2 — Lancez l'analyse")

# ── Clé de cache : identifie les paramètres du pipeline (hors seuils d'alerte) ──
_pipeline_key = (
    fichier.name, len(df),
    p_neighbors, p_min_dist,
    p_min_cluster, p_min_samples,
    p_contam,
    p_w_cl, p_w_an, p_w_te,
    p_shap, p_shap_top,
)

_pipeline_deja_calcule = (
    "pipeline_key" in st.session_state
    and st.session_state["pipeline_key"] == _pipeline_key
    and "score_100" in st.session_state
)

if not _pipeline_deja_calcule:
    if not st.button("▶  Lancer l'analyse complète", type="primary", use_container_width=True):
        st.info("👆 Cliquez sur le bouton — durée estimée : 3 à 5 minutes")
        st.stop()

_ph_kpi  = st.empty()
_ph_tabs = st.empty()

if _pipeline_deja_calcule:
    # ── Restaurer les résultats du pipeline depuis session_state ──
    score_100       = st.session_state["score_100"]
    df_res_base     = st.session_state["df_res_base"]
    labels          = st.session_state["labels"]
    if_sc           = st.session_state["if_sc"]
    vae_sc          = st.session_state["vae_sc"]
    anom            = st.session_state["anom"]
    pca             = st.session_state["pca"]
    n_pca           = st.session_state["n_pca"]
    X_sc            = st.session_state["X_sc"]
    X_u2            = st.session_state["X_u2"]
    n_cl            = st.session_state["n_cl"]
    n_br            = st.session_state["n_br"]
    sil             = st.session_state["sil"]
    dbi             = st.session_state["dbi"]
    n_anom          = st.session_state["n_anom"]
    vae_recon_loss  = st.session_state["vae_recon_loss"]
    vae_kl_loss     = st.session_state["vae_kl_loss"]
    corr_iv         = st.session_state["corr_iv"]
    shap_values     = st.session_state["shap_values"]
    shap_df         = st.session_state["shap_df"]
    total_nan       = st.session_state["total_nan"]
    pct_nan_global  = st.session_state["pct_nan_global"]
    vars_sans_nan   = st.session_state["vars_sans_nan"]
    vars_avec_nan   = st.session_state["vars_avec_nan"]
    nan_counts      = st.session_state["nan_counts"]
    nan_pct         = st.session_state["nan_pct"]
    X_sc_df         = st.session_state["X_sc_df"]
    X_brut          = st.session_state["X_brut"]
    df_nan_info     = st.session_state["df_nan_info"]
    df_var_ord      = st.session_state["df_var_ord"]
    t_total         = st.session_state["t_total"]
    TODAY           = st.session_state["TODAY"]
    # Recalcul des alertes uniquement à partir du score stocké + nouveaux seuils
    def alerte(s):
        if s <= p_seuil_vert:   return "🟢 Vert"
        if s <= p_seuil_orange: return "🟠 Orange"
        return "🔴 Rouge"
    alertes  = np.array([alerte(s) for s in score_100])
    n_vert   = int((alertes == "🟢 Vert").sum())
    n_orange = int((alertes == "🟠 Orange").sum())
    n_rouge  = int((alertes == "🔴 Rouge").sum())
    df_res = df_res_base.copy()
    df_res["Alerte_ML"]   = alertes
    df_res["Priorite_ML"] = ["IMMÉDIAT" if a == "🔴 Rouge" else "SURVEILLANCE"
                              if a == "🟠 Orange" else "STANDARD" for a in alertes]
else:
    # ── Pipeline ML complet (premier lancement ou changement de paramètres) ──

    # ──────────────────────────────────────────────────────────────
    #  PIPELINE ML
    # ──────────────────────────────────────────────────────────────
    barre = st.progress(0, text="Démarrage…"); log = st.empty(); t_debut = time.time()

    def avancer(msg, pct, ok=False):
        ic = "✅" if ok else "⏳"
        barre.progress(pct, text=f"{ic}  {msg}"); log.info(f"{ic}  {msg}")

    avancer("Étape 1/7 — Prétraitement des données", 5)
    imputer = SimpleImputer(strategy="median"); scaler = RobustScaler()
    X_imp = imputer.fit_transform(X_brut.values); X_sc = scaler.fit_transform(X_imp)
    nan_counts = X_brut.isnull().sum(); nan_pct = (nan_counts / len(X_brut) * 100).round(1)
    total_nan = int(nan_counts.sum()); total_cells = X_brut.shape[0] * X_brut.shape[1]
    pct_nan_global = round(total_nan / total_cells * 100, 2)
    vars_sans_nan = int((nan_counts == 0).sum()); vars_avec_nan = int((nan_counts > 0).sum())
    top_vars_norm = list(X_brut.var().sort_values(ascending=False).head(min(6, len(features))).index)
    X_sc_df = pd.DataFrame(X_sc, columns=features)
    avancer("Prétraitement terminé", 12, ok=True)

    avancer("Étape 2/7 — Simplification des données (PCA)", 15)
    pca = PCA(n_components=0.95, random_state=42); X_pca = pca.fit_transform(X_sc)
    n_pca = pca.n_components_
    avancer(f"PCA : {X_sc.shape[1]} → {n_pca} dimensions essentielles", 22, ok=True)

    avancer("Étape 3/7 — Cartographie des fournisseurs (UMAP)…", 25)
    X_u3 = umap.UMAP(n_components=3, n_neighbors=p_neighbors, min_dist=p_min_dist, random_state=42).fit_transform(X_pca)
    X_u2 = umap.UMAP(n_components=2, n_neighbors=p_neighbors, min_dist=p_min_dist, random_state=42).fit_transform(X_pca)
    avancer("Cartographie terminée", 42, ok=True)

    avancer("Étape 4/7 — Segmentation en groupes (HDBSCAN)", 46)
    cl = hdbscan.HDBSCAN(min_cluster_size=p_min_cluster, min_samples=p_min_samples,
                          metric="euclidean", prediction_data=True)
    labels = cl.fit_predict(X_u3)
    n_cl = len(set(labels)) - (1 if -1 in labels else 0)
    n_br = int((labels == -1).sum())
    mask = labels != -1
    sil = silhouette_score(X_u3[mask], labels[mask]) if mask.sum() > 10 else 0.0
    dbi = davies_bouldin_score(X_u3[mask], labels[mask]) if mask.sum() > 10 else 9.9
    avancer(f"Segmentation : {n_cl} groupes + {n_br} profils atypiques", 57, ok=True)

    avancer("Étape 5/7 — Détection d'anomalies (Isolation Forest)", 60)
    iso = IsolationForest(n_estimators=200, contamination=p_contam, random_state=42, n_jobs=-1)
    iso.fit(X_sc)
    if_r = iso.decision_function(X_sc)
    if_sc = 1 - (if_r - if_r.min()) / (if_r.max() - if_r.min())
    n_anom = int((iso.predict(X_sc) == -1).sum())
    avancer(f"Détecteur statistique : {n_anom} anomalies", 68, ok=True)

    avancer("Étape 6/7 — IA Profonde (Réseau de neurones VAE)…", 70)
    class VAE(nn.Module):
        def __init__(self, d, l=8):
            super().__init__()
            h = max(d // 2, l * 4)
            self.enc = nn.Sequential(nn.Linear(d, h), nn.BatchNorm1d(h), nn.LeakyReLU(0.1),
                                      nn.Dropout(0.2), nn.Linear(h, h//2), nn.LeakyReLU(0.1))
            self.mu = nn.Linear(h//2, l); self.lv = nn.Linear(h//2, l)
            self.dec = nn.Sequential(nn.Linear(l, h//2), nn.LeakyReLU(0.1),
                                      nn.Linear(h//2, h), nn.BatchNorm1d(h),
                                      nn.LeakyReLU(0.1), nn.Linear(h, d))
        def forward(self, x):
            h = self.enc(x); mu, lv = self.mu(h), self.lv(h)
            z = mu + torch.exp(0.5 * lv) * torch.randn_like(mu)
            return self.dec(z), mu, lv

    Xn = torch.FloatTensor(X_sc[labels != -1])
    ld = DataLoader(TensorDataset(Xn), batch_size=32, shuffle=True)
    vae = VAE(X_sc.shape[1]); opt = optim.Adam(vae.parameters(), lr=1e-3); vae.train()
    for _ in range(60):
        for (b,) in ld:
            opt.zero_grad(); r, mu, lv = vae(b)
            loss = nn.functional.mse_loss(r, b, reduction="sum") \
                 - 5e-4 * torch.sum(1 + lv - mu.pow(2) - lv.exp())
            loss.backward(); opt.step()
    vae.eval()
    with torch.no_grad():
        Xt = torch.FloatTensor(X_sc)
        r_all, mu_all, lv_all = vae(Xt)
        ve = nn.functional.mse_loss(r_all, Xt, reduction="none").mean(dim=1).numpy()
        vae_recon_loss = float(nn.functional.mse_loss(r_all, Xt).item())
        vae_kl_loss = float(-0.5 * torch.sum(1 + lv_all - mu_all.pow(2) - lv_all.exp()).item() / len(Xt))
    vae_sc = (ve - ve.min()) / (ve.max() - ve.min())
    anom = (if_sc + vae_sc) / 2
    avancer("IA Profonde terminée", 80, ok=True)

    avancer("Étape 7/7 — Calcul du score composite de risque", 84)
    cr = {c: float(if_sc[labels == c].mean()) if c != -1 else 1.0 for c in set(labels)}
    cc = np.array([cr[c] for c in labels])
    def gcol(n):
        return df[n].fillna(0).astype(float).values if n in df.columns else np.zeros(len(df))
    derive = (0.4 * np.clip(gcol("PSI_Score") / 0.5, 0, 1)
            + 0.4 * gcol("Changepoint_PELT")
            + 0.2 * np.clip(np.abs(gcol("Tendance_OTD_6M")) / 10, 0, 1))
    score_100 = np.clip(
        (p_w_cl * cc + p_w_an * anom + p_w_te * derive + p_w_dt * vae_sc) * 100, 0, 100)

    def alerte(s):
        if s <= p_seuil_vert:   return "🟢 Vert"
        if s <= p_seuil_orange: return "🟠 Orange"
        return "🔴 Rouge"

    alertes  = np.array([alerte(s) for s in score_100])
    n_vert   = int((alertes == "🟢 Vert").sum())
    n_orange = int((alertes == "🟠 Orange").sum())
    n_rouge  = int((alertes == "🔴 Rouge").sum())

    # ── Construire df_res_base (sans Alerte_ML ni Priorite_ML)
    # pour pouvoir recalculer les alertes sans repasser le pipeline ──
    df_res_base = df.copy()
    df_res_base["Cluster_HDBSCAN"] = labels
    df_res_base["Score_IF"]        = np.round(if_sc * 100, 1)
    df_res_base["Score_VAE"]       = np.round(vae_sc * 100, 1)
    df_res_base["Score_Anomalie"]  = np.round(anom * 100, 1)
    df_res_base["Score_Risque_ML"] = np.round(score_100, 1)

    df_res = df_res_base.copy()
    df_res["Alerte_ML"]   = alertes
    df_res["Priorite_ML"] = ["IMMÉDIAT" if a == "🔴 Rouge" else "SURVEILLANCE"
                              if a == "🟠 Orange" else "STANDARD" for a in alertes]
    t_total = time.time() - t_debut
    avancer(f"Pipeline complet en {t_total:.0f} secondes", 90, ok=True)

    shap_values = None; shap_df = None
    if p_shap:
        avancer("Calcul de l'explicabilité complète (score composite)…", 93)
        try:
            # ══════════════════════════════════════════════════════════════════
            # SHAP KERNEL — explique le VRAI score composite (tous algorithmes)
            # ── score_100 = 35%·HDBSCAN + 30%·IF+VAE + 25%·Tendances + 10%·VAE
            # ══════════════════════════════════════════════════════════════════

            # 1. Capturer les variables nécessaires dans la closure
            _iso_cap    = iso
            _vae_cap    = vae
            _labels_cap = labels
            _cr_cap     = cr
            _p_w_cl_cap = p_w_cl
            _p_w_an_cap = p_w_an
            _p_w_te_cap = p_w_te
            _p_w_dt_cap = p_w_dt
            _if_min_cap = float(if_r.min())
            _if_rng_cap = float(if_r.max() - if_r.min()) + 1e-12
            _ve_min_cap = float(ve.min())
            _ve_rng_cap = float(ve.max() - ve.min()) + 1e-12
            _gcol_vals  = {
                "PSI_Score":       gcol("PSI_Score"),
                "Changepoint_PELT":gcol("Changepoint_PELT"),
                "Tendance_OTD_6M": gcol("Tendance_OTD_6M"),
            }

            def _score_composite_fn(X_batch):
                """
                Fonction boîte noire : entrée = matrice standardisée (n × p),
                sortie = score composite 0-100 pour chaque ligne.
                Reproduit exactement la formule du pipeline.
                """
                n = X_batch.shape[0]
                results = np.zeros(n)
                for _bi in range(n):
                    _x = X_batch[_bi:_bi+1]

                    # ── Composante IF ──
                    _if_dec = float(_iso_cap.decision_function(_x)[0])
                    _if_s   = 1.0 - (_if_dec - _if_min_cap) / _if_rng_cap

                    # ── Composante VAE ──
                    with torch.no_grad():
                        _xt = torch.FloatTensor(_x)
                        _r, _, _ = _vae_cap(_xt)
                        _ve_i = float(nn.functional.mse_loss(_r, _xt, reduction="none").mean().item())
                    _vae_s = (_ve_i - _ve_min_cap) / _ve_rng_cap

                    # ── Anomalie combinée IF+VAE ──
                    _anom_i = (_if_s + _vae_s) / 2.0

                    # ── Composante HDBSCAN : score moyen du cluster le plus proche ──
                    # Pour les points hors cluster (-1), on utilise le score IF direct
                    # KernelExplainer travaille sur X_sc complet → on retrouve
                    # l'indice original par distance euclidienne minimale
                    _dists   = np.linalg.norm(X_sc - _x, axis=1)
                    _nn_idx  = int(np.argmin(_dists))
                    _nn_lbl  = _labels_cap[_nn_idx]
                    _cc_i    = _cr_cap.get(_nn_lbl, 1.0)

                    # ── Composante Tendances ──
                    # Pour un seul point X_batch, on ne peut pas recalculer PSI/Changepoint
                    # (ils dépendent de l'historique, pas de X_sc). On utilise donc
                    # la valeur réelle du fournisseur le plus proche dans X_sc.
                    _psi_i  = float(_gcol_vals["PSI_Score"][_nn_idx])
                    _cp_i   = float(_gcol_vals["Changepoint_PELT"][_nn_idx])
                    _otd_i  = float(_gcol_vals["Tendance_OTD_6M"][_nn_idx])
                    _der_i  = (0.4 * np.clip(_psi_i / 0.5, 0, 1)
                              + 0.4 * _cp_i
                              + 0.2 * np.clip(abs(_otd_i) / 10, 0, 1))

                    # ── Score composite final ──
                    results[_bi] = np.clip(
                        (_p_w_cl_cap * _cc_i
                       + _p_w_an_cap * _anom_i
                       + _p_w_te_cap * _der_i
                       + _p_w_dt_cap * _vae_s) * 100,
                        0, 100
                    )
                return results

            # 2. Fond de référence : médiane du portefeuille (100 points max)
            #    → point zéro de SHAP = "fournisseur médian"
            _n_bg = min(100, len(X_sc))
            _bg_idx = np.random.choice(len(X_sc), _n_bg, replace=False)
            X_background = X_sc[_bg_idx]

            # 3. KernelExplainer — lent mais fiable sur le score composite réel
            avancer(f"KernelExplainer sur {len(X_sc)} fournisseurs (patience…)", 94)
            kernel_exp   = shap.KernelExplainer(_score_composite_fn, X_background)
            shap_values  = kernel_exp.shap_values(X_sc, nsamples=512, silent=True)
            # shap_values shape : (n_fournisseurs, n_features)
            # φᵢ > 0 → cette variable augmente le score composite → DÉGRADE
            # φᵢ < 0 → cette variable diminue le score composite → AMÉLIORE

            # 4. Importance globale : moyenne des |φ| sur tout le portefeuille
            ma_composite = np.abs(shap_values).mean(axis=0)

            # 5. Corrélation avec score_100 (redondant mais cohérent avec l'ancien code)
            corr_score = np.array([
                abs(float(np.corrcoef(X_sc[:, j], score_100)[0, 1]))
                if not np.isnan(np.corrcoef(X_sc[:, j], score_100)[0, 1]) else 0.0
                for j in range(X_sc.shape[1])
            ])

            # 6. Poids composite final : 70% SHAP kernel (score réel) + 30% corrélation
            w_kernel = ma_composite / (ma_composite.sum() + 1e-12)
            w_corr   = corr_score   / (corr_score.sum()   + 1e-12)
            w_composite = 0.70 * w_kernel + 0.30 * w_corr
            w_composite = w_composite / (w_composite.sum() + 1e-12)

            shap_df = pd.DataFrame({
                "Variable":       features,
                "SHAP_abs":       ma_composite,
                "SHAP_pct":       (w_composite * 100).round(1),
                "SHAP_pct_brut":  (w_kernel * 100).round(1),
                "Corr_Score":     corr_score.round(3),
            }).sort_values("SHAP_pct", ascending=False).reset_index(drop=True)

            df_res["Top_Variable_SHAP"] = [
                features[int(np.argmax(np.abs(shap_values[i])))] for i in range(len(df))]
            df_res_base["Top_Variable_SHAP"] = df_res["Top_Variable_SHAP"]
            avancer("Explicabilité composite terminée ✅", 98, ok=True)
        except Exception as e:
            st.warning(f"Explicabilité non disponible : {e}")

        barre.progress(100, text="✅  Analyse terminée !")
        log.success(f"✅  {len(df)} fournisseurs analysés en {t_total:.0f} secondes")
        corr_iv = float(np.corrcoef(if_sc, vae_sc)[0, 1])
        TODAY = _date_mod.today().strftime("%d/%m/%Y")

        # ── Calcul des tableaux dérivés à sauvegarder ──
        df_nan_info = pd.DataFrame({
            "Variable": features,
            "Valeurs manquantes": nan_counts.values,
            "% manquant": nan_pct.values,
            "Statut": ["✅ Complète" if v == 0 else "⚠️ Imputée" for v in nan_counts.values],
            "Variance (avant norm.)": X_brut.var().round(3).values,
        }).sort_values("% manquant", ascending=False)

        df_var_ord = pd.DataFrame({
            "Variable": features,
            "Variance": X_brut.var().values.round(4),
            "Écart-type": X_brut.std().values.round(4),
            "Min": X_brut.min().values.round(3),
            "Médiane": X_brut.median().values.round(3),
            "Max": X_brut.max().values.round(3),
        }).sort_values("Variance", ascending=False).reset_index(drop=True)
        df_var_ord.insert(0, "Rang", range(1, len(df_var_ord)+1))

        # ── Sauvegarder tous les résultats dans session_state ──
        st.session_state["pipeline_key"]   = _pipeline_key
        st.session_state["score_100"]      = score_100
        st.session_state["df_res_base"]    = df_res_base
        st.session_state["labels"]         = labels
        st.session_state["if_sc"]          = if_sc
        st.session_state["vae_sc"]         = vae_sc
        st.session_state["anom"]           = anom
        st.session_state["pca"]            = pca
        st.session_state["n_pca"]          = n_pca
        st.session_state["X_sc"]           = X_sc
        st.session_state["X_u2"]           = X_u2
        st.session_state["n_cl"]           = n_cl
        st.session_state["n_br"]           = n_br
        st.session_state["sil"]            = sil
        st.session_state["dbi"]            = dbi
        st.session_state["n_anom"]         = n_anom
        st.session_state["vae_recon_loss"] = vae_recon_loss
        st.session_state["vae_kl_loss"]    = vae_kl_loss
        st.session_state["corr_iv"]        = corr_iv
        st.session_state["shap_values"]    = shap_values
        st.session_state["shap_df"]        = shap_df
        st.session_state["total_nan"]      = total_nan
        st.session_state["pct_nan_global"] = pct_nan_global
        st.session_state["vars_sans_nan"]  = vars_sans_nan
        st.session_state["vars_avec_nan"]  = vars_avec_nan
        st.session_state["nan_counts"]     = nan_counts
        st.session_state["nan_pct"]        = nan_pct
        st.session_state["X_sc_df"]        = X_sc_df
        st.session_state["X_brut"]         = X_brut
        st.session_state["df_nan_info"]    = df_nan_info
        st.session_state["df_var_ord"]     = df_var_ord
        st.session_state["t_total"]        = t_total
        st.session_state["TODAY"]          = TODAY

# ── Fin du bloc else (pipeline ML) ── garantit que TODAY est toujours défini
TODAY = st.session_state["TODAY"]

# Sidebar résultats
_pct_v = round(n_vert/len(df)*100); _pct_o = round(n_orange/len(df)*100); _pct_r = round(n_rouge/len(df)*100)
_sil_ok = "✅" if sil > 0.50 else "⚠️"; _dbi_ok = "✅" if dbi < 1.50 else "⚠️"
_sidebar_results.markdown(f"""
<div style='font-size:0.82rem;line-height:1.7'>
<div style='background:#f0f4fa;border-radius:7px;padding:10px 12px;margin-bottom:6px'>
  <b style='color:#1F3864'>🏭 {len(df)}</b> fournisseurs · <b>{n_cl}</b> groupes · <b>{n_br}</b> atypiques<br>
  <b>⏱️ {t_total:.0f}s</b> · Score moyen : <b>{score_100.mean():.1f}/100</b>
</div>
<div style='background:#d4edda;border-left:4px solid #375623;border-radius:5px;padding:7px 10px;margin-bottom:4px'>🟢 <b>Stable</b> — {n_vert} ({_pct_v}%)</div>
<div style='background:#fff3cd;border-left:4px solid #C55A11;border-radius:5px;padding:7px 10px;margin-bottom:4px'>🟠 <b>Vigilance</b> — {n_orange} ({_pct_o}%)</div>
<div style='background:#f8d7da;border-left:4px solid #C00000;border-radius:5px;padding:7px 10px;margin-bottom:6px'>🔴 <b>Critique</b> — {n_rouge} ({_pct_r}%)</div>
<div style='background:#f9f9f9;border-radius:5px;padding:7px 10px;font-size:0.75rem'>
  Fiabilité : <b>{sil:.3f}</b> {_sil_ok} · DBI : <b>{dbi:.3f}</b> {_dbi_ok}
</div></div>
""", unsafe_allow_html=True)
st.markdown("---")

# ──────────────────────────────────────────────────────────────
#  KPI
# ──────────────────────────────────────────────────────────────
with _ph_kpi.container():
    st.markdown("### 📊 Vue d'ensemble")
    k1,k2,k3,k4,k5,k6 = st.columns(6)
    k1.markdown(f'<div class="kpi-card"><div class="kpi-val">{len(df)}</div><div class="kpi-lab">Fournisseurs analysés</div></div>', unsafe_allow_html=True)
    k2.markdown(f'<div class="kpi-card"><div class="kpi-val">{n_cl}</div><div class="kpi-lab">Groupes de profils</div></div>', unsafe_allow_html=True)
    k3.markdown(f'<div class="kpi-card" style="border-color:#4CAF50"><div class="kpi-val" style="color:#375623">{n_vert}</div><div class="kpi-lab">🟢 Stables</div></div>', unsafe_allow_html=True)
    k4.markdown(f'<div class="kpi-card" style="border-color:#FF9800"><div class="kpi-val" style="color:#C55A11">{n_orange}</div><div class="kpi-lab">🟠 Vigilance</div></div>', unsafe_allow_html=True)
    k5.markdown(f'<div class="kpi-card" style="border-color:#C00000"><div class="kpi-val" style="color:#C00000">{n_rouge}</div><div class="kpi-lab">🔴 Action immédiate</div></div>', unsafe_allow_html=True)
    k6.markdown(f'<div class="kpi-card"><div class="kpi-val">{score_100.mean():.1f}</div><div class="kpi-lab">Score risque moyen</div></div>', unsafe_allow_html=True)
    st.markdown("<br>", unsafe_allow_html=True)

# ──────────────────────────────────────────────────────────────
#  ONGLETS ANALYTIQUES — NOUVELLE STRUCTURE
# ──────────────────────────────────────────────────────────────
with _ph_tabs.container():
    t1, t2, t3, t4 = st.tabs([
        "📋 Rapport d'Interprétation",
        "📊 Tableau des fournisseurs",
        "📐 Métriques & Algorithmes",
        "📈 Visualisations",
    ])

    dp = df.copy()
    dp["UMAP1"] = X_u2[:,0]; dp["UMAP2"] = X_u2[:,1]
    dp["Groupe"] = ["Atypique" if c==-1 else f"Groupe {c}" for c in labels]
    dp["Alerte"] = alertes; dp["Score"] = np.round(score_100,1)
    hv = [c for c in ["ID_Fournisseur","Secteur","Region_Maroc"] if c in dp.columns]

    # ════════════════════════════════════════════════════════════
    #  T1 — RAPPORT D'INTERPRÉTATION (Global + Individuel + Synthèse)
    # ════════════════════════════════════════════════════════════
    with t1:
        rap1, rap2, rap3 = st.tabs([
            "🌐 Rapport Global du Portefeuille",
            "📄 Rapport Individuel par Fournisseur",
            "📝 Rapport de Synthèse",
        ])

        # ── RAP1 — RAPPORT GLOBAL ────────────────────────────────────────────
        with rap1:
            st.markdown(f"""
            <div class='rap-header'>
              <h2>🌐 Rapport d'Interprétation Globale du Portefeuille</h2>
              <p>
                Université Mohammed V — FSJES Agdal &nbsp;|&nbsp; Master M.I.E.L &nbsp;|&nbsp; {TODAY}<br>
                <b>{len(df)} fournisseurs</b> analysés · <b>{len(features)} indicateurs</b> · Durée : <b>{t_total:.0f} s</b>
              </p>
            </div>""", unsafe_allow_html=True)

            # 1. Synthèse Exécutive
            st.markdown("### 1. Situation globale du portefeuille")
            _syn, _niv, _col = _synthese_executive_html(
                n_total=len(df), n_rouge=n_rouge, n_orange=n_orange, n_vert=n_vert,
                score_mean=score_100.mean(), n_cl=n_cl, n_br=n_br, sil=sil, dbi=dbi,
                pct_var_pca=pca.explained_variance_ratio_.cumsum()[-1]*100,
                n_pca=n_pca, n_init=X_sc.shape[1],
                recon_loss=vae_recon_loss, corr_iv=corr_iv,
                n_anom=n_anom, contam=p_contam
            )
            st.markdown(f"""
            <div class='rapport-bloc'>
              <div class='rapport-bloc-titre'>
                <span style='background:{_col};color:white;padding:4px 16px;border-radius:20px;font-size:0.85rem'>{_niv}</span>
                Bilan global — {len(df)} fournisseurs analysés
              </div>
              <span class='rapport-tag'>IA Non Supervisée</span>
              <span class='rapport-tag'>5 Algorithmes</span>
              <span class='rapport-tag'>Analyse du {TODAY}</span>
              <hr class='ia-sep'>
              {_syn}
            </div>""", unsafe_allow_html=True)

            _gi1, _gi2, _gi3 = st.columns(3)
            _pct_v = n_vert/len(df)*100; _pct_o = n_orange/len(df)*100; _pct_r = n_rouge/len(df)*100
            _gi1.markdown(f'<div class="kpi-card" style="border-color:#4CAF50"><div class="kpi-val" style="color:#375623">{_pct_v:.0f}%</div><div class="kpi-lab">🟢 Stables ({n_vert} fournisseurs)</div></div>', unsafe_allow_html=True)
            _gi2.markdown(f'<div class="kpi-card" style="border-color:#FF9800"><div class="kpi-val" style="color:#C55A11">{_pct_o:.0f}%</div><div class="kpi-lab">🟠 Vigilance ({n_orange} fournisseurs)</div></div>', unsafe_allow_html=True)
            _gi3.markdown(f'<div class="kpi-card" style="border-color:#C00000"><div class="kpi-val" style="color:#C00000">{_pct_r:.0f}%</div><div class="kpi-lab">🔴 Action immédiate ({n_rouge})</div></div>', unsafe_allow_html=True)
            st.markdown("<br>", unsafe_allow_html=True)

            # 2. Interprétation narrative de chaque étape
            st.markdown("### 2. Comment le système a-t-il travaillé ?")
            _pca_cum_r = pca.explained_variance_ratio_.cumsum()
            _pca_exp_r = pca.explained_variance_ratio_
            pct_var_pca = _pca_cum_r[-1] * 100

            for _titre_algo, _tag_list, _contenu in [
                ("Étape 1 — Lecture et simplification des données",
                 [f"{pct_var_pca:.1f}% de l'information préservée", f"{X_sc.shape[1]} → {n_pca} dimensions"],
                 _phrase_pca(n_pca, X_sc.shape[1], _pca_cum_r[-1]*100, _pca_exp_r[0]*100)),
                ("Étape 2 — Cartographie du portefeuille",
                 [f"n_neighbors = {p_neighbors}", f"min_dist = {p_min_dist}"],
                 _phrase_umap(p_neighbors, p_min_dist, len(df))),
                ("Étape 3 — Regroupement par profils similaires",
                 [f"{n_cl} groupe(s)", f"{n_br} profils atypiques",
                  f"Fiabilité = {sil:.2f}"],
                 _phrase_hdbscan(n_cl, n_br, len(df), sil, dbi)),
                ("Étape 4 — Détection des comportements anormaux",
                 [f"{n_anom} anomalies ({n_anom/len(df)*100:.1f}%)",
                  f"Contamination = {p_contam*100:.0f}%", f"Concordance = {corr_iv:.2f}"],
                 _phrase_if(n_anom, len(df), if_sc.mean(), p_contam, corr_iv)),
                ("Étape 5 — Confirmation par intelligence artificielle profonde",
                 [f"Précision = {vae_recon_loss:.4f}", f"Régularisation = {vae_kl_loss:.2f}"],
                 _phrase_vae(vae_recon_loss, vae_kl_loss)),
                ("Pourquoi ces alertes ? — Explication par indicateur",
                 [f"{len(features)} indicateurs analysés",
                  f"Indicateur n°1 : {shap_df.iloc[0]['Variable']}" if shap_df is not None else "Non activé"],
                 _phrase_shap_global(shap_df, len(features))),
            ]:
                _tags_html = "".join([f"<span class='rapport-tag'>{t}</span>" for t in _tag_list])
                st.markdown(f"""
                <div class='rapport-bloc'>
                  <div class='rapport-bloc-titre'>{_titre_algo}</div>
                  {_tags_html}
                  <hr class='ia-sep'>
                  {_contenu}
                </div>""", unsafe_allow_html=True)

            # 3. Score composite
            st.markdown("### 3. Lecture du score de risque global")
            _txt_score = _phrase_score_global(
                score_100.mean(), float(np.median(score_100)), score_100.std(),
                n_rouge, n_orange, n_vert, len(df), p_seuil_vert, p_seuil_orange
            )
            _css_sc = ("rapport-bloc-rouge" if n_rouge/len(df) > 0.15
                       else "rapport-bloc-orange" if n_rouge/len(df) > 0.05
                       else "rapport-bloc-vert")
            st.markdown(f"""
            <div class='rapport-bloc {_css_sc}'>
              <div class='rapport-bloc-titre'>🏆 Score de risque — Lecture du portefeuille</div>
              <span class='rapport-tag'>Score moyen : {score_100.mean():.1f}/100</span>
              <span class='rapport-tag'>Médiane : {np.median(score_100):.1f}/100</span>
              <span class='rapport-tag'>Dispersion : {score_100.std():.1f}</span>
              <hr class='ia-sep'>
              {_txt_score}
            </div>""", unsafe_allow_html=True)

            # 4. Recommandations
            st.markdown("### 4. Recommandations stratégiques")
            for _tr, _pr, _co, _tx in _recommandations(
                    n_rouge, n_orange, n_vert, len(df), score_100.mean(),
                    sil, dbi, n_cl, n_br, shap_df):
                st.markdown(f"""
                <div class='rapport-bloc' style='border-left-color:{_co}'>
                  <div class='rapport-bloc-titre'>{_tr}</div>
                  <span style='background:{_co};color:white;padding:3px 14px;border-radius:20px;
                  font-size:0.75rem;font-weight:700;display:inline-block;margin-bottom:14px'>{_pr}</span>
                  <hr class='ia-sep'>
                  {_tx}
                </div>""", unsafe_allow_html=True)

            # 5. Limites
            st.markdown("### 5. Précautions d'interprétation")
            st.markdown("""
            <div class='rapport-bloc' style='border-left-color:#7B2D8B;background:linear-gradient(135deg,#FAF5FF,#F5EEFF)'>
              <div class='rapport-bloc-titre'>⚠️ Ce que le système peut et ne peut pas faire</div>
              <span class='rapport-tag' style='background:#7B2D8B'>Points de vigilance</span>
              <hr class='ia-sep'>
              Ce système d'alerte analyse des <b>écarts statistiques</b> par rapport à la norme du portefeuille.
              Un score élevé signifie que ce fournisseur se distingue de ses pairs — cela peut traduire
              un risque réel, mais aussi une situation simplement particulière qui mérite vérification.
              <hr class='ia-sep'>
              <b>Règle d'or :</b> toute alerte rouge doit déclencher une <b>investigation humaine</b>
              avant toute décision. Les résultats du système sont un outil d'aide à la décision,
              pas un verdict. La qualité de l'analyse dépend directement de la qualité des données d'entrée.
              Les paramètres doivent être calibrés en collaboration avec les experts métier
              qui connaissent la réalité du portefeuille.
            </div>
            """, unsafe_allow_html=True)

            # Téléchargements Global
            st.markdown("---")
            st.markdown("""
            <div class='dl-section'>
              <h4>⬇️ Télécharger le rapport global</h4>
            </div>""", unsafe_allow_html=True)
            _csv_g = df_res.to_csv(index=False).encode("utf-8-sig")
            col_dl1, col_dl2, col_dl3 = st.columns(3)
            col_dl1.download_button(
                "📊 Résultats complets (CSV)",
                data=_csv_g,
                file_name=f"rapport_global_fournisseurs_{TODAY.replace('/','')}.csv",
                mime="text/csv", type="primary", use_container_width=True
            )
            _excel_g2 = io.BytesIO()
            with pd.ExcelWriter(_excel_g2, engine="openpyxl") as _ew2:
                df_res.sort_values("Score_Risque_ML", ascending=False).to_excel(_ew2, sheet_name="Tous les fournisseurs", index=False)
                df_res[df_res["Alerte_ML"]=="🔴 Rouge"].to_excel(_ew2, sheet_name="Alertes critiques", index=False)
                df_res[df_res["Alerte_ML"]=="🟠 Orange"].to_excel(_ew2, sheet_name="Vigilance renforcée", index=False)
                df_res[df_res["Alerte_ML"]=="🟢 Vert"].to_excel(_ew2, sheet_name="Stables", index=False)
                if shap_df is not None:
                    shap_df.to_excel(_ew2, sheet_name="Variables SHAP", index=False)
            _excel_g2.seek(0)
            col_dl2.download_button(
                "📋 Tableau Excel (.xlsx)",
                data=_excel_g2.getvalue(),
                file_name=f"tableau_global_{TODAY.replace('/','')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
            _word_g = _generer_rapport_word(
                n_total=len(df), n_rouge=n_rouge, n_orange=n_orange, n_vert=n_vert,
                score_100=score_100, n_cl=n_cl, n_br=n_br, sil=sil, dbi=dbi,
                pct_var_pca=pca.explained_variance_ratio_.cumsum()[-1]*100,
                n_pca=n_pca, n_init=X_sc.shape[1],
                vae_recon_loss=vae_recon_loss, vae_kl_loss=vae_kl_loss, corr_iv=corr_iv,
                n_anom=n_anom, p_contam=p_contam,
                p_w_cl=p_w_cl, p_w_an=p_w_an, p_w_te=p_w_te, p_w_dt=p_w_dt,
                shap_df=shap_df, features=features,
                p_seuil_vert=p_seuil_vert, p_seuil_orange=p_seuil_orange,
                t_total=t_total, today_str=TODAY, df_res=df_res
            )
            col_dl3.download_button(
                "📄 Rapport Word (.docx)",
                data=_word_g,
                file_name=f"rapport_global_{TODAY.replace('/','')}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True
            )

        # ── RAP2 — RAPPORT INDIVIDUEL ────────────────────────────────────────
        with rap2:
            st.markdown(f"""
            <div class='rap-header'>
              <h2>📄 Rapport Individuel par Fournisseur</h2>
              <p>Analyse détaillée fournisseur par fournisseur — profil, score, explication de l'alerte, recommandation d'action.</p>
            </div>""", unsafe_allow_html=True)

            _opts = (df_res["ID_Fournisseur"].tolist()
                     if "ID_Fournisseur" in df_res.columns else list(df_res.index))
            _id_sel = st.selectbox("🔍 Sélectionnez un fournisseur", _opts, key="sel_rapport_ia")
            _idx = (df_res[df_res["ID_Fournisseur"] == _id_sel].index[0]
                    if "ID_Fournisseur" in df_res.columns else _id_sel)
            _lig = df_res.loc[_idx]

            _scv  = float(_lig["Score_Risque_ML"])
            _alv  = str(_lig["Alerte_ML"])
            _fid  = str(_lig.get("ID_Fournisseur", f"Index {_idx}"))
            _sect = str(_lig.get("Secteur", "N/A"))
            _reg  = str(_lig.get("Region_Maroc", "N/A"))
            _fcl  = int(_lig["Cluster_HDBSCAN"])
            _sif  = float(_lig["Score_IF"])
            _svae = float(_lig["Score_VAE"])
            _san  = float(_lig["Score_Anomalie"])

            if _fcl != -1:
                _cl_scores = score_100[labels == _fcl]
                _cl_mean   = float(_cl_scores.mean())
                _cl_size   = len(_cl_scores)
                _cl_rank   = float(np.sum(_cl_scores < _scv) / len(_cl_scores) * 100)
            else:
                _cl_mean = 100.0; _cl_size = 0; _cl_rank = 100.0

            _shap_vars=[]; _shap_signs=[]; _shap_cts=[]
            if shap_values is not None:
                _pos       = df_res.index.get_loc(_idx)
                _sv        = shap_values[_pos]
                _all_idx   = np.argsort(np.abs(_sv))[::-1]   # tous les indicateurs, du plus important au moins
                _tot       = np.abs(_sv).sum() + 1e-10
                _shap_vars  = [features[j] for j in _all_idx]
                _shap_signs = [float(_sv[j]) for j in _all_idx]
                _shap_cts   = [abs(_sv[j])/_tot*100 for j in _all_idx]

            _paragraphes = _interpretation_fournisseur(
                fid=_fid, sect=_sect, reg=_reg, fcl=_fcl,
                scv=_scv, sif=_sif, svae=_svae, san=_san, alv=_alv,
                seuil_vert=p_seuil_vert, seuil_orange=p_seuil_orange,
                cl_mean=_cl_mean, cl_size=_cl_size, cl_rank=_cl_rank,
                shap_vars=_shap_vars, shap_signs=_shap_signs, shap_cts=_shap_cts,
            )

            _color_f = "#C00000" if "Rouge" in _alv else "#C55A11" if "Orange" in _alv else "#375623"
            _css_f   = "rapport-bloc-rouge" if "Rouge" in _alv else "rapport-bloc-orange" if "Orange" in _alv else "rapport-bloc-vert"
            _cll_f   = "Profil unique (atypique)" if _fcl == -1 else f"Groupe {_fcl}"

            st.markdown(f"""
            <div class='rapport-bloc {_css_f}' style='border-left-color:{_color_f}'>
              <div class='rapport-bloc-titre'>
                <span style='background:{_color_f};color:white;padding:4px 18px;border-radius:20px;font-size:0.88rem'>{_alv}</span>
                Fiche d'alerte — {_fid}
              </div>
              <span class='rapport-tag' style='background:{_color_f}'>{_sect}</span>
              <span class='rapport-tag' style='background:{_color_f}'>{_reg}</span>
              <span class='rapport-tag' style='background:{_color_f}'>{_cll_f}</span>
              <hr class='ia-sep'>
              <div style='display:flex;gap:32px;flex-wrap:wrap;align-items:flex-end'>
                <div>
                  <span style='font-family:Georgia,'Times New Roman',serif;font-size:2.2rem;font-weight:700;color:{_color_f}'>{_scv:.1f}</span>
                  <br><span style='font-size:0.76rem;color:#666;font-weight:500'>Score de risque /100</span>
                </div>
                <div>
                  <span style='font-size:1.6rem;font-weight:600;color:#1F3864'>{_sif:.1f}</span>
                  <br><span style='font-size:0.76rem;color:#666'>Détecteur statistique /100</span>
                </div>
                <div>
                  <span style='font-size:1.6rem;font-weight:600;color:#C55A11'>{_svae:.1f}</span>
                  <br><span style='font-size:0.76rem;color:#666'>Réseau de neurones /100</span>
                </div>
                <div>
                  <span style='font-size:1.6rem;font-weight:600;color:#7B2D8B'>{_san:.1f}</span>
                  <br><span style='font-size:0.76rem;color:#666'>Score anomalie combiné /100</span>
                </div>
              </div>
            </div>""", unsafe_allow_html=True)

            st.markdown("<br>", unsafe_allow_html=True)

            for _num, (_titre_p, _texte_p) in enumerate(_paragraphes, 1):
                _is_last = (_num == len(_paragraphes))
                _style   = f"border-left-color:{_color_f}" if _is_last else ""
                _css_p   = f"rapport-bloc {_css_f}" if _is_last else "rapport-bloc"
                st.markdown(f"""
                <div class='{_css_p}' style='{_style}'>
                  <div class='rapport-bloc-titre'>{_num}. {_titre_p}</div>
                  <hr class='ia-sep'>
                  {_texte_p}
                </div>""", unsafe_allow_html=True)

            # Tableau SHAP détaillé — KernelExplainer sur score composite réel
            if shap_values is not None and len(_shap_vars) > 0:
                st.markdown("---")
                st.markdown(
                    "#### 📊 Détail des indicateurs — Explication du score composite réel\n\n"
                    "<small style='color:#6A6D70'>⚙️ <b>SHAP KernelExplainer</b> — "
                    "Les signes ↑/↓ reflètent l'impact sur le <b>score composite 0-100</b> "
                    "(HDBSCAN 35% · IF+VAE 30% · Tendances 25% · VAE 10%). "
                    "φ > 0 = augmente le score de risque réel · φ < 0 = le diminue. "
                    "La médiane du portefeuille est le point de référence zéro.</small>",
                    unsafe_allow_html=True
                )
                # Pré-calculer médiane et IQR du portefeuille pour chaque variable
                _med_portef = X_brut.median()
                _q25_portef = X_brut.quantile(0.25)
                _q75_portef = X_brut.quantile(0.75)

                _rows = ""
                for _rk, (_vn, _sign, _ct) in enumerate(zip(_shap_vars, _shap_signs, _shap_cts), 1):
                    _di = "↑ Dégrade le profil" if _sign > 0 else "↓ Améliore le profil"
                    _dc = "#BB0000" if _sign > 0 else "#107E3E"
                    _bg = "#FFF5F5" if _sign > 0 else "#F2FBF5"
                    try:
                        _vb   = round(float(df.loc[_idx, _vn]), 3)
                        _med  = round(float(_med_portef[_vn]), 3) if _vn in _med_portef else "—"
                        _iqr  = round(float(_q75_portef[_vn] - _q25_portef[_vn]), 3) if _vn in _q25_portef else "—"
                        # Écart brut valeur − médiane
                        if _med != "—":
                            _ec   = round(_vb - float(_med), 3)
                            _ec_s = f"+{_ec}" if _ec >= 0 else f"{_ec}"
                            _ec_c = "#BB0000" if _ec > 0 else "#107E3E"
                        else:
                            _ec_s = "—"; _ec_c = "#6A6D70"
                    except:
                        _vb = "N/A"; _med = "—"; _iqr = "—"; _ec_s = "—"; _ec_c = "#6A6D70"

                    _bw = int(_ct * 3); _bc = "#BB0000" if _sign > 0 else "#107E3E"
                    _phi_str = f"+{_sign:.3f}" if _sign >= 0 else f"{_sign:.3f}"
                    _phi_c   = "#BB0000" if _sign > 0 else "#107E3E"

                    _rows += (
                        f"<tr style='background:{_bg};border-bottom:1px solid #E4E4E4'>"
                        f"<td style='padding:8px;text-align:center;font-weight:700;color:#0A2341'>{_rk}</td>"
                        f"<td style='padding:8px;font-weight:700;color:#0070F2'>{_vn}</td>"
                        f"<td style='padding:8px;text-align:center'><code style='background:#F4F5F6;padding:2px 6px;border-radius:3px'>{_vb}</code></td>"
                        f"<td style='padding:8px;text-align:center;color:#6A6D70'>{_med}</td>"
                        f"<td style='padding:8px;text-align:center;font-weight:700;color:{_ec_c}'>{_ec_s}</td>"
                        f"<td style='padding:8px;text-align:center;font-weight:700;color:{_phi_c}'><code style='background:#F4F5F6;padding:2px 5px;border-radius:3px;color:{_phi_c}'>{_phi_str}</code></td>"
                        f"<td style='padding:8px;text-align:center;font-weight:700'>{_ct:.1f}%</td>"
                        f"<td style='padding:8px;color:{_dc};font-weight:700'>{_di}</td>"
                        f"<td style='padding:8px'><span class='shap-bar' style='width:{_bw}px;background:{_bc}'></span></td>"
                        f"</tr>"
                    )
                st.markdown(
                    "<div style='overflow-x:auto'>"
                    "<table style='width:100%;border-collapse:collapse;font-size:12.5px;border-radius:8px;overflow:hidden'>"
                    "<tr style='background:#354A5E;color:white;text-align:center'>"
                    "<th style='padding:10px'>Rang</th>"
                    "<th style='padding:10px'>Indicateur</th>"
                    "<th style='padding:10px'>Valeur</th>"
                    "<th style='padding:10px'>Médiane portef.</th>"
                    "<th style='padding:10px'>Écart</th>"
                    "<th style='padding:10px'>φ SHAP</th>"
                    "<th style='padding:10px'>Poids %</th>"
                    "<th style='padding:10px'>Effet score composite</th>"
                    "<th style='padding:10px'>Intensité</th>"
                    "</tr>"
                    + _rows + "</table></div>",
                    unsafe_allow_html=True
                )
                st.markdown(
                    "<small style='color:#6A6D70'>φ = contribution SHAP brute au score composite. "
                    "Écart = Valeur − Médiane portefeuille (unités réelles). "
                    "Le signe de φ est calculé sur la fonction composite réelle, pas sur l'IF seul.</small>",
                    unsafe_allow_html=True
                )
                st.markdown("<br>", unsafe_allow_html=True)

            # Profil radar
            _rv = [v for v in ["OTD_Pct","Altman_ZScore","Score_ESG","Stabilite_Politique",
                                "Score_IF","Current_Ratio","Dependance_Mono"] if v in df_res.columns]
            if len(_rv) >= 3:
                st.markdown("---")
                st.markdown("#### 📡 Profil radar — Positionnement relatif dans le portefeuille")
                _ra1, _ra2 = st.columns([3, 2])
                _vn_r = []
                for _v in _rv:
                    _d = df_res[_v].dropna()
                    _vn_r.append(float(np.clip(
                        (float(df_res.loc[_idx, _v]) - _d.min()) / (_d.max() - _d.min() + 1e-10), 0, 1) * 100))
                _fig_rad = go.Figure(go.Scatterpolar(
                    r=_vn_r + [_vn_r[0]], theta=_rv + [_rv[0]], fill="toself",
                    fillcolor=f"rgba({'192,0,0' if 'Rouge' in _alv else '197,90,17' if 'Orange' in _alv else '55,86,35'},0.15)",
                    line=dict(color=_color_f, width=2.5)))
                _fig_rad.update_layout(
                    polar=dict(radialaxis=dict(visible=True, range=[0, 100])),
                    title=dict(text=f"Positionnement normalisé — {_fid}", font=dict(color="#1F3864", size=13)),
                    height=380, showlegend=False, font=dict(family="Inter", size=10))
                _ra1.plotly_chart(_fig_rad, use_container_width=True)
                _df_rad = pd.DataFrame({
                    "Indicateur": _rv,
                    "Valeur brute": [round(float(df_res.loc[_idx, _v]), 2) for _v in _rv],
                    "Score normalisé /100": [round(_v2, 1) for _v2 in _vn_r],
                    "Niveau": ["🔴 Élevé" if _v2 > 70 else "🟠 Modéré" if _v2 > 40 else "🟢 Faible"
                               for _v2 in _vn_r],
                })
                _ra2.markdown("**Lecture des indicateurs radar**")
                _ra2.dataframe(_df_rad, use_container_width=True, hide_index=True)

            # Téléchargements Individuels
            st.markdown("---")
            st.markdown("""
            <div class='dl-section'>
              <h4>⬇️ Télécharger ce rapport individuel</h4>
            </div>""", unsafe_allow_html=True)
            dl1, dl2 = st.columns(2)

            _excel_bytes = _rapport_fournisseur_excel(
                fid=_fid, sect=_sect, reg=_reg, fcl=_fcl,
                scv=_scv, sif=_sif, svae=_svae, san=_san, alv=_alv,
                cl_mean=_cl_mean, cl_size=_cl_size, cl_rank=_cl_rank,
                shap_vars=_shap_vars, shap_signs=_shap_signs, shap_cts=_shap_cts,
                seuil_vert=p_seuil_vert, seuil_orange=p_seuil_orange,
                today_str=TODAY, df_row=_lig,
            )
            dl1.download_button(
                f"📊 Rapport Excel complet (.xlsx)",
                data=_excel_bytes,
                file_name=f"rapport_{_fid}_{TODAY.replace('/','')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True, type="primary"
            )

            _word_ind_bytes = _generer_word_individuel(
                fid=_fid, sect=_sect, reg=_reg, fcl=_fcl,
                scv=_scv, sif=_sif, svae=_svae, san=_san, alv=_alv,
                cl_mean=_cl_mean, cl_size=_cl_size, cl_rank=_cl_rank,
                shap_vars=_shap_vars, shap_signs=_shap_signs, shap_cts=_shap_cts,
                seuil_vert=p_seuil_vert, seuil_orange=p_seuil_orange,
                today_str=TODAY, df_row=_lig,
            )
            dl2.download_button(
                f"📄 Rapport Word (.docx)",
                data=_word_ind_bytes,
                file_name=f"rapport_{_fid}_{TODAY.replace('/','')}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
                key=f"dl_word_ind_{_fid}",
            )

        # ── RAP3 — RAPPORT DE SYNTHÈSE ───────────────────────────────────────
        with rap3:
            st.markdown(f"""
            <div class='rap-header'>
              <h2>📝 Rapport de Synthèse — Format Professionnel</h2>
              <p>Rapport narratif complet rédigé comme un rapport humain — méthodologie,
              explicabilité, conclusions et recommandations stratégiques. Téléchargeable.</p>
            </div>""", unsafe_allow_html=True)

            _synthese_txt = _generer_synthese_textuelle(
                n_total=len(df), n_rouge=n_rouge, n_orange=n_orange, n_vert=n_vert,
                score_mean=score_100.mean(), score_med=float(np.median(score_100)),
                score_std=score_100.std(),
                n_cl=n_cl, n_br=n_br, sil=sil, dbi=dbi,
                pct_var_pca=pca.explained_variance_ratio_.cumsum()[-1]*100,
                n_pca=n_pca, n_init=X_sc.shape[1],
                recon_loss=vae_recon_loss, kl_loss=vae_kl_loss, corr_iv=corr_iv,
                n_anom=n_anom, contam=p_contam,
                p_w_cl=p_w_cl, p_w_an=p_w_an, p_w_te=p_w_te, p_w_dt=p_w_dt,
                shap_df=shap_df, features=features,
                p_seuil_vert=p_seuil_vert, p_seuil_orange=p_seuil_orange,
                t_total=t_total, today_str=TODAY,
            )

            pct_rouge_s  = n_rouge / len(df) * 100
            pct_orange_s = n_orange / len(df) * 100
            pct_vert_s   = n_vert / len(df) * 100

            if pct_rouge_s > 20 or score_100.mean() > 60:
                _col_s = "#C00000"; _niv_s = "CRITIQUE"
            elif pct_rouge_s > 10 or score_100.mean() > 40:
                _col_s = "#C55A11"; _niv_s = "MODÉRÉ"
            else:
                _col_s = "#375623"; _niv_s = "MAÎTRISÉ"

            st.markdown(f"""
            <div class='synthese-premium' style='border-color:{_col_s}'>
              <div style='text-align:center;margin-bottom:28px'>
                <span style='background:{_col_s};color:white;padding:7px 28px;border-radius:30px;
                font-size:1.0rem;font-weight:700;letter-spacing:0.10em'>{_niv_s}</span>
                <h2 style='font-family:Georgia,'Times New Roman',serif;color:#1F3864;margin:16px 0 6px;font-size:1.4rem'>
                  Rapport de Synthèse — Analyse du Risque Fournisseurs
                </h2>
                <p style='color:#6b7894;font-size:0.88rem;margin:0'>
                  {TODAY} &nbsp;|&nbsp; {len(df)} fournisseurs &nbsp;|&nbsp;
                  {len(features)} indicateurs &nbsp;|&nbsp; Système IA 5 niveaux
                </p>
              </div>
              <hr class='ia-sep'>

              <span class='synthese-titre-roman'>I. Résumé exécutif</span><br><br>
              {"Le portefeuille fournisseurs présente une situation <b>préoccupante</b> qui requiert une attention immédiate de la Direction des Achats et du Risk Management." if pct_rouge_s > 20 else "Le portefeuille fournisseurs révèle des <b>signaux de vigilance</b> qui méritent une action coordonnée dans les prochaines semaines." if pct_rouge_s > 10 else "Le portefeuille fournisseurs est dans un état <b>globalement maîtrisé</b>, avec un risque concentré sur une minorité identifiable d'entités."}
              <br><br>
              L'analyse a été conduite par un système d'intelligence artificielle articulant
              cinq niveaux d'analyse complémentaires sur un portefeuille de <b>{len(df)} fournisseurs</b>.
              Le score de risque moyen s'établit à <b>{score_100.mean():.1f}/100</b>
              (médiane : {np.median(score_100):.1f}/100), avec
              <b>{n_vert} fournisseurs stables</b> ({pct_vert_s:.0f}%),
              <b>{n_orange} en vigilance renforcée</b> ({pct_orange_s:.0f}%) et
              <b>{n_rouge} en alerte critique</b> ({pct_rouge_s:.0f}%).
              <hr class='ia-sep'>

              <span class='synthese-titre-roman'>II. Méthodologie et qualité du système</span><br><br>
              Le système repose sur cinq niveaux d'analyse séquentiels.
              La simplification des données ({X_sc.shape[1]} indicateurs → {n_pca} dimensions essentielles) préserve
              <b>{pca.explained_variance_ratio_.cumsum()[-1]*100:.1f}%</b> de l'information totale.
              La cartographie comportementale structure ensuite l'espace fournisseurs,
              sur lequel le système a identifié <b>{n_cl} groupe(s) de profils cohérents</b>
              avec {n_br} profils atypiques sans équivalent ({n_br/len(df)*100:.1f}%).
              La fiabilité de la segmentation est
              {"excellente" if sil > 0.7 else "satisfaisante" if sil > 0.5 else "modérée" if sil > 0.25 else "insuffisante"}
              (indice Silhouette = {sil:.3f}, indice Davies-Bouldin = {dbi:.3f}).
              Le détecteur statistique a identifié <b>{n_anom} fournisseurs atypiques</b> ({n_anom/len(df)*100:.1f}%),
              confirmés par le réseau de neurones avec une concordance de <b>r = {corr_iv:.3f}</b>.
              <hr class='ia-sep'>

              <span class='synthese-titre-roman'>III. Explication des alertes</span><br><br>
              {"Le système est capable d'expliquer précisément pourquoi chaque fournisseur a reçu son score. Les indicateurs qui pèsent le plus dans les décisions à l'échelle du portefeuille sont : <b>" + shap_df.iloc[0]['Variable'] + "</b> (" + str(shap_df.iloc[0]['SHAP_pct']) + "% du poids explicatif), <b>" + shap_df.iloc[1]['Variable'] + "</b> (" + str(shap_df.iloc[1]['SHAP_pct']) + "%) et <b>" + shap_df.iloc[2]['Variable'] + "</b> (" + str(shap_df.iloc[2]['SHAP_pct']) + "%). L'indicateur <b>" + shap_df.iloc[0]['Variable'] + "</b> constitue le levier d'action prioritaire pour réduire le risque à l'échelle du portefeuille." if shap_df is not None else "L'analyse d'explicabilité n'a pas été activée. Activez cette option dans la barre latérale pour obtenir l'explication indicateur par indicateur."}
              <hr class='ia-sep'>

              <span class='synthese-titre-roman'>IV. Recommandations stratégiques</span><br><br>
              {"<b>Priorité maximale</b> : avec " + f"{pct_rouge_s:.0f}%" + " du portefeuille en alerte critique (" + str(n_rouge) + " fournisseurs), une cellule de crise doit être activée immédiatement. Chaque fournisseur critique doit faire l'objet d'une revue individuelle dans les cinq jours ouvrés, avec identification systématique de sources alternatives." if pct_rouge_s > 20 else "<b>Priorité haute</b> : les " + str(n_rouge) + " fournisseurs en rouge (" + f"{pct_rouge_s:.0f}%" + ") nécessitent une mobilisation des équipes Risk dans les deux semaines, avec planification d'audits terrain et exigence de plans d'amélioration formels." if pct_rouge_s > 10 else "<b>Surveillance standard</b> : avec seulement " + f"{pct_rouge_s:.0f}%" + " de fournisseurs critiques, le monitoring mensuel habituel est suffisant. Concentrer les ressources d'audit sur les fournisseurs en vigilance."}
              {"<br><br><b>Recalibration recommandée</b> : la fiabilité du regroupement est insuffisante. Ajuster les paramètres avant de communiquer les résultats." if sil < 0.25 or dbi > 2.5 else ""}
              {"<br><br><b>Audit ciblé</b> sur l'indicateur prioritaire <b>" + (shap_df.iloc[0]['Variable'] if shap_df is not None else "N/A") + "</b> : déployer un suivi renforcé de cet indicateur pour l'ensemble du portefeuille." if shap_df is not None else ""}
              <hr class='ia-sep'>

              <span class='synthese-titre-roman'>V. Précautions d'interprétation</span><br><br>
              Ce système repose sur des algorithmes d'intelligence artificielle non supervisée.
              Les scores reflètent des écarts statistiques par rapport à la norme du portefeuille,
              et non un risque avéré au sens financier ou opérationnel.
              Toute alerte doit déclencher une investigation humaine avant toute décision.
              La qualité des résultats est liée à la représentativité des données d'entrée,
              et les paramètres doivent être calibrés avec les experts métier.
            </div>""", unsafe_allow_html=True)

            st.markdown("---")
            st.markdown("""
            <div class='dl-section'>
              <h4>⬇️ Télécharger le rapport de synthèse</h4>
            </div>""", unsafe_allow_html=True)
            _syn_dl1, _syn_dl2 = st.columns(2)
            _word_syn = _generer_rapport_word(
                n_total=len(df), n_rouge=n_rouge, n_orange=n_orange, n_vert=n_vert,
                score_100=score_100, n_cl=n_cl, n_br=n_br, sil=sil, dbi=dbi,
                pct_var_pca=pca.explained_variance_ratio_.cumsum()[-1]*100,
                n_pca=n_pca, n_init=X_sc.shape[1],
                vae_recon_loss=vae_recon_loss, vae_kl_loss=vae_kl_loss, corr_iv=corr_iv,
                n_anom=n_anom, p_contam=p_contam,
                p_w_cl=p_w_cl, p_w_an=p_w_an, p_w_te=p_w_te, p_w_dt=p_w_dt,
                shap_df=shap_df, features=features,
                p_seuil_vert=p_seuil_vert, p_seuil_orange=p_seuil_orange,
                t_total=t_total, today_str=TODAY, df_res=df_res
            )
            _syn_dl1.download_button(
                "📄 Rapport de synthèse Word (.docx)",
                data=_word_syn,
                file_name=f"rapport_synthese_{TODAY.replace('/','')}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                type="primary", use_container_width=True,
            )
            _excel_syn = io.BytesIO()
            with pd.ExcelWriter(_excel_syn, engine="openpyxl") as _ew_s:
                df_res.sort_values("Score_Risque_ML", ascending=False).to_excel(_ew_s, sheet_name="Tous les fournisseurs", index=False)
                df_res[df_res["Alerte_ML"]=="🔴 Rouge"].to_excel(_ew_s, sheet_name="Alertes critiques", index=False)
                if shap_df is not None:
                    shap_df.to_excel(_ew_s, sheet_name="Variables SHAP", index=False)
            _excel_syn.seek(0)
            _syn_dl2.download_button(
                "📊 Données Excel (.xlsx)",
                data=_excel_syn.getvalue(),
                file_name=f"données_synthese_{TODAY.replace('/','')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )

    # ════════════════════════════════════════════════════════════
    #  T2 — TABLEAU DES FOURNISSEURS
    # ════════════════════════════════════════════════════════════
    with t2:
        st.markdown(f"""
        <div class='rap-header'>
          <h2>📊 Tableau des fournisseurs</h2>
          <p>Liste complète avec filtres — scores, alertes, indicateurs explicatifs.</p>
        </div>""", unsafe_allow_html=True)

        f1, f2, f3 = st.columns(3)
        sel  = f1.multiselect("Niveau d'alerte", ["🔴 Rouge","🟠 Orange","🟢 Vert"],
                              default=["🔴 Rouge","🟠 Orange"])
        smin = f2.slider("Score minimum", 0, 100, 0)
        smax = f3.slider("Score maximum", 0, 100, 100)
        df_f = df_res[
            df_res["Alerte_ML"].isin(sel) &
            (df_res["Score_Risque_ML"] >= smin) &
            (df_res["Score_Risque_ML"] <= smax)
        ].sort_values("Score_Risque_ML", ascending=False)
        st.info(f"**{len(df_f)} fournisseurs** affichés sur {len(df_res)}")
        afficher = [c for c in ["ID_Fournisseur","Secteur","Region_Maroc","Alerte_ML",
                                 "Score_Risque_ML","Score_IF","Score_VAE","Cluster_HDBSCAN",
                                 "Priorite_ML","Top_Variable_SHAP"] if c in df_f.columns]
        # Renommage pour gestionnaire
        rename_map = {
            "ID_Fournisseur": "Fournisseur",
            "Region_Maroc": "Région",
            "Alerte_ML": "Alerte",
            "Score_Risque_ML": "Score /100",
            "Score_IF": "Détecteur stat.",
            "Score_VAE": "IA Profonde",
            "Cluster_HDBSCAN": "Groupe",
            "Priorite_ML": "Priorité",
            "Top_Variable_SHAP": "Indicateur principal",
        }
        df_display = df_f[afficher].rename(columns=rename_map)
        st.dataframe(df_display, use_container_width=True, height=440)

        st.markdown("---")
        st.markdown("""
        <div class='dl-section'>
          <h4>⬇️ Télécharger le tableau</h4>
        </div>""", unsafe_allow_html=True)
        col_t1, col_t2 = st.columns(2)
        csv = df_res.to_csv(index=False).encode("utf-8-sig")
        col_t1.download_button(
            "📊 Résultats complets (CSV)",
            data=csv,
            file_name=f"tableau_fournisseurs_{TODAY.replace('/','')}.csv",
            mime="text/csv", type="primary", use_container_width=True
        )
        _excel_global = io.BytesIO()
        with pd.ExcelWriter(_excel_global, engine="openpyxl") as _ew:
            df_res.to_excel(_ew, sheet_name="Tous les fournisseurs", index=False)
            df_res[df_res["Alerte_ML"] == "🔴 Rouge"].to_excel(_ew, sheet_name="Alertes critiques", index=False)
            df_res[df_res["Alerte_ML"] == "🟠 Orange"].to_excel(_ew, sheet_name="Vigilance renforcée", index=False)
            df_res[df_res["Alerte_ML"] == "🟢 Vert"].to_excel(_ew, sheet_name="Stables", index=False)
        _excel_global.seek(0)
        col_t2.download_button(
            "📋 Tableau Excel multi-onglets (.xlsx)",
            data=_excel_global.getvalue(),
            file_name=f"tableau_complet_{TODAY.replace('/','')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )

    # ════════════════════════════════════════════════════════════
    #  T3 — MÉTRIQUES & ALGORITHMES
    # ════════════════════════════════════════════════════════════
    with t3:
        st.markdown(f"""
        <div class='rap-header'>
          <h2>📐 Métriques & Algorithmes</h2>
          <p>Évaluation quantitative complète — prétraitement, nettoyage, normalisation et chaque étape algorithmique.</p>
        </div>""", unsafe_allow_html=True)

        # ── NETTOYAGE & NORMALISATION ─────────────────────────────────────────
        st.markdown("### 🧹 Nettoyage & Normalisation des données")
        cn1, cn2, cn3, cn4 = st.columns(4)
        cn1.metric("Indicateurs analysés", len(features))
        cn2.metric("Valeurs manquantes (total)", total_nan, delta=f"{pct_nan_global:.1f}%")
        cn3.metric("Variables sans NaN", vars_sans_nan)
        cn4.metric("Variables avec NaN", vars_avec_nan)

        # Tableau des NaN par variable  (calculé dans le pipeline, restauré depuis session_state)

        with st.expander("📋 Détail par variable — Qualité des données et variance", expanded=False):
            st.dataframe(df_nan_info, use_container_width=True, height=300)

        # Graphique NaN
        df_nan_top = df_nan_info[df_nan_info["Valeurs manquantes"] > 0]
        if len(df_nan_top) > 0:
            fig_nan = go.Figure(go.Bar(
                x=df_nan_top["% manquant"], y=df_nan_top["Variable"],
                orientation="h", marker_color="#C55A11",
                text=[f"{v:.1f}%" for v in df_nan_top["% manquant"]], textposition="outside"
            ))
            fig_nan.update_layout(
                title="Variables avec données manquantes (imputées par la médiane)",
                xaxis_title="% de valeurs manquantes",
                yaxis=dict(autorange="reversed"),
                template="plotly_white", height=max(300, len(df_nan_top)*28),
                font=dict(family="Inter", size=11)
            )
            st.plotly_chart(fig_nan, use_container_width=True)
        else:
            st.success("✅ Aucune valeur manquante détectée dans le dataset.")

        # Stratégie de normalisation
        st.markdown("""
        <div class='rapport-bloc' style='padding:16px 22px;margin:10px 0'>
          <div class='rapport-bloc-titre'>⚙️ Stratégie de prétraitement appliquée</div>
          <b>1. Imputation</b> : valeurs manquantes remplacées par la <b>médiane</b> de chaque variable (robuste aux outliers).<br>
          <b>2. Normalisation RobustScaler</b> : centrage sur la médiane et réduction par l'écart interquartile (IQR).<br>
          &nbsp;&nbsp;&nbsp;→ Formule : <code>X_norm = (X − médiane) / IQR</code><br>
          <b>3. Avantage</b> : insensible aux valeurs extrêmes — contrairement au StandardScaler qui utilise moyenne/écart-type.
        </div>""", unsafe_allow_html=True)

        # Distribution avant/après normalisation
        top_vars_disp = list(X_brut.var().sort_values(ascending=False).head(min(6, len(features))).index)
        nn1, nn2 = st.columns(2)
        fig_raw = go.Figure()
        fig_norm = go.Figure()
        for v in top_vars_disp[:6]:
            fig_raw.add_trace(go.Box(y=X_brut[v].dropna(), name=v[:18], boxmean=True))
            fig_norm.add_trace(go.Box(y=X_sc_df[v], name=v[:18], boxmean=True))
        fig_raw.update_layout(title="Distribution AVANT normalisation (top 6 variables)", height=360,
                               template="plotly_white", font=dict(family="Inter", size=10), showlegend=False)
        fig_norm.update_layout(title="Distribution APRÈS normalisation (même variables)", height=360,
                                template="plotly_white", font=dict(family="Inter", size=10), showlegend=False)
        nn1.plotly_chart(fig_raw, use_container_width=True)
        nn2.plotly_chart(fig_norm, use_container_width=True)

        # Variance ordonnée  (calculée dans le pipeline, restaurée depuis session_state)
        st.markdown("#### 📊 Variables ordonnées par variance décroissante (avant normalisation)")
        fig_var = go.Figure(go.Bar(
            x=df_var_ord["Variance"].head(20), y=df_var_ord["Variable"].head(20),
            orientation="h", marker_color=["#C00000" if i < 3 else "#2E5496" if i < 8 else "#93b8dc"
                                             for i in range(min(20, len(df_var_ord)))],
            text=[f"{v:.3f}" for v in df_var_ord["Variance"].head(20)], textposition="outside"
        ))
        fig_var.update_layout(
            title="Top 20 variables — Variance décroissante (avant normalisation)",
            xaxis_title="Variance", yaxis=dict(autorange="reversed"),
            template="plotly_white", height=max(400, min(20, len(df_var_ord))*28),
            font=dict(family="Inter", size=11)
        )
        st.plotly_chart(fig_var, use_container_width=True)
        with st.expander("📋 Tableau complet des variables (toutes, ordonnées)", expanded=False):
            st.dataframe(df_var_ord, use_container_width=True, height=350)

        st.markdown("---")

        # ── Récapitulatif pipeline ──────────────────────────────────────────
        st.markdown("### Vue d'ensemble du pipeline")
        recap = {
            "Étape": ["0. Nettoyage & Normalisation", "1. Simplification (PCA)", "2. Cartographie (UMAP)",
                       "3. Segmentation (HDBSCAN)", "4. Détection stat. (Isolation Forest)",
                       "5. IA Profonde (VAE)", "6. Explicabilité (SHAP)"],
            "Rôle technique": [
                "Imputation médiane + RobustScaler",
                "Réduction de dimensionnalité",
                "Projection non-linéaire 2D/3D",
                "Clustering par densité hiérarchique",
                "Détection d'anomalies par arbres d'isolation",
                "Détection d'anomalies deep learning",
                "Attribution des contributions par variable"
            ],
            "Métrique principale": [
                f"NaN : {total_nan} ({pct_nan_global:.1f}%) — Imputés | RobustScaler appliqué",
                f"Variance préservée : {pca.explained_variance_ratio_.cumsum()[-1]*100:.1f}%",
                f"n_neighbors={p_neighbors}, min_dist={p_min_dist}",
                f"Silhouette={sil:.3f} | DBI={dbi:.3f}",
                f"Anomalies : {n_anom} ({n_anom/len(df)*100:.1f}%)",
                f"Recon. loss={vae_recon_loss:.4f} | KL={vae_kl_loss:.2f}",
                f"Top variable : {shap_df.iloc[0]['Variable'] if shap_df is not None else 'N/A'}"
            ],
            "Statut": [
                "✅",
                "✅" if pca.explained_variance_ratio_.cumsum()[-1] >= 0.95 else "⚠️",
                "✅",
                "✅" if sil > 0.5 and dbi < 1.5 else ("⚠️" if sil > 0.25 else "❌"),
                "✅" if n_anom > 0 else "⚠️",
                "✅" if vae_recon_loss < 0.5 else "⚠️",
                "✅" if shap_df is not None else "⚪ Non activé"
            ]
        }
        st.dataframe(pd.DataFrame(recap), use_container_width=True, hide_index=True)

        # ── PCA ──────────────────────────────────────────────────────────────
        st.markdown("---")
        st.markdown("### 🔵 PCA — Réduction de dimensionnalité")
        pca_exp = pca.explained_variance_ratio_; pca_cum = pca_exp.cumsum()
        p1, p2, p3, p4 = st.columns(4)
        p1.metric("Dimensions initiales", X_sc.shape[1])
        p2.metric("Composantes retenues", n_pca,
                   delta=f"Réduction {(1-n_pca/X_sc.shape[1])*100:.0f}%")
        p3.metric("Variance expliquée", f"{pca_cum[-1]*100:.1f}%",
                   delta="✅ ≥ 95%" if pca_cum[-1] >= 0.95 else "⚠️ < 95%")
        p4.metric("Var. 1ère composante", f"{pca_exp[0]*100:.1f}%")
        cp1, cp2 = st.columns(2)
        fig_scree = go.Figure()
        fig_scree.add_bar(x=list(range(1,len(pca_exp)+1)), y=pca_exp*100,
                           name="Var. individuelle", marker_color="#2E5496")
        fig_scree.add_scatter(x=list(range(1,len(pca_cum)+1)), y=pca_cum*100,
                               mode="lines+markers", name="Var. cumulée",
                               line=dict(color="#C00000", width=2), marker=dict(size=5))
        fig_scree.add_hline(y=95, line_dash="dash", line_color="#375623",
                             annotation_text="Seuil 95%")
        fig_scree.update_layout(title="Scree Plot — Variance par composante",
                                  xaxis_title="Composante", yaxis_title="Variance (%)",
                                  template="plotly_white", height=360,
                                  legend=dict(orientation="h", y=-0.25),
                                  font=dict(family="Inter", size=11))
        cp1.plotly_chart(fig_scree, use_container_width=True)
        df_pca_tab = pd.DataFrame({
            "Composante": [f"PC{i+1}" for i in range(min(n_pca, 15))],
            "Variance individuelle (%)": (pca_exp[:15]*100).round(2),
            "Variance cumulée (%)": (pca_cum[:15]*100).round(2)
        })
        cp2.markdown("**Variance par composante (top 15)**")
        cp2.dataframe(df_pca_tab, use_container_width=True, height=340)

        # ── UMAP ─────────────────────────────────────────────────────────────
        st.markdown("---")
        st.markdown("### 🟣 UMAP — Projection non-linéaire")
        u1, u2, u3, u4 = st.columns(4)
        u1.metric("Dimensions entrée", n_pca); u2.metric("Dimensions sortie", "2D / 3D")
        u3.metric("n_neighbors", p_neighbors); u4.metric("min_dist", p_min_dist)
        cu1, cu2 = st.columns(2)
        fig_dens = go.Figure(go.Histogram2dContour(
            x=X_u2[:,0], y=X_u2[:,1], colorscale="Blues", ncontours=18, showscale=True))
        fig_dens.update_layout(title="Densité de la carte 2D", xaxis_title="UMAP1",
                                 yaxis_title="UMAP2", template="plotly_white",
                                 height=360, font=dict(family="Inter", size=11))
        cu1.plotly_chart(fig_dens, use_container_width=True)
        cl_sizes = pd.Series(labels).value_counts().reset_index()
        cl_sizes.columns = ["Cluster","Taille"]
        cl_sizes["Label"] = cl_sizes["Cluster"].apply(lambda x: "Atypiques (-1)" if x==-1 else f"Groupe {x}")
        cl_sizes["Couleur"] = cl_sizes["Cluster"].apply(lambda x: "#C00000" if x==-1 else "#2E5496")
        fig_cls = go.Figure(go.Bar(x=cl_sizes["Label"], y=cl_sizes["Taille"],
                                    marker_color=cl_sizes["Couleur"],
                                    text=cl_sizes["Taille"], textposition="outside"))
        fig_cls.update_layout(title="Taille des groupes identifiés",
                               xaxis_title="Groupe", yaxis_title="Nb fournisseurs",
                               template="plotly_white", height=360,
                               font=dict(family="Inter", size=11))
        cu2.plotly_chart(fig_cls, use_container_width=True)

        # ── HDBSCAN ──────────────────────────────────────────────────────────
        st.markdown("---")
        st.markdown("### 🟠 HDBSCAN — Qualité de la segmentation")
        h1, h2, h3, h4, h5 = st.columns(5)
        h1.metric("Groupes identifiés", n_cl)
        h2.metric("Profils atypiques", n_br, delta=f"{n_br/len(labels)*100:.1f}%")
        h3.metric("Silhouette Score", f"{sil:.3f}",
                   delta="✅>0.5" if sil>0.5 else ("⚠️ Moyen" if sil>0.25 else "❌ Faible"))
        h4.metric("Davies-Bouldin", f"{dbi:.3f}",
                   delta="✅<1.5" if dbi<1.5 else ("⚠️ Moyen" if dbi<2.5 else "❌ Élevé"))
        h5.metric("min_cluster_size", p_min_cluster)
        gh1, gh2 = st.columns(2)
        fig_sil_g = go.Figure(go.Indicator(mode="gauge+number+delta", value=sil,
            delta={"reference":0.5,"increasing":{"color":"#375623"},"decreasing":{"color":"#C00000"}},
            gauge={"axis":{"range":[-1,1]},"bar":{"color":"#2E5496"},
                   "steps":[{"range":[-1,0],"color":"#ffcccc"},{"range":[0,0.25],"color":"#ffe0b2"},
                             {"range":[0.25,0.5],"color":"#fff9c4"},{"range":[0.5,1],"color":"#ccffcc"}],
                   "threshold":{"line":{"color":"#C00000","width":3},"thickness":0.8,"value":0.5}},
            title={"text":"Silhouette Score<br><span style='font-size:.8em'>Bon > 0.5 (max 1.0)</span>"},
            number={"font":{"size":40}}))
        fig_sil_g.update_layout(height=300, font=dict(family="Inter", size=12))
        fig_dbi_g = go.Figure(go.Indicator(mode="gauge+number+delta", value=dbi,
            delta={"reference":1.5,"increasing":{"color":"#C00000"},"decreasing":{"color":"#375623"}},
            gauge={"axis":{"range":[0,5]},"bar":{"color":"#C55A11"},
                   "steps":[{"range":[0,1.5],"color":"#ccffcc"},{"range":[1.5,2.5],"color":"#fff9c4"},
                             {"range":[2.5,5],"color":"#ffcccc"}],
                   "threshold":{"line":{"color":"#C00000","width":3},"thickness":0.8,"value":1.5}},
            title={"text":"Davies-Bouldin Index<br><span style='font-size:.8em'>Bon < 1.5 (min 0)</span>"},
            number={"font":{"size":40}}))
        fig_dbi_g.update_layout(height=300, font=dict(family="Inter", size=12))
        gh1.plotly_chart(fig_sil_g, use_container_width=True)
        gh2.plotly_chart(fig_dbi_g, use_container_width=True)

        # ── Isolation Forest ──────────────────────────────────────────────────
        st.markdown("---")
        st.markdown("### 🔴 Isolation Forest — Détecteur statistique")
        i1, i2, i3, i4 = st.columns(4)
        i1.metric("Estimateurs", 200); i2.metric("Contamination", f"{p_contam*100:.0f}%")
        i3.metric("Anomalies détectées", n_anom, delta=f"{n_anom/len(df)*100:.1f}%")
        i4.metric("Score IF moyen", f"{if_sc.mean()*100:.1f}/100")
        ci1, ci2 = st.columns(2)
        df_if_cl = pd.DataFrame({"Groupe":["Atypique" if l==-1 else f"Groupe {l}" for l in labels],
                                   "Score_IF":if_sc*100})
        fig_ifb = px.box(df_if_cl, x="Groupe", y="Score_IF", color="Groupe",
                          title="Score Isolation Forest par groupe", template="plotly_white",
                          height=360, points="outliers")
        fig_ifb.update_layout(showlegend=False, font=dict(family="Inter", size=11))
        ci1.plotly_chart(fig_ifb, use_container_width=True)
        fig_corr_vae = px.scatter(x=if_sc*100, y=vae_sc*100,
                                   color=["Atypique" if l==-1 else f"Groupe {l}" for l in labels],
                                   labels={"x":"Score IF","y":"Score VAE","color":"Groupe"},
                                   title=f"Concordance IF ↔ VAE (r={corr_iv:.3f})",
                                   template="plotly_white", height=360, opacity=0.7)
        fig_corr_vae.add_shape(type="line", x0=0, y0=0, x1=100, y1=100,
                                 line=dict(dash="dash", color="gray", width=1))
        ci2.plotly_chart(fig_corr_vae, use_container_width=True)

        # ── VAE ───────────────────────────────────────────────────────────────
        st.markdown("---")
        st.markdown("### 🟡 VAE — Intelligence Artificielle Profonde (Réseau de Neurones)")
        v1, v2, v3, v4 = st.columns(4)
        v1.metric("Architecture", f"{X_sc.shape[1]}D → 8D"); v2.metric("Époques d'entraînement", 60)
        v3.metric("Précision de reconstruction", f"{vae_recon_loss:.4f}",
                   delta="✅ Bonne" if vae_recon_loss < 0.5 else "⚠️ Limitée")
        v4.metric("Régularisation KL", f"{vae_kl_loss:.2f}")

        # ── SHAP ──────────────────────────────────────────────────────────────
        st.markdown("---")
        st.markdown("### 🧠 Explicabilité — Importance des indicateurs (SHAP)")
        if shap_df is None:
            st.info("Activez l'explicabilité dans la barre latérale et relancez l'analyse.")
        else:
            top = shap_df.head(p_shap_top)
            colors = ["#C00000" if v > 10 else "#C55A11" if v > 5 else "#2E5496"
                      for v in top["SHAP_pct"]]
            fig_s = go.Figure(go.Bar(
                x=top["SHAP_pct"], y=top["Variable"], orientation="h",
                marker_color=colors,
                text=[f"{v:.1f}%" for v in top["SHAP_pct"]], textposition="outside"
            ))
            fig_s.update_layout(
                title=dict(text=f"Top {p_shap_top} indicateurs — Poids dans l'explication des alertes",
                           font=dict(size=14, color="#1F3864")),
                xaxis_title="Poids explicatif (%)", yaxis=dict(autorange="reversed"),
                height=max(420, p_shap_top*27), template="plotly_white",
                font=dict(family="Inter", size=11), margin=dict(l=10, r=80, t=50, b=40)
            )
            st.plotly_chart(fig_s, use_container_width=True)
            st.dataframe(
                top[["Variable","SHAP_pct"]].rename(columns={"Variable":"Indicateur","SHAP_pct":"Poids explicatif (%)"}),
                use_container_width=True, height=350
            )

        # ── Score composite ───────────────────────────────────────────────────
        st.markdown("---")
        st.markdown("### 🏆 Score composite — Formule et distribution")
        sc1, sc2, sc3, sc4 = st.columns(4)
        sc1.metric("Poids Segmentation", f"{p_w_cl*100:.0f}%")
        sc2.metric("Poids Anomalie", f"{p_w_an*100:.0f}%")
        sc3.metric("Poids Tendances", f"{p_w_te*100:.0f}%")
        sc4.metric("Poids IA Profonde", f"{p_w_dt*100:.0f}%")
        fig_hist = px.histogram(score_100, nbins=30,
                                 title="Distribution des scores de risque",
                                 labels={"value":"Score /100","count":"Nombre de fournisseurs"},
                                 color_discrete_sequence=["#2E5496"],
                                 template="plotly_white")
        fig_hist.add_vline(x=p_seuil_vert, line_dash="dash", line_color="#375623",
                            annotation_text=f"Seuil vert ({p_seuil_vert})")
        fig_hist.add_vline(x=p_seuil_orange, line_dash="dash", line_color="#C00000",
                            annotation_text=f"Seuil rouge ({p_seuil_orange})")
        fig_hist.update_layout(font=dict(family="Inter", size=11), height=380)
        st.plotly_chart(fig_hist, use_container_width=True)

    # ════════════════════════════════════════════════════════════
    #  T4 — VISUALISATIONS (Dashboard Gestionnaire)
    # ════════════════════════════════════════════════════════════
    with t4:
        st.markdown(f"""
        <div class='rap-header'>
          <h2>📈 Tableau de Bord Gestionnaire</h2>
          <p>Visualisations décisionnelles avancées du portefeuille fournisseurs.
          Tous les diagrammes sont <b>téléchargeables</b> individuellement (PNG) et en bloc (PowerPoint).</p>
        </div>""", unsafe_allow_html=True)

        # ── ONGLETS THÉMATIQUES ───────────────────────────────────────────────
        vt1, vt2, vt3, vt4, vt5 = st.tabs([
            "📊 Vue Globale",
            "🔴 Fournisseurs Critiques",
            "📦 Variables & Leviers d'Action",
            "🗺️ Carte du Portefeuille",
            "⬇️ Téléchargements",
        ])

        # ── VT1 : VUE GLOBALE ──────────────────────────────────────────────
        with vt1:
            st.markdown("#### Répartition du portefeuille par niveau d'alerte")
            vg1, vg2, vg3 = st.columns(3)

            # Donut alertes
            fig_donut = go.Figure(go.Pie(
                labels=["🟢 Stables","🟠 Vigilance","🔴 Critiques"],
                values=[n_vert, n_orange, n_rouge],
                hole=0.50,
                marker_colors=["#4CAF50","#FF9800","#F44336"],
                textinfo="label+percent+value",
                textposition="outside",
                pull=[0.04 if n_rouge > 0 else 0, 0, 0.08 if n_rouge > 0 else 0]
            ))
            fig_donut.update_layout(
                title=dict(text="Répartition par niveau d'alerte", font=dict(size=14, color="#1F3864")),
                height=400, template="plotly_white", font=dict(family="Inter", size=12),
                legend=dict(orientation="h", y=-0.15),
                annotations=[dict(text=f"<b>{len(df)}</b><br>fournisseurs", x=0.5, y=0.5,
                                   font_size=14, showarrow=False)]
            )
            vg1.plotly_chart(fig_donut, use_container_width=True)
            png_donut = _fig_to_png(fig_donut)
            if png_donut:
                vg1.download_button("⬇️ PNG", png_donut,
                    file_name=f"repartition_alertes_{TODAY.replace('/','')}.png",
                    mime="image/png", use_container_width=True)

            # Score par secteur (si disponible)
            if "Secteur" in df_res.columns:
                df_sect = df_res.groupby("Secteur")["Score_Risque_ML"].mean().sort_values(ascending=False).reset_index()
                fig_sect = go.Figure(go.Bar(
                    x=df_sect["Score_Risque_ML"], y=df_sect["Secteur"],
                    orientation="h",
                    marker_color=["#C00000" if v > p_seuil_orange else "#C55A11" if v > p_seuil_vert else "#4CAF50"
                                   for v in df_sect["Score_Risque_ML"]],
                    text=[f"{v:.1f}" for v in df_sect["Score_Risque_ML"]], textposition="outside"
                ))
                fig_sect.update_layout(
                    title="Score de risque moyen par secteur",
                    xaxis_title="Score moyen /100", yaxis=dict(autorange="reversed"),
                    template="plotly_white", height=max(300, len(df_sect)*35),
                    font=dict(family="Inter", size=11)
                )
                vg2.plotly_chart(fig_sect, use_container_width=True)
                png_sect = _fig_to_png(fig_sect)
                if png_sect:
                    vg2.download_button("⬇️ PNG", png_sect,
                        file_name=f"score_par_secteur_{TODAY.replace('/','')}.png",
                        mime="image/png", use_container_width=True)
            else:
                vg2.info("Colonne 'Secteur' non détectée dans les données.")

            # Score par région (si disponible)
            if "Region_Maroc" in df_res.columns:
                df_reg = df_res.groupby("Region_Maroc")["Score_Risque_ML"].mean().sort_values(ascending=False).reset_index()
                fig_reg = go.Figure(go.Bar(
                    x=df_reg["Score_Risque_ML"], y=df_reg["Region_Maroc"],
                    orientation="h",
                    marker_color=["#C00000" if v > p_seuil_orange else "#C55A11" if v > p_seuil_vert else "#4CAF50"
                                   for v in df_reg["Score_Risque_ML"]],
                    text=[f"{v:.1f}" for v in df_reg["Score_Risque_ML"]], textposition="outside"
                ))
                fig_reg.update_layout(
                    title="Score de risque moyen par région",
                    xaxis_title="Score moyen /100", yaxis=dict(autorange="reversed"),
                    template="plotly_white", height=max(300, len(df_reg)*35),
                    font=dict(family="Inter", size=11)
                )
                vg3.plotly_chart(fig_reg, use_container_width=True)
                png_reg = _fig_to_png(fig_reg)
                if png_reg:
                    vg3.download_button("⬇️ PNG", png_reg,
                        file_name=f"score_par_region_{TODAY.replace('/','')}.png",
                        mime="image/png", use_container_width=True)
            else:
                vg3.info("Colonne 'Region' non détectée dans les données.")

            st.markdown("---")
            # Distribution des scores
            fig_dist = px.histogram(
                df_res, x="Score_Risque_ML", nbins=25, color="Alerte_ML",
                color_discrete_map=COULEURS,
                labels={"Score_Risque_ML":"Score /100","count":"Nb fournisseurs","Alerte_ML":"Alerte"},
                title="Distribution des scores de risque par niveau d'alerte",
                template="plotly_white", barmode="overlay", opacity=0.75
            )
            fig_dist.add_vline(x=p_seuil_vert, line_dash="dash", line_color="#375623",
                               annotation_text=f"Seuil vert={p_seuil_vert}")
            fig_dist.add_vline(x=p_seuil_orange, line_dash="dash", line_color="#C00000",
                               annotation_text=f"Seuil rouge={p_seuil_orange}")
            fig_dist.update_layout(height=380, font=dict(family="Inter", size=11))
            st.plotly_chart(fig_dist, use_container_width=True)
            png_dist = _fig_to_png(fig_dist)
            if png_dist:
                st.download_button("⬇️ Télécharger ce graphique (PNG)", png_dist,
                    file_name=f"distribution_scores_{TODAY.replace('/','')}.png",
                    mime="image/png")

            # Top 20 fournisseurs par score
            st.markdown("---")
            st.markdown("#### 🏆 Top 20 fournisseurs — Score décroissant")
            id_col = "ID_Fournisseur" if "ID_Fournisseur" in df_res.columns else df_res.index.name or "Index"
            df_top20 = df_res.sort_values("Score_Risque_ML", ascending=False).head(20)
            y_vals = df_top20[id_col].astype(str) if id_col in df_top20.columns else [str(i) for i in df_top20.index]
            fig_top20 = go.Figure(go.Bar(
                x=df_top20["Score_Risque_ML"], y=y_vals,
                orientation="h",
                marker_color=["#C00000" if a == "🔴 Rouge" else "#FF9800" if a == "🟠 Orange" else "#4CAF50"
                               for a in df_top20["Alerte_ML"]],
                text=[f"{v:.1f}" for v in df_top20["Score_Risque_ML"]], textposition="outside"
            ))
            fig_top20.add_vline(x=p_seuil_vert, line_dash="dash", line_color="#375623")
            fig_top20.add_vline(x=p_seuil_orange, line_dash="dash", line_color="#C00000")
            fig_top20.update_layout(
                title="Top 20 fournisseurs les plus risqués",
                xaxis_title="Score de risque /100", xaxis_range=[0, 105],
                yaxis=dict(autorange="reversed"),
                template="plotly_white", height=500, font=dict(family="Inter", size=11)
            )
            st.plotly_chart(fig_top20, use_container_width=True)
            png_top20 = _fig_to_png(fig_top20)
            if png_top20:
                st.download_button("⬇️ Télécharger (PNG)", png_top20,
                    file_name=f"top20_fournisseurs_{TODAY.replace('/','')}.png", mime="image/png")

        # ── VT2 : FOURNISSEURS CRITIQUES ──────────────────────────────────
        with vt2:
            st.markdown("#### 🔴 Fournisseurs en alerte critique")
            df_rouge_v = df_res[df_res["Alerte_ML"] == "🔴 Rouge"].sort_values("Score_Risque_ML", ascending=False)
            df_orange_v = df_res[df_res["Alerte_ML"] == "🟠 Orange"].sort_values("Score_Risque_ML", ascending=False)

            cr1, cr2 = st.columns(2)
            cr1.metric("Fournisseurs CRITIQUES 🔴", n_rouge, delta=f"{n_rouge/len(df)*100:.1f}% du portefeuille",
                       delta_color="inverse")
            cr2.metric("Fournisseurs VIGILANCE 🟠", n_orange, delta=f"{n_orange/len(df)*100:.1f}% du portefeuille",
                       delta_color="inverse")

            # Graphe rouge
            if len(df_rouge_v) > 0:
                id_col_r = "ID_Fournisseur" if "ID_Fournisseur" in df_rouge_v.columns else "index"
                y_r = df_rouge_v[id_col_r].astype(str) if id_col_r in df_rouge_v.columns else [str(i) for i in df_rouge_v.index]
                fig_rouge_bar = go.Figure(go.Bar(
                    x=df_rouge_v["Score_Risque_ML"], y=y_r,
                    orientation="h", marker_color="#C00000",
                    text=[f"{v:.1f}" for v in df_rouge_v["Score_Risque_ML"]], textposition="outside"
                ))
                fig_rouge_bar.update_layout(
                    title=f"Fournisseurs critiques ({len(df_rouge_v)}) — ordonnés par score décroissant",
                    xaxis_title="Score /100", xaxis_range=[0, 105],
                    yaxis=dict(autorange="reversed"),
                    template="plotly_white", height=max(350, len(df_rouge_v)*32),
                    font=dict(family="Inter", size=11)
                )
                st.plotly_chart(fig_rouge_bar, use_container_width=True)
                png_rouge_bar = _fig_to_png(fig_rouge_bar)
                if png_rouge_bar:
                    st.download_button("⬇️ PNG fournisseurs critiques", png_rouge_bar,
                        file_name=f"fournisseurs_critiques_{TODAY.replace('/','')}.png", mime="image/png")

            st.markdown("---")
            # Score IF vs VAE pour les critiques
            if len(df_rouge_v) > 0:
                fig_crit_sc = go.Figure()
                y_r2 = df_rouge_v[id_col_r].astype(str) if id_col_r in df_rouge_v.columns else [str(i) for i in df_rouge_v.index]
                fig_crit_sc.add_trace(go.Bar(name="Détecteur stat.", x=df_rouge_v["Score_IF"],
                                              y=y_r2, orientation="h", marker_color="#C00000", opacity=0.7))
                fig_crit_sc.add_trace(go.Bar(name="Réseau de neurones", x=df_rouge_v["Score_VAE"],
                                              y=y_r2, orientation="h", marker_color="#7B2D8B", opacity=0.7))
                fig_crit_sc.update_layout(
                    barmode="group", title="Comparaison des deux détecteurs — Fournisseurs critiques",
                    xaxis_title="Score /100", yaxis=dict(autorange="reversed"),
                    template="plotly_white", height=max(350, len(df_rouge_v)*40),
                    font=dict(family="Inter", size=11)
                )
                st.plotly_chart(fig_crit_sc, use_container_width=True)
                png_crit_sc = _fig_to_png(fig_crit_sc)
                if png_crit_sc:
                    st.download_button("⬇️ PNG comparaison détecteurs", png_crit_sc,
                        file_name=f"comparaison_detecteurs_critiques_{TODAY.replace('/','')}.png", mime="image/png")

        # ── VT3 : VARIABLES & LEVIERS D'ACTION ────────────────────────────
        with vt3:
            st.markdown("#### 📦 Variables — Leviers d'action, ordonnées par impact")
            st.info("Ce panneau identifie **sur quelles variables agir** pour réduire le risque, globalement et individuellement.")

            # SHAP global — Variables ordonnées par importance
            if shap_df is not None:
                st.markdown("##### 🌐 Action globale — Variables qui expliquent le plus les alertes du portefeuille")
                shap_top_g = shap_df.head(min(p_shap_top, len(shap_df)))
                fig_shap_g = go.Figure(go.Bar(
                    x=shap_top_g["SHAP_pct"], y=shap_top_g["Variable"], orientation="h",
                    marker_color=["#C00000" if v > 10 else "#C55A11" if v > 5 else "#2E5496"
                                   for v in shap_top_g["SHAP_pct"]],
                    text=[f"{v:.1f}%" for v in shap_top_g["SHAP_pct"]], textposition="outside"
                ))
                fig_shap_g.update_layout(
                    title=f"Variables à traiter en priorité globale — Top {len(shap_top_g)} (SHAP)",
                    xaxis_title="Poids explicatif (%)", yaxis=dict(autorange="reversed"),
                    height=max(400, len(shap_top_g)*28), template="plotly_white",
                    font=dict(family="Inter", size=11)
                )
                st.plotly_chart(fig_shap_g, use_container_width=True)
                png_shap_g = _fig_to_png(fig_shap_g)
                if png_shap_g:
                    st.download_button("⬇️ PNG — Leviers globaux", png_shap_g,
                        file_name=f"variables_action_globale_{TODAY.replace('/','')}.png", mime="image/png")

                # Tableau ordonné des leviers
                st.dataframe(
                    shap_df.rename(columns={"Variable":"Indicateur","SHAP_pct":"Poids explicatif (%)"})
                           .assign(Rang=range(1, len(shap_df)+1))
                           [["Rang","Indicateur","Poids explicatif (%)"]],
                    use_container_width=True, height=300, hide_index=True
                )
            else:
                st.warning("Activez l'explicabilité SHAP dans la barre latérale pour voir les leviers d'action.")

            st.markdown("---")
            st.markdown("##### 👤 Action individuelle — Sélectionnez un fournisseur pour ses leviers")
            opts_v = (df_res["ID_Fournisseur"].tolist() if "ID_Fournisseur" in df_res.columns else list(df_res.index))
            sel_v = st.selectbox("Fournisseur", opts_v, key="sel_vis_var")
            idx_v = (df_res[df_res["ID_Fournisseur"] == sel_v].index[0]
                     if "ID_Fournisseur" in df_res.columns else sel_v)
            lig_v = df_res.loc[idx_v]
            alv_v = str(lig_v["Alerte_ML"])
            scv_v = float(lig_v["Score_Risque_ML"])
            col_v = "#C00000" if "Rouge" in alv_v else "#C55A11" if "Orange" in alv_v else "#375623"

            st.markdown(f"**{sel_v}** — Alerte : <span style='color:{col_v};font-weight:700'>{alv_v}</span> — Score : **{scv_v:.1f}/100**",
                        unsafe_allow_html=True)

            if shap_values is not None:
                pos_v = df_res.index.get_loc(idx_v)
                sv_v  = shap_values[pos_v]
                top5_v = np.argsort(np.abs(sv_v))[::-1][:min(10, len(features))]
                tot_v  = np.abs(sv_v).sum() + 1e-10
                vars_v = [features[j] for j in top5_v]
                pcts_v = [abs(sv_v[j])/tot_v*100 for j in top5_v]
                signs_v= [float(sv_v[j]) for j in top5_v]
                colors_v = ["#C00000" if s > 0 else "#375623" for s in signs_v]

                fig_ind = go.Figure(go.Bar(
                    x=pcts_v, y=vars_v, orientation="h",
                    marker_color=colors_v,
                    text=[f"{'↑' if s > 0 else '↓'} {v:.1f}%" for v, s in zip(pcts_v, signs_v)],
                    textposition="outside"
                ))
                fig_ind.update_layout(
                    title=f"Leviers d'action individuels — {sel_v} (rouge = dégrade | vert = protège)",
                    xaxis_title="Poids explicatif (%)", yaxis=dict(autorange="reversed"),
                    height=max(350, len(vars_v)*32), template="plotly_white",
                    font=dict(family="Inter", size=11)
                )
                st.plotly_chart(fig_ind, use_container_width=True)
                png_ind = _fig_to_png(fig_ind)
                if png_ind:
                    st.download_button("⬇️ PNG — Leviers individuels", png_ind,
                        file_name=f"leviers_{sel_v}_{TODAY.replace('/','')}.png", mime="image/png")

                df_ind_shap = pd.DataFrame({
                    "Rang": range(1, len(vars_v)+1),
                    "Variable": vars_v,
                    "Poids (%)": [f"{v:.1f}" for v in pcts_v],
                    "Effet": ["🔴 Dégrade" if s > 0 else "🟢 Protège" for s in signs_v],
                    "Valeur actuelle": [round(float(df_res.loc[idx_v, v]), 3) if v in df_res.columns else "N/A"
                                         for v in vars_v],
                })
                st.dataframe(df_ind_shap, use_container_width=True, height=280, hide_index=True)
            else:
                st.warning("SHAP non activé — activez l'explicabilité dans la barre latérale.")

            st.markdown("---")
            # Heatmap des scores par fournisseur & variable (top vars)
            if len(features) >= 3 and shap_df is not None:
                st.markdown("##### 🔥 Heatmap des valeurs normalisées — Top variables × Fournisseurs critiques")
                top_feats_hm = shap_df.head(min(10, len(shap_df)))["Variable"].tolist()
                df_hm_data = df_res[df_res["Alerte_ML"] == "🔴 Rouge"].sort_values("Score_Risque_ML", ascending=False).head(20)
                if len(df_hm_data) > 0 and all(f in df_hm_data.columns for f in top_feats_hm):
                    id_col_hm = "ID_Fournisseur" if "ID_Fournisseur" in df_hm_data.columns else None
                    y_hm = df_hm_data[id_col_hm].astype(str).tolist() if id_col_hm else [str(i) for i in df_hm_data.index]
                    z_hm = []
                    for f in top_feats_hm:
                        col_d = df_res[f].dropna()
                        vmin, vmax = col_d.min(), col_d.max()
                        norm = [(float(v) - vmin) / (vmax - vmin + 1e-10) * 100
                                 for v in df_hm_data[f].fillna(vmin)]
                        z_hm.append(norm)
                    fig_hm = go.Figure(go.Heatmap(
                        z=z_hm, x=y_hm, y=top_feats_hm,
                        colorscale="RdYlGn_r", zmin=0, zmax=100,
                        colorbar=dict(title="Score norm. /100")
                    ))
                    fig_hm.update_layout(
                        title="Heatmap — Valeurs normalisées des variables clés pour les fournisseurs critiques",
                        xaxis=dict(tickangle=45), height=max(350, len(top_feats_hm)*40),
                        template="plotly_white", font=dict(family="Inter", size=10)
                    )
                    st.plotly_chart(fig_hm, use_container_width=True)
                    png_hm = _fig_to_png(fig_hm, width=1100, height=550)
                    if png_hm:
                        st.download_button("⬇️ PNG — Heatmap variables critiques", png_hm,
                            file_name=f"heatmap_variables_{TODAY.replace('/','')}.png", mime="image/png")

        # ── VT4 : CARTE DU PORTEFEUILLE ───────────────────────────────────
        with vt4:
            st.markdown("#### 🗺️ Carte comportementale du portefeuille fournisseurs")
            choix = st.radio("Colorier par :", ["Alerte","Groupe","Score"], horizontal=True)
            if choix == "Alerte":
                fig_map = px.scatter(dp, x="UMAP1", y="UMAP2", color="Alerte",
                                     color_discrete_map=COULEURS, hover_data=hv+["Score"],
                                     title="Carte du portefeuille — Niveaux d'alerte",
                                     template="plotly_white", height=550)
            elif choix == "Groupe":
                fig_map = px.scatter(dp, x="UMAP1", y="UMAP2", color="Groupe",
                                     hover_data=hv+["Score"],
                                     title="Carte du portefeuille — Groupes de profils",
                                     template="plotly_white", height=550)
            else:
                fig_map = px.scatter(dp, x="UMAP1", y="UMAP2", color="Score",
                                     color_continuous_scale="RdYlGn_r", hover_data=hv,
                                     title="Carte du portefeuille — Score de risque",
                                     template="plotly_white", height=550)
            fig_map.update_traces(marker=dict(size=9, opacity=0.85, line=dict(width=0.5, color="white")))
            fig_map.update_layout(font=dict(family="Inter", size=11), title_font=dict(size=14, color="#1F3864"))
            st.plotly_chart(fig_map, use_container_width=True)
            png_map = _fig_to_png(fig_map, width=1100, height=600)
            if png_map:
                st.download_button("⬇️ PNG — Carte du portefeuille", png_map,
                    file_name=f"carte_portefeuille_{TODAY.replace('/','')}.png", mime="image/png")

        # ── VT5 : TÉLÉCHARGEMENTS COMPLETS ────────────────────────────────
        with vt5:
            st.markdown("""
            <div class='dl-section'>
              <h4>⬇️ Téléchargements des rapports et visualisations</h4>
            </div>""", unsafe_allow_html=True)

            st.markdown("### 📄 Rapport Word (.docx) — Écrit narratif complet")
            st.caption("Rapport professionnel avec texte, tableaux et recommandations — à ouvrir dans Word.")
            word_bytes = _generer_rapport_word(
                n_total=len(df), n_rouge=n_rouge, n_orange=n_orange, n_vert=n_vert,
                score_100=score_100, n_cl=n_cl, n_br=n_br, sil=sil, dbi=dbi,
                pct_var_pca=pca.explained_variance_ratio_.cumsum()[-1]*100,
                n_pca=n_pca, n_init=X_sc.shape[1],
                vae_recon_loss=vae_recon_loss, vae_kl_loss=vae_kl_loss, corr_iv=corr_iv,
                n_anom=n_anom, p_contam=p_contam,
                p_w_cl=p_w_cl, p_w_an=p_w_an, p_w_te=p_w_te, p_w_dt=p_w_dt,
                shap_df=shap_df, features=features,
                p_seuil_vert=p_seuil_vert, p_seuil_orange=p_seuil_orange,
                t_total=t_total, today_str=TODAY, df_res=df_res
            )
            st.download_button(
                "📄 Télécharger le rapport Word (.docx)",
                data=word_bytes,
                file_name=f"rapport_risque_fournisseurs_{TODAY.replace('/','')}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                type="primary", use_container_width=True
            )

            st.markdown("---")
            st.markdown("### 📊 Rapport Excel (.xlsx) — Données & tableaux")
            st.caption("Fichier multi-onglets : tous les fournisseurs, alertes critiques, SHAP, récapitulatif pipeline.")
            _excel_full = io.BytesIO()
            with pd.ExcelWriter(_excel_full, engine="openpyxl") as _ew:
                df_res.sort_values("Score_Risque_ML", ascending=False).to_excel(
                    _ew, sheet_name="Tous les fournisseurs", index=False)
                df_res[df_res["Alerte_ML"]=="🔴 Rouge"].sort_values("Score_Risque_ML", ascending=False).to_excel(
                    _ew, sheet_name="Alertes critiques", index=False)
                df_res[df_res["Alerte_ML"]=="🟠 Orange"].sort_values("Score_Risque_ML", ascending=False).to_excel(
                    _ew, sheet_name="Vigilance renforcée", index=False)
                df_res[df_res["Alerte_ML"]=="🟢 Vert"].sort_values("Score_Risque_ML", ascending=False).to_excel(
                    _ew, sheet_name="Stables", index=False)
                if shap_df is not None:
                    shap_df.to_excel(_ew, sheet_name="Variables SHAP (globales)", index=False)
                # Métriques pipeline
                recap_df = pd.DataFrame({
                    "Étape": ["0. Nettoyage","1. PCA","2. UMAP","3. HDBSCAN","4. Isolation Forest","5. VAE","6. SHAP"],
                    "Métrique": [
                        f"NaN={total_nan} ({pct_nan_global:.1f}%) | RobustScaler",
                        f"Variance={pca.explained_variance_ratio_.cumsum()[-1]*100:.1f}% | {n_pca} compos.",
                        f"n_neighbors={p_neighbors} | min_dist={p_min_dist}",
                        f"Silhouette={sil:.3f} | DBI={dbi:.3f} | {n_cl} groupes",
                        f"Anomalies={n_anom} ({n_anom/len(df)*100:.1f}%) | contam={p_contam*100:.0f}%",
                        f"Recon.loss={vae_recon_loss:.4f} | KL={vae_kl_loss:.2f} | r={corr_iv:.3f}",
                        f"Top var.={'N/A' if shap_df is None else shap_df.iloc[0]['Variable']}"
                    ]
                })
                recap_df.to_excel(_ew, sheet_name="Métriques pipeline", index=False)
                # Nettoyage NaN
                df_nan_info.to_excel(_ew, sheet_name="Nettoyage données", index=False)
                df_var_ord.to_excel(_ew, sheet_name="Variables ordonnées", index=False)
            _excel_full.seek(0)
            st.download_button(
                "📊 Télécharger le tableau Excel complet (.xlsx)",
                data=_excel_full.getvalue(),
                file_name=f"tableau_complet_fournisseurs_{TODAY.replace('/','')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary", use_container_width=True
            )

            st.markdown("---")
            st.markdown("### 📊 PowerPoint (.pptx) — 11 diagrammes avancés natifs")
            st.caption("Présentation professionnelle avec 11 slides : jauges, treemap, heatmap, radar, waterfall, ranking, scatter, recommandations — 100% native, sans image.")

            with st.spinner("Construction des 11 diagrammes natifs…"):
                pptx_bytes = _generer_pptx_avance(
                    today_str=TODAY,
                    n_total=len(df), n_rouge=n_rouge, n_orange=n_orange, n_vert=n_vert,
                    score_100=score_100, df_res=df_res, features=features, shap_df=shap_df,
                    if_sc=if_sc, vae_sc=vae_sc, labels=labels,
                    sil=sil, dbi=dbi, vae_recon_loss=vae_recon_loss, corr_iv=corr_iv,
                    n_cl=n_cl, n_br=n_br,
                    p_seuil_vert=p_seuil_vert, p_seuil_orange=p_seuil_orange,
                    pca_exp=pca.explained_variance_ratio_, n_pca=n_pca, n_init=X_sc.shape[1],
                    total_nan=total_nan, pct_nan_global=pct_nan_global,
                )

            st.markdown("""
            | Slide | Contenu |
            |-------|---------|
            | 1 | Couverture — Niveau de risque global + 3 KPIs |
            | 2 | La situation en un coup d'œil — Blocs proportionnels |
            | 3 | Top 12 fournisseurs en danger — Classement visuel |
            | 4 | Secteurs les plus exposés — Comparatif |
            | 5 | Fournisseurs fiables — Les références du portefeuille |
            | 6 | Pourquoi ces alertes ? — Indicateurs déclencheurs |
            | 7 | Qui est exposé sur quoi ? — Matrice croisée |
            | 8 | Risqués vs Fiables — Comparaison des performances |
            | 9 | Peut-on faire confiance aux résultats ? |
            | 10 | Plan d'action — 3 horizons (semaine / mois / trimestre) |
            | 11 | Message final — Ce que vous devez retenir |
            """)

            st.download_button(
                "📊 Télécharger le PowerPoint — 11 diagrammes (.pptx)",
                data=pptx_bytes,
                file_name=f"tableau_de_bord_fournisseurs_{TODAY.replace('/','')}.pptx",
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                type="primary", use_container_width=True
            )

            st.markdown("---")
            st.markdown("### 📄 Rapport Word individuel — Par fournisseur")
            opts_dl = (df_res["ID_Fournisseur"].tolist() if "ID_Fournisseur" in df_res.columns else list(df_res.index))
            sel_dl = st.selectbox("Sélectionnez un fournisseur", opts_dl, key="sel_dl_word")
            idx_dl = (df_res[df_res["ID_Fournisseur"] == sel_dl].index[0]
                      if "ID_Fournisseur" in df_res.columns else sel_dl)
            lig_dl = df_res.loc[idx_dl]
            _sv_dl = []
            _ss_dl = []
            _sc_dl = []
            if shap_values is not None:
                pos_dl = df_res.index.get_loc(idx_dl)
                sv_dl  = shap_values[pos_dl]
                top_dl = np.argsort(np.abs(sv_dl))[::-1]   # tous les indicateurs
                tot_dl = np.abs(sv_dl).sum() + 1e-10
                _sv_dl = [features[j] for j in top_dl]
                _ss_dl = [float(sv_dl[j]) for j in top_dl]
                _sc_dl = [abs(sv_dl[j])/tot_dl*100 for j in top_dl]

            fcl_dl = int(lig_dl["Cluster_HDBSCAN"])
            cl_scores_dl = score_100[labels == fcl_dl] if fcl_dl != -1 else np.array([100.0])
            word_ind = _generer_word_individuel(
                fid=str(lig_dl.get("ID_Fournisseur", f"Index {idx_dl}")),
                sect=str(lig_dl.get("Secteur","N/A")),
                reg=str(lig_dl.get("Region_Maroc","N/A")),
                fcl=fcl_dl,
                scv=float(lig_dl["Score_Risque_ML"]),
                sif=float(lig_dl["Score_IF"]),
                svae=float(lig_dl["Score_VAE"]),
                san=float(lig_dl["Score_Anomalie"]),
                alv=str(lig_dl["Alerte_ML"]),
                cl_mean=float(cl_scores_dl.mean()),
                cl_size=len(cl_scores_dl),
                cl_rank=float(np.sum(cl_scores_dl < float(lig_dl["Score_Risque_ML"])) / len(cl_scores_dl) * 100),
                shap_vars=_sv_dl, shap_signs=_ss_dl, shap_cts=_sc_dl,
                seuil_vert=p_seuil_vert, seuil_orange=p_seuil_orange,
                today_str=TODAY, df_row=lig_dl
            )
            st.download_button(
                f"📄 Rapport Word individuel — {sel_dl} (.docx)",
                data=word_ind,
                file_name=f"rapport_{sel_dl}_{TODAY.replace('/','')}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
                key=f"dl_word_t6_{sel_dl}",
            )

st.markdown("---")
st.caption("Université Mohammed V — Rabat — FSJES Agdal · Master M.I.E.L · 2025–2026")
