"""
utils.py
---------
Fonctions de calcul pour le dashboard de réduction du downtime.
Toutes les fonctions prennent un DataFrame pandas "standardisé" avec au minimum
les colonnes : Date, Machine, Cause, Duree_min
(la colonne Responsable est optionnelle)

Ce module est volontairement séparé de app.py pour que la logique de calcul
soit testable indépendamment de l'interface Streamlit.
"""

import pandas as pd
import numpy as np

REQUIRED_COLUMNS = ["Date", "Machine", "Cause", "Duree_min"]

# Mots-clés utilisés pour deviner automatiquement la colonne "Famille" (catégorie
# de machine : Cutting Machine, Kit Seal, Outils, Press...) dans un export RadGrid
# ou tout autre export de pannes. Chaque nouvel export peut avoir des noms de
# colonnes légèrement différents, donc on garde une liste large de candidats.
FAMILY_COLUMN_CANDIDATES = [
    "sub description", "famille", "family", "categorie", "catégorie",
    "category", "plant group", "type de machine", "asset type",
]


def auto_detect_family_column(columns):
    """Devine la colonne 'Famille' (catégorie de machine) dans une liste de colonnes,
    en cherchant les mots-clés les plus probables. Retourne None si rien ne correspond."""
    for candidate in FAMILY_COLUMN_CANDIDATES:
        for col in columns:
            if candidate in str(col).lower():
                return col
    return None


def _detect_header_row(raw: pd.DataFrame, max_scan: int = 10) -> int:
    """
    Cherche, dans les premières lignes du fichier brut, celle qui ressemble le plus
    à une ligne d'en-tête (plusieurs cellules remplies, contenant des mots-clés
    typiques d'un export de pannes comme 'date', 'duration'/'durée', 'asset', etc.).
    """
    keywords = ["date", "duration", "durée", "duree", "asset", "machine", "cause", "description"]
    for i in range(min(max_scan, len(raw))):
        row = raw.iloc[i]
        non_empty = row.notna().sum()
        row_text = " ".join(str(v).lower() for v in row if pd.notna(v))
        if non_empty >= 3 and any(k in row_text for k in keywords):
            return i
    return 0


def load_data(file) -> pd.DataFrame:
    """
    Charge un fichier Excel (.xlsx/.xls) ou CSV et retourne un DataFrame brut.

    Robuste aux différents exports RadGrid : certains fichiers ont l'en-tête
    directement en ligne 1, d'autres ont une ou plusieurs lignes de titre/logo
    au-dessus. Cette fonction détecte automatiquement la vraie ligne d'en-tête
    au lieu de supposer qu'elle est toujours en première position.
    """
    name = getattr(file, "name", str(file))

    if name.lower().endswith(".csv"):
        raw = pd.read_csv(file, header=None)
    elif name.lower().endswith(".xls"):
        raw = pd.read_excel(file, header=None, engine="xlrd")
    else:
        raw = pd.read_excel(file, header=None)

    header_row_idx = _detect_header_row(raw)

    df = raw.iloc[header_row_idx + 1:].copy()
    df.columns = raw.iloc[header_row_idx]

    # Retire les colonnes sans nom (souvent des colonnes vides en bout de fichier)
    df = df.loc[:, df.columns.notna()]
    df.columns = [str(c).strip() for c in df.columns]
    df = df.dropna(how="all").reset_index(drop=True)
    return df


def standardize_columns(df: pd.DataFrame, mapping: dict) -> pd.DataFrame:
    """
    Renomme les colonnes du fichier utilisateur vers le schéma standard
    attendu par les fonctions de calcul, à partir d'un mapping choisi
    dans l'interface (ex: {"Date panne": "Date", "Équipement": "Machine", ...}).
    """
    df = df.rename(columns=mapping)
    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError(
            f"Colonnes manquantes après mapping : {missing}. "
            f"Merci de vérifier la correspondance des colonnes."
        )
    return df


def clean_data(df: pd.DataFrame) -> pd.DataFrame:
    """Nettoie les types (dates, durées numériques) et retire les lignes invalides."""
    df = df.copy()
    df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
    df["Duree_min"] = pd.to_numeric(df["Duree_min"], errors="coerce")
    df["Machine"] = df["Machine"].astype(str).str.strip()
    df["Cause"] = df["Cause"].astype(str).str.strip()

    # La colonne "Famille" (catégorie de machine) est optionnelle : on la nettoie
    # seulement si elle a été mappée, sans jamais l'exiger.
    if "Famille" in df.columns:
        df["Famille"] = df["Famille"].astype(str).str.strip()

    n_before = len(df)
    df = df.dropna(subset=["Date", "Duree_min"])
    df = df[df["Duree_min"] >= 0]
    n_after = len(df)

    df.attrs["lignes_supprimees"] = n_before - n_after
    return df


def compute_pareto(df: pd.DataFrame, group_col: str = "Cause") -> pd.DataFrame:
    """Pareto niveau 1 : classement des causes (ou machines) par durée totale cumulée."""
    grouped = df.groupby(group_col)["Duree_min"].sum().sort_values(ascending=False)
    pct = (grouped / grouped.sum()) * 100
    cumul = pct.cumsum()
    result = pd.DataFrame({
        "Duree_totale_min": grouped,
        "Pourcentage_%": pct.round(1),
        "Cumul_%": cumul.round(1),
    })
    result.index.name = group_col
    return result.reset_index()


def compute_pareto_level2(df: pd.DataFrame, top_value: str, level1_col: str = "Cause",
                           level2_col: str = "Machine") -> pd.DataFrame:
    """Pareto niveau 2 : détail par machine (ou autre dimension) pour UNE cause donnée."""
    subset = df[df[level1_col] == top_value]
    if subset.empty:
        return pd.DataFrame(columns=[level2_col, "Duree_totale_min", "Pourcentage_%", "Cumul_%"])
    return compute_pareto(subset, group_col=level2_col)


def compute_paynter(df: pd.DataFrame, group_col: str = "Cause") -> pd.DataFrame:
    """Tableau Paynter : durée totale par cause et par semaine ISO."""
    df = df.copy()
    df["Semaine"] = df["Date"].dt.isocalendar().year.astype(str) + "-S" + \
        df["Date"].dt.isocalendar().week.astype(str).str.zfill(2)
    paynter = df.pivot_table(
        index=group_col, columns="Semaine", values="Duree_min",
        aggfunc="sum", fill_value=0
    )
    # Trie les semaines chronologiquement
    paynter = paynter[sorted(paynter.columns)]
    return paynter


def compute_alerts(df: pd.DataFrame, threshold_min: float, group_col: str = "Machine") -> pd.DataFrame:
    """Retourne les machines (ou causes) dont le cumul de downtime dépasse le seuil."""
    totals = df.groupby(group_col)["Duree_min"].sum().sort_values(ascending=False)
    alerts = totals[totals > threshold_min]
    return alerts.reset_index().rename(columns={"Duree_min": "Duree_totale_min"})


def predict_next_week(paynter: pd.DataFrame, row_name: str) -> dict:
    """
    Prédiction simple de la durée de panne de la semaine suivante pour une cause donnée,
    par régression linéaire sur l'historique des semaines. Si moins de 3 points de
    données, retombe sur une moyenne mobile simple.
    """
    if row_name not in paynter.index:
        return {"prediction": None, "methode": "aucune donnée"}

    y = paynter.loc[row_name].values.astype(float)
    n = len(y)

    if n < 3:
        pred = float(np.mean(y)) if n > 0 else 0.0
        return {"prediction": round(pred, 1), "methode": "moyenne simple (peu de données)"}

    X = np.arange(n).reshape(-1, 1)
    try:
        from sklearn.linear_model import LinearRegression
        model = LinearRegression().fit(X, y)
        pred = model.predict([[n]])[0]
        pred = max(0.0, float(pred))  # une durée ne peut pas être négative
        return {"prediction": round(pred, 1), "methode": "régression linéaire"}
    except ImportError:
        # Fallback si scikit-learn n'est pas installé : moyenne mobile sur les 4 dernières semaines
        pred = float(np.mean(y[-4:]))
        return {"prediction": round(pred, 1), "methode": "moyenne mobile (scikit-learn indisponible)"}


def generate_text_summary(df: pd.DataFrame, pareto1: pd.DataFrame, group_col: str = "Cause") -> str:
    """
    Génère un court résumé en français, directement réutilisable dans un rapport
    ou une présentation, à partir des résultats calculés.
    """
    if df.empty or pareto1.empty:
        return "Pas assez de données pour générer un résumé."

    nb_events = len(df)
    total_h = round(df["Duree_min"].sum() / 60, 1)
    top_row = pareto1.iloc[0]
    top_name = top_row[group_col]
    top_pct = top_row["Pourcentage_%"]
    top_2_cumul = pareto1.iloc[min(1, len(pareto1) - 1)]["Cumul_%"]

    nb_causes_80 = (pareto1["Cumul_%"] <= 80).sum() + 1
    nb_causes_80 = min(nb_causes_80, len(pareto1))

    resume = (
        f"Sur la période analysée, {nb_events} événements de panne ont été enregistrés, "
        f"représentant un total de {total_h} heures d'arrêt. "
        f"La cause principale est « {top_name} », responsable à elle seule de {top_pct}% "
        f"du downtime total. "
        f"Conformément à la règle de Pareto (80/20), {nb_causes_80} cause(s) sur {len(pareto1)} "
        f"expliquent déjà {top_2_cumul}% du problème. "
        f"Il est donc recommandé de concentrer les actions correctives en priorité sur « {top_name} » "
        f"avant de traiter les causes secondaires."
    )
    return resume


def build_action_plan_template(pareto1: pd.DataFrame, group_col: str = "Cause", top_n: int = 5) -> pd.DataFrame:
    """
    Génère un plan d'action pré-rempli avec les causes prioritaires (issues du Pareto),
    dans le même format que le tableau "Action Plan" utilisé en interne chez Aptiv
    (Primary Reason Code / Secondary Reason Code + Root Cause / Corrective Action / Effect).
    Les colonnes à remplir manuellement par l'équipe maintenance sont laissées vides.
    """
    if pareto1.empty:
        return pd.DataFrame()

    top = pareto1.head(top_n).copy()
    plan = pd.DataFrame({
        "Priorité": range(1, len(top) + 1),
        "Primary Reason Code": top[group_col],
        "Root Cause Effect (%)": top["Pourcentage_%"],
        "Secondary Reason Code / Root Cause (à compléter)": "",
        "Permanent Corrective Action (à compléter)": "",
        "Responsable (à compléter)": "",
        "Date échéance (à compléter)": "",
        "Statut (à compléter)": "À traiter",
    })
    return plan


def format_excel_sheet(worksheet, n_cols, header_color="1F4E78"):
    """
    Applique une mise en forme professionnelle à une feuille Excel :
    en-tête coloré et en gras, texte blanc, colonnes ajustées à la largeur du contenu,
    première ligne figée. Rend le fichier exporté directement présentable en réunion.
    """
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    header_fill = PatternFill(start_color=header_color, end_color=header_color, fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    for col_idx in range(1, n_cols + 1):
        cell = worksheet.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # Ajuste automatiquement la largeur des colonnes selon leur contenu
    for col_idx in range(1, n_cols + 1):
        letter = get_column_letter(col_idx)
        max_len = 10
        for row in worksheet.iter_rows(min_col=col_idx, max_col=col_idx):
            for cell in row:
                if cell.value is not None:
                    max_len = max(max_len, len(str(cell.value)))
        worksheet.column_dimensions[letter].width = min(max_len + 3, 45)

    worksheet.freeze_panes = "A2"


def summary_kpis(df: pd.DataFrame) -> dict:
    """Indicateurs clés affichés en haut du dashboard."""
    return {
        "nb_evenements": len(df),
        "duree_totale_min": round(df["Duree_min"].sum(), 1),
        "duree_totale_h": round(df["Duree_min"].sum() / 60, 1),
        "machine_top": df.groupby("Machine")["Duree_min"].sum().idxmax() if not df.empty else "N/A",
        "cause_top": df.groupby("Cause")["Duree_min"].sum().idxmax() if not df.empty else "N/A",
        "periode_debut": df["Date"].min(),
        "periode_fin": df["Date"].max(),
    }
