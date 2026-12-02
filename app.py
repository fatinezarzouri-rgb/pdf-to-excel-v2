import os
import re
import tempfile
from io import BytesIO

import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

try:
    import camelot.io as camelot
    CAMELOT_ERROR = None
except Exception as exc:  # ghostscript / opencv manquants
    camelot = None
    CAMELOT_ERROR = str(exc)

MAX_HEADER_ROWS = 3
HEADER_FILL = PatternFill("solid", fgColor="8EAADB")
THIN = Side(style="thin", color="000000")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
EXCEL_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

st.set_page_config(page_title="PDF vers Excel", page_icon="📄", layout="wide")
st.title("📄 PDF vers Excel")
st.sidebar.caption("Version : regroupement par en-tête")  # témoin : doit apparaître si la version à jour tourne


# --------------------------------------------------------------------------- #
# Nettoyage et détection d'en-têtes
# --------------------------------------------------------------------------- #
# Caractères mal décodés par la couche texte de ce type de PDF (police sans encodage Unicode).
# Relevés sur les fichiers Labotest : KÈnitra -> Kénitra, GrËs -> Grès, altÈrÈ -> altéré, etc.
MOJIBAKE = {
    "È": "é", "Ë": "è", "Í": "ê", "‡": "à", "‚": "â",
    "Ø": "é", "Ł": "è",  # forme Excel de È et Ë
}


def fix_text(s):
    # Majuscule en début de mot : Ègalement -> Également, Èchantillon -> Échantillon
    s = re.sub(r"(?<![A-Za-zÀ-ÿ])[ÈØ](?=[a-zà-ÿ])", "É", s)
    s = "".join(MOJIBAKE.get(ch, ch) for ch in s)
    # Le « â » de « grisâtre » est parfois perdu à l'extraction
    s = re.sub(r"\bgristre\b", "grisâtre", s)
    return re.sub(r"\bbruntre\b", "brunâtre", s)


def clean_text(value):
    if value is None:
        return ""
    text = re.sub(r"\s+", " ", str(value).replace("\n", " ")).strip()
    return fix_text(text)


def clean_dataframe(df):
    cleaned = df.copy()
    # `DataFrame.map` remplace `applymap` à partir de pandas 2.1
    mapper = cleaned.map if hasattr(cleaned, "map") else cleaned.applymap
    return mapper(clean_text)


def normalize_text(value):
    value = clean_text(value).lower()
    value = re.sub(r"[^a-z0-9à-ÿ()_,.'/%\-]+", "", value)
    return value.strip()


def is_header(row):
    filled = [clean_text(x) for x in row if clean_text(x)]
    if len(filled) < 2:
        return False
    text_count = sum(bool(re.search(r"[A-Za-zÀ-ÿ]", x)) for x in filled)
    number_count = sum(bool(re.search(r"\d", x)) for x in filled)
    return text_count >= 2 and text_count >= number_count


def make_unique_columns(columns):
    seen = {}
    result = []
    for col in columns:
        col = clean_text(col) or "Colonne"
        if col not in seen:
            seen[col] = 0
            result.append(col)
        else:
            seen[col] += 1
            result.append(f"{col}_{seen[col]}")
    return result


def build_headers_from_rows(header_rows):
    max_cols = max(len(row) for row in header_rows)
    headers = []
    for col in range(max_cols):
        parts = []
        for row in header_rows:
            value = clean_text(row[col]) if col < len(row) else ""
            if value and value not in parts:
                parts.append(value)
        headers.append(" ".join(parts).strip() or f"Colonne_{col + 1}")
    return make_unique_columns(headers)


# --------------------------------------------------------------------------- #
# Extraction Camelot
# --------------------------------------------------------------------------- #
def extract_tables(pdf_path, use_stream_fallback=False):
    """Essaie d'abord 'lattice' (tableaux à traits), puis 'stream' si demandé."""
    flavors = ["lattice"] + (["stream"] if use_stream_fallback else [])
    for flavor in flavors:
        tables = camelot.read_pdf(pdf_path, pages="all", flavor=flavor, strip_text="\n")
        result = []
        for table in tables:
            df = clean_dataframe(table.df)
            # Un tableau d'une seule ligne est une bannière de page (Labotest, maître d'ouvrage...)
            if df.empty or df.shape[0] < 2:
                continue
            result.append({
                "df": df,
                "page": int(table.parsing_report.get("page", 0)),
            })
        if result:
            return result
    return []


def has_content(df):
    return not df.empty and any(
        clean_text(x) for row in df.values.tolist() for x in row
    )


def split_header_and_data(df):
    rows = df.values.tolist()
    header_rows = []
    for i in range(min(MAX_HEADER_ROWS, len(rows))):
        if is_header(rows[i]):
            header_rows.append(rows[i])
        else:
            break
    if not header_rows:
        return None, df.reset_index(drop=True), []
    headers = build_headers_from_rows(header_rows)
    data = df.iloc[len(header_rows):].reset_index(drop=True)
    return tuple(headers), data, header_rows


def merge_tables(raw_tables):
    """Regroupe les tableaux de même largeur et de même en-tête (suites de pages)."""
    groups = {}
    current = None  # dernier tableau avec en-tête, parcouru page par page

    for item in raw_tables:
        df = item["df"]
        header, data, header_rows = split_header_and_data(df)
        col_count = df.shape[1]

        # Un morceau qui ne contient que l'en-tête n'est pas un tableau : on l'ignore.
        if not has_content(data):
            continue

        if header is not None:
            header_key = tuple(normalize_text(x) for x in header)
            # Même en-tête (et même nombre de colonnes) = même feuille, où qu'il se trouve
            signature = f"{col_count}_" + "|".join(header_key)
            key = signature
            current = (key, signature, header_key, header, header_rows)
        elif current is not None:
            # Pas d'en-tête en haut de page : c'est la suite du dernier tableau de la page précédente
            key, _, header_key, header, header_rows = current
        else:
            # Premier morceau du PDF sans en-tête : en-tête générique
            header_key = tuple(f"col_{i}" for i in range(col_count))
            header = tuple(f"Colonne_{i + 1}" for i in range(col_count))
            header_rows = []
            signature = f"{col_count}_" + "|".join(header_key)
            key = signature
            current = (key, signature, header_key, header, header_rows)

        if key not in groups:
            groups[key] = {
                "header_key": header_key,
                "display_header": header,
                "header_rows": header_rows,
                "data": data,
                "pages": [item["page"]],
            }
        else:
            groups[key]["data"] = pd.concat([groups[key]["data"], data], ignore_index=True)
            groups[key]["pages"].append(item["page"])

    return list(groups.values())


def remove_repeated_headers(df, header_key):
    """Supprime les lignes qui répètent l'en-tête (en haut de chaque page)."""
    if header_key is None or df.empty:
        return df
    header_list = list(header_key)
    mask = df.apply(
        lambda row: [normalize_text(x) for x in row.tolist()] == header_list, axis=1
    )
    return df[~mask.astype(bool)]


def build_final_dataframe(table):
    df = remove_repeated_headers(table["data"].copy(), table["header_key"])
    headers = list(table["display_header"])
    if len(headers) == df.shape[1]:
        df.columns = make_unique_columns(headers)
    else:
        df.columns = make_unique_columns(
            [f"Colonne_{i}" for i in range(1, df.shape[1] + 1)]
        )
    return df.reset_index(drop=True)


# --------------------------------------------------------------------------- #
# Mise en forme Excel
# --------------------------------------------------------------------------- #
def can_merge(ws, r1, c1, r2, c2):
    """Évite les plages qui se chevauchent (Excel signalerait le fichier comme corrompu)."""
    return not any(
        rng.min_row <= r2 and rng.max_row >= r1 and rng.min_col <= c2 and rng.max_col >= c1
        for rng in ws.merged_cells.ranges
    )


def safe_merge(ws, r1, c1, r2, c2):
    if (r2 > r1 or c2 > c1) and can_merge(ws, r1, c1, r2, c2):
        ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)


def merge_header_cells(ws, header_row_count):
    """Fusionne horizontalement puis verticalement les cellules d'en-tête."""
    if header_row_count < 1:
        return
    max_col = ws.max_column

    for row in range(1, header_row_count + 1):
        start = None
        for col in range(1, max_col + 1):
            if ws.cell(row=row, column=col).value not in (None, ""):
                if start is not None:
                    safe_merge(ws, row, start, row, col - 1)
                start = col
        if start is not None:
            safe_merge(ws, row, start, row, max_col)

    for col in range(1, max_col + 1):
        top_value = ws.cell(row=1, column=col).value
        if top_value not in (None, "") and all(
            ws.cell(row=r, column=col).value in (None, "")
            for r in range(2, header_row_count + 1)
        ):
            safe_merge(ws, 1, col, header_row_count, col)


def merge_data_runs(ws, start_row):
    """Fusionne verticalement les cellules vides situées sous une valeur (comme dans le PDF)."""
    max_row, max_col = ws.max_row, ws.max_column
    for col in range(1, max_col + 1):
        start = None
        for row in range(start_row, max_row + 1):
            if ws.cell(row=row, column=col).value not in (None, ""):
                if start is not None:
                    safe_merge(ws, start, col, row - 1, col)
                start = row
        if start is not None:
            safe_merge(ws, start, col, max_row, col)


def style_sheet(ws, header_row_count):
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
        for cell in row:
            cell.border = BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            if cell.row <= header_row_count:
                cell.font = Font(bold=True)
                cell.fill = HEADER_FILL

    for col in range(1, ws.max_column + 1):
        letter = get_column_letter(col)
        longest = max(
            (len(str(c.value)) for c in ws[letter] if c.value not in (None, "")),
            default=0,
        )
        ws.column_dimensions[letter].width = min(max(longest + 2, 12), 40)


def header_rows_for(table):
    """Seuls les en-têtes réellement détectés sont écrits ; pas de ligne d'en-tête inventée."""
    return [list(r) for r in table["header_rows"]]


def to_tsv(header_rows, final_df):
    """Texte copiable (séparateur tabulation) : en-tête détecté + données, sans valeurs inventées."""
    rows = [list(r) for r in header_rows] + final_df.values.tolist()
    return pd.DataFrame(rows).to_csv(sep="\t", header=False, index=False)


def write_sheet(writer, sheet_name, table, final_df):
    header_rows = header_rows_for(table)
    n = len(header_rows)

    # Les données commencent après les lignes d'en-tête : rien n'est écrasé.
    final_df.to_excel(writer, sheet_name=sheet_name, index=False, header=False, startrow=n)
    ws = writer.sheets[sheet_name]

    for r, row in enumerate(header_rows, start=1):
        for c, value in enumerate(row, start=1):
            ws.cell(row=r, column=c).value = value

    merge_header_cells(ws, n)
    merge_data_runs(ws, n + 1)
    style_sheet(ws, n)


# --------------------------------------------------------------------------- #
# Pipeline complet
# --------------------------------------------------------------------------- #
def build_workbook(pdf_bytes, use_stream_fallback=False):
    with tempfile.TemporaryDirectory() as tmp_dir:
        pdf_path = os.path.join(tmp_dir, "source.pdf")
        with open(pdf_path, "wb") as fh:
            fh.write(pdf_bytes)
        raw_tables = extract_tables(pdf_path, use_stream_fallback)

    merged = merge_tables(raw_tables)
    if not merged:
        return {"excel": None, "sheets": []}

    output = BytesIO()
    sheets = []
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for i, table in enumerate(merged, start=1):
            final_df = build_final_dataframe(table)
            sheet_name = f"Tableau_{i}"[:31]
            write_sheet(writer, sheet_name, table, final_df)
            tsv = to_tsv(header_rows_for(table), final_df)
            sheets.append((sheet_name, final_df, sorted(set(table["pages"])), tsv))

    return {"excel": output.getvalue(), "sheets": sheets}


# --------------------------------------------------------------------------- #
# Interface
# --------------------------------------------------------------------------- #
if camelot is None:
    st.error(f"Camelot n'est pas disponible : {CAMELOT_ERROR}")
    st.info("Vérifiez packages.txt (ghostscript, libgl1) et requirements.txt (camelot-py).")
    st.stop()

uploaded_file = st.file_uploader("Importer un PDF", type=["pdf"])
use_stream = False  # mode « stream » désactivé : seule la lecture par traits est utilisée

if uploaded_file is not None and st.button("Extraire les tableaux", type="primary"):
    try:
        with st.spinner("Extraction des tableaux..."):
            result = build_workbook(uploaded_file.getvalue(), use_stream)
        st.session_state["result"] = result
        st.session_state["result_name"] = uploaded_file.name
    except Exception as exc:
        st.session_state.pop("result", None)
        st.error(f"Échec de l'extraction : {exc}")
        if "ghostscript" in str(exc).lower():
            st.info("Ghostscript semble absent : vérifiez packages.txt.")

result = st.session_state.get("result")
if uploaded_file is not None and result and st.session_state.get("result_name") == uploaded_file.name:
    if not result["sheets"]:
        st.error("Aucun tableau détecté.")
    else:
        for _, final_df, _, _ in result["sheets"]:
            st.dataframe(final_df.astype(str))

        base_name = os.path.splitext(uploaded_file.name)[0]
        st.download_button(
            label="📥 Télécharger l'Excel",
            data=result["excel"],
            file_name=f"{base_name}_tableaux.xlsx",
            mime=EXCEL_MIME,
        )
