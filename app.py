"""Frontend Streamlit : extraction de factures vers Excel (déployable sur Streamlit Cloud)."""

import base64
import io
import json
import os
from pathlib import Path

import pandas as pd
import streamlit as st
from dotenv import load_dotenv
from groq import Groq
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

try:
    import fitz  # PyMuPDF, pour les factures PDF
except ImportError:
    fitz = None


ROOT = Path(__file__).resolve().parent
PROMPT_FILE = ROOT / "prompts_system" / "note_de_frais.txt"
SUPPORTED_TYPES = ["pdf", "jpg", "jpeg", "png", "webp"]
IMAGE_MIME = {".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".png": "image/png", ".webp": "image/webp"}
FIELDS = ["nom commerce", "adresse", "montant_total_ht", "montant_total_ttc"]
COLUMNS = {
    "file": "Fichier",
    "nom commerce": "Commerce",
    "adresse": "Adresse",
    "montant_total_ht": "Total HT",
    "montant_total_ttc": "Total TTC",
    "status": "État",
}
DONE = "Terminé"


# --------------------------------------------------------------------------- #
# Configuration
# --------------------------------------------------------------------------- #
def get_secret(name: str, default: str | None = None) -> str | None:
    """Lit un secret depuis st.secrets (Streamlit Cloud), sinon depuis .env / l'environnement."""
    try:
        if name in st.secrets:
            return str(st.secrets[name])
    except Exception:  # Aucun fichier secrets.toml en local.
        pass
    load_dotenv(ROOT / ".env")
    return os.getenv(name, default)


# --------------------------------------------------------------------------- #
# Extraction
# --------------------------------------------------------------------------- #
def file_to_images(name: str, data: bytes) -> list[tuple[str, str]]:
    """Retourne les pages d'une facture sous forme de (type MIME, base64)."""
    suffix = Path(name).suffix.lower()
    if suffix == ".pdf":
        if fitz is None:
            raise RuntimeError("Installez PyMuPDF pour traiter les fichiers PDF.")
        pages = []
        with fitz.open(stream=data, filetype="pdf") as document:
            for page in document:
                pixmap = page.get_pixmap(matrix=fitz.Matrix(1.5, 1.5), alpha=False)
                pages.append(("image/png", base64.b64encode(pixmap.tobytes("png")).decode("ascii")))
        return pages
    if suffix not in IMAGE_MIME:
        raise ValueError(f"Format non pris en charge : {suffix}")
    return [(IMAGE_MIME[suffix], base64.b64encode(data).decode("ascii"))]


@st.cache_data(show_spinner=False)
def extract_invoice(name: str, data: bytes, api_key: str, model: str) -> dict[str, str]:
    """Envoie la facture au modèle vision Groq et retourne les champs extraits."""
    prompt = PROMPT_FILE.read_text(encoding="utf-8")
    content = [{"type": "text", "text": prompt}]
    for mime, encoded in file_to_images(name, data):
        content.append({"type": "image_url", "image_url": {"url": f"data:{mime};base64,{encoded}"}})

    client = Groq(api_key=api_key)
    response = client.chat.completions.create(
        messages=[{"role": "user", "content": content}],
        model=model,
        response_format={"type": "json_object"},
        temperature=0,
    )
    result = json.loads(response.choices[0].message.content)
    return {field: str(result.get(field, "")) for field in FIELDS}


# --------------------------------------------------------------------------- #
# Export Excel
# --------------------------------------------------------------------------- #
def build_excel(table: pd.DataFrame) -> bytes:
    """Construit le classeur Excel (même mise en forme que l'application de bureau)."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Factures"
    sheet.append(["Fichier", "Nom commerce", "Adresse", "Montant total HT", "Montant total TTC"])
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="263D60")
    for _, row in table.iterrows():
        sheet.append([
            row[COLUMNS["file"]],
            row[COLUMNS["nom commerce"]],
            row[COLUMNS["adresse"]],
            row[COLUMNS["montant_total_ht"]],
            row[COLUMNS["montant_total_ttc"]],
        ])
    for column, width in {"A": 30, "B": 28, "C": 42, "D": 20, "E": 20}.items():
        sheet.column_dimensions[column].width = width
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    buffer = io.BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


# --------------------------------------------------------------------------- #
# Interface
# --------------------------------------------------------------------------- #
def file_key(uploaded) -> str:
    return f"{uploaded.name}::{uploaded.size}"


def main():
    st.set_page_config(page_title="Tikenter — Factures vers Excel", page_icon="🧾", layout="wide")
    st.title("🧾 Factures → Excel")
    st.caption("Ajoutez plusieurs reçus ou factures, extrayez les montants, puis exportez le tableau.")

    api_key = get_secret("GROQ_KEY")
    model = get_secret("GROQ_MODEL", "qwen/qwen3.8-27b")
    if not api_key:
        st.error(
            "La clé **GROQ_KEY** est introuvable. Sur Streamlit Cloud, ajoutez-la dans "
            "*Settings → Secrets* (`GROQ_KEY = \"...\"`). En local, renseignez-la dans le fichier `.env`."
        )
        st.stop()

    results: dict[str, dict] = st.session_state.setdefault("results", {})
    st.session_state.setdefault("uploader_id", 0)

    uploads = st.file_uploader(
        "Déposez vos factures ici (PDF, JPG, JPEG, PNG ou WEBP)",
        type=SUPPORTED_TYPES,
        accept_multiple_files=True,
        key=f"uploader_{st.session_state['uploader_id']}",
    )
    uploads = uploads or []

    col_analyse, col_reset, _ = st.columns([1, 1, 4])
    pending = [f for f in uploads if results.get(file_key(f), {}).get("status") != DONE]
    analyse = col_analyse.button(
        "Analyser les factures", type="primary", disabled=not pending, use_container_width=True
    )
    if col_reset.button("Réinitialiser", use_container_width=True):
        st.session_state["results"] = {}
        st.session_state["uploader_id"] += 1
        st.session_state.pop("editor", None)
        st.rerun()

    if analyse:
        progress = st.progress(0.0, text="Démarrage de l'analyse…")
        with st.status(f"Analyse de {len(pending)} facture(s)…", expanded=True) as status:
            errors = 0
            for index, uploaded in enumerate(pending, start=1):
                progress.progress((index - 1) / len(pending), text=f"Analyse {index}/{len(pending)} : {uploaded.name}")
                try:
                    data = extract_invoice(uploaded.name, uploaded.getvalue(), api_key, model)
                    results[file_key(uploaded)] = {"file": uploaded.name, **data, "status": DONE}
                    st.write(f"✅ {uploaded.name}")
                except Exception as exc:
                    errors += 1
                    results[file_key(uploaded)] = {
                        "file": uploaded.name, **{f: "" for f in FIELDS}, "status": f"Erreur : {str(exc)[:120]}"
                    }
                    st.write(f"❌ {uploaded.name} — {exc}")
            progress.progress(1.0, text="Analyse terminée.")
            status.update(
                label=f"Analyse terminée : {len(pending) - errors} réussie(s), {errors} erreur(s).",
                state="error" if errors and errors == len(pending) else "complete",
                expanded=bool(errors),
            )
        st.session_state.pop("editor", None)

    if not uploads:
        st.info("Aucune facture ajoutée pour le moment.")
        return

    rows = []
    for uploaded in uploads:
        row = results.get(file_key(uploaded)) or {
            "file": uploaded.name, **{f: "" for f in FIELDS}, "status": "À analyser"
        }
        rows.append({COLUMNS[k]: row[k] for k in COLUMNS})
    table = pd.DataFrame(rows, columns=list(COLUMNS.values()))

    st.subheader("Résultats")
    st.caption("Vous pouvez corriger les valeurs extraites directement dans le tableau avant l'export.")
    edited = st.data_editor(
        table,
        key="editor",
        hide_index=True,
        use_container_width=True,
        disabled=[COLUMNS["file"], COLUMNS["status"]],
        column_config={COLUMNS["adresse"]: st.column_config.TextColumn(width="large")},
    )

    done = edited[edited[COLUMNS["status"]] == DONE]
    st.download_button(
        f"📥 Exporter vers Excel ({len(done)} facture(s))",
        data=build_excel(done) if len(done) else b"",
        file_name="factures.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        disabled=done.empty,
        type="primary",
    )

    with st.expander("Aperçu des factures"):
        cols = st.columns(3)
        for index, uploaded in enumerate(uploads):
            with cols[index % 3]:
                if Path(uploaded.name).suffix.lower() == ".pdf":
                    st.markdown(f"📄 **{uploaded.name}** (PDF)")
                else:
                    st.image(uploaded, caption=uploaded.name, use_container_width=True)


if __name__ == "__main__":
    main()
