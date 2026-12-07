"""Frontend Streamlit : factures -> Excel."""

import base64
import io
import json
import os
from pathlib import Path

import streamlit as st

ROOT = Path(__file__).resolve().parent
PROMPT_FILE = ROOT / "prompts_system" / "note_de_frais.txt"
MIME = {".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".png": "image/png", ".webp": "image/webp"}
FIELDS = ["nom commerce", "adresse", "montant_total_ht", "montant_total_ttc"]


def get_setting(name, default=None):
    try:
        value = st.secrets.get(name)
        if value:
            return str(value)
    except Exception:
        pass
    return os.getenv(name, default)


def to_images(name, data):
    suffix = Path(name).suffix.lower()
    if suffix == ".pdf":
        import fitz  # PyMuPDF

        with fitz.open(stream=data, filetype="pdf") as doc:
            return [
                ("image/png", base64.b64encode(page.get_pixmap(matrix=fitz.Matrix(1.5, 1.5)).tobytes("png")).decode())
                for page in doc
            ]
    return [(MIME[suffix], base64.b64encode(data).decode())]


def extract(name, data, api_key, model):
    from groq import Groq

    content = [{"type": "text", "text": PROMPT_FILE.read_text(encoding="utf-8")}]
    for mime, b64 in to_images(name, data):
        content.append({"type": "image_url", "image_url": {"url": f"data:{mime};base64,{b64}"}})
    response = Groq(api_key=api_key).chat.completions.create(
        messages=[{"role": "user", "content": content}],
        model=model,
        response_format={"type": "json_object"},
        temperature=0,
    )
    result = json.loads(response.choices[0].message.content)
    return {"fichier": name, **{f: str(result.get(f, "")) for f in FIELDS}}


def to_excel(rows):
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.title = "Factures"
    ws.append(["Fichier", "Nom commerce", "Adresse", "Montant total HT", "Montant total TTC"])
    for row in rows:
        ws.append([row["fichier"], *(row[f] for f in FIELDS)])
    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


st.title("Factures → Excel")

api_key = get_setting("GROQ_KEY")
model = get_setting("GROQ_MODEL", "qwen/qwen3.8-27b")
if not api_key:
    st.warning("Clé GROQ_KEY absente : ajoutez-la dans Settings → Secrets de Streamlit Cloud.")

files = st.file_uploader("Factures", type=["pdf", "jpg", "jpeg", "png", "webp"], accept_multiple_files=True)

if st.button("Analyser", disabled=not (files and api_key)):
    rows = []
    for f in files:
        with st.spinner(f"Analyse de {f.name}…"):
            try:
                rows.append(extract(f.name, f.getvalue(), api_key, model))
            except Exception as exc:
                st.error(f"{f.name} : {exc}")
    st.session_state["rows"] = rows

rows = st.session_state.get("rows", [])
if rows:
    st.dataframe(rows)
    st.download_button("Télécharger l'Excel", to_excel(rows), file_name="factures.xlsx")
