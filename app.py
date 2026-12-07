"""Frontend Streamlit minimal : factures -> Excel."""

import base64
import io
import json
import os
from pathlib import Path

import streamlit as st
from groq import Groq
from openpyxl import Workbook

ROOT = Path(__file__).resolve().parent
PROMPT = (ROOT / "prompts_system" / "note_de_frais.txt").read_text(encoding="utf-8")
MIME = {".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".png": "image/png", ".webp": "image/webp"}
FIELDS = ["nom commerce", "adresse", "montant_total_ht", "montant_total_ttc"]


def get_key(name, default=None):
    try:
        return st.secrets[name]
    except Exception:
        return os.getenv(name, default)


def to_images(name, data):
    suffix = Path(name).suffix.lower()
    if suffix == ".pdf":
        import fitz  # PyMuPDF, chargé seulement si besoin

        with fitz.open(stream=data, filetype="pdf") as doc:
            return [("image/png", base64.b64encode(p.get_pixmap(matrix=fitz.Matrix(1.5, 1.5)).tobytes("png")).decode()) for p in doc]
    return [(MIME[suffix], base64.b64encode(data).decode())]


def extract(name, data, api_key, model):
    content = [{"type": "text", "text": PROMPT}]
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

api_key = get_key("GROQ_KEY")
model = get_key("GROQ_MODEL", "qwen/qwen3.8-27b")
if not api_key:
    st.error("Ajoutez GROQ_KEY dans Settings → Secrets de Streamlit Cloud.")
    st.stop()

files = st.file_uploader("Factures", type=["pdf", "jpg", "jpeg", "png", "webp"], accept_multiple_files=True)

if files and st.button("Analyser"):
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
