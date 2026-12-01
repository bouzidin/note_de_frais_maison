"""Interface de traitement de plusieurs factures et export Excel."""

import base64
import json
import os
import threading
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from dotenv import load_dotenv
from groq import Groq
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except ImportError:  # L'application reste utilisable avec « Ajouter des factures ».
    DND_FILES = None
    TkinterDnD = None

try:
    import fitz  # PyMuPDF, pour les factures PDF
except ImportError:
    fitz = None


ROOT = Path(__file__).resolve().parent
SUPPORTED_IMAGES = {".jpg", ".jpeg", ".png", ".webp"}
SUPPORTED_FILES = SUPPORTED_IMAGES | {".pdf"}
PROMPT_FILE = ROOT / "prompts_system" / "note_de_frais.txt"


def _image_data(path: Path) -> list[tuple[str, str]]:
    """Retourne les pages d'une facture sous forme de type MIME et base64."""
    if path.suffix.lower() == ".pdf":
        if fitz is None:
            raise RuntimeError("Installez PyMuPDF pour traiter les fichiers PDF.")
        pages = []
        with fitz.open(path) as document:
            for page in document:
                pixmap = page.get_pixmap(matrix=fitz.Matrix(1.5, 1.5), alpha=False)
                pages.append(("image/png", base64.b64encode(pixmap.tobytes("png")).decode("ascii")))
        return pages

    mime = {".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".png": "image/png", ".webp": "image/webp"}[path.suffix.lower()]
    return [(mime, base64.b64encode(path.read_bytes()).decode("ascii"))]


def extract_information_from_invoice(path: Path) -> dict[str, str]:
    load_dotenv(ROOT / ".env")
    api_key = os.getenv("GROQ_KEY")
    if not api_key:
        raise RuntimeError("La clé GROQ_KEY est absente du fichier .env.")

    prompt = PROMPT_FILE.read_text(encoding="utf-8")
    content = [{"type": "text", "text": prompt}]
    for mime, encoded in _image_data(path):
        content.append({"type": "image_url", "image_url": {"url": f"data:{mime};base64,{encoded}"}})

    client = Groq(api_key=api_key)
    response = client.chat.completions.create(
        messages=[{"role": "user", "content": content}],
        model=os.getenv("GROQ_MODEL", "qwen/qwen3.8-27b"),
        response_format={"type": "json_object"},
        temperature=0,
    )
    data = json.loads(response.choices[0].message.content)
    return {
        "nom commerce": str(data.get("nom commerce", "")),
        "adresse": str(data.get("adresse", "")),
        "montant_total_ht": str(data.get("montant_total_ht", "")),
        "montant_total_ttc": str(data.get("montant_total_ttc", "")),
    }


class InvoiceApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Tikenter — Factures vers Excel")
        self.root.geometry("940x620")
        self.root.minsize(760, 500)
        self.rows: dict[str, dict] = {}
        self._build_ui()

    def _build_ui(self):
        self.root.configure(bg="#f4f6fa")
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Treeview", rowheight=32, font=("Segoe UI", 9), background="white", fieldbackground="white")
        style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"), background="#e8edf5")
        style.configure("Accent.TButton", font=("Segoe UI", 10, "bold"), padding=(14, 9))

        main = tk.Frame(self.root, bg="#f4f6fa", padx=26, pady=22)
        main.pack(fill="both", expand=True)
        tk.Label(main, text="Factures → Excel", bg="#f4f6fa", fg="#17243a", font=("Segoe UI", 22, "bold")).pack(anchor="w")
        tk.Label(main, text="Ajoutez plusieurs reçus ou factures, extrayez les montants, puis exportez le tableau.", bg="#f4f6fa", fg="#5b6575", font=("Segoe UI", 10)).pack(anchor="w", pady=(4, 16))

        self.drop = tk.Frame(main, bg="white", highlightbackground="#a9b9d1", highlightthickness=1, height=112)
        self.drop.pack(fill="x", pady=(0, 15))
        self.drop.pack_propagate(False)
        tk.Label(self.drop, text="Déposez vos factures ici", bg="white", fg="#263d60", font=("Segoe UI", 13, "bold")).pack(pady=(22, 3))
        tk.Label(self.drop, text="PDF, JPG, JPEG, PNG ou WEBP", bg="white", fg="#788397", font=("Segoe UI", 9)).pack()
        if TkinterDnD is not None:
            self.drop.drop_target_register(DND_FILES)
            self.drop.dnd_bind("<<Drop>>", self._on_drop)

        toolbar = tk.Frame(main, bg="#f4f6fa")
        toolbar.pack(fill="x", pady=(0, 10))
        ttk.Button(toolbar, text="＋ Ajouter des factures", command=self.add_files).pack(side="left")
        self.process_button = ttk.Button(toolbar, text="Analyser les factures", style="Accent.TButton", command=self.process_all)
        self.process_button.pack(side="left", padx=8)
        self.export_button = ttk.Button(toolbar, text="Exporter vers Excel", command=self.export_excel, state="disabled")
        self.export_button.pack(side="right")

        columns = ("file", "merchant", "address", "ht", "ttc", "status")
        self.table = ttk.Treeview(main, columns=columns, show="headings", selectmode="extended")
        for key, title, width in [("file", "Fichier", 190), ("merchant", "Commerce", 145), ("address", "Adresse", 205), ("ht", "Total HT", 85), ("ttc", "Total TTC", 90), ("status", "État", 100)]:
            self.table.heading(key, text=title)
            self.table.column(key, width=width, anchor="w" if key in ("file", "merchant", "address", "status") else "center")
        self.table.pack(fill="both", expand=True)
        self.table.bind("<Delete>", self.remove_selected)

        footer = tk.Frame(main, bg="#f4f6fa")
        footer.pack(fill="x", pady=(10, 0))
        ttk.Button(footer, text="Retirer la sélection", command=self.remove_selected).pack(side="left")
        self.status = tk.StringVar(value="Prêt. La clé GROQ_KEY doit être configurée dans .env.")
        tk.Label(footer, textvariable=self.status, bg="#f4f6fa", fg="#697589", font=("Segoe UI", 9)).pack(side="right")
        if TkinterDnD is None:
            self.status.set("Glisser-déposer indisponible : installez tkinterdnd2, ou utilisez Ajouter des factures.")

    def _on_drop(self, event):
        try:
            paths = self.root.tk.splitlist(event.data)
        except tk.TclError:
            paths = [event.data.strip("{}").strip()]
        self._add_paths(paths)

    def add_files(self):
        paths = filedialog.askopenfilenames(title="Choisir des factures", filetypes=[("Factures", "*.pdf *.jpg *.jpeg *.png *.webp"), ("Tous les fichiers", "*.*")])
        self._add_paths(paths)

    def _add_paths(self, paths):
        added = 0
        for raw in paths:
            path = Path(raw)
            if not path.is_file() or path.suffix.lower() not in SUPPORTED_FILES:
                continue
            key = str(path.resolve())
            if key in self.rows:
                continue
            values = {"path": path, "data": None, "status": "À analyser"}
            self.rows[key] = values
            self.table.insert("", "end", iid=key, values=(path.name, "", "", "", "", values["status"]))
            added += 1
        self.status.set(f"{added} fichier(s) ajouté(s). {len(self.rows)} au total.")

    def process_all(self):
        pending = [(key, row["path"]) for key, row in self.rows.items() if row["data"] is None and row["status"] != "Erreur"]
        if not pending:
            self.status.set("Aucune facture à analyser.")
            return
        self.process_button.configure(state="disabled")
        self.status.set(f"Analyse de {len(pending)} facture(s)…")
        threading.Thread(target=self._process_worker, args=(pending,), daemon=True).start()

    def _process_worker(self, pending):
        for index, (key, path) in enumerate(pending, start=1):
            self.root.after(0, self._set_status, f"Analyse {index}/{len(pending)} : {path.name}")
            try:
                data = extract_information_from_invoice(path)
                self.root.after(0, self._update_row, key, data, "Terminé")
            except Exception as exc:
                self.root.after(0, self._update_row, key, None, f"Erreur : {str(exc)[:65]}")
        self.root.after(0, self._finish_processing)

    def _set_status(self, text):
        self.status.set(text)

    def _update_row(self, key, data, state):
        if key not in self.rows:
            return
        self.rows[key]["data"] = data
        self.rows[key]["status"] = state
        invoice = data or {}
        self.table.item(key, values=(self.rows[key]["path"].name, invoice.get("nom commerce", ""), invoice.get("adresse", ""), invoice.get("montant_total_ht", ""), invoice.get("montant_total_ttc", ""), state))

    def _finish_processing(self):
        self.process_button.configure(state="normal")
        done = sum(row["data"] is not None for row in self.rows.values())
        self.export_button.configure(state="normal" if done else "disabled")
        self.status.set(f"Analyse terminée : {done} facture(s) prête(s) à exporter.")

    def export_excel(self):
        processed = [(row["path"], row["data"]) for row in self.rows.values() if row["data"] is not None]
        if not processed:
            messagebox.showinfo("Export Excel", "Analysez au moins une facture avant l'export.")
            return
        destination = filedialog.asksaveasfilename(title="Enregistrer le fichier Excel", defaultextension=".xlsx", initialfile="factures.xlsx", filetypes=[("Fichier Excel", "*.xlsx")])
        if not destination:
            return
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Factures"
        headers = ["Fichier", "Nom commerce", "Adresse", "Montant total HT", "Montant total TTC"]
        sheet.append(headers)
        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="263D60")
        for path, data in processed:
            sheet.append([path.name, data.get("nom commerce", ""), data.get("adresse", ""), data.get("montant_total_ht", ""), data.get("montant_total_ttc", "")])
        for column, width in {"A": 30, "B": 28, "C": 42, "D": 20, "E": 20}.items():
            sheet.column_dimensions[column].width = width
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        try:
            workbook.save(destination)
        except OSError as exc:
            messagebox.showerror("Export impossible", str(exc))
            return
        self.status.set(f"Fichier Excel créé : {destination}")
        messagebox.showinfo("Export terminé", f"{len(processed)} facture(s) exportée(s) dans :\n{destination}")

    def remove_selected(self, _event=None):
        for key in self.table.selection():
            self.table.delete(key)
            self.rows.pop(key, None)
        self.export_button.configure(state="normal" if any(row["data"] for row in self.rows.values()) else "disabled")
        self.status.set(f"{len(self.rows)} facture(s) dans la liste.")


def main():
    root = TkinterDnD.Tk() if TkinterDnD is not None else tk.Tk()
    InvoiceApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
