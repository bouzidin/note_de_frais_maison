# Tikenter — extraction de factures vers Excel

Petite interface de bureau en Python : glissez-déposez plusieurs factures (ou choisissez-les), lancez leur extraction, puis exportez les résultats dans un classeur Excel.

Formats acceptés : PDF, JPG, JPEG, PNG et WEBP. Les factures sont analysées avec l'API Groq ; configurez `GROQ_KEY` dans le fichier `.env` avant de lancer l'application. Vous pouvez définir `GROQ_MODEL` dans ce même fichier pour choisir le modèle vision.

## Installation et lancement

```powershell
pip install -r requirements.txt
python note_de_frais.py
```

Le glisser-déposer dépend de `tkinterdnd2`. Le bouton « Ajouter des factures » reste disponible si cette extension ne peut pas être chargée. Les PDF sont rendus en images avec PyMuPDF avant analyse.
