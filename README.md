# Tikenter — extraction de factures vers Excel

Petite interface de bureau en Python : glissez-déposez plusieurs factures (ou choisissez-les), lancez leur extraction, puis exportez les résultats dans un classeur Excel.

Formats acceptés : PDF, JPG, JPEG, PNG et WEBP. Les factures sont analysées avec l'API Groq ; configurez `GROQ_KEY` dans le fichier `.env` avant de lancer l'application. Vous pouvez définir `GROQ_MODEL` dans ce même fichier pour choisir le modèle vision.

## Installation et lancement

```powershell
pip install -r requirements.txt
python note_de_frais.py
```

Le glisser-déposer de la version bureau dépend de `tkinterdnd2` (à installer séparément : `pip install tkinterdnd2`, non inclus dans `requirements.txt` car inutile sur Streamlit Cloud). Le bouton « Ajouter des factures » reste disponible si cette extension ne peut pas être chargée. Les PDF sont rendus en images avec PyMuPDF avant analyse.

## Version web (Streamlit)

`app.py` propose la même fonctionnalité dans le navigateur : téléversement de plusieurs factures, analyse, correction des valeurs dans le tableau, puis téléchargement du fichier Excel.

```powershell
streamlit run app.py
```

En local, la clé est lue dans `.streamlit/secrets.toml` ou dans la variable d'environnement `GROQ_KEY`.

### Déploiement sur Streamlit Cloud

1. Poussez le dépôt sur GitHub.
2. Sur [share.streamlit.io](https://share.streamlit.io), créez une application avec `app.py` comme point d'entrée.
3. Dans *Settings → Secrets*, ajoutez :

   ```toml
   GROQ_KEY = "votre_cle_groq"
   # GROQ_MODEL = "qwen/qwen3.8-27b"  # optionnel
   ```
