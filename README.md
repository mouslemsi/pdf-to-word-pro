# PDF → Word Pro

Application Streamlit gratuite de conversion PDF vers Word.

## Fonctionnalités
- Conversion d'un PDF vers un fichier `.docx`.
- Conversion de plusieurs PDF vers une archive `.zip`.
- Détection heuristique des PDF scannés.
- OCR avec Tesseract en français et/ou anglais.
- Mode PDF classique, OCR forcé ou détection automatique.
- Traitement temporaire des fichiers.

## Déploiement gratuit sur Streamlit Community Cloud

1. Crée un dépôt GitHub et ajoute tous les fichiers de ce dossier.
2. Va sur https://share.streamlit.io/ et connecte ton compte GitHub.
3. Choisis le dépôt, la branche et `app_pro.py` comme fichier principal.
4. Lance le déploiement.

Streamlit Cloud installera les dépendances Python depuis `requirements.txt` et les paquets système depuis `packages.txt`.

## Limites à connaître
- Le mode `pdf2docx` reconstruit la mise en page : le résultat peut différer de l'original, notamment sur les PDF complexes.
- L'OCR extrait le texte et crée un document Word éditable, mais ne reproduit pas fidèlement les colonnes, tableaux ou positions exactes d'un scan.
- Les documents mixtes (certaines pages scannées et d'autres numériques) sont détectés au niveau du fichier : en mode automatique, un document reconnu comme scanné est envoyé entièrement à l'OCR.
- Le traitement dépend des ressources et limites d'exécution de Streamlit Community Cloud. Les fichiers très volumineux ou les PDF contenant beaucoup de pages peuvent dépasser les ressources disponibles.
- Pour des documents confidentiels, privilégie un hébergement privé que tu contrôles.

## Lancer en local

```bash
python -m venv .venv
# Windows : .venv\Scripts\activate
# macOS/Linux : source .venv/bin/activate
pip install -r requirements.txt
streamlit run app_pro.py
```

Tesseract doit également être installé sur ta machine et accessible dans le PATH.
