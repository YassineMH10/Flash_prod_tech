# Flash Prod Pipeline - Streamlit

## Lancer en local

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Déploiement GitHub + Streamlit Community Cloud

1. Crée un dépôt GitHub.
2. Ajoute `app.py`, `requirements.txt` et `README.md`.
3. Push sur GitHub.
4. Va sur Streamlit Community Cloud.
5. Connecte ton dépôt.
6. Main file path: `app.py`.
7. Deploy.

## Remarque

La logique métier du pipeline a été conservée.
Les adaptations portent uniquement sur les composants spécifiques à Google Colab :
- `!pip install`
- `files.upload()`
- `files.download()`
- `display(HTML(...))`
