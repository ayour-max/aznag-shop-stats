# AZNAG SHOP — Statistiques

Application Streamlit pour lire un fichier Excel de commandes, calculer les ventes et exporter un rapport.

## Lancer localement
```bash
pip install -r requirements.txt
streamlit run app.py
```

## Publier gratuitement
1. Créez un dépôt GitHub et ajoutez `app.py` et `requirements.txt`.
2. Ouvrez https://share.streamlit.io et connectez GitHub.
3. Choisissez le dépôt, le fichier `app.py`, puis déployez.
4. Ouvrez le lien de l'application sur iPhone dans Safari.
5. Safari → Partager → Ajouter à l'écran d'accueil.

Note : vérifiez la colonne du prix et la colonne quantité avant d'interpréter le total. Si le prix de la feuille est déjà le total de la commande, choisissez « كل سطر = طلب واحد » pour éviter de multiplier par la quantité.
