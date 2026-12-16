# Sauvegarder le projet sur GitHub

Le dossier est prêt : le fichier `.gitignore` exclut les empreintes de pages (`4-collecte/etat/`, recréées à chaque collecte) et les fichiers système. Aucun mot de passe ni clé n'est présent dans le projet.

## Une seule fois

1. **Créer un compte** gratuit sur https://github.com, si ce n'est pas déjà fait.
2. **Installer Git** sur l'ordinateur, par exemple avec :

   ```powershell
   winget install --id Git.Git -e
   ```

   Puis fermer et rouvrir PowerShell.
3. **Indiquer son nom** (il apparaît sur chaque enregistrement) :

   ```powershell
   git config --global user.name "Votre nom"
   git config --global user.email "adresse-du-compte-github"
   ```

4. **Créer le dépôt local et le premier enregistrement (commit)**, depuis le dossier du projet :

   ```powershell
   git init -b main
   git add .
   git commit -m "Observatoire tarifaire : données, tableau de bord, collecte automatique"
   ```

5. **Créer un dépôt vide sur GitHub** : bouton « New repository », nom `observatoire-tarifaire`, visibilité **Private** conseillée (les sources et la méthode d'un régulateur), sans README ni .gitignore.
6. **Relier et envoyer** (remplacer `VOTRE-COMPTE`) :

   ```powershell
   git remote add origin https://github.com/VOTRE-COMPTE/observatoire-tarifaire.git
   git push -u origin main
   ```

   Une fenêtre de connexion GitHub s'ouvre au premier envoi : c'est vous qui vous connectez.

## Ensuite, à chaque fin de phase

```powershell
git add .
git commit -m "Ce qui a changé"
git push
```
