# Analyse de la Premier League 2023–2024

Ce projet prépare et organise les statistiques de la saison 2023–2024 de la Premier League afin de faciliter leur consultation et leur analyse dans Excel ou Power BI.

## Objectifs

- Nettoyer les fichiers CSV contenus dans l’archive de données.
- Regrouper les statistiques de tirs et de buts des joueurs et des équipes.
- Structurer les statistiques, résultats et classements dans des classeurs Excel faciles à explorer.
- Fournir une base préparée pour l’analyse et la visualisation des performances.

## Fichiers du projet

- `EPL 23-24 project/prepare_epl_data.py` : script Python de préparation des données.
- `EPL 23-24 project/Manager.xlsx` : table de référence des clubs, managers, capitaines et stades.
- `archive.zip` : archive d’entrée contenant les fichiers CSV de la saison. Elle doit se trouver dans le dossier parent du projet, à côté de `EPL-23-24-project-main`.
- `EPL 23-24 project/outputs/` : dossier de sortie créé ou mis à jour par le script.

## Prérequis

- Windows et Python 3.11 ou une version plus récente.
- Aucune bibliothèque Python externe n’est nécessaire : le script utilise uniquement les modules fournis avec Python.
- Le fichier `archive.zip` et le classeur `Manager.xlsx` doivent être présents aux emplacements indiqués dans la commande ci-dessous.

Vérifier que Python est disponible :

```powershell
python --version
```

Si la commande `python` n’est pas reconnue, utiliser le chemin complet de `python.exe` dans la commande d’exécution.

## Installation et exécution

1. Placer `archive.zip` dans le dossier parent de `EPL-23-24-project-main` (par exemple le dossier `Bureau`).
2. Ouvrir PowerShell à la racine de `EPL-23-24-project-main`.
3. Exécuter le script. Exemple avec la version de Python utilisée dans l’environnement Windows du projet :

```powershell
& "C:\Users\aloui\AppData\Local\Python\pythoncore-3.14-64\python.exe" ".\EPL 23-24 project\prepare_epl_data.py" --archive "..\archive.zip" --reference-manager ".\EPL 23-24 project\Manager.xlsx" --output-dir ".\EPL 23-24 project\outputs"
```

On peut remplacer le chemin complet de Python par `python` si Python est ajouté au `PATH` :

```powershell
python ".\EPL 23-24 project\prepare_epl_data.py" --archive "..\archive.zip" --reference-manager ".\EPL 23-24 project\Manager.xlsx" --output-dir ".\EPL 23-24 project\outputs"
```

## Résultats générés

- `Shots.xlsx` : onglets `Player Shots` et `Team Shots`.
- `Manager.xlsx` : copie nettoyée de la table de référence des managers.
- `EPL stats.xlsx` : statistiques CSV organisées en onglets, avec des récapitulatifs tels que le classement, les matchs par journée, les équipes et les tirs/buts.

Le script indique à la fin le nombre de CSV lus, les classeurs créés et le nombre de lignes ou d’onglets produits.

## Étapes de nettoyage

Le script nettoie les en-têtes et les espaces superflus, convertit les cellules numériques et les valeurs vrai/faux, ignore les lignes entièrement vides et supprime les doublons exacts. Les valeurs manquantes restent vides ; elles ne sont pas remplacées par des estimations.

Les métriques de tirs de joueurs disponibles dans l’archive sont principalement exprimées par 90 minutes. Le script conserve ces mesures telles qu’elles sont fournies et ne les transforme pas en totaux de tirs estimés.

## Limites et provenance

L’archive ZIP ne contient pas les informations sur les managers : le classeur `Manager.xlsx` est donc lu depuis le projet de référence et nettoyé lors de l’export. Le projet dépend aussi de la présence des deux sources d’entrée : l’archive ZIP et ce classeur de référence.
