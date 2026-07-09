# Gestion de Stock - Application de Magasin

Application de bureau pour la gestion de stock, la facturation et le suivi des ventes d'un magasin. Développée en Python avec une interface graphique moderne basée sur **ttkbootstrap**.

## Fonctionnalités

- **Authentification** — Connexion sécurisée avec rôles admin/utilisateur (mots de passe hashés SHA-256)
- **Gestion des produits** — Ajout, modification, suppression, recherche et filtrage par catégorie
- **Gestion de stock** — Suivi des entrées/sorties avec historique des mouvements
- **Facturation** — Création et impression de factures (HTML, Word, PDF)
- **Rapports de ventes** — Rapports détaillés par période, export en TXT/HTML/CSV
- **Tableau de bord** — Indicateurs clés, alertes de stock bas, graphiques de ventes
- **Importation en masse** — Import de produits depuis un fichier `.docx`

## Prérequis

- Python 3.9 ou supérieur
- pip (gestionnaire de paquets Python)

## Installation

```bash
# Cloner le dépôt
git clone https://github.com/rochrmt/gestion-de-stock.git
cd gestion-de-stock

# Créer un environnement virtuel (recommandé)
python -m venv .venv

# Activer l'environnement virtuel
# Windows :
.venv\Scripts\activate
# Linux/macOS :
source .venv/bin/activate

# Installer les dépendances
pip install -r requirements.txt
```

## Lancement

```bash
python main.py
```

La base de données est créée automatiquement au premier lancement.

### Identifiants par défaut

| Utilisateur | Mot de passe | Rôle  |
|-------------|-------------|-------|
| `admin`     | `admin`     | Admin |
| `user`      | `user`      | User  |

> **Important** : Changez les identifiants par défaut après la première connexion.

## Structure du projet

```
├── main.py                 # Application principale (interface graphique)
├── database.py             # Couche d'accès aux données (SQLite)
├── invoice_printer.py      # Génération et impression de factures PDF
├── fix_print_server.py     # Serveur web local pour l'impression HTML
├── import_products.py      # Import de produits depuis fichier Word
├── tkcalendar.py           # Widget calendrier personnalisé
├── creer_base_complete.py  # Script de création de la base avec données de test
├── logo/                   # Logo et ressources visuelles
├── requirements.txt        # Dépendances Python
├── ADMIN_GUIDE.md          # Guide d'utilisation administrateur
└── README.md               # Ce fichier
```

## Technologies

- **Python 3** — Langage principal
- **ttkbootstrap** — Interface graphique moderne (thème Superhero)
- **SQLite** — Base de données embarquée
- **matplotlib** — Graphiques et visualisations
- **python-docx** — Génération de factures Word et import de données
- **ReportLab** — Génération de factures PDF
- **Pillow** — Traitement d'images

## Licence

Ce projet est à usage personnel et éducatif.
