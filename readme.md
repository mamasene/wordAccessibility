# Word Accessibility — Add-on NVDA

Améliore l'accessibilité de Microsoft Word avec le lecteur d'écran NVDA.

## Fonctionnalités

- Annonce automatique des boîtes de dialogue (Rechercher/Remplacer, confirmations)
- Commande de relecture du dernier message de dialogue (NVDA+Shift+R)
- Script de débogage pour inspecter l'élément courant (NVDA+Shift+F12)

## Structure du projet

```
Winword_add-on/
├── addon/
│   ├── appModules/
│   │   ├── __init__.py          Marqueur de package Python
│   │   └── winword.py           Module d'application Word
│   ├── doc/
│   │   └── fr/
│   │       └── readme.md        Documentation utilisateur (FR)
│   └── locale/
│       └── fr/
│           └── LC_MESSAGES/
│               └── nvda.po      Traductions françaises
├── site_scons/                  Outils SCons (du template officiel nvaccess)
├── buildVars.py                 Métadonnées de l'add-on
├── manifest.ini.tpl             Template du manifeste
├── manifest-translated.ini.tpl  Template pour locales traduites
├── sconstruct                   Build SCons
├── build_simple.ps1             Build PowerShell (alternative)
├── style.css                    CSS pour la documentation HTML
└── .gitignore
```

## Build

### Méthode 1 : SCons (recommandée)

Prérequis : Python 3.10+ et `scons` (`pip install scons markdown`)

```bash
scons
```

Produit : `wordAccessibility-0.2.0.nvda-addon`

### Méthode 2 : PowerShell (alternative)

```powershell
.\build_simple.ps1
```

## Installation

1. NVDA > Outils > Gérer les modules complémentaires
2. Installer... > sélectionner le fichier `.nvda-addon`
3. Redémarrer NVDA

## Développement rapide

1. Activer le « Developer Scratchpad » dans NVDA (Paramètres > Avancé)
2. Copier `addon/appModules/winword.py` dans `%APPDATA%\nvda\scratchpad\appModules\`
3. Recharger avec `NVDA+Ctrl+F3`

## Compatibilité

- NVDA >= 2023.1 (testé jusqu'à 2025.3)
- Microsoft Word (toutes versions modernes)

## Auteur

Mama Sene
