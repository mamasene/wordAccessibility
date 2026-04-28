# Word Accessibility — Documentation

Add-on NVDA pour Microsoft Word — Version 0.2.0 — Auteur : Mama Sene

## Description

Cet add-on améliore l'accessibilité de Microsoft Word avec NVDA :

- **Annonce automatique des dialogues** : quand une boîte de dialogue
  apparaît (par exemple après Rechercher/Remplacer), son contenu
  textuel est annoncé automatiquement.
- **Commande de relecture** : si vous n'avez pas bien entendu le
  message, vous pouvez le relire à tout moment.

## Raccourcis clavier

| Raccourci | Action |
|---|---|
| NVDA+Shift+R | Relire le dernier message de dialogue |
| NVDA+Shift+F12 | Inspecter l'élément courant (mode débogage) |

## Comment ça fonctionne

1. Ouvrez la boîte de dialogue Rechercher/Remplacer (Ctrl+H)
2. Effectuez un remplacement (bouton « Remplacer tout »)
3. Le message de confirmation (ex: « Word a effectué 3 remplacements »)
   est annoncé automatiquement
4. Le focus reste normalement sur le bouton OK
5. Pressez NVDA+Shift+R pour relire le message si besoin

## Compatibilité

- NVDA minimum : 2023.1
- Dernière version testée : 2025.3
- Microsoft Word : toutes versions modernes

## Licence

GPL v2
