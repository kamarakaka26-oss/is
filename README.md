# Mémoire — Matériaux Composites

Génération automatique d'un mémoire de fin d'études Word (.docx) sur les matériaux composites, **avec 49 figures intégrées en images réelles**.

## 📄 Le mémoire

Le fichier final est : **`Memoire_Materiaux_Composites.docx`**

- ~50 pages, structure complète : page de garde, dédicace, remerciements, résumé/abstract, sommaire, liste des figures, introduction, 4 chapitres, conclusion, bibliographie.
- 49 figures intégrées directement dans le document (PNG dans `assets/`).
- Tables, en-tête, pied de page, numérotation, styles cohérents.

## 🛠️ Architecture du projet

| Fichier | Rôle |
|---|---|
| `lib_png.py` | Encodeur PNG pur Python (zlib + struct), avec une police bitmap 7×9 et une API de dessin (rect, line, circle, text, gradient...). |
| `lib_docx.py` | Constructeur de fichier `.docx` (OOXML) en pur Python via `zipfile` + chaînes XML. Supporte paragraphes, runs, tableaux, images, en-tête/pied, styles, numérotation. |
| `figures.py` | Génère les 49 PNGs dans `assets/` : ~22 schémas techniques + ~27 cartes-placeholders pour photos. |
| `build_memoire.py` | Construit le mémoire complet et écrit `Memoire_Materiaux_Composites.docx`. |
| `assets/` | 49 images PNG (générées). |

## ▶️ Régénérer le document

Aucune dépendance externe — uniquement la **bibliothèque standard Python 3** :

```bash
python3 figures.py        # (re)génère les 49 PNGs dans assets/
python3 build_memoire.py  # construit Memoire_Materiaux_Composites.docx
```

## 🖼️ Remplacer une figure par une vraie photo

Les figures décoratives (photos de produits, machines...) sont actuellement des **placeholders stylisés**. Pour les remplacer :

1. Place une image PNG dans `assets/` avec le **même nom de fichier** (par ex. `assets/fig_IV_02.png` pour le M80 Stiletto).
2. Relance `python3 build_memoire.py`.

L'image sera automatiquement insérée à la bonne place avec sa légende.

## 🎨 Personnalisation

La palette de couleurs est centralisée en haut de `build_memoire.py` (NAVY, STEEL, GOLD, etc.). Modifier ces constantes change l'apparence de l'ensemble du document.

---

*Document généré sur Kiro — pure Python stdlib, aucune dépendance.*
