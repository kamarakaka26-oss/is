"""
Generates the full thesis Memoire_Materiaux_Composites.docx
using only Python stdlib (no external dependencies).

Embeds all 49 figures from assets/ as real images.
"""
import os
import sys

from lib_docx import (
    Document, run, run_break, run_pagenum, run_tab,
    paragraph, table, table_row, cell, image_run,
    in_to_twips, EMU_PER_INCH, TWIPS_PER_INCH,
)

HERE = os.path.dirname(os.path.abspath(__file__))
ASSETS = os.path.join(HERE, "assets")
OUTPUT = os.path.join(HERE, "Memoire_Materiaux_Composites.docx")

# ─── COLOR PALETTE (must match the figures) ──────────────────────────────────
NAVY = "1B3A6B"
STEEL = "2E6DA4"
SILVER = "D6E4F0"
ACCENT = "E8F4FD"
CREAM = "F8FBFF"
GOLD = "C8960C"
BLACK = "1A1A1A"
GRAY = "555555"
LGRAY = "888888"
WHITE = "FFFFFF"
RED = "C0392B"
GREEN = "27AE60"
ORANGE = "E67E22"


# ─── HELPERS FOR PARAGRAPH STYLES ────────────────────────────────────────────


def heading1(text):
    return paragraph(
        run(text, font="Arial", size=32, bold=True, color=NAVY),
        heading=1,
        spacing_before=480, spacing_after=200,
        indent_left=200,
        shading=ACCENT,
        border={"bottom": {"color": STEEL, "sz": 8, "space": 6}},
    )


def heading2(text):
    return paragraph(
        run("◆  ", font="Arial", size=26, color=GOLD)
        + run(text, font="Arial", size=26, bold=True, color=NAVY),
        heading=2,
        spacing_before=320, spacing_after=160, indent_left=160,
    )


def heading3(text):
    return paragraph(
        run("▸ ", font="Arial", size=24, color=STEEL)
        + run(text, font="Arial", size=24, bold=True, color=STEEL),
        heading=3,
        spacing_before=240, spacing_after=120, indent_left=360,
    )


def body(text, **kw):
    return paragraph(
        run(text, font="Arial", size=22, color=BLACK, **kw),
        alignment="both",
        spacing_before=100, spacing_after=100, spacing_line=320,
        indent_left=360,
    )


def body_bold(prefix, rest):
    return paragraph(
        run(prefix, font="Arial", size=22, bold=True, color=NAVY)
        + run(rest, font="Arial", size=22, color=BLACK),
        alignment="both",
        spacing_before=100, spacing_after=100, spacing_line=320,
        indent_left=360,
    )


def bullet(text):
    return paragraph(
        run(text, font="Arial", size=22, color=BLACK),
        numbering_id=1, numbering_level=0,
        spacing_before=80, spacing_after=80,
    )


def numbered(text):
    return paragraph(
        run(text, font="Arial", size=22, color=BLACK),
        numbering_id=2, numbering_level=0,
        spacing_before=80, spacing_after=80,
    )


def page_break():
    return paragraph(
        '<w:r><w:br w:type="page"/></w:r>',
    )


def spacer(n=1):
    return paragraph(
        run("", font="Arial", size=22),
        spacing_before=80 * n, spacing_after=80 * n,
    )


def info_box(text):
    """A blue-bordered info box with light-blue background."""
    cell_xml = cell(
        [paragraph(
            run(text, font="Arial", size=22, color=BLACK),
            alignment="both",
        )],
        width=9026,
        shading=ACCENT,
        borders={
            "top": {"color": STEEL, "sz": 6},
            "bottom": {"color": STEEL, "sz": 6},
            "left": {"color": NAVY, "sz": 18},
            "right": {"color": "FFFFFF", "sz": 0, "val": "nil"},
        },
        margins={"top": 140, "bottom": 140, "left": 200, "right": 140},
    )
    return table([table_row([cell_xml])], widths=[9026])


def figure_caption(text):
    return paragraph(
        run("» ", font="Arial", size=20, color=GOLD, bold=True)
        + run(text, font="Arial", size=20, italic=True, color=GRAY),
        alignment="center",
        spacing_before=60, spacing_after=200,
    )


def chapter_title_pages(num, title, subtitle):
    """Big chapter title block - 3 stacked rows on a navy background."""
    return [
        spacer(2),
        paragraph(
            run(f"CHAPITRE {num}", font="Arial", size=20, color=GOLD,
                bold=True, allcaps=True),
            alignment="center",
            shading=NAVY,
            border={
                "top": {"color": GOLD, "sz": 12, "space": 1},
                "left": {"color": GOLD, "sz": 12, "space": 1},
                "right": {"color": GOLD, "sz": 12, "space": 1},
            },
            spacing_before=0, spacing_after=0,
        ),
        paragraph(
            run(title.upper(), font="Arial", size=34, color=WHITE, bold=True),
            alignment="center",
            shading=NAVY,
            border={
                "left": {"color": GOLD, "sz": 12, "space": 1},
                "right": {"color": GOLD, "sz": 12, "space": 1},
            },
            spacing_before=0, spacing_after=0,
        ),
        paragraph(
            run(subtitle, font="Arial", size=22, color=SILVER, italic=True),
            alignment="center",
            shading=NAVY,
            border={
                "bottom": {"color": GOLD, "sz": 12, "space": 1},
                "left": {"color": GOLD, "sz": 12, "space": 1},
                "right": {"color": GOLD, "sz": 12, "space": 1},
            },
            spacing_before=0, spacing_after=0,
        ),
        spacer(2),
    ]


# ─── HEADER & FOOTER ─────────────────────────────────────────────────────────


def make_header():
    return paragraph(
        run("Memoire de Licence  -  Materiaux Composites",
            font="Arial", size=18, color=GRAY)
        + run_tab()
        + run("Universite M. Boudiaf - M'Sila  |  2023/2024",
              font="Arial", size=18, color=LGRAY),
        border={"bottom": {"color": NAVY, "sz": 6, "space": 1}},
        tab_stops=[{"pos": 9000}],
        spacing_before=0, spacing_after=120,
    )


def make_footer():
    return paragraph(
        run("Departement de Genie Mecanique  -  Filiere : Construction Mecanique",
            font="Arial", size=18, color=LGRAY)
        + run_tab()
        + run("Page ", font="Arial", size=18, color=GRAY)
        + run_pagenum(),
        border={"top": {"color": STEEL, "sz": 4, "space": 1}},
        tab_stops=[{"pos": 9000}],
        spacing_before=120, spacing_after=0,
    )


# ─── COVER PAGE ──────────────────────────────────────────────────────────────


def build_cover():
    out = []
    # Top institution bar
    out.append(paragraph(
        run("REPUBLIQUE ALGERIENNE DEMOCRATIQUE ET POPULAIRE",
            font="Arial", size=22, bold=True, color=GOLD, allcaps=True),
        alignment="center",
        shading=NAVY,
        border={"top": {"color": GOLD, "sz": 8, "space": 1}},
        spacing_before=0, spacing_after=0,
    ))
    out.append(paragraph(
        run("Ministere de l'Enseignement Superieur et de la Recherche Scientifique",
            font="Arial", size=20, color=SILVER),
        alignment="center", shading=NAVY,
        spacing_before=0, spacing_after=0,
    ))
    out.append(paragraph(
        run("UNIVERSITE MOHAMED BOUDIAF - M'SILA",
            font="Arial", size=24, bold=True, color=WHITE),
        alignment="center", shading=NAVY,
        spacing_before=0, spacing_after=0,
    ))
    out.append(paragraph(
        run("Faculte de Technologie  |  Departement de Genie Mecanique",
            font="Arial", size=20, color=SILVER),
        alignment="center", shading=NAVY,
        border={"bottom": {"color": GOLD, "sz": 8, "space": 1}},
        spacing_before=0, spacing_after=0,
    ))
    out.append(spacer(2))

    # Logo placeholder
    out.append(paragraph(
        run("[ LOGO UNIVERSITE ]", font="Arial", size=24,
            color=LGRAY, italic=True),
        alignment="center", spacing_before=0, spacing_after=200,
    ))
    out.append(spacer(1))

    # Main title box (table 1×1 with thick gold border on steel background)
    title_cell = cell(
        [
            paragraph(
                run("MEMOIRE DE FIN D'ETUDES", font="Arial", size=28,
                    bold=True, color=GOLD, allcaps=True),
                alignment="center",
                spacing_before=0, spacing_after=80,
            ),
            paragraph(
                run("en vue de l'obtention du Diplome de Licence Academique",
                    font="Arial", size=20, color=SILVER, italic=True),
                alignment="center",
                spacing_before=0, spacing_after=160,
            ),
            paragraph(
                run("ETUDE APPROFONDIE DES MATERIAUX COMPOSITES",
                    font="Arial", size=38, bold=True, color=WHITE),
                alignment="center",
                spacing_before=0, spacing_after=80,
            ),
            paragraph(
                run("Proprietes - Fabrication - Applications Industrielles",
                    font="Arial", size=22, color=SILVER, italic=True),
                alignment="center",
                spacing_before=0, spacing_after=0,
            ),
        ],
        width=9026, shading=STEEL,
        borders={
            "top": {"color": GOLD, "sz": 16},
            "left": {"color": GOLD, "sz": 16},
            "bottom": {"color": GOLD, "sz": 16},
            "right": {"color": GOLD, "sz": 16},
        },
        margins={"top": 300, "bottom": 300, "left": 400, "right": 400},
    )
    out.append(table([table_row([title_cell])], widths=[9026]))
    out.append(spacer(2))

    # Two-column author/director table
    pres_cell = cell(
        [
            paragraph(run("Presentes par :", font="Arial", size=20,
                          color=GOLD, bold=True), alignment="center"),
            paragraph(run("Bounab Hicham", font="Arial", size=22,
                          color=WHITE, bold=True), alignment="center"),
            paragraph(run("Doucene Imane", font="Arial", size=22,
                          color=WHITE, bold=True), alignment="center"),
        ],
        width=4513, shading=NAVY,
        borders={
            "top": {"color": STEEL, "sz": 4},
            "left": {"color": STEEL, "sz": 4},
            "bottom": {"color": STEEL, "sz": 4},
            "right": {"color": STEEL, "sz": 4},
        },
        margins={"top": 140, "bottom": 140, "left": 200, "right": 200},
    )
    dir_cell = cell(
        [
            paragraph(run("Directeur de Memoire :", font="Arial", size=20,
                          color=GOLD, bold=True), alignment="center"),
            paragraph(run("Dr. Zaoui Moussa", font="Arial", size=22,
                          color=WHITE, bold=True), alignment="center"),
            paragraph(run("Filiere : L3 - Construction Mecanique",
                          font="Arial", size=20, color=SILVER),
                      alignment="center"),
        ],
        width=4513, shading=NAVY,
        borders={
            "top": {"color": STEEL, "sz": 4},
            "left": {"color": STEEL, "sz": 4},
            "bottom": {"color": STEEL, "sz": 4},
            "right": {"color": STEEL, "sz": 4},
        },
        margins={"top": 140, "bottom": 140, "left": 200, "right": 200},
    )
    out.append(table([table_row([pres_cell, dir_cell])],
                     widths=[4513, 4513]))
    out.append(spacer(2))

    out.append(paragraph(
        run("ANNEE UNIVERSITAIRE  2023 / 2024", font="Arial", size=24,
            bold=True, color=GOLD, allcaps=True),
        alignment="center", shading=NAVY,
        border={"top": {"color": GOLD, "sz": 6, "space": 1},
                "bottom": {"color": GOLD, "sz": 6, "space": 1}},
        spacing_before=100, spacing_after=100,
    ))
    out.append(page_break())
    return out


# ─── DEDICACE ────────────────────────────────────────────────────────────────


def build_dedicace():
    return [
        paragraph(
            run("DEDICACE", font="Arial", size=36, bold=True,
                color=NAVY, allcaps=True),
            alignment="center",
            spacing_before=1440, spacing_after=400,
        ),
        paragraph(
            run("", font="Arial", size=22),
            border={"bottom": {"color": GOLD, "sz": 8, "space": 1}},
            spacing_before=0, spacing_after=600,
        ),
        spacer(2),
        paragraph(
            run("A nos familles, piliers de notre reussite,",
                font="Arial", size=24, italic=True, color=GRAY),
            alignment="center", spacing_before=200, spacing_after=200,
        ),
        paragraph(
            run("a nos enseignants qui nous ont eclaires,",
                font="Arial", size=24, italic=True, color=GRAY),
            alignment="center", spacing_before=200, spacing_after=200,
        ),
        paragraph(
            run("et a tous ceux qui ont cru en nous.",
                font="Arial", size=24, italic=True, color=GRAY),
            alignment="center", spacing_before=200, spacing_after=200,
        ),
        spacer(1),
        paragraph(
            run("Ce travail vous est dedie.",
                font="Arial", size=26, bold=True, color=NAVY),
            alignment="center", spacing_before=200, spacing_after=200,
        ),
        page_break(),
    ]


# ─── REMERCIEMENTS ────────────────────────────────────────────────────────────


def build_remerciements():
    return [
        paragraph(
            run("REMERCIEMENTS", font="Arial", size=36, bold=True,
                color=NAVY, allcaps=True),
            alignment="center",
            spacing_before=600, spacing_after=400,
        ),
        paragraph(
            run("", font="Arial", size=22),
            border={"bottom": {"color": GOLD, "sz": 8, "space": 1}},
            spacing_before=0, spacing_after=400,
        ),
        spacer(1),
        body("Nous tenons a exprimer notre profonde gratitude envers toutes "
             "les personnes qui ont contribue, de pres ou de loin, a la "
             "realisation de ce memoire de fin d'etudes."),
        spacer(1),
        body("Nos remerciements les plus sinceres s'adressent en premier lieu "
             "a notre directeur de memoire, Monsieur le Docteur Zaoui Moussa, "
             "pour son encadrement rigoureux, ses precieux conseils "
             "scientifiques et sa disponibilite permanente tout au long de ce "
             "travail. Sa rigueur methodologique et son sens pedagogique ont "
             "ete une source d'inspiration constante."),
        spacer(1),
        body("Nous exprimons egalement notre reconnaissance envers l'ensemble "
             "du corps enseignant du Departement de Genie Mecanique de "
             "l'Universite Mohamed Boudiaf de M'Sila, dont les cours et la "
             "passion pour les sciences de l'ingenieur ont forge notre "
             "formation."),
        spacer(1),
        body("Nous remercions chaleureusement les membres du jury qui ont "
             "bien voulu accorder de leur temps precieux pour evaluer ce "
             "travail et apporter leurs observations constructives."),
        spacer(1),
        body("Enfin, nous adressons notre profonde reconnaissance a nos "
             "familles respectives pour leur soutien indefectible, leur "
             "patience et leurs encouragements qui ont ete le moteur de "
             "notre perseverance."),
        spacer(1),
        paragraph(
            run("Bounab Hicham & Doucene Imane",
                font="Arial", size=22, bold=True, italic=True, color=NAVY),
            alignment="right",
            spacing_before=400, spacing_after=200,
        ),
        page_break(),
    ]


# ─── RESUME ──────────────────────────────────────────────────────────────────


def build_resume():
    return [
        paragraph(
            run("RESUME", font="Arial", size=32, bold=True,
                color=NAVY, allcaps=True),
            alignment="center", spacing_before=400, spacing_after=400,
        ),
        paragraph(
            run("", font="Arial", size=22),
            border={"bottom": {"color": STEEL, "sz": 6, "space": 1}},
            spacing_before=0, spacing_after=300,
        ),
        info_box(
            "Ce memoire constitue une etude bibliographique et analytique "
            "approfondie des materiaux composites modernes. Il couvre leurs "
            "familles principales, leurs constituants fondamentaux (matrices, "
            "renforts, additifs), les procedes de mise en oeuvre industriels "
            "ainsi que leurs domaines d'application dans les secteurs nautique, "
            "aeronautique, automobile et du genie civil. Une attention "
            "particuliere est portee aux innovations recentes et aux "
            "perspectives futures de ces materiaux d'avenir."
        ),
        spacer(1),
        paragraph(
            run("Mots-cles :", font="Arial", size=22, bold=True, color=NAVY),
            alignment="center", spacing_before=200, spacing_after=200,
        ),
        paragraph(
            run("Materiaux composites - Matrice polymere - Fibres de renfort - "
                "Procedes de fabrication - Applications industrielles",
                font="Arial", size=20, color=STEEL, italic=True),
            alignment="center",
            spacing_before=0, spacing_after=200,
        ),
        spacer(1),
        paragraph(
            run("", font="Arial", size=22),
            border={"top": {"color": STEEL, "sz": 4, "space": 1}},
            spacing_before=200, spacing_after=100,
        ),
        paragraph(
            run("ABSTRACT", font="Arial", size=28, bold=True,
                color=NAVY, allcaps=True),
            alignment="center", spacing_before=100, spacing_after=200,
        ),
        info_box(
            "This thesis presents an in-depth bibliographic and analytical "
            "study of modern composite materials. It covers the main families "
            "of composites, their fundamental constituents (matrices, "
            "reinforcements, additives), industrial manufacturing processes, "
            "and their application fields in the naval, aeronautics, automotive, "
            "and civil engineering sectors. Special attention is given to "
            "recent innovations and future prospects for these forward-looking "
            "materials."
        ),
        spacer(1),
        paragraph(
            run("Keywords: Composite materials - Polymer matrix - "
                "Reinforcement fibers - Manufacturing processes - "
                "Industrial applications",
                font="Arial", size=20, color=STEEL, italic=True),
            alignment="center", spacing_before=0, spacing_after=0,
        ),
        page_break(),
    ]


# ─── TABLE DES MATIERES ──────────────────────────────────────────────────────


def build_toc():
    out = [
        paragraph(
            run("SOMMAIRE", font="Arial", size=32, bold=True,
                color=NAVY, allcaps=True),
            alignment="center", spacing_before=400, spacing_after=400,
        ),
        paragraph(
            run("", font="Arial", size=22),
            border={"bottom": {"color": GOLD, "sz": 8, "space": 1}},
            spacing_before=0, spacing_after=400,
        ),
    ]

    toc_items = [
        ("Dedicace", "II", True),
        ("Remerciements", "III", True),
        ("Resume / Abstract", "IV", True),
        ("Sommaire", "V", True),
        ("Liste des figures", "VI", True),
        ("Introduction generale", "1", True),
        ("Chapitre 1  -  Les grandes familles de composites", "4", True),
        ("     1.1  Composites a matrice organique", "5", False),
        ("     1.2  Composites a matrice et renfort metalliques", "9", False),
        ("     1.3  Composites a base d'elastomere", "10", False),
        ("     1.4  Bio-composites", "11", False),
        ("Chapitre 2  -  Les constituants des materiaux composites", "13", True),
        ("     2.1  La matrice", "14", False),
        ("     2.2  Le renfort", "18", False),
        ("     2.3  Charges et additifs", "23", False),
        ("Chapitre 3  -  Mise en oeuvre des materiaux composites", "24", True),
        ("     3.1  Procedes manuels", "25", False),
        ("     3.2  Procedes moyenne serie", "27", False),
        ("     3.3  Procedes grande serie", "31", False),
        ("     3.4  Procedes de moulage en continu", "33", False),
        ("     3.5  Structure des pieces composites", "35", False),
        ("Chapitre 4  -  Les composites dans l'industrie", "38", True),
        ("     4.1  Industrie nautique", "39", False),
        ("     4.2  Industrie aeronautique", "41", False),
        ("     4.3  Industrie automobile", "44", False),
        ("     4.4  BTP et genie civil", "47", False),
        ("Chapitre 5  -  Les endommagements et les limites des composites", "53", True),
        ("     5.1  Mecanismes d'endommagement microscopiques", "54", False),
        ("     5.2  Endommagement par fatigue", "57", False),
        ("     5.3  Endommagement par impact", "58", False),
        ("     5.4  Vieillissement environnemental", "60", False),
        ("     5.5  Methodes de controle non destructif (CND)", "62", False),
        ("     5.6  Limites des materiaux composites", "64", False),
        ("Chapitre 6  -  Domaines d'utilisation des composites dans l'industrie", "66", True),
        ("     6.1  Energies renouvelables", "67", False),
        ("     6.2  Industrie spatiale", "70", False),
        ("     6.3  Transport ferroviaire", "71", False),
        ("     6.4  Medical et biomedical", "72", False),
        ("     6.5  Sport et loisirs", "73", False),
        ("     6.6  Defense et securite", "74", False),
        ("     6.7  Electronique et boitiers industriels", "76", False),
        ("     6.8  Synthese et perspectives", "77", False),
        ("Conclusion generale", "79", True),
        ("References bibliographiques", "80", True),
    ]
    for title, page, is_main in toc_items:
        out.append(paragraph(
            run(title, font="Arial",
                size=22 if is_main else 20,
                bold=is_main,
                color=NAVY if is_main else GRAY)
            + run_tab()
            + run(page, font="Arial", size=20, bold=is_main,
                  color=STEEL if is_main else LGRAY),
            tab_stops=[{"pos": 8500}],
            spacing_before=160 if is_main else 80,
            spacing_after=160 if is_main else 80,
            border={"bottom": {"color": "CCCCCC", "sz": 2, "val": "dotted",
                               "space": 1}} if is_main else None,
        ))

    out.append(page_break())
    return out


# ─── LISTE DES FIGURES ───────────────────────────────────────────────────────


FIGURES = [
    ("Fig. I-01", "Schema de principe d'un materiau composite "
                  "(matrice + renfort + additifs)", "5"),
    ("Fig. I-02", "Diagramme module de Young / densite - "
                  "positionnement des composites", "6"),
    ("Fig. I-03", "Les grandes familles de materiaux composites", "7"),
    ("Fig. I-04", "Granules de polyurethane thermoplastique (TPU)", "8"),
    ("Fig. I-05", "Reservoir sous pression en composite "
                  "thermoplastique", "8"),
    ("Fig. I-06", "Exemples de pieces en composites thermoplastiques", "9"),
    ("Fig. I-07", "Exemples de pieces en composites thermodurcissables", "10"),
    ("Fig. I-08", "Comparatif thermodurcissable vs thermoplastique", "11"),
    ("Fig. I-09", "Application du carbone : disques de frein avion "
                  "et Formule 1", "12"),
    ("Fig. I-10", "Applications des composites a matrice metallique", "13"),
    ("Fig. I-11", "Applications des composites a base d'elastomere", "14"),
    ("Fig. I-12", "Recyclabilite des bio-composites - cycle de vie", "15"),
    ("Fig. II-01", "Classification des matrices", "17"),
    ("Fig. II-02", "Structure moleculaire des thermodurcissables", "18"),
    ("Fig. II-03", "Structure moleculaire des thermoplastiques", "19"),
    ("Fig. II-04", "Classification des renforts", "21"),
    ("Fig. II-05", "Fibre de verre - nappe", "22"),
    ("Fig. II-06", "Fibre de carbone - tissu", "22"),
    ("Fig. II-07", "Procede de fabrication des fibres de carbone", "23"),
    ("Fig. II-08", "Fibre d'aramide", "24"),
    ("Fig. II-09", "Charges et additifs types", "25"),
    ("Fig. III-01", "Moulage au contact - moule negatif", "27"),
    ("Fig. III-02", "Principe de la stratification au contact", "28"),
    ("Fig. III-03", "Machine de projection simultanee", "29"),
    ("Fig. III-04", "Pistolet de projection simultanee", "29"),
    ("Fig. III-05", "Principe de la projection simultanee", "30"),
    ("Fig. III-06", "Moulage par injection de resine (RTM)", "31"),
    ("Fig. III-07", "Machine d'injection RTM", "31"),
    ("Fig. III-08", "Principe du moulage RTM", "32"),
    ("Fig. III-09", "Moulage par compression a froid", "33"),
    ("Fig. III-10", "Principe du moulage par compression a froid", "33"),
    ("Fig. III-11", "Pavillon de camion par compression a froid", "34"),
    ("Fig. III-12", "Moulage par compression a chaud", "34"),
    ("Fig. III-13", "Moulage par injection HP", "35"),
    ("Fig. III-14", "Principe du moulage par injection HP", "36"),
    ("Fig. III-15", "Principe du moulage par pultrusion", "37"),
    ("Fig. III-16", "Resultats de fabrication par pultrusion", "37"),
    ("Fig. III-17", "Structure monocouche unidirectionnelle", "38"),
    ("Fig. III-18", "Plaque stratifiee - sequence d'empilement", "39"),
    ("Fig. III-19", "Structure sandwich composite", "40"),
    ("Fig. IV-01", "Polymeres renforces de fibres en construction navale", "42"),
    ("Fig. IV-02", "M80 Stiletto - bateau en fibre de carbone", "43"),
    ("Fig. IV-03", "Repartition des materiaux dans le Boeing 787", "44"),
    ("Fig. IV-04", "Contraintes des differentes parties d'un avion", "45"),
    ("Fig. IV-05", "Composites dans le bombardier furtif B-2", "46"),
    ("Fig. IV-06", "Fibre de carbone dans les pieces structurelles auto", "47"),
    ("Fig. IV-07", "Fibre de verre - mastic et reparations carrosserie", "48"),
    ("Fig. IV-08", "Matieres plastiques en securite passive automobile", "49"),
    ("Fig. IV-09", "Composites fibres dans les structures en beton", "50"),
    ("Fig. V-01", "Modes d'endommagement microscopiques d'un composite", "54"),
    ("Fig. V-02", "Delaminage entre plis dans un stratifie", "55"),
    ("Fig. V-03", "Courbes de fatigue S-N : composite vs metaux", "57"),
    ("Fig. V-04", "Cartographie d'un dommage par impact (BVID)", "59"),
    ("Fig. V-05", "Cinetique de prise d'eau d'un stratifie", "60"),
    ("Fig. V-06", "Cartographie thermographique d'un defaut interne", "62"),
    ("Fig. V-07", "Synthese des methodes de CND pour composites", "63"),
    ("Fig. V-08", "Bilan synthetique : avantages vs limites", "65"),
    ("Fig. VI-01", "Structure d'une pale d'eolienne", "67"),
    ("Fig. VI-02", "Reservoir d'hydrogene type IV", "68"),
    ("Fig. VI-03", "Elements composites d'un satellite", "70"),
    ("Fig. VI-04", "Face avant de TGV en composite", "71"),
    ("Fig. VI-05", "Prothese carbone et plaque osseuse PEEK", "72"),
    ("Fig. VI-06", "Equipements sportifs en composites carbone", "73"),
    ("Fig. VI-07", "Casque et gilet pare-balles composites", "75"),
    ("Fig. VI-08", "Boitier composite et substrat FR-4", "76"),
]


def build_figure_list():
    out = [
        paragraph(
            run("LISTE DES FIGURES", font="Arial", size=32, bold=True,
                color=NAVY, allcaps=True),
            alignment="center", spacing_before=400, spacing_after=400,
        ),
        paragraph(
            run("", font="Arial", size=22),
            border={"bottom": {"color": STEEL, "sz": 6, "space": 1}},
            spacing_before=0, spacing_after=300,
        ),
    ]
    for ref, caption, page in FIGURES:
        out.append(paragraph(
            run(f"{ref}  -  ", font="Arial", size=20, bold=True, color=NAVY)
            + run(caption, font="Arial", size=20, color=BLACK)
            + run_tab()
            + run(page, font="Arial", size=20, color=STEEL),
            tab_stops=[{"pos": 8500}],
            spacing_before=80, spacing_after=80,
        ))
    out.append(page_break())
    return out


# ─── INTRODUCTION ────────────────────────────────────────────────────────────


def build_intro():
    return [
        heading1("INTRODUCTION GENERALE"),
        spacer(1),
        body("Les materiaux composites occupent aujourd'hui une place "
             "centrale dans l'ingenierie moderne. Nes d'une intuition "
             "fondamentale - que l'association de plusieurs materiaux peut "
             "surpasser les performances de chacun pris isolement - ces "
             "materiaux n'ont cesse d'evoluer depuis leurs premieres "
             "applications industrielles dans les annees 1940."),
        spacer(1),
        body("Apres une phase d'engouement dans les annees 1980-1990, "
             "parfois suivie de deceptions liees a des defis de fabrication "
             "et de maitrise des couts, les composites connaissent "
             "aujourd'hui une veritable renaissance. Les progres realises "
             "en matiere de procedes industriels, de modelisation numerique "
             "et de comprehension des mecanismes d'endommagement ont permis "
             "d'elargir considerablement leur domaine d'application."),
        spacer(1),
        info_box("Un materiau composite est l'association d'au moins deux "
                 "materiaux de nature differente - generalement une matrice "
                 "et un renfort - dont les proprietes combinees surpassent "
                 "celles de chaque constituant separe. Cette synergie est "
                 "le fondement meme de l'interet suscite par ces materiaux "
                 "dans tous les secteurs industriels exigeants."),
        spacer(1),
        body("Parmi leurs atouts les plus remarquables, on retiendra :"),
        bullet("Une legerete exceptionnelle, avec une densite 3 a 5 fois "
               "inferieure a celle de l'acier pour des performances "
               "mecaniques comparables ou superieures."),
        bullet("Une resistance mecanique et une rigidite specifiques "
               "remarquables, avantageuses pour les structures soumises "
               "a des charges variables."),
        bullet("Une excellente resistance a la corrosion, a la fatigue et "
               "aux agressions chimiques, garantissant une longevite "
               "accrue des structures."),
        bullet("Une grande liberte de conception geometrique, permettant "
               "l'integration de fonctions et la production de pieces "
               "complexes en une seule operation."),
        bullet("Des proprietes thermiques, electriques et acoustiques "
               "modulables selon les besoins de l'application visee."),
        spacer(1),
        body("L'objectif de ce memoire est d'offrir une synthese rigoureuse "
             "et structuree des connaissances actuelles sur les materiaux "
             "composites. Organise en quatre chapitres complementaires, ce "
             "travail aborde successivement les grandes familles de "
             "composites, leurs constituants fondamentaux, les principaux "
             "procedes de mise en oeuvre industriels, et enfin leurs "
             "domaines d'application dans les industries cles de notre "
             "epoque."),
        spacer(1),
        body("Cette etude s'appuie sur une revue bibliographique "
             "approfondie, enrichie par l'analyse critique de travaux "
             "academiques et industriels recents, dans le but de fournir "
             "un document de reference utile tant pour les etudiants que "
             "pour les praticiens du genie mecanique."),
        page_break(),
    ]




# ─── IMAGE INSERTION HELPER ──────────────────────────────────────────────────


def fig(doc, filename, ref_caption, max_w_in=5.8):
    """Add a figure (centered image + caption) to the document."""
    path = os.path.join(ASSETS, filename)
    if not os.path.isfile(path):
        # Skip silently if file doesn't exist (shouldn't happen)
        return
    doc.add_image(path, max_width_in=max_w_in, alignment="center")
    doc.add(figure_caption(ref_caption))


def image_placeholder(label, width=8500, height=2800):
    """Visible bordered placeholder showing 'INSERER IMAGE ICI' for chapters
    where the user will manually insert their own photos."""
    return table(
        [table_row([cell(
            [
                paragraph(
                    run("[ INSERER IMAGE ICI ]", font="Arial", size=24,
                        bold=True, color="AAAAAA"),
                    alignment="center",
                    spacing_before=200, spacing_after=120,
                ),
                paragraph(
                    run(label, font="Arial", size=20, italic=True,
                        color=LGRAY),
                    alignment="center",
                    spacing_before=0, spacing_after=200,
                ),
            ],
            width=width,
            shading="EEF5FC",
            borders={
                "top": {"color": "AACCEE", "sz": 8},
                "bottom": {"color": "AACCEE", "sz": 8},
                "left": {"color": "AACCEE", "sz": 8},
                "right": {"color": "AACCEE", "sz": 8},
            },
            margins={"top": 200, "bottom": 200, "left": 200, "right": 200},
            valign="center",
        )])],
        widths=[width],
    )


def fig_placeholder(doc, label, ref_caption):
    """Add a visible image placeholder + caption (for unphotographed figures)."""
    doc.add(image_placeholder(label))
    doc.add(figure_caption(ref_caption))


# ─── CHAPITRE 1 ──────────────────────────────────────────────────────────────


def build_chap1(doc):
    out = []
    out.extend(chapter_title_pages(
        "1", "Les Grandes Familles de Composites",
        "Classification - Proprietes - Comparatifs"
    ))
    out.append(heading1("1. LES GRANDES FAMILLES DE COMPOSITES"))
    out.append(body(
        "La classification des materiaux composites repose principalement "
        "sur la nature de la matrice, qui constitue la phase continue du "
        "materiau. C'est elle qui confere au composite ses proprietes "
        "physico-chimiques globales, assure la cohesion du renfort et "
        "distribue les efforts mecaniques. Cinq grandes familles se "
        "distinguent dans la litterature specialisee :"))
    out.append(spacer(1))
    out.append(bullet("Composites a matrice organique (thermoplastique, "
                       "thermodurcissable, elastomere)"))
    out.append(bullet("Composites a matrice et renfort metalliques"))
    out.append(bullet("Bio-composites"))
    out.append(spacer(1))
    doc.add(out)
    fig(doc, "fig_I_01.png",
        "Fig. I-01 - Principe : matrice + renfort + additifs")
    fig(doc, "fig_I_02.png",
        "Fig. I-02 - Diagramme module de Young / densite")
    fig(doc, "fig_I_03.png",
        "Fig. I-03 - Classification generale des familles de composites")

    out = []
    # 1.1
    out.append(heading2("1.1  Composites a Matrice Organique"))
    out.append(body(
        "Les matrices organiques constituent la categorie la plus repandue "
        "dans l'industrie. On distingue trois sous-familles selon leur "
        "comportement thermique :"))

    # 1.1.1
    out.append(heading3("1.1.1  Matrices Thermoplastiques"))
    out.append(body(
        "Les matrices thermoplastiques sont constituees de chaines "
        "macromoleculaires lineaires ou faiblement ramifiees, qui se "
        "ramollissent reversiblement sous l'effet de la chaleur et se "
        "solidifient au refroidissement. Cette reversibilite est leur "
        "caracteristique cle : elle autorise le recyclage, le formage "
        "secondaire et une reparation simplifiee."))
    out.append(spacer(1))
    out.append(body(
        "Parmi les thermoplastiques les plus utilises dans les composites "
        "haute performance, on trouve le polyetheretherketone (PEEK), le "
        "polyamide (PA), le polyphenylene sulfide (PPS) et le polypropylene "
        "(PP) pour les applications de grande diffusion. Ces matrices se "
        "presentent sous forme de granules, de films, de poudres ou de "
        "filaments."))
    doc.add(out)
    fig(doc, "fig_I_04.png", "Fig. I-04 - Granules de TPU")
    fig(doc, "fig_I_05.png", "Fig. I-05 - Reservoir sous pression")
    fig(doc, "fig_I_06.png", "Fig. I-06 - Pieces thermoplastiques")

    # AVANTAGES / LIMITES table
    adv_limit_table = build_advantages_limits_table()
    doc.add(adv_limit_table)
    doc.add(spacer(1))

    out = []
    # 1.1.2
    out.append(heading3("1.1.2  Matrices Thermodurcissables"))
    out.append(body(
        "Les thermodurcissables sont des resines liquides ou semi-liquides "
        "qui subissent une reticulation chimique irreversible sous l'action "
        "de la chaleur ou d'un durcisseur. Ce reseau tridimensionnel "
        "confere au materiau final une rigidite et une tenue thermique "
        "superieures a celles des thermoplastiques, au prix d'une "
        "impossibilite de reformage ou de recyclage classique."))
    out.append(spacer(1))
    out.append(body(
        "Les resines les plus utilisees dans l'industrie composite sont "
        "les epoxydes, les polyesters insatures, les resines vinylester "
        "et les phenoliques. Les resines epoxydes, en particulier, "
        "dominent les applications haute performance en raison de leur "
        "excellent rapport entre resistance mecanique, adhesion aux "
        "renforts et stabilite dimensionnelle."))
    doc.add(out)

    # Epoxy properties table
    doc.add(build_epoxy_table())
    doc.add(figure_caption(
        "Tableau I-01 - Caracteristiques mecaniques typiques des resines "
        "epoxydes"))

    fig(doc, "fig_I_07.png", "Fig. I-07 - Pieces thermodurcissables")
    fig(doc, "fig_I_08.png", "Fig. I-08 - Comparatif TD vs TP")

    out = []
    out.append(heading3("1.1.3  Composites Carbone-Carbone"))
    out.append(body(
        "Les composites carbone-carbone (C/C) representent un cas "
        "particulier de thermodurcissables dans lesquels la matrice "
        "elle-meme est en carbone, obtenue par pyrolyse d'un precurseur. "
        "Le renfort est constitue de fibres de carbone haute performance. "
        "Ces materiaux exhibent des proprietes exceptionnelles a tres "
        "haute temperature (>2000 C) et sont incontournables pour les "
        "disques de freins d'avions de ligne, les disques de Formule 1 "
        "et les boucliers thermiques de rentree atmospherique."))
    doc.add(out)
    fig(doc, "fig_I_09.png", "Fig. I-09 - Disques de frein C/C")

    out = []
    out.append(heading2("1.2  Composites a Matrice et Renfort Metalliques"))
    out.append(body(
        "Les composites a matrice metallique (CMM) combinent une matrice "
        "legere - le plus souvent en alliage d'aluminium, de titane ou de "
        "magnesium - avec des renforts sous forme de particules (carbure "
        "de silicium SiC, alumine Al2O3), de fibres courtes ou de fibres "
        "longues. Ils beneficient ainsi de la ductilite et de la "
        "conductivite thermique des metaux, tout en ameliorant "
        "sensiblement leur rigidite specifique et leur resistance a "
        "l'usure."))
    out.append(spacer(1))
    out.append(body(
        "Leurs applications privilegiees concernent les bielles de moteur "
        "haute performance, les plateaux de frein, les structures de "
        "satellites et certains elements de fuselage militaire. Leur cout "
        "de production reste eleve, ce qui limite encore leur diffusion "
        "a des marches de niche."))
    doc.add(out)
    fig(doc, "fig_I_10.png", "Fig. I-10 - Applications des CMM")

    out = []
    out.append(heading2("1.3  Composites a Base d'Elastomere"))
    out.append(body(
        "Les matrices elastomeres - silicones, polyurethanes (PU), "
        "neoprenes - conferent aux composites une souplesse et une "
        "capacite d'amortissement des vibrations uniques. Ces materiaux "
        "sont particulierement utilises pour la fabrication de "
        "pneumatiques renforces de fibres d'acier ou de Kevlar, de joints "
        "d'etancheite, de courroies de transmission, de supports "
        "antivibratoires et de tuyaux haute pression."))
    doc.add(out)
    fig(doc, "fig_I_11.png", "Fig. I-11 - Composites elastomeres")

    out = []
    out.append(heading2("1.4  Bio-Composites"))
    out.append(body(
        "Les bio-composites representent une reponse aux enjeux de "
        "durabilite environnementale. Ils integrent des renforts d'origine "
        "naturelle (fibres de lin, jute, chanvre, sisal, bambou, coco, "
        "bois) associes a des matrices biosourcees ou conventionnelles. "
        "L'objectif est de reduire l'empreinte carbone et d'offrir des "
        "materiaux biodegradables ou recyclables."))
    out.append(spacer(1))
    out.append(body(
        "Si leurs proprietes mecaniques restent inferieures a celles des "
        "composites a fibres synthetiques, les progres recents en termes "
        "de traitement de surface des fibres naturelles et d'optimisation "
        "de l'interface fibre-matrice permettent d'envisager des "
        "applications structurelles legeres dans l'automobile, "
        "l'ameublement et la construction."))
    doc.add(out)
    fig(doc, "fig_I_12.png",
        "Fig. I-12 - Cycle de vie des bio-composites")
    doc.add(page_break())


def build_advantages_limits_table():
    """Two-column AVANTAGES / LIMITES table."""
    head_left = cell(
        [paragraph(run("AVANTAGES", font="Arial", size=20, bold=True,
                       color=GOLD), alignment="center")],
        width=4000, shading=NAVY,
        borders={"top": {"color": STEEL, "sz": 4},
                 "left": {"color": STEEL, "sz": 4},
                 "bottom": {"color": STEEL, "sz": 4},
                 "right": {"color": STEEL, "sz": 4}},
        margins={"top": 100, "bottom": 100, "left": 140, "right": 140},
    )
    head_right = cell(
        [paragraph(run("LIMITES", font="Arial", size=20, bold=True,
                       color=GOLD), alignment="center")],
        width=5026, shading=NAVY,
        borders={"top": {"color": STEEL, "sz": 4},
                 "left": {"color": STEEL, "sz": 4},
                 "bottom": {"color": STEEL, "sz": 4},
                 "right": {"color": STEEL, "sz": 4}},
        margins={"top": 100, "bottom": 100, "left": 140, "right": 140},
    )
    body_left = cell(
        [paragraph(run(f"- {t}", font="Arial", size=20, color=BLACK),
                   spacing_before=60, spacing_after=60)
         for t in [
             "Recyclables et reformables",
             "Bonne resistance aux chocs",
             "Temps de mise en oeuvre reduits",
             "Aptitude au soudage",
         ]],
        width=4000, shading=ACCENT,
        borders={"top": {"color": STEEL, "sz": 4},
                 "left": {"color": STEEL, "sz": 4},
                 "bottom": {"color": STEEL, "sz": 4},
                 "right": {"color": STEEL, "sz": 4}},
        margins={"top": 100, "bottom": 100, "left": 140, "right": 140},
    )
    body_right = cell(
        [paragraph(run(f"- {t}", font="Arial", size=20, color=BLACK),
                   spacing_before=60, spacing_after=60)
         for t in [
             "Temperatures de service plus basses",
             "Fluage possible sous charge prolongee",
             "Moins rigides que les thermodurcissables",
         ]],
        width=5026, shading=ACCENT,
        borders={"top": {"color": STEEL, "sz": 4},
                 "left": {"color": STEEL, "sz": 4},
                 "bottom": {"color": STEEL, "sz": 4},
                 "right": {"color": STEEL, "sz": 4}},
        margins={"top": 100, "bottom": 100, "left": 140, "right": 140},
    )
    return table(
        [table_row([head_left, head_right]),
         table_row([body_left, body_right])],
        widths=[4000, 5026],
    )


def build_epoxy_table():
    """Caracteristiques mecaniques des resines epoxydes."""
    rows = []
    # Header
    h1 = cell(
        [paragraph(run("Propriete mecanique", font="Arial", size=20,
                       bold=True, color=WHITE), alignment="center")],
        width=4513, shading=STEEL,
        borders={"top": {"color": STEEL, "sz": 4},
                 "left": {"color": STEEL, "sz": 4},
                 "bottom": {"color": STEEL, "sz": 4},
                 "right": {"color": STEEL, "sz": 4}},
        margins={"top": 80, "bottom": 80, "left": 120, "right": 120},
    )
    h2 = cell(
        [paragraph(run("Valeur typique (resine epoxyde)", font="Arial",
                       size=20, bold=True, color=WHITE),
                   alignment="center")],
        width=4513, shading=STEEL,
        borders={"top": {"color": STEEL, "sz": 4},
                 "left": {"color": STEEL, "sz": 4},
                 "bottom": {"color": STEEL, "sz": 4},
                 "right": {"color": STEEL, "sz": 4}},
        margins={"top": 80, "bottom": 80, "left": 120, "right": 120},
    )
    rows.append(table_row([h1, h2]))

    data = [
        ("Masse volumique", "1 100 - 1 500 kg/m3"),
        ("Module d'elasticite (traction)", "3 - 5 GPa"),
        ("Contrainte a rupture (traction)", "60 - 80 MPa"),
        ("Contrainte a rupture (flexion)", "100 - 150 MPa"),
        ("Allongement a la rupture", "2 - 5 %"),
        ("Resistance au cisaillement", "30 - 50 MPa"),
        ("Temperature sous charge (HDT)", "jusqu'a 290 C"),
    ]
    for i, (prop, val) in enumerate(data):
        bg = ACCENT if i % 2 == 0 else WHITE
        c1 = cell(
            [paragraph(run(prop, font="Arial", size=20, color=NAVY))],
            width=4513, shading=bg,
            borders={"top": {"color": STEEL, "sz": 4},
                     "left": {"color": STEEL, "sz": 4},
                     "bottom": {"color": STEEL, "sz": 4},
                     "right": {"color": STEEL, "sz": 4}},
            margins={"top": 80, "bottom": 80, "left": 120, "right": 120},
        )
        c2 = cell(
            [paragraph(run(val, font="Arial", size=20, bold=True,
                           color=STEEL), alignment="center")],
            width=4513, shading=bg,
            borders={"top": {"color": STEEL, "sz": 4},
                     "left": {"color": STEEL, "sz": 4},
                     "bottom": {"color": STEEL, "sz": 4},
                     "right": {"color": STEEL, "sz": 4}},
            margins={"top": 80, "bottom": 80, "left": 120, "right": 120},
        )
        rows.append(table_row([c1, c2]))

    return table(rows, widths=[4513, 4513])


# ─── CHAPITRE 2 ──────────────────────────────────────────────────────────────


def build_chap2(doc):
    out = []
    out.extend(chapter_title_pages(
        "2", "Les Constituants des Materiaux Composites",
        "Matrice - Renfort - Charges et Additifs"
    ))
    out.append(heading1("2. LES CONSTITUANTS DES MATERIAUX COMPOSITES"))
    out.append(body(
        "Tout materiau composite est l'assemblage structure de trois "
        "elements fondamentaux : la matrice, le renfort, et les "
        "charges/additifs. Chacun remplit un role precis et complementaire "
        "dans la performance globale du materiau. Une comprehension "
        "approfondie de leurs proprietes individuelles et de leurs "
        "interactions est indispensable a tout ingenieur travaillant dans "
        "ce domaine."))
    doc.add(out)

    out = []
    out.append(heading2("2.1  La Matrice"))
    out.append(body(
        "La matrice est la phase continue qui enrobe les renforts. Elle "
        "remplit plusieurs fonctions essentielles : lier et positionner "
        "les fibres, distribuer et transmettre les efforts mecaniques, "
        "proteger les renforts des agressions exterieures (humidite, "
        "temperature, agents chimiques), et conferer au composite ses "
        "proprietes physico-chimiques macroscopiques."))
    doc.add(out)
    fig(doc, "fig_II_01.png", "Fig. II-01 - Classification des matrices")

    out = []
    out.append(heading3("2.1.1  Matrices Thermodurcissables"))
    out.append(body(
        "Apres polymerisation, ces matrices forment un reseau "
        "tridimensionnel dense (reticulation) qui leur confere une "
        "excellente tenue thermique, une rigidite elevee et une bonne "
        "resistance chimique. La transformation est exothermique et "
        "irreversible."))
    doc.add(out)
    fig(doc, "fig_II_02.png",
        "Fig. II-02 - Structure 3D reticulee des thermodurcissables")

    out = []
    out.append(heading3("2.1.2  Matrices Thermoplastiques"))
    out.append(body(
        "Les matrices thermoplastiques presentent une structure "
        "moleculaire lineaire ou faiblement ramifiee. Elles se distinguent "
        "par leur reversibilite thermique : elles se ramollissent a la "
        "chaleur et se solidifient au refroidissement, ce qui les rend "
        "recyclables et reformables. Les applications a haute performance "
        "utilisent notamment les familles PEEK, PPS et PEI."))
    doc.add(out)
    fig(doc, "fig_II_03.png",
        "Fig. II-03 - Structure lineaire des thermoplastiques")

    out = []
    out.append(heading3("2.1.3  Matrices Thermostables (Elastomeres)"))
    out.append(body(
        "Les elastomeres presentent des proprietes mecaniques stables sur "
        "de larges plages de temperatures. Caracterises par de grandes "
        "deformations reversibles (jusqu'a 400 %), ils sont utilises "
        "lorsque l'amortissement des vibrations ou la flexibilite a basse "
        "temperature est primordiale."))

    out.append(heading3("2.1.4  Matrices Ceramiques et Metalliques"))
    out.append(body(
        "Reservees aux applications extremes (turbines, rentree "
        "atmospherique, electronique haute puissance), les matrices "
        "ceramiques (carbures de Si, de B) et metalliques (alliages d'Al, "
        "Ti, Ni) offrent des tenues thermiques et mecaniques inegalees, "
        "au prix d'une complexite de fabrication et d'un cout tres "
        "eleves."))

    out.append(heading2("2.2  Le Renfort"))
    out.append(body(
        "Le renfort est la phase discontinue du composite. Il assure "
        "l'essentiel de la resistance mecanique - notamment en traction - "
        "grace a sa structure moleculaire orientee et a son rapport "
        "surface/volume eleve. Les fibres constituent la forme de renfort "
        "la plus repandue, et se declinent en trois architectures :"))
    out.append(bullet("Lineique : fils continus, meches (rovings), fils "
                       "textiles"))
    out.append(bullet("Surfacique : tissus bidirectionnels, mats, "
                       "non-tisses, pre-impregnes (prepregs)"))
    out.append(bullet("Multidirectionnelle : tresses, tissages 3D, "
                       "structures tricotees"))
    doc.add(out)
    fig(doc, "fig_II_04.png", "Fig. II-04 - Classification des renforts")

    out = []
    out.append(heading3("2.2.1  Fibres de Verre"))
    out.append(body(
        "Les fibres de verre sont obtenues par fusion puis filage de "
        "silice et d'additifs (alumine, magnesie, oxyde de bore). Elles "
        "representent plus de 90 % des renforts utilises dans les "
        "composites de grande diffusion. Leur excellent rapport "
        "cout/performance, leur resistance chimique et leur isotropie "
        "transverse en font le choix privilegie des applications non "
        "structurales a structurales legeres. On distingue les types E "
        "(electrique), S (structural haute resistance) et AR (resistance "
        "aux alcalis)."))
    doc.add(out)
    fig(doc, "fig_II_05.png", "Fig. II-05 - Nappe de fibres de verre")

    out = []
    out.append(heading3("2.2.2  Fibres de Carbone"))
    out.append(body(
        "Les fibres de carbone sont produites par oxydation puis "
        "carbonisation de precurseurs en polyacrylonitrile (PAN) sous "
        "atmosphere inerte. Leur structure graphitique orientee leur "
        "confere une rigidite axiale et une resistance specifique "
        "exceptionnelles. On distingue :"))
    out.append(bullet("Fibres Haute Resistance (HR) : carbonisation a "
                       "1 000 - 1 500 C, allongement a rupture 1.5-2.5 %"))
    out.append(bullet("Fibres Haut Module (HM) : graphitisation a "
                       "1 800 - 3 000 C, module > 400 GPa"))
    doc.add(out)
    fig(doc, "fig_II_06.png", "Fig. II-06 - Tissu de fibres de carbone")
    fig(doc, "fig_II_07.png",
        "Fig. II-07 - Procede de fabrication des fibres de carbone")

    out = []
    out.append(heading3("2.2.3  Fibres d'Aramide"))
    out.append(body(
        "Les aramides (commercialises sous le nom Kevlar, Twaron) sont "
        "des polyamides aromatiques dont la structure moleculaire "
        "ordonnee confere une resistance en traction exceptionnelle et "
        "une densite tres faible (rho ~ 1.44 g/cm3). Leur point faible "
        "est la resistance en compression, limitee par le manque "
        "d'adherence a la matrice. Ils sont utilises dans les blindages "
        "legers, les equipements de protection balistique, les cables "
        "de navires et certaines structures aerospatiales."))
    doc.add(out)
    fig(doc, "fig_II_08.png", "Fig. II-08 - Tissu de fibres d'aramide")

    out = []
    out.append(heading2("2.3  Charges et Additifs"))
    out.append(body(
        "Les charges et additifs sont incorpores dans la formulation du "
        "composite pour moduler et optimiser des proprietes specifiques "
        "sans affecter fondamentalement la structure renfort-matrice. "
        "Leurs fonctions sont multiples :"))
    out.append(bullet("Reduction du cout matiere (charges de craie, "
                       "kaolin, carbonate de calcium)"))
    out.append(bullet("Amelioration de la resistance au feu (hydroxyde "
                       "d'aluminium, phosphates)"))
    out.append(bullet("Modification des proprietes electriques (charges "
                       "conductrices ou isolantes)"))
    out.append(bullet("Controle du retrait dimensionnel lors de la "
                       "polymerisation"))
    out.append(bullet("Protection contre le vieillissement UV et "
                       "thermique (stabilisants)"))
    out.append(bullet("Facilitation du demoulage (agents de demoulage "
                       "internes)"))
    out.append(spacer(1))
    out.append(body(
        "Un materiau composite est donc veritablement \"concu sur "
        "mesure\" : chaque constituant est selectionne et dose selon un "
        "cahier des charges precis, faisant de l'ingenierie des "
        "composites une discipline a la croisee de la chimie des "
        "polymeres, de la mecanique des structures et des sciences des "
        "materiaux."))
    doc.add(out)
    fig(doc, "fig_II_09.png", "Fig. II-09 - Charges et additifs")
    doc.add(page_break())


# ─── CHAPITRE 3 ──────────────────────────────────────────────────────────────


def build_chap3(doc):
    out = []
    out.extend(chapter_title_pages(
        "3", "Mise en Oeuvre des Materiaux Composites",
        "Procedes - Structures - Optimisation"
    ))
    out.append(heading1("3. LA MISE EN OEUVRE DES MATERIAUX COMPOSITES"))
    out.append(body(
        "La mise en oeuvre des composites est une etape determinante : "
        "c'est elle qui fixe la microstructure finale, le taux de fibres, "
        "le taux de vides (porosites) et donc les proprietes mecaniques "
        "de la piece. Contrairement aux materiaux metalliques, la matiere "
        "et la piece sont souvent creees simultanement. On classe "
        "generalement les procedes selon le volume de production vise."))
    out.append(spacer(1))
    out.append(info_box(
        "Regle fondamentale : chaque procede induit un taux volumique de "
        "fibres (Vf) different. Le moulage au contact donne Vf ~ 20-35 %, "
        "le RTM Vf ~ 40-55 %, et les pre-impregnes autoclaves Vf ~ "
        "55-65 %. Plus Vf est eleve, meilleures sont les proprietes "
        "mecaniques, mais plus le procede est couteux."))
    out.append(spacer(1))
    out.append(heading2("3.1  Procedes Manuels (Petite Serie)"))
    out.append(heading3("3.1.1  Moulage au Contact"))
    out.append(body(
        "Le moulage au contact est le procede fondateur de l'industrie "
        "composite. Entierement manuel, il consiste a deposer couche par "
        "couche les renforts secs dans un moule ouvert, prealablement "
        "enduit d'un agent demoulant et d'un gel-coat de surface. La "
        "resine catalysee est appliquee a l'aide d'un pinceau ou d'un "
        "rouleau, et les bulles d'air sont chassees avec un debulleur."))
    out.append(spacer(1))
    out.append(body(
        "La polymerisation s'effectue a temperature ambiante, sans "
        "pression. Ce procede ne necessite que peu d'investissements, "
        "mais la qualite depend fortement de l'habilete du stratifieur. "
        "Il est adapte pour des series de 500 a 800 pieces/moule/an."))
    doc.add(out)
    fig(doc, "fig_III_01.png", "Fig. III-01 - Moule pour stratification")
    fig(doc, "fig_III_02.png",
        "Fig. III-02 - Principe de la stratification au contact")

    out = []
    out.append(heading3("3.1.2  Moulage par Projection Simultanee"))
    out.append(body(
        "Ce procede semi-mecanise utilise une machine de projection qui "
        "coupe simultanement le roving de verre, melange la resine et le "
        "catalyseur, et projette le tout sur le moule ouvert. L'operateur "
        "compacte ensuite au debulleur. Cette methode est plus productive "
        "que le contact manuel, mais conduit a des taux de fibres moins "
        "eleves et des orientations aleatoires."))
    doc.add(out)
    fig(doc, "fig_III_03.png", "Fig. III-03 - Machine de projection")
    fig(doc, "fig_III_04.png", "Fig. III-04 - Pistolet de projection")
    fig(doc, "fig_III_05.png",
        "Fig. III-05 - Principe de la projection simultanee")

    out = []
    out.append(heading2("3.2  Procedes Moyenne Serie"))
    out.append(heading3("3.2.1  Moulage par Injection de Resine (RTM)"))
    out.append(body(
        "Le Resin Transfer Moulding (RTM) est un procede en moule ferme. "
        "Une preforme de renfort sec est deposee dans le moule, puis une "
        "resine liquide a basse viscosite est injectee sous faible "
        "pression (1 a 10 bars) pour impregner le renfort. Ce procede "
        "permet d'obtenir des pieces aux deux faces d'aspect, avec des "
        "taux de fibres eleves et une faible teneur en styrene emis."))
    doc.add(out)
    fig(doc, "fig_III_06.png", "Fig. III-06 - Moulage RTM")
    fig(doc, "fig_III_07.png", "Fig. III-07 - Machine d'injection RTM")
    fig(doc, "fig_III_08.png", "Fig. III-08 - Principe du moulage RTM")

    out = []
    out.append(heading3("3.2.2  Moulage par Compression a Froid"))
    out.append(body(
        "Dans ce procede, le renfort pre-impregne ou impregne sur place "
        "est comprime entre deux demi-moules montes sur une presse. La "
        "pression mecanique assure l'impregnation complete et chasse les "
        "bulles. La reticulation s'effectue a froid ou legerement en "
        "temperature grace a la chaleur exothermique de la "
        "polymerisation. Il est adapte aux pieces de carrosserie de bus, "
        "de camions ou de vehicules industriels."))
    doc.add(out)
    fig(doc, "fig_III_09.png",
        "Fig. III-09 - Equipement de compression a froid")
    fig(doc, "fig_III_10.png",
        "Fig. III-10 - Principe de la compression a froid")
    fig(doc, "fig_III_11.png",
        "Fig. III-11 - Pavillon de camion en composite")

    out = []
    out.append(heading3("3.2.3  Moulage par Compression a Chaud (SMC/BMC)"))
    out.append(body(
        "Les feuilles SMC (Sheet Moulding Compound) ou les blocs BMC "
        "(Bulk Moulding Compound) contenant deja la resine, les charges "
        "et les renforts courts sont places dans un moule chauffe "
        "(140-160 C) et comprimes a des pressions de 50-100 bars. Ce "
        "procede offre une excellente repetabilite et est tres adapte a "
        "la production en serie de pieces automobiles standardisees."))
    doc.add(out)
    fig(doc, "fig_III_12.png", "Fig. III-12 - Compression a chaud (SMC)")

    out = []
    out.append(heading2("3.3  Procedes Grande Serie"))
    out.append(heading3("3.3.1  Moulage par Injection Haute Pression"))
    out.append(body(
        "Sur des presses d'injection conventionnelles, la matiere "
        "thermoplastique est fondue dans une vis de plastification "
        "chauffee, puis injectee a haute pression (150-180 bars) dans un "
        "moule ferme regule entre 150 et 160 C. Ce procede est le plus "
        "automatise et le plus productif, permettant des cadences de "
        "plusieurs centaines de pieces par heure pour des geometries "
        "complexes."))
    out.append(spacer(1))
    out.append(body(
        "Pour les composites a renfort long (LFT - Long Fiber "
        "Thermoplastic), des techniques specifiques permettent de "
        "conserver des fibres de 10 a 50 mm dans la piece finale, "
        "ameliorant significativement les proprietes mecaniques par "
        "rapport aux thermoplastiques charges de fibres courtes."))
    doc.add(out)
    fig(doc, "fig_III_13.png", "Fig. III-13 - Machine d'injection HP")
    fig(doc, "fig_III_14.png",
        "Fig. III-14 - Cycle de moulage par injection HP")

    out = []
    out.append(heading2("3.4  Procedes de Moulage en Continu"))
    out.append(heading3("3.4.1  Pultrusion"))
    out.append(body(
        "La pultrusion est le seul procede continu de fabrication de "
        "profiles composites a section constante. Les renforts (rovings, "
        "mats, tissus) sont tires a travers un bain de resine pour etre "
        "impregnes, puis passent dans une filiere chauffee ou la "
        "polymerisation s'effectue simultanement au formage. Des vitesses "
        "de 0.5 a 5 m/min sont couramment atteintes."))
    out.append(spacer(1))
    out.append(body(
        "Les produits pultrudes (profiles structuraux, barres d'armature, "
        "lames de ressort, cables) presentent un taux de fibres tres "
        "eleve (jusqu'a 80 % en volume) dans la direction principale, "
        "d'ou leurs proprietes mecaniques axiales remarquables."))
    doc.add(out)
    fig(doc, "fig_III_15.png", "Fig. III-15 - Principe de la pultrusion")
    fig(doc, "fig_III_16.png", "Fig. III-16 - Profiles pultrudes")

    out = []
    out.append(heading2("3.5  Structure des Pieces Composites"))
    out.append(body(
        "Les pieces composites peuvent etre realisees selon trois "
        "architectures structurales, chacune adaptee a des sollicitations "
        "specifiques :"))
    out.append(heading3("3.5.1  Structures Monocouches"))
    out.append(body(
        "Un monocouche (ou pli) est l'unite elementaire : fibres "
        "orientees dans une direction precise, noyees dans la matrice. "
        "Ses proprietes sont fortement anisotropes : excellentes dans la "
        "direction des fibres, beaucoup plus faibles "
        "perpendiculairement."))
    doc.add(out)
    fig(doc, "fig_III_17.png", "Fig. III-17 - Structure monocouche")

    out = []
    out.append(heading3("3.5.2  Structures Stratifiees"))
    out.append(body(
        "Un stratifie est un empilement ordonne de plis d'orientations "
        "differentes. Le concepteur choisit la sequence d'empilement "
        "pour optimiser la reponse mecanique dans toutes les directions "
        "de sollicitation. La theorie des plaques stratifiees (CLT) "
        "permet de predire les rigidites et les deformations d'un "
        "stratifie a partir des proprietes de ses plis."))
    doc.add(out)
    fig(doc, "fig_III_18.png", "Fig. III-18 - Plaque stratifiee")

    out = []
    out.append(heading3("3.5.3  Structures Sandwich"))
    out.append(body(
        "Les structures sandwich associent deux peaux minces et rigides "
        "(composites stratifies) a une ame legere epaisse (mousse PVC, "
        "nid d'abeille en aluminium ou Nomex, balsa). Ce concept "
        "maximise la rigidite en flexion a masse minimale - principe "
        "directement issu de la poutre en I. Les structures sandwich "
        "sont omnipresentes dans les panneaux d'avion, les coques de "
        "bateau, les pales d'helicoptere et les planchers de bus."))
    doc.add(out)
    fig(doc, "fig_III_19.png", "Fig. III-19 - Structure sandwich")
    doc.add(page_break())


# ─── CHAPITRE 4 ──────────────────────────────────────────────────────────────


def build_chap4(doc):
    out = []
    out.extend(chapter_title_pages(
        "4", "Les Composites dans l'Industrie",
        "Nautique - Aeronautique - Automobile - BTP"
    ))
    out.append(heading1("4. LES COMPOSITES DANS L'INDUSTRIE"))
    out.append(body(
        "Depuis leur industrialisation dans les annees 1950, les materiaux "
        "composites ont revolutionne de nombreux secteurs. Leur "
        "combinaison unique de legerete, resistance et durabilite les "
        "positionne aujourd'hui comme des materiaux incontournables pour "
        "repondre aux defis modernes : reduction de l'empreinte carbone, "
        "amelioration des performances et adaptation a des environnements "
        "extremes."))
    doc.add(out)

    # 4-sectors header table
    sec_cells = []
    colors = [NAVY, STEEL, GREEN, ORANGE]
    titles = ["NAUTIQUE", "AERONAUTIQUE", "AUTOMOBILE", "BTP / GENIE CIVIL"]
    for i, (col, title) in enumerate(zip(colors, titles)):
        sec_cells.append(cell(
            [paragraph(run(title, font="Arial", size=20, bold=True,
                           color=WHITE), alignment="center")],
            width=2256 if i < 3 else 2258,
            shading=col,
            borders={"top": {"color": STEEL, "sz": 4},
                     "left": {"color": STEEL, "sz": 4},
                     "bottom": {"color": STEEL, "sz": 4},
                     "right": {"color": STEEL, "sz": 4}},
            margins={"top": 120, "bottom": 120, "left": 100, "right": 100},
        ))
    doc.add(table([table_row(sec_cells)],
                  widths=[2256, 2256, 2256, 2258]))
    doc.add(spacer(1))

    out = []
    out.append(heading2("4.1  Industrie Nautique"))
    out.append(body(
        "Le secteur nautique a ete l'un des premiers a adopter massivement "
        "les composites a matrice polyester et fibre de verre, des les "
        "annees 1960. Aujourd'hui, les composites haute performance "
        "(carbone-epoxy, aramide) ont envahi la voile de competition, "
        "la plaisance haut de gamme et la construction de navires "
        "militaires."))
    out.append(spacer(1))
    out.append(body(
        "Les avantages des composites en milieu marin sont multiples : "
        "insensibilite a la corrosion marine, entretien minimal (pas de "
        "peinture anti-corrosion), fabrication de coques monocoques en "
        "une seule piece, reduction de masse favorable a la consommation "
        "de carburant et a la vitesse. Les polymeres renforces de fibres "
        "(PRF) generent egalement moins de bruit sous-marin que l'acier, "
        "preservant ainsi la faune marine."))
    doc.add(out)
    fig(doc, "fig_IV_01.png", "Fig. IV-01 - PRF en construction navale")

    out = []
    out.append(body(
        "Parmi les exemples emblematiques, le M80 Stiletto est le plus "
        "grand bateau en fibre de carbone jamais construit en Amerique : "
        "une coque de 27 metres en carbone-epoxy pour une masse totale "
        "de seulement 195 tonnes, soit une reduction de 30 % par rapport "
        "a une construction en aluminium equivalente."))
    doc.add(out)
    fig(doc, "fig_IV_02.png", "Fig. IV-02 - M80 Stiletto")

    out = []
    out.append(heading2("4.2  Industrie Aeronautique"))
    out.append(body(
        "L'aeronautique constitue le secteur le plus exigeant en termes "
        "de rapport resistance/poids. C'est egalement celui qui a le plus "
        "contribue au developpement des composites haute performance "
        "depuis les annees 1970. La competition permanente pour reduire "
        "la consommation de carburant et augmenter les performances a "
        "ete le moteur principal de l'innovation."))
    out.append(spacer(1))
    out.append(body(
        "Le tournant historique a ete franchi avec le Boeing 787 "
        "Dreamliner, premier avion commercial dont 50 % de la masse "
        "structurale est en materiaux composites - principalement des "
        "stratifies carbone-epoxy et des structures sandwich carbone. "
        "Cette percee a permis une reduction de consommation de "
        "carburant de 20 % par rapport a des avions de generation "
        "precedente de meme capacite."))
    doc.add(out)
    fig(doc, "fig_IV_03.png", "Fig. IV-03 - Repartition des materiaux 787")

    out = []
    out.append(body(
        "Le choix des materiaux composites pour l'aeronautique obeit a "
        "des criteres stricts et multidimensionnels :"))
    out.append(numbered("Definir les exigences de performance "
                        "(resistance, rigidite, tolerance aux dommages, "
                        "duree de vie en fatigue)"))
    out.append(numbered("Identifier l'environnement de service "
                        "(temperature, humidite, gradient thermique, "
                        "sollicitations dynamiques)"))
    out.append(numbered("Selectionner le renfort adapte : carbone pour "
                        "les structures primaires, verre pour les "
                        "radomes, aramide pour les protections"))
    out.append(numbered("Choisir la resine selon la temperature de "
                        "service requise (epoxyde jusqu'a 120 C, "
                        "bismaleimide jusqu'a 200 C, polyimide au-dela)"))
    out.append(numbered("Optimiser le procede de fabrication (drapage "
                        "manuel, infusion, autoclave, placement "
                        "automatise de fibres ATL/AFP)"))
    out.append(numbered("Evaluer le cout total de cycle de vie, incluant "
                        "fabrication, maintenance et fin de vie"))
    out.append(numbered("Valider la conformite aux exigences des "
                        "autorites de certification (EASA, FAA)"))
    doc.add(out)
    fig(doc, "fig_IV_04.png",
        "Fig. IV-04 - Sollicitations sur la structure d'un avion")

    out = []
    out.append(body(
        "Les avions militaires exploitent egalement les composites a "
        "grande echelle. Le bombardier furtif B-2 Spirit, par exemple, "
        "utilise des stratifies fibre de verre/epoxyde et "
        "graphite/epoxyde pour ses ailes, ces materiaux contribuant a "
        "la fois a la reduction de signature radar et a la legerete de "
        "la structure."))
    doc.add(out)
    fig(doc, "fig_IV_05.png", "Fig. IV-05 - Bombardier furtif B-2")

    out = []
    out.append(heading2("4.3  Industrie Automobile"))
    out.append(body(
        "L'automobile est l'un des marches de croissance les plus "
        "importants pour les materiaux composites, sous la double "
        "pression des reglementations sur les emissions de CO2 et de la "
        "generalisation des vehicules electriques dont l'autonomie depend "
        "directement de la masse embarquee."))
    out.append(spacer(1))
    out.append(body(
        "Trois familles de materiaux composites dominent les applications "
        "automobiles :"))
    out.append(heading3("4.3.1  Composites Carbone-Epoxyde"))
    out.append(body(
        "Reserves aux vehicules premium et de competition (BMW Serie i, "
        "McLaren, Ferrari, Lamborghini), ces composites permettent des "
        "reductions de masse de 30 a 50 % sur les pieces structurelles "
        "(caisse, capot, toit, chassis monocoque). Leur cout reste eleve "
        "(matiere + mise en oeuvre), mais les progres des techniques "
        "HP-RTM et des pre-impregnes a cuisson rapide (snap-cure) ouvrent "
        "la voie a une diffusion plus large."))
    doc.add(out)
    fig(doc, "fig_IV_06.png", "Fig. IV-06 - Carbone en automobile")

    out = []
    out.append(heading3("4.3.2  Composites Verre-Polymere"))
    out.append(body(
        "Plus abordables et plus repandus, les composites verre-polyester "
        "ou verre-polypropylene constituent la grande majorite des "
        "pieces composites dans les vehicules de serie. Pare-chocs, "
        "hayon, ailes, plancher de coffre, couvercle d'airbag sont autant "
        "d'exemples. Ils permettent une reduction de masse de 20 a 30 % "
        "par rapport aux pieces acier et s'affranchissent de la "
        "corrosion."))
    doc.add(out)
    fig(doc, "fig_IV_07.png",
        "Fig. IV-07 - Reparation carrosserie en fibre de verre")
    fig(doc, "fig_IV_08.png",
        "Fig. IV-08 - Plastiques en securite passive automobile")

    out = []
    out.append(heading3("4.3.3  Thermoplastiques Renforces (LFT/GMT)"))
    out.append(body(
        "Les granules thermoplastiques charges de fibres longues (LFT) "
        "ou les mats de verre impregnes de polypropylene (GMT) permettent "
        "une production rapide en grande serie par pressage a chaud. On "
        "les retrouve dans les planchettes de bord, les supports de "
        "batterie, les renforts de portieres et diverses pieces "
        "semi-structurelles."))
    out.append(spacer(1))
    out.append(body(
        "A l'horizon 2030, les analystes anticipent que les composites "
        "representeront jusqu'a 25 % de la masse d'un vehicule moyen, "
        "contre environ 10 % aujourd'hui, sous l'impulsion de "
        "l'electrification et du durcissement des normes d'emissions."))

    out.append(heading2("4.4  BTP et Genie Civil"))
    out.append(body(
        "Dans le batiment et les travaux publics, les composites trouvent "
        "des applications croissantes pour le renforcement et la "
        "rehabilitation des structures existantes. Leur resistance a la "
        "corrosion les rend particulierement adaptes aux environnements "
        "agressifs (milieu marin, zones chimiquement polluees, ambiances "
        "humides)."))
    out.append(spacer(1))
    out.append(body("Les applications actuelles les plus developpees "
                    "incluent :"))
    out.append(bullet("Renforcement en flexion et en cisaillement des "
                       "poutres et dalles en beton arme (collage de "
                       "lamelles CFRP ou encollage de tissus)"))
    out.append(bullet("Confinement des poteaux en beton pour ameliorer "
                       "leur ductilite sismique (chemisage de CFRP ou "
                       "GFRP)"))
    out.append(bullet("Armatures composites (barres FRP) comme "
                       "alternative aux armatures acier dans les betons "
                       "exposes a la corrosion"))
    out.append(bullet("Tabliers de ponts entierement en composites "
                       "(passerelles pietonnes, ponts routiers legers)"))
    out.append(bullet("Profils structuraux pultrudes pour les structures "
                       "legeres industrielles"))
    out.append(spacer(1))
    out.append(body(
        "L'un des defis majeurs reste la durabilite a long terme : les "
        "effets combines des UV, de l'humidite, des cycles thermiques et "
        "des charges de service sur les proprietes des composites colles "
        "au beton font l'objet de nombreux programmes de recherche dans "
        "le monde."))
    doc.add(out)
    fig(doc, "fig_IV_09.png", "Fig. IV-09 - Renforts FRP en BTP")
    doc.add(page_break())


# ─── CHAPITRE 5 ──────────────────────────────────────────────────────────────


def build_chap5(doc):
    out = []
    out.extend(chapter_title_pages(
        "5", "Les Endommagements et les Limites des Composites",
        "Mecanismes - Detection - Maitrise"
    ))
    out.append(heading1(
        "5. LES ENDOMMAGEMENTS ET LES LIMITES DES COMPOSITES"))
    out.append(body(
        "Malgre leurs performances exceptionnelles, les materiaux "
        "composites presentent une physique de l'endommagement complexe "
        "et fondamentalement differente de celle des materiaux "
        "metalliques. La ou un metal se deforme plastiquement avant de "
        "rompre, un composite accumule un ensemble de micro-endommagements "
        "qui interagissent et peuvent rester invisibles a l'oeil nu "
        "jusqu'a la rupture catastrophique. Comprendre ces mecanismes est "
        "indispensable pour concevoir des structures sures et durables."))
    out.append(spacer(1))
    out.append(info_box(
        "L'endommagement d'un composite est multi-echelle : il commence "
        "a l'echelle microscopique (fissures matricielles, decohesions) "
        "et progresse jusqu'a l'echelle structurelle (delaminages, "
        "ruptures de fibres). Un composite peut perdre jusqu'a 50 % de "
        "sa raideur sans presenter de fissure visible en surface."))
    out.append(spacer(1))

    out.append(heading2("5.1  Mecanismes d'Endommagement Microscopiques"))
    out.append(body(
        "A l'echelle de la microstructure, on distingue quatre modes "
        "principaux d'endommagement, qui se manifestent generalement de "
        "maniere sequentielle et interactive."))
    out.append(spacer(1))
    doc.add(out)
    fig_placeholder(doc,
        "Fig. V-01 - Les quatre modes d'endommagement microscopiques d'un composite",
        "Fig. V-01 - Modes d'endommagement : (a) fissuration matricielle, "
        "(b) decohesion fibre-matrice, (c) rupture de fibres, (d) delaminage")

    out = []
    out.append(heading3("5.1.1  Fissuration de la Matrice"))
    out.append(body(
        "Premier mode d'endommagement a apparaitre, la fissuration "
        "matricielle (matrix cracking) resulte des contraintes "
        "transversales qui s'exercent dans les plis desorientes par "
        "rapport a la sollicitation principale. Ces fissures, "
        "perpendiculaires aux fibres, se developpent dans des plis a 90 "
        "degres des que la deformation atteint typiquement 0,4 % a 0,6 % "
        "pour un epoxyde. Bien que peu critiques pour la rigidite "
        "globale, elles constituent les sites privilegies d'amorcage des "
        "autres modes d'endommagement."))

    out.append(heading3("5.1.2  Decohesion Fibre-Matrice"))
    out.append(body(
        "La decohesion fibre-matrice (debonding) se produit lorsque "
        "l'interface entre la fibre et la resine cede sous l'effet du "
        "cisaillement. La qualite de cette interface - qui depend du "
        "traitement d'ensimage de la fibre et de l'adherence chimique "
        "avec la resine - est determinante pour les performances en "
        "cisaillement et en compression du composite."))

    out.append(heading3("5.1.3  Rupture des Fibres"))
    out.append(body(
        "La rupture des fibres (fiber breakage) intervient lorsque la "
        "contrainte locale dans une fibre depasse sa resistance. Ce mode "
        "est generalement le plus tardif et le plus critique : il signe "
        "la perte de la fonction principale du composite. Les fibres se "
        "rompent rarement de maniere simultanee - leur statistique de "
        "rupture suit generalement une loi de Weibull, traduisant la "
        "dispersion intrinseque des defauts."))

    out.append(heading3("5.1.4  Delaminage"))
    out.append(body(
        "Le delaminage (delamination) est la separation entre deux plis "
        "adjacents. Il s'amorce typiquement aux bords libres, ou des "
        "contraintes interlaminaires (sigma_z, tau_xz, tau_yz) prennent "
        "des valeurs critiques. Le delaminage est particulierement "
        "redoute en aeronautique car il peut se propager rapidement sous "
        "chargement de fatigue ou de compression, conduisant a la ruine "
        "de la structure par flambement local."))
    doc.add(out)
    fig_placeholder(doc,
        "Fig. V-02 - Delaminage entre plis dans un stratifie - observation microscopique",
        "Fig. V-02 - Delaminage entre plis dans un stratifie observe par "
        "microscopie en coupe")

    out = []
    out.append(heading2("5.2  Endommagement par Fatigue"))
    out.append(body(
        "Sous chargement cyclique, les composites presentent un "
        "comportement en fatigue tres different de celui des metaux. La "
        "courbe de Wohler (S-N) d'un composite carbone-epoxy est "
        "generalement plus plate que celle d'un alliage d'aluminium : "
        "pour 10^6 cycles, un composite peut conserver jusqu'a 70 a 80 % "
        "de sa resistance statique, contre 40 a 50 % pour l'aluminium. "
        "Cette tenue exceptionnelle en fatigue est l'une des raisons "
        "majeures du choix des composites en aeronautique."))
    out.append(spacer(1))
    out.append(body("Cependant, l'evolution de l'endommagement en "
                    "fatigue reste complexe : on observe typiquement "
                    "trois phases :"))
    out.append(numbered(
        "Phase initiale (0-10 % de la duree de vie) : developpement "
        "rapide de fissures matricielles et de decohesions, perte de "
        "raideur de l'ordre de 5-10 %."))
    out.append(numbered(
        "Phase stationnaire (10-90 % de la duree de vie) : croissance "
        "lente et progressive du dommage, raideur quasi-stable."))
    out.append(numbered(
        "Phase finale (>90 %) : acceleration brutale de l'endommagement "
        "par accumulation de ruptures de fibres et propagation de "
        "delaminages, conduisant a la ruine."))
    doc.add(out)
    fig_placeholder(doc,
        "Fig. V-03 - Courbes de fatigue S-N : composite carbone vs alliages metalliques",
        "Fig. V-03 - Comparaison des courbes de fatigue S-N : composite "
        "carbone-epoxyde vs alliages d'aluminium et acier")

    out = []
    out.append(heading2("5.3  Endommagement par Impact"))
    out.append(body(
        "L'impact constitue l'une des sollicitations les plus critiques "
        "pour un composite stratifie. Contrairement aux metaux qui "
        "absorbent l'energie par deformation plastique localisee, les "
        "composites dissipent l'energie d'impact par creation de "
        "dommages internes etendus, souvent invisibles depuis la "
        "surface."))
    out.append(spacer(1))
    out.append(body("On distingue trois regimes d'impact selon "
                    "l'energie incidente :"))
    out.append(bullet(
        "BVID (Barely Visible Impact Damage) : dommage a peine visible, "
        "energie typiquement < 35 J. La surface ne presente qu'une "
        "indentation millimetrique, mais l'interieur peut contenir des "
        "delaminages s'etendant sur plusieurs centimetres."))
    out.append(bullet(
        "VID (Visible Impact Damage) : dommage visible, energie 35 a "
        "100 J. Une fissure ou enfoncement est observable sur la peau "
        "impactee, et le dommage interne est etendu."))
    out.append(bullet(
        "Perforation : energie > 100 J typiquement. Trou traversant "
        "avec dommage peripherique etendu."))
    out.append(spacer(1))
    out.append(body(
        "Les BVID representent un enjeu majeur de securite : ils "
        "peuvent considerablement reduire la resistance residuelle "
        "(jusqu'a 50 % en compression) tout en restant indetectables "
        "par inspection visuelle de routine. C'est pourquoi les "
        "structures aeronautiques composites sont dimensionnees avec "
        "des facteurs de securite prenant en compte la presence "
        "possible d'un BVID."))
    doc.add(out)
    fig_placeholder(doc,
        "Fig. V-04 - Cartographie d'un dommage par impact : BVID en surface vs etendue interne",
        "Fig. V-04 - Dommage par impact basse vitesse : surface impactee "
        "(indentation faible) et etendue interne du delaminage")

    out = []
    out.append(heading2("5.4  Vieillissement Environnemental"))
    out.append(body(
        "Les performances des composites evoluent au cours du temps "
        "sous l'effet des sollicitations environnementales. Les "
        "principaux facteurs de vieillissement sont l'humidite, la "
        "temperature, le rayonnement UV, les agents chimiques et les "
        "chocs thermiques."))

    out.append(heading3("5.4.1  Effets de l'Humidite"))
    out.append(body(
        "L'absorption d'eau dans une matrice epoxyde peut atteindre 1 a "
        "4 % en masse a saturation. Cette humidification provoque "
        "plusieurs phenomenes : plastification de la matrice (chute de "
        "Tg de 10 a 30 C), gonflement (avec contraintes internes), "
        "hydrolyse partielle des liaisons chimiques, et fragilisation "
        "de l'interface fibre-matrice. Le module de cisaillement "
        "transverse peut chuter de 30 a 50 % en condition saturee."))
    doc.add(out)
    fig_placeholder(doc,
        "Fig. V-05 - Cinetique de prise d'eau d'un stratifie carbone-epoxyde",
        "Fig. V-05 - Courbe d'absorption d'eau (loi de Fick) pour un "
        "stratifie carbone-epoxyde immerge")

    out = []
    out.append(heading3("5.4.2  Effets Thermiques"))
    out.append(body(
        "Les cycles thermiques generent des contraintes internes du "
        "fait des coefficients de dilatation tres differents entre "
        "fibres (proches de zero pour le carbone) et matrice "
        "(50-80 x 10^-6 /C). Ces contraintes peuvent amorcer des "
        "microfissures matricielles, particulierement dans les "
        "structures soumises a de forts gradients thermiques (rentree "
        "atmospherique, fuselage avion, structures spatiales)."))

    out.append(heading3("5.4.3  Effets du Rayonnement UV"))
    out.append(body(
        "Le rayonnement ultraviolet provoque la photodegradation des "
        "polymeres en surface, se traduisant par un jaunissement, une "
        "perte de brillance et une fragilisation superficielle. Pour "
        "les pieces exposees (coques de bateau, eoliennes, structures "
        "exterieures), des couches de protection (gel-coat, peintures "
        "UV) sont systematiquement appliquees."))

    out.append(heading2("5.5  Methodes de Controle Non Destructif (CND)"))
    out.append(body(
        "La detection des endommagements internes est indispensable "
        "tout au long du cycle de vie d'une piece composite. Plusieurs "
        "techniques de controle non destructif (CND) sont mises en "
        "oeuvre, chacune adaptee a un type de defaut particulier :"))
    out.append(spacer(1))
    out.append(bullet(
        "Ultrasons (US) : la technique la plus utilisee. Detecte "
        "delaminages, porosites, inclusions et defauts d'impregnation. "
        "Resolution typique 0,5 mm. Methodes A-scan, B-scan, C-scan."))
    out.append(bullet(
        "Radiographie X : detecte les defauts denses (corps etrangers, "
        "ruptures de fibres) mais peu sensible aux delaminages."))
    out.append(bullet(
        "Thermographie infrarouge : excitation thermique pulsee "
        "permettant de detecter les defauts proches de la surface par "
        "leur signature thermique."))
    out.append(bullet(
        "Emission acoustique : ecoute des micro-ruptures pendant un "
        "essai mecanique, utile pour le suivi de structures en service."))
    out.append(bullet(
        "Shearographie : interferometrie laser detectant les variations "
        "de deformation autour des defauts sous chargement."))
    doc.add(out)
    fig_placeholder(doc,
        "Fig. V-06 - Cartographie d'un defaut interne par thermographie infrarouge",
        "Fig. V-06 - Cartographie thermographique d'un defaut interne dans un panneau composite")
    fig_placeholder(doc,
        "Fig. V-07 - Synthese des principales methodes de CND pour composites",
        "Fig. V-07 - Comparatif des methodes de CND : domaines d'application et types de defauts detectes")

    out = []
    out.append(heading2("5.6  Limites des Materiaux Composites"))
    out.append(body(
        "Au-dela des problematiques d'endommagement, les composites "
        "presentent un certain nombre de limitations intrinseques qu'il "
        "convient de connaitre pour faire un choix materiau pertinent."))
    out.append(spacer(1))
    out.append(body_bold(
        "Cout eleve : ",
        "le prix au kilogramme d'un composite carbone-epoxy peut etre "
        "10 a 50 fois superieur a celui d'un acier de construction. Ce "
        "surcout n'est justifie que lorsque le gain de masse apporte "
        "une valeur fonctionnelle elevee (carburant economise en "
        "aeronautique, autonomie en automobile electrique)."))
    out.append(body_bold(
        "Anisotropie : ",
        "les proprietes d'un composite varient fortement selon la "
        "direction. Un calcul mecanique exhaustif est necessaire pour "
        "chaque direction de sollicitation, alors qu'un metal isotrope "
        "se caracterise par un seul module de Young."))
    out.append(body_bold(
        "Difficulte de reparation : ",
        "contrairement aux metaux qui peuvent etre soudes ou rivetes, "
        "la reparation d'un composite necessite des operations "
        "delicates de stratification additionnelle (patch repair, scarf "
        "repair) avec procedures qualifiees."))
    out.append(body_bold(
        "Recyclage limite : ",
        "les composites thermodurcissables ne peuvent pas etre refondus. "
        "Les techniques actuelles (broyage et reutilisation comme "
        "charge, pyrolyse, solvolyse) ne recuperent qu'une fraction de "
        "la valeur initiale du materiau."))
    out.append(body_bold(
        "Sensibilite environnementale : ",
        "vieillissement humide, UV, temperature cyclique necessitent "
        "des protections et des surdimensionnements."))
    out.append(body_bold(
        "Inspection complexe : ",
        "le controle des structures composites en service exige des "
        "techniques CND avancees et couteuses, avec un nombre de "
        "defauts a surveiller plus grand que pour un metal."))
    doc.add(out)
    fig_placeholder(doc,
        "Fig. V-08 - Synthese des avantages et limites des composites",
        "Fig. V-08 - Bilan synthetique : atouts vs limites des materiaux composites")

    doc.add(page_break())


# ─── CHAPITRE 6 ──────────────────────────────────────────────────────────────


def build_chap6(doc):
    out = []
    out.extend(chapter_title_pages(
        "6", "Domaines d'Utilisation des Composites dans l'Industrie",
        "Energie - Spatial - Medical - Sport - Defense"
    ))
    out.append(heading1(
        "6. DOMAINES D'UTILISATION DES COMPOSITES DANS L'INDUSTRIE"))
    out.append(body(
        "Au-dela des secteurs traditionnels du nautisme, de "
        "l'aeronautique, de l'automobile et du genie civil detailles au "
        "chapitre 4, les materiaux composites se sont massivement "
        "deployes dans une multitude de domaines specialises. Leur "
        "capacite a associer legerete, resistance et fonctions avancees "
        "(transparence aux ondes, bio-compatibilite, isolation, etc.) "
        "en a fait des materiaux de reference pour repondre aux defis "
        "technologiques les plus pointus du XXIe siecle."))
    out.append(spacer(1))
    out.append(info_box(
        "Selon l'etude de marche JEC Composites 2023, le marche mondial "
        "des composites represente plus de 100 milliards de dollars, "
        "avec un taux de croissance annuel de 6 a 8 % attendu jusqu'en "
        "2030. Les domaines de croissance les plus dynamiques sont "
        "l'eolien, l'hydrogene, l'aerospatial et le medical."))
    out.append(spacer(1))

    out.append(heading2("6.1  Energies Renouvelables"))
    out.append(body(
        "Le secteur des energies renouvelables est devenu le premier "
        "consommateur mondial de fibres de verre et l'un des plus "
        "importants pour les fibres de carbone. Les composites y "
        "repondent a des exigences de legerete, de durabilite "
        "environnementale (>20 ans en service), et de fabrication de "
        "pieces de tres grande dimension."))

    out.append(heading3("6.1.1  Energie Eolienne"))
    out.append(body(
        "Les pales d'eoliennes sont l'application phare des composites "
        "en energie. Une pale moderne mesure 60 a 110 metres de long et "
        "pese 15 a 35 tonnes. Sa structure est typiquement constituee "
        "de stratifies verre-epoxyde ou verre-polyester pour les zones "
        "courantes, et de carbone-epoxyde dans les longerons (spar "
        "caps) supportant les efforts de flexion. Le procede d'infusion "
        "sous vide (VARTM) permet la fabrication monobloc de pieces "
        "aussi imposantes."))
    doc.add(out)
    fig_placeholder(doc,
        "Fig. VI-01 - Structure d'une pale d'eolienne moderne en composites",
        "Fig. VI-01 - Pale d'eolienne 80 m : longerons carbone, peau "
        "verre-epoxyde, mousse PVC en ame")

    out = []
    out.append(heading3("6.1.2  Energie Solaire et Photovoltaique"))
    out.append(body(
        "Les composites trouvent des applications dans les structures "
        "de support des panneaux photovoltaiques (cadres legers et "
        "resistants a la corrosion), dans les trackers solaires "
        "(structures mobiles legeres suivant la course du soleil), et "
        "dans les centrales solaires a concentration (miroirs "
        "paraboliques composites). Leur interet est double : reduire "
        "la masse a supporter par les fondations et garantir une duree "
        "de vie de 25-30 ans en environnement exterieur."))

    out.append(heading3("6.1.3  Hydrogene et Stockage Energetique"))
    out.append(body(
        "Les reservoirs d'hydrogene sous haute pression (350 a 700 "
        "bars) destines aux vehicules a pile a combustible sont "
        "obligatoirement realises en composites bobines. On distingue "
        "quatre types :"))
    out.append(bullet("Type I : acier integral (lourd, peu adapte a "
                       "la mobilite)."))
    out.append(bullet("Type II : liner metallique avec frettage "
                       "composite equatorial."))
    out.append(bullet("Type III : liner metallique avec composite "
                       "integral (carbone)."))
    out.append(bullet(
        "Type IV : liner polymere avec coque composite carbone - le "
        "plus performant, utilise sur les voitures a hydrogene (Toyota "
        "Mirai, Hyundai Nexo)."))
    doc.add(out)
    fig_placeholder(doc,
        "Fig. VI-02 - Reservoir d'hydrogene type IV : liner polymere + bobinage carbone",
        "Fig. VI-02 - Architecture d'un reservoir d'hydrogene type IV a "
        "enroulement filamentaire carbone")

    out = []
    out.append(heading2("6.2  Industrie Spatiale"))
    out.append(body(
        "Le spatial constitue le secteur le plus exigeant en termes de "
        "rapport rigidite/masse. Chaque kilogramme place en orbite "
        "coutant entre 10 000 et 100 000 dollars selon le lanceur, "
        "l'allegement des structures est un imperatif economique "
        "majeur. Les composites carbone-epoxyde et carbone-cyanate "
        "ester representent typiquement 60 a 80 % de la masse "
        "structurale des satellites modernes."))
    out.append(spacer(1))
    out.append(body("Applications principales :"))
    out.append(bullet("Coiffes et inter-etages de lanceurs (Ariane 6, "
                       "Falcon 9, Vega-C)."))
    out.append(bullet("Tubes et plateformes de satellites en sandwich "
                       "carbone / nid d'abeille aluminium."))
    out.append(bullet("Reflecteurs d'antennes spatiales en stratifie "
                       "carbone tres haut module."))
    out.append(bullet("Panneaux solaires deployables, mats, bras "
                       "articules."))
    out.append(bullet("Tuyeres et corps de moteurs-fusees (composites "
                       "C/C, C/SiC)."))
    doc.add(out)
    fig_placeholder(doc,
        "Fig. VI-03 - Structure d'un satellite : elements en composites carbone",
        "Fig. VI-03 - Cartographie des elements composites dans un satellite "
        "de telecommunication")

    out = []
    out.append(heading2("6.3  Transport Ferroviaire"))
    out.append(body(
        "Le ferroviaire moderne (TGV, Shinkansen, metros automatiques) "
        "integre de plus en plus de composites pour repondre aux "
        "objectifs de reduction de masse, d'amelioration de "
        "l'aerodynamique et de l'esthetique. La face avant des trains "
        "a grande vitesse est typiquement realisee en sandwich "
        "verre-epoxyde / mousse, offrant a la fois resistance aux "
        "chocs (oiseaux, projectiles), absorption d'energie et "
        "possibilite de formes complexes."))
    out.append(spacer(1))
    out.append(body(
        "Autres applications : carenages aerodynamiques, conduits "
        "d'air, planchers interieurs alleges, sieges, bogies. Les "
        "contraintes specifiques au ferroviaire incluent la resistance "
        "au feu (norme EN 45545), la durabilite 30 ans, et les couts "
        "de production en serie moderee (50 a 500 unites par modele)."))
    doc.add(out)
    fig_placeholder(doc,
        "Fig. VI-04 - Face avant aerodynamique d'un TGV en composite",
        "Fig. VI-04 - Nez de TGV en sandwich verre-epoxyde / mousse - "
        "fabrication par infusion")

    out = []
    out.append(heading2("6.4  Medical et Biomedical"))
    out.append(body(
        "Les composites s'imposent progressivement dans le medical pour "
        "leurs proprietes uniques : transparence aux rayons X, "
        "bio-compatibilite, legerete pour les protheses portees au "
        "quotidien, et possibilite d'imprimer des geometries "
        "complexes."))
    out.append(spacer(1))
    out.append(body("Applications majeures :"))
    out.append(bullet(
        "Protheses de membres (jambes, bras) en carbone-epoxyde, "
        "permettant un retour d'energie elastique appreciable pour les "
        "amputes et sportifs paralympiques."))
    out.append(bullet(
        "Plaques et tables de radiographie radio-transparentes "
        "(verre-epoxyde, fibres aramide)."))
    out.append(bullet(
        "Implants orthopediques et plaques de fixation osseuses en "
        "composites carbone-PEEK, dont le module est proche de celui "
        "de l'os cortical (~20 GPa), evitant le phenomene de stress "
        "shielding."))
    out.append(bullet("Fauteuils roulants, deambulateurs et ortheses "
                       "legeres."))
    out.append(bullet("Boitiers de defibrillateurs externes, tables "
                       "d'operation, supports radiologiques."))
    doc.add(out)
    fig_placeholder(doc,
        "Fig. VI-05 - Prothese de course en fibre de carbone et plaque osseuse en PEEK-carbone",
        "Fig. VI-05 - Applications biomedicales : prothese de course "
        "carbone et plaque de fixation osseuse PEEK-carbone")

    out = []
    out.append(heading2("6.5  Sport et Loisirs"))
    out.append(body(
        "Le sport de haut niveau a ete l'un des moteurs historiques de "
        "la diffusion des composites carbone vers le grand public. "
        "Aujourd'hui, pratiquement tous les equipements sportifs de "
        "performance contiennent des composites :"))
    out.append(spacer(1))
    out.append(bullet(
        "Cadres de velos route, VTT, BMX en carbone monocoque (cadre "
        "<800 g pour un velo route haut de gamme)."))
    out.append(bullet(
        "Raquettes de tennis, badminton et squash en composites "
        "carbone-graphite."))
    out.append(bullet(
        "Cannes a peche, batons de ski, skis et snowboards (couches de "
        "carbone et verre)."))
    out.append(bullet("Arcs et fleches de tir a l'arc."))
    out.append(bullet("Crosses de hockey, battes de baseball, casques."))
    out.append(bullet("Voiles et mats de planche a voile, kitesurf."))
    doc.add(out)
    fig_placeholder(doc,
        "Fig. VI-06 - Equipements sportifs en composites carbone",
        "Fig. VI-06 - Selection d'equipements sportifs en composites "
        "carbone : cadre de velo, raquette, ski")

    out = []
    out.append(heading2("6.6  Defense et Securite"))
    out.append(body(
        "Le secteur de la defense exploite les composites pour trois "
        "fonctions complementaires : reduction de masse des vehicules, "
        "protection balistique, et discretion electromagnetique "
        "(furtivite)."))

    out.append(heading3("6.6.1  Protection Balistique"))
    out.append(body(
        "Les blindages composites combinent typiquement plusieurs "
        "couches : ceramique en face avant (carbure de bore B4C, "
        "carbure de silicium SiC) pour fragmenter le projectile, et "
        "stratifie aramide ou polyethylene ultra haute densite "
        "(UHMWPE, type Dyneema) pour absorber l'energie residuelle. "
        "Cette architecture multicouche offre une resistance "
        "balistique equivalente a l'acier blinde pour 30 a 50 % de "
        "masse en moins."))
    out.append(spacer(1))
    out.append(body(
        "Applications : gilets pare-balles (niveaux NIJ I a IV), "
        "casques militaires (PASGT, ACH), blindage de vehicules (VBL, "
        "VBCI, MRAP), boucliers de protection."))

    out.append(heading3("6.6.2  Furtivite Radar"))
    out.append(body(
        "Les composites carbone et certaines matrices specifiques "
        "(resines absorbantes) permettent de reduire la signature "
        "radar (RCS - Radar Cross Section) des avions et batiments "
        "militaires. Les structures sandwiches multifrequences "
        "combinent absorbants dielectriques et geometries "
        "diffractantes."))
    doc.add(out)
    fig_placeholder(doc,
        "Fig. VI-07 - Casque, gilet pare-balles et blindage composite",
        "Fig. VI-07 - Equipements de protection balistique : casque ACH "
        "et gilet aramide / UHMWPE")

    out = []
    out.append(heading2("6.7  Electronique et Boitiers Industriels"))
    out.append(body(
        "Les composites sont egalement presents dans l'industrie "
        "electronique sous deux angles : comme materiaux structuraux "
        "legers (boitiers d'equipements portables, antennes, drones) "
        "et comme substrats specialises (circuits imprimes rigides "
        "FR-4, substrats hyperfrequences)."))
    out.append(spacer(1))
    out.append(body(
        "Le FR-4, qui constitue plus de 90 % des circuits imprimes "
        "mondiaux, est un composite verre-epoxyde avec retardateur de "
        "flamme. Son module eleve, sa stabilite dimensionnelle et son "
        "faible cout en font le standard mondial. Pour les "
        "applications hyperfrequences (5G, radar, communications "
        "spatiales), des substrats specialises a matrice PTFE (Teflon) "
        "ou cyanate ester sont utilises."))
    doc.add(out)
    fig_placeholder(doc,
        "Fig. VI-08 - Boitier composite d'equipement electronique et circuit imprime FR-4",
        "Fig. VI-08 - Application des composites en electronique : "
        "boitier carbone et substrat FR-4 verre-epoxyde")

    # Synthesis table
    out = []
    out.append(heading2("6.8  Synthese et Perspectives"))
    out.append(body(
        "Le tableau ci-dessous recapitule les principaux composites "
        "utilises selon le secteur industriel, avec leurs criteres de "
        "selection dominants :"))
    out.append(spacer(1))
    doc.add(out)
    doc.add(build_synthesis_table())
    doc.add(figure_caption(
        "Tableau VI-01 - Synthese des composites dominants par secteur industriel"))
    doc.add(spacer(1))
    doc.add(body(
        "Les tendances emergentes pour la decennie a venir incluent : "
        "l'industrialisation des bio-composites (matrices et fibres "
        "bio-sourcees), le developpement de procedes de recyclage "
        "economiquement viables, l'integration de fonctions "
        "intelligentes (capteurs integres, structures "
        "auto-reparantes), et l'utilisation massive de la fabrication "
        "additive composite (impression 3D continu fibre)."))

    doc.add(page_break())


def build_synthesis_table():
    """Tableau VI-01: Synthese des composites par secteur."""
    rows = []
    # Header
    headers = ["Secteur", "Composite dominant", "Critere principal"]
    widths = [2500, 3000, 3526]
    head_cells = []
    for i, h in enumerate(headers):
        head_cells.append(cell(
            [paragraph(run(h, font="Arial", size=20, bold=True, color=WHITE),
                       alignment="center")],
            width=widths[i], shading=NAVY,
            borders={"top": {"color": STEEL, "sz": 4},
                     "left": {"color": STEEL, "sz": 4},
                     "bottom": {"color": STEEL, "sz": 4},
                     "right": {"color": STEEL, "sz": 4}},
            margins={"top": 80, "bottom": 80, "left": 120, "right": 120},
        ))
    rows.append(table_row(head_cells))

    data = [
        ("Eolien", "Verre-epoxyde + carbone",
         "Tres grandes dimensions, durabilite 20+ ans"),
        ("Hydrogene", "Carbone-epoxyde bobine",
         "Pression 700 bars, fatigue cyclique"),
        ("Spatial", "Carbone-cyanate ester / C-C",
         "Rigidite specifique max, stabilite thermique"),
        ("Ferroviaire", "Verre-phenolique",
         "Resistance au feu (EN 45545)"),
        ("Medical", "Carbone-PEEK / aramide",
         "Bio-compatibilite, radio-transparence"),
        ("Sport", "Carbone HR/HM epoxyde",
         "Legerete + retour d'energie"),
        ("Defense", "Aramide + UHMWPE + ceramique",
         "Protection balistique"),
        ("Electronique", "Verre-epoxyde FR-4",
         "Stabilite dimensionnelle, isolation"),
    ]
    for i, (sec, comp, crit) in enumerate(data):
        bg = ACCENT if i % 2 == 0 else WHITE
        c1 = cell([paragraph(run(sec, font="Arial", size=20, bold=True,
                                 color=NAVY))],
                  width=widths[0], shading=bg,
                  borders={"top": {"color": STEEL, "sz": 4},
                           "left": {"color": STEEL, "sz": 4},
                           "bottom": {"color": STEEL, "sz": 4},
                           "right": {"color": STEEL, "sz": 4}},
                  margins={"top": 80, "bottom": 80, "left": 120, "right": 120})
        c2 = cell([paragraph(run(comp, font="Arial", size=20, color=STEEL))],
                  width=widths[1], shading=bg,
                  borders={"top": {"color": STEEL, "sz": 4},
                           "left": {"color": STEEL, "sz": 4},
                           "bottom": {"color": STEEL, "sz": 4},
                           "right": {"color": STEEL, "sz": 4}},
                  margins={"top": 80, "bottom": 80, "left": 120, "right": 120})
        c3 = cell([paragraph(run(crit, font="Arial", size=20, color=BLACK))],
                  width=widths[2], shading=bg,
                  borders={"top": {"color": STEEL, "sz": 4},
                           "left": {"color": STEEL, "sz": 4},
                           "bottom": {"color": STEEL, "sz": 4},
                           "right": {"color": STEEL, "sz": 4}},
                  margins={"top": 80, "bottom": 80, "left": 120, "right": 120})
        rows.append(table_row([c1, c2, c3]))

    return table(rows, widths=widths)


# ─── CONCLUSION ──────────────────────────────────────────────────────────────


def build_conclusion(doc):
    out = []
    out.append(heading1("CONCLUSION GENERALE"))
    out.append(spacer(1))
    out.append(body(
        "Au terme de cette etude, il apparait clairement que les "
        "materiaux composites s'imposent comme l'une des innovations "
        "materielles les plus marquantes du XXe siecle, dont les effets "
        "se prolongent et s'intensifient au XXIe siecle. Leur capacite a "
        "etre \"concus sur mesure\" - en ajustant la nature et "
        "l'orientation du renfort, la formulation de la matrice et le "
        "procede de mise en oeuvre - les distingue fondamentalement de "
        "tout autre materiau d'ingenierie."))
    out.append(spacer(1))
    out.append(body("L'analyse des quatre axes structurant ce memoire "
                    "permet de degager plusieurs enseignements cles :"))
    out.append(spacer(1))
    out.append(numbered(
        "La diversite des familles de composites - des thermodurcissables "
        "aux bio-composites en passant par les CMM - offre un panel de "
        "solutions adapte a quasiment tous les cahiers des charges "
        "industriels, qu'ils soient mecaniques, thermiques, electriques "
        "ou environnementaux."))
    out.append(numbered(
        "La maitrise des constituants - matrice, renfort, additifs - est "
        "la cle de l'ingenierie composite. C'est a ce niveau que se "
        "jouent les compromis fondamentaux entre performance, cout, "
        "masse et durabilite."))
    out.append(numbered(
        "Les procedes de mise en oeuvre ont connu une modernisation "
        "profonde : l'automatisation (AFP, ATL, RTM haute pression) et "
        "la simulation numerique ont permis d'ameliorer la repetabilite, "
        "de reduire les couts et d'elargir les volumes de production."))
    out.append(numbered(
        "Les applications industrielles temoignent d'une adoption "
        "croissante et transversale : de l'aeronautique a l'automobile "
        "en passant par le genie civil, les composites s'affirment "
        "comme des materiaux de reference pour les structures alliant "
        "legerete et performance."))
    out.append(spacer(1))
    out.append(info_box(
        "La transition vers une economie plus durable place les materiaux "
        "composites face a un double defi : reduire leur propre empreinte "
        "environnementale (bio-resines, recyclage thermochimique, "
        "composites biosources) tout en contribuant a la decarbonation "
        "des secteurs qui les utilisent (allegement des vehicules "
        "electriques, eoliennes, structures basse-consommation)."))
    out.append(spacer(1))
    out.append(body(
        "Les perspectives d'evolution sont prometteuses. Le developpement "
        "des composites thermoplastiques haute performance permettra "
        "d'allier les avantages mecaniques des thermodurcissables au "
        "recyclage des thermoplastiques. Les techniques de fabrication "
        "additive (impression 3D de composites) ouvrent de nouvelles "
        "possibilites geometriques. Enfin, l'intelligence artificielle "
        "et le jumeau numerique offrent des outils inedits pour "
        "l'optimisation des structures et la prediction de leur duree "
        "de vie."))
    out.append(spacer(1))
    out.append(body(
        "Ce memoire, bien qu'inscrit dans un cadre bibliographique, pose "
        "les bases d'une reflexion experimentale que nous esperons "
        "poursuivre dans nos travaux futurs, notamment par la "
        "caracterisation mecanique de stratifies verre/epoxyde et "
        "l'etude de l'influence du drapage sur la tolerance aux "
        "dommages."))
    out.append(page_break())
    doc.add(out)


# ─── BIBLIOGRAPHIE ───────────────────────────────────────────────────────────


def build_bibliography(doc):
    out = []
    out.append(paragraph(
        run("REFERENCES BIBLIOGRAPHIQUES", font="Arial", size=32,
            bold=True, color=NAVY, allcaps=True),
        alignment="center", spacing_before=400, spacing_after=400,
    ))
    out.append(paragraph(
        run("", font="Arial", size=22),
        border={"bottom": {"color": STEEL, "sz": 6, "space": 1}},
        spacing_before=0, spacing_after=400,
    ))

    refs = [
        ("[1]", "A. BOUDENNE",
         "Etude experimentale et theorique des proprietes "
         "thermophysiques de materiaux composites a matrice polymere",
         "These de doctorat, Universite Paris XII", "2003"),
        ("[2]", "J.-M. BERTHELOT",
         "Materiaux composites - Comportement mecanique et analyse des "
         "structures (5e ed.)", "Lavoisier, Paris", "2012"),
        ("[3]", "M. TROADEC",
         "Caracterisation des interactions physico-chimiques dans un "
         "materiau composite a base de phyllosilicates, de chaux et de "
         "fibres cellulosiques", "These de doctorat", "2007"),
        ("[4]", "M. LAAREJ",
         "Etude par spectroscopie Raman et modelisation d'un composite "
         "RTM", "These de doctorat, Universite Tlemcen", "2010"),
        ("[5]", "CARMA",
         "Glossaire des materiaux composites (Actualisation)",
         "CARMA editions, France", "2006"),
        ("[6]", "L. BERREUR, B. DE MAILLARD, S. NOSPERGER",
         "L'industrie francaise des materiaux composites",
         "Rapport d'etude technique", "2002"),
        ("[7]", "J. CUGNONI",
         "Identification par recalage modal et frequentiel des "
         "proprietes constitutives de coques en materiaux composites",
         "These EPFL, Lausanne", "2005"),
        ("[8]", "C. BINETRUY", "Structures sandwiches",
         "Techniques de l'Ingenieur, AM5", "2008"),
        ("[9]", "WEST SYSTEM / GURIT",
         "Guide de conception des materiaux composites en nautisme",
         "Documentation technique", "2015"),
        ("[10]", "BOEING COMMERCIAL AIRPLANES",
         "787 Dreamliner - Material and structural innovations",
         "Technical Report, Seattle", "2010"),
        ("[11]", "F. CAMPBELL",
         "Manufacturing Processes for Advanced Composites",
         "Elsevier Science", "2004"),
        ("[12]", "P. MALLICK",
         "Fiber-Reinforced Composites - Materials, Manufacturing, and "
         "Design (3rd ed.)", "CRC Press", "2007"),
        ("[13]", "A. KELLY, C. ZWEBEN (eds.)",
         "Comprehensive Composite Materials (Vol. 1-6)",
         "Elsevier Science", "2000"),
    ]

    for num, auth, title, source, year in refs:
        out.append(paragraph(
            run(f"{num} ", font="Arial", size=20, bold=True, color=NAVY)
            + run(f"{auth}. ", font="Arial", size=20, bold=True, color=BLACK)
            + run(f'"{title}". ', font="Arial", size=20, italic=True,
                  color=BLACK)
            + run(f"{source}. {year}.", font="Arial", size=20, color=GRAY),
            spacing_before=120, spacing_after=120,
            indent_left=400, indent_hanging=400,
        ))

    doc.add(out)


# ─── MAIN ────────────────────────────────────────────────────────────────────


def main():
    print("Building Memoire_Materiaux_Composites.docx...")
    doc = Document()
    doc.set_header(make_header())
    doc.set_footer(make_footer())

    print("  - Cover page")
    doc.add(build_cover())

    print("  - Dedicace")
    doc.add(build_dedicace())

    print("  - Remerciements")
    doc.add(build_remerciements())

    print("  - Resume")
    doc.add(build_resume())

    print("  - Sommaire")
    doc.add(build_toc())

    print("  - Liste des figures")
    doc.add(build_figure_list())

    print("  - Introduction")
    doc.add(build_intro())

    print("  - Chapitre 1")
    build_chap1(doc)

    print("  - Chapitre 2")
    build_chap2(doc)

    print("  - Chapitre 3")
    build_chap3(doc)

    print("  - Chapitre 4")
    build_chap4(doc)

    print("  - Chapitre 5")
    build_chap5(doc)

    print("  - Chapitre 6")
    build_chap6(doc)

    print("  - Conclusion")
    build_conclusion(doc)

    print("  - Bibliographie")
    build_bibliography(doc)

    print(f"  -> Saving to {OUTPUT}")
    doc.save(OUTPUT)
    print(f"DONE. {os.path.getsize(OUTPUT)} bytes, "
          f"{len(doc.images)} embedded images.")


if __name__ == "__main__":
    main()
