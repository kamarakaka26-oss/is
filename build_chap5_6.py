"""
Génère le document Chapitres_5_et_6_v2.docx (Chapitres 5 et 6 du mémoire).

Équivalent Python du script chapitres_5_6_v2.js, utilisant lib_docx.py
(zéro dépendance externe — uniquement la stdlib Python).

Sortie : ./Chapitres_5_et_6_v2.docx
"""
import os
import sys

from lib_docx import (
    Document, run, run_break, run_pagenum, run_tab,
    paragraph, table, table_row, cell,
)

HERE = os.path.dirname(os.path.abspath(__file__))
OUTPUT = os.path.join(HERE, "Chapitres_5_et_6_v2.docx")

# ─── PALETTE IDENTIQUE AU MÉMOIRE PRINCIPAL ─────────────────────────────────
NAVY   = "1B3A6B"
STEEL  = "2E6DA4"
SILVER = "D6E4F0"
ACCENT = "E8F4FD"
BLACK  = "1A1A1A"
GRAY   = "555555"
LGRAY  = "888888"
WHITE  = "FFFFFF"
GOLD   = "C8960C"
RED    = "C0392B"


# ─── HELPERS DE STYLE ────────────────────────────────────────────────────────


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
    return paragraph('<w:r><w:br w:type="page"/></w:r>')


def spacer(n=1):
    return paragraph(
        run("", font="Arial", size=22),
        spacing_before=80 * n, spacing_after=80 * n,
    )


def info_box(text, fill=ACCENT, accent=NAVY, border_color=STEEL,
             text_color=BLACK):
    """Boîte info : barre verticale gauche + bordures haut/bas."""
    cell_xml = cell(
        [paragraph(
            run(text, font="Arial", size=22, color=text_color),
            alignment="both",
        )],
        width=9026,
        shading=fill,
        borders={
            "top":    {"color": border_color, "sz": 6},
            "bottom": {"color": border_color, "sz": 6},
            "left":   {"color": accent, "sz": 18},
            "right":  {"color": "FFFFFF", "sz": 0, "val": "nil"},
        },
        margins={"top": 140, "bottom": 140, "left": 200, "right": 140},
    )
    return table([table_row([cell_xml])], widths=[9026])


def warning_box(text):
    """Boîte d'avertissement (rouge)."""
    cell_xml = cell(
        [paragraph(
            run("⚠  " + text, font="Arial", size=22, color=RED),
            alignment="both",
        )],
        width=9026,
        shading="FDF2F0",
        borders={
            "top":    {"color": RED, "sz": 6},
            "bottom": {"color": RED, "sz": 6},
            "left":   {"color": RED, "sz": 18},
            "right":  {"color": "FFFFFF", "sz": 0, "val": "nil"},
        },
        margins={"top": 140, "bottom": 140, "left": 200, "right": 140},
    )
    return table([table_row([cell_xml])], widths=[9026])


def image_placeholder(label, width=9026):
    """Cadre vide bleu clair tenant lieu d'emplacement d'image.
    À remplacer dans Word par l'image réelle (Insertion > Image)."""
    cell_xml = cell(
        [
            paragraph(
                run("[ IMAGE ]", font="Arial", size=24, bold=True,
                    color="AAAAAA"),
                alignment="center",
            ),
            paragraph(
                run(label, font="Arial", size=20, italic=True, color=LGRAY),
                alignment="center",
            ),
        ],
        width=width,
        shading="EEF5FC",
        borders={
            "top":    {"color": "AACCEE", "sz": 4},
            "bottom": {"color": "AACCEE", "sz": 4},
            "left":   {"color": "AACCEE", "sz": 4},
            "right":  {"color": "AACCEE", "sz": 4},
        },
        margins={"top": 300, "bottom": 300, "left": 200, "right": 200},
        valign="center",
    )
    return table([table_row([cell_xml])], widths=[width])


def figure_caption(text):
    return paragraph(
        run("» ", font="Arial", size=20, color=GOLD, bold=True)
        + run(text, font="Arial", size=20, italic=True, color=GRAY),
        alignment="center",
        spacing_before=100, spacing_after=200,
    )


def chapter_title_pages(num, title, subtitle):
    """Bandeau navy + or pour titre de chapitre."""
    return [
        spacer(2),
        paragraph(
            run(f"CHAPITRE {num}", font="Arial", size=20, color=GOLD,
                bold=True, allcaps=True),
            alignment="center",
            shading=NAVY,
            border={
                "top":   {"color": GOLD, "sz": 12, "space": 1},
                "left":  {"color": GOLD, "sz": 12, "space": 1},
                "right": {"color": GOLD, "sz": 12, "space": 1},
            },
            spacing_before=0, spacing_after=0,
        ),
        paragraph(
            run(title.upper(), font="Arial", size=34, color=WHITE, bold=True),
            alignment="center",
            shading=NAVY,
            border={
                "left":  {"color": GOLD, "sz": 12, "space": 1},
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
                "left":   {"color": GOLD, "sz": 12, "space": 1},
                "right":  {"color": GOLD, "sz": 12, "space": 1},
            },
            spacing_before=0, spacing_after=0,
        ),
        spacer(2),
    ]


# ─── HEADER & FOOTER ─────────────────────────────────────────────────────────


def make_header():
    return paragraph(
        run("Mémoire de Licence  —  Matériaux Composites",
            font="Arial", size=18, color=GRAY)
        + run_tab()
        + run("Université M. Boudiaf – M'Sila  |  2023/2024",
              font="Arial", size=18, color=LGRAY),
        border={"bottom": {"color": NAVY, "sz": 6, "space": 1}},
        tab_stops=[{"pos": 9000}],
        spacing_before=0, spacing_after=120,
    )


def make_footer():
    return paragraph(
        run("Département de Génie Mécanique  —  Filière : Construction Mécanique",
            font="Arial", size=18, color=LGRAY)
        + run_tab()
        + run("Page ", font="Arial", size=18, color=GRAY)
        + run_pagenum(),
        border={"top": {"color": STEEL, "sz": 4, "space": 1}},
        tab_stops=[{"pos": 9000}],
        spacing_before=120, spacing_after=0,
    )


# ─── CELLULES DE TABLEAU UTILITAIRES ─────────────────────────────────────────


def th_cell(text, width):
    """Cellule d'en-tête (fond navy, texte blanc)."""
    return cell(
        [paragraph(
            run(text, font="Arial", size=20, bold=True, color=WHITE),
            alignment="center",
        )],
        width=width, shading=NAVY,
        borders={
            "top":    {"color": STEEL, "sz": 4},
            "bottom": {"color": STEEL, "sz": 4},
            "left":   {"color": STEEL, "sz": 4},
            "right":  {"color": STEEL, "sz": 4},
        },
        margins={"top": 100, "bottom": 100, "left": 120, "right": 120},
    )


def td_cell(content_xml, width, fill=WHITE, align=None, valign="top"):
    return cell(
        [content_xml],
        width=width, shading=fill,
        borders={
            "top":    {"color": STEEL, "sz": 4},
            "bottom": {"color": STEEL, "sz": 4},
            "left":   {"color": STEEL, "sz": 4},
            "right":  {"color": STEEL, "sz": 4},
        },
        margins={"top": 80, "bottom": 80, "left": 120, "right": 120},
        valign=valign,
    )


def td_text(text, width, fill=WHITE, align=None, **run_kw):
    p = paragraph(
        run(text, font="Arial", size=20, color=BLACK, **run_kw),
        alignment=align,
    )
    return td_cell(p, width, fill=fill)


# ═══════════════════════════════════════════════════════════════════════════
#  LISTE DES FIGURES — CHAPITRES 5 ET 6
# ═══════════════════════════════════════════════════════════════════════════


def build_figure_list():
    out = []
    out.append(paragraph(
        run("LISTE DES FIGURES — CHAPITRES 5 ET 6",
            font="Arial", size=32, bold=True, color=NAVY, allcaps=True),
        alignment="center",
        spacing_before=400, spacing_after=400,
    ))
    out.append(paragraph(
        run("", font="Arial", size=22),
        border={"bottom": {"color": GOLD, "sz": 8, "space": 1}},
        spacing_before=0, spacing_after=400,
    ))

    fig_list = [
        ("Fig. V-01",  "Mécanismes de fissuration matricielle dans un composite unidirectionnel", "Chap. 5"),
        ("Fig. V-02",  "Délaminage inter-laminaire entre deux plis de nature différente",         "Chap. 5"),
        ("Fig. V-03",  "Décohésion fibre-matrice — observation au microscope électronique",       "Chap. 5"),
        ("Fig. V-04",  "Rupture des fibres de carbone en traction",                                "Chap. 5"),
        ("Fig. V-05",  "Flambement local (microbuckling) des fibres sous compression axiale",     "Chap. 5"),
        ("Fig. V-06",  "Cartographie des dommages par impact (thermographie infrarouge)",          "Chap. 5"),
        ("Fig. V-07",  "Évolution de la raideur normalisée E/E₀ en fonction des cycles de fatigue", "Chap. 5"),
        ("Fig. V-08",  "Absorption d'humidité et chute de Tg d'une résine époxyde",                "Chap. 5"),
        ("Fig. V-09",  "Diagramme araignée — comparatif composites vs matériaux métalliques",      "Chap. 5"),
        ("Fig. V-10",  "CND par ultrasons (C-Scan) et thermographie infrarouge active",            "Chap. 5"),
        ("Fig. VI-01", "Monocouche unidirectionnel — axes matériaux (1, 2, 3)",                    "Chap. 6"),
        ("Fig. VI-02", "Monocouche à fibres courtes orientées aléatoirement (mat)",                "Chap. 6"),
        ("Fig. VI-03", "Monocouche tissu bidirectionnel équilibré — notations d'orientation",      "Chap. 6"),
        ("Fig. VI-04", "Séquence d'empilement d'un stratifié symétrique équilibré",                "Chap. 6"),
        ("Fig. VI-05", "Conventions de numérotation des plis et axe z du stratifié",               "Chap. 6"),
        ("Fig. VI-06", "Stratifié quasi-isotrope [0/±45/90]s — diagramme polaire des raideurs",    "Chap. 6"),
        ("Fig. VI-07", "Structure sandwich : peaux stratifiées + âme nid d'abeille Nomex®",         "Chap. 6"),
        ("Fig. VI-08", "Répartition des contraintes normales σ dans un sandwich en flexion",        "Chap. 6"),
        ("Fig. VI-09", "Types d'âmes : nid d'abeille aluminium, balsa, mousse PVC",                "Chap. 6"),
        ("Fig. VI-10", "Panneau sandwich composite testé en flexion 4 points (NASA)",              "Chap. 6"),
        ("Fig. VI-11", "Modes de ruine d'une structure sandwich",                                  "Chap. 6"),
    ]

    for ref, caption, chap in fig_list:
        out.append(paragraph(
            run(f"{ref}  — ", font="Arial", size=20, bold=True, color=NAVY)
            + run(caption, font="Arial", size=20, color=BLACK)
            + run_tab()
            + run(chap, font="Arial", size=20, bold=True, color=STEEL),
            spacing_before=80, spacing_after=80,
            tab_stops=[{"pos": 8500, "val": "right"}],
            border={"bottom": {"color": "CCCCCC", "sz": 2, "val": "dotted",
                               "space": 1}},
        ))

    out.append(page_break())
    return out


# ═══════════════════════════════════════════════════════════════════════════
#  CHAPITRE 5 — LES ENDOMMAGEMENTS ET LES LIMITES DES COMPOSITES
# ═══════════════════════════════════════════════════════════════════════════


def build_chap5():
    out = []
    out.extend(chapter_title_pages(
        "5", "Les Endommagements et les Limites des Composites",
        "Mécanismes · Fatigue · Vieillissement · Contrôle non destructif"
    ))

    out.append(heading1("5. LES ENDOMMAGEMENTS ET LES LIMITES DES COMPOSITES"))

    out.append(body(
        "La compréhension des mécanismes d'endommagement est au cœur de la "
        "conception fiable des structures composites. Contrairement aux "
        "matériaux métalliques dont la rupture est précédée d'une déformation "
        "plastique visible, les composites peuvent accumuler des dommages "
        "internes diffus sans signe extérieur apparent, jusqu'à une rupture "
        "soudaine. Cette spécificité impose des approches de conception et de "
        "contrôle radicalement différentes."
    ))
    out.append(spacer(1))
    out.append(info_box(
        "Définition : L'endommagement d'un matériau composite est tout "
        "processus irréversible qui dégrade ses propriétés mécaniques "
        "(rigidité, résistance, durée de vie). On distingue quatre classes : "
        "la fissuration matricielle, la décohésion fibre-matrice, le "
        "délaminage inter-laminaire et la rupture des fibres."
    ))
    out.append(spacer(1))

    # 5.1
    out.append(heading2("5.1  Les Mécanismes Élémentaires d'Endommagement"))
    out.append(body(
        "Les composites présentent une hiérarchie de mécanismes qui s'activent "
        "progressivement avec l'augmentation de la charge ou du nombre de "
        "cycles. Ces mécanismes sont interdépendants : l'un initie et aggrave "
        "l'autre, conduisant à une ruine progressive."
    ))
    out.append(spacer(1))

    out.append(heading3("5.1.1  Fissuration Matricielle"))
    out.append(body(
        "La fissuration matricielle est généralement le premier mécanisme à "
        "s'enclencher. Des microfissures se développent perpendiculairement "
        "à la direction de chargement dans les plis dont les fibres sont mal "
        "orientées par rapport à l'effort. Ces fissures n'entraînent pas une "
        "rupture immédiate, mais elles créent des chemins de diffusion pour "
        "l'humidité, dégradent la rigidité transversale et amorcent les autres "
        "mécanismes d'endommagement."
    ))
    out.append(spacer(1))
    out.append(image_placeholder(
        "Fig. V-01 — Fissuration matricielle dans un composite unidirectionnel"
    ))
    out.append(figure_caption(
        "Fig. V-01 — Mécanismes de fissuration matricielle dans un composite "
        "unidirectionnel (fibres + matrice)"
    ))

    out.append(heading3("5.1.2  Décohésion Fibre-Matrice"))
    out.append(body(
        "Lorsque les contraintes d'interface dépassent la résistance "
        "d'adhérence, une décohésion se produit à l'interphase fibre-matrice. "
        "Ce phénomène annule le transfert de charge entre les deux "
        "constituants, réduisant drastiquement la résistance en compression "
        "et en cisaillement interlaminaire. Il est favorisé par une mauvaise "
        "compatibilité chimique fibre-matrice ou par une humidité élevée en "
        "service."
    ))
    out.append(spacer(1))
    out.append(image_placeholder(
        "Fig. V-03 — Décohésion fibre-matrice au microscope électronique à "
        "balayage (MEB)"
    ))
    out.append(figure_caption(
        "Fig. V-03 — Décohésion fibre-matrice observée au MEB — l'interface "
        "est rompue le long de la fibre"
    ))

    out.append(heading3("5.1.3  Délaminage Inter-laminaire"))
    out.append(body(
        "Le délaminage est la séparation de deux plis adjacents le long de "
        "leur interface. C'est l'un des modes les plus critiques car il "
        "provoque une perte brutale de rigidité en flexion et en compression "
        "hors-plan. Il est amorcé au voisinage des bords libres, des trous "
        "ou des zones d'impact, par des contraintes de pelage (mode I) ou de "
        "cisaillement (modes II et III)."
    ))
    out.append(spacer(1))
    out.append(image_placeholder(
        "Fig. V-02 — Délaminage inter-laminaire entre deux plis de séquences "
        "différentes"
    ))
    out.append(figure_caption(
        "Fig. V-02 — Délaminage inter-laminaire entre deux plis "
        "d'orientations différentes"
    ))
    out.append(spacer(1))

    # Tableau modes de délaminage
    delam_rows = [
        table_row([
            th_cell("Mode", 1800),
            th_cell("Type de contrainte", 3613),
            th_cell("Situation typique", 3613),
        ]),
    ]
    for i, (m, t, s) in enumerate([
        ("Mode I",   "Ouverture — traction hors-plan",      "Zone d'impact, bord libre"),
        ("Mode II",  "Glissement — cisaillement dans le plan", "Flambage, compression axiale"),
        ("Mode III", "Déchirure — cisaillement anti-plan",  "Torsion, chargement combiné"),
    ]):
        fill = ACCENT if i % 2 == 0 else WHITE
        delam_rows.append(table_row([
            td_cell(paragraph(
                run(m, font="Arial", size=20, bold=True, color=NAVY),
                alignment="center"
            ), 1800, fill=fill),
            td_text(t, 3613, fill=fill),
            td_text(s, 3613, fill=fill),
        ]))
    out.append(table(delam_rows, widths=[1800, 3613, 3613]))
    out.append(figure_caption(
        "Tableau V-01 — Les trois modes de délaminage inter-laminaire et "
        "leurs situations d'occurrence"
    ))
    out.append(spacer(1))

    out.append(heading3("5.1.4  Rupture des Fibres"))
    out.append(body(
        "La rupture des fibres est le mécanisme ultime menant à la ruine de "
        "la structure. En traction, elle se produit de façon statistique : "
        "les fibres les plus défectueuses rompent en premier, redistribuant "
        "la charge sur les voisines jusqu'à une rupture en cascade. En "
        "compression, les fibres peuvent flamber localement (microbuckling) "
        "lorsque le soutien latéral de la matrice est insuffisant ou dégradé."
    ))
    out.append(spacer(1))
    out.append(image_placeholder(
        "Fig. V-04 — Rupture des fibres en traction  |  "
        "Fig. V-05 — Microbuckling en compression"
    ))
    out.append(figure_caption(
        "Fig. V-04 — Rupture de fibres de carbone en traction  |  "
        "Fig. V-05 — Flambement local (microbuckling) en compression"
    ))

    # 5.2
    out.append(heading2("5.2  Endommagement par Impact"))
    out.append(body(
        "L'impact est l'une des menaces les plus redoutées pour les "
        "structures composites en service : chute d'outils lors de la "
        "maintenance, impact d'oiseaux, grêle, débris de piste. Sa "
        "dangerosité réside dans le fait que les dommages internes peuvent "
        "être très étendus alors que la surface reste apparemment intacte — "
        "phénomène désigné BVID (Barely Visible Impact Damage)."
    ))
    out.append(spacer(1))
    out.append(body(
        "Un impact génère une séquence caractéristique : indentation de "
        "surface et fissuration matricielle locale, puis réseau de "
        "délaminages en forme de « pin oak » (chêne inversé), et enfin "
        "ruptures de fibres pour des énergies élevées. L'aire délaminée peut "
        "représenter plusieurs dizaines de fois l'aire de la zone "
        "d'indentation visible."
    ))
    out.append(spacer(1))
    out.append(image_placeholder(
        "Fig. V-06 — Cartographie des dommages par impact (thermographie "
        "infrarouge active)"
    ))
    out.append(figure_caption(
        "Fig. V-06 — Carte d'endommagement par impact obtenue par "
        "thermographie infrarouge active"
    ))
    out.append(spacer(1))
    out.append(warning_box(
        "Règle de conception (tolérance aux dommages) : toute structure "
        "composite aéronautique doit conserver une résistance résiduelle "
        "suffisante en présence d'un BVID (énergie d'impact ≤ 35 J selon "
        "EASA CS-25). Ce critère est intégré dès la phase de "
        "pré-dimensionnement."
    ))
    out.append(spacer(1))

    # 5.3
    out.append(heading2("5.3  Fatigue des Matériaux Composites"))
    out.append(body(
        "Le comportement en fatigue des composites diffère profondément de "
        "celui des métaux. Là où les métaux présentent une propagation de "
        "fissure unique bien définie, les composites accumulent des "
        "endommagements diffus et multi-sites qui se traduisent par une "
        "dégradation progressive et continue de la rigidité. On distingue "
        "trois phases :"
    ))
    out.append(spacer(1))
    out.append(numbered(
        "Phase I — Initiation rapide : multiplication des fissures "
        "matricielles dès les premiers cycles jusqu'à saturation (état CDS). "
        "La rigidité chute de 5 à 15 %."
    ))
    out.append(numbered(
        "Phase II — Propagation stable : croissance lente des délaminages et "
        "dégradation de l'interface fibre-matrice. La rigidité décroît "
        "quasi-linéairement."
    ))
    out.append(numbered(
        "Phase III — Rupture finale : accumulation des ruptures de fibres "
        "conduisant à la ruine catastrophique. Chute brutale de la rigidité."
    ))
    out.append(spacer(1))
    out.append(image_placeholder(
        "Fig. V-07 — Évolution de la raideur normalisée E/E₀ en fonction du "
        "nombre de cycles"
    ))
    out.append(figure_caption(
        "Fig. V-07 — Dégradation de la raideur normalisée E/E₀ au cours de "
        "la fatigue cyclique d'un stratifié carbone/époxyde"
    ))

    # 5.4
    out.append(heading2("5.4  Vieillissement et Effets Environnementaux"))
    out.append(body(
        "Les matrices polymères sont sensibles aux conditions "
        "environnementales au long cours. Les principaux agents de "
        "vieillissement à considérer dans la conception sont :"
    ))
    out.append(spacer(1))

    out.append(heading3("5.4.1  Absorption d'Humidité"))
    out.append(body(
        "Les matrices époxyde peuvent absorber jusqu'à 3 à 6 % d'eau en "
        "masse dans des conditions saturantes. Cette absorption provoque un "
        "gonflement hygroscopique, une plastification de la matrice et une "
        "chute significative de la température de transition vitreuse Tg de "
        "10 à 30 °C. La résistance en compression et le cisaillement "
        "interlaminaire à chaud-humide peuvent être réduits de 20 à 40 % par "
        "rapport à l'état sec."
    ))
    out.append(spacer(1))
    out.append(image_placeholder(
        "Fig. V-08 — Cinétique d'absorption d'humidité et chute de Tg d'une "
        "résine époxyde"
    ))
    out.append(figure_caption(
        "Fig. V-08 — Absorption d'humidité et chute de la température de "
        "transition vitreuse Tg d'une résine époxyde"
    ))

    out.append(heading3("5.4.2  Vieillissement Thermique"))
    out.append(body(
        "Une exposition prolongée à des températures élevées provoque une "
        "post-réticulation ou une oxydation thermo-chimique de la matrice. "
        "Des cycles thermiques répétés génèrent des contraintes résiduelles "
        "internes par dilatations différentielles entre fibres et matrice, "
        "pouvant initier des microfissures même sans chargement mécanique."
    ))

    out.append(heading3("5.4.3  Rayonnement Ultraviolet et Fluage"))
    out.append(body(
        "L'exposition aux UV dégrade la matrice en surface par "
        "photo-oxydation : fragilisation, microfissures superficielles, "
        "jaunissement. Une protection par gel-coat ou film polyuréthane est "
        "systématique. Sous charge statique maintenue, les matrices "
        "polymères se déforment lentement dans le temps (fluage), phénomène "
        "à prendre en compte pour les structures soumises à des charges "
        "permanentes."
    ))

    # 5.5
    out.append(heading2("5.5  Limites Intrinsèques des Matériaux Composites"))
    out.append(body(
        "Malgré leurs performances remarquables, les matériaux composites "
        "présentent des limitations qui conditionnent leurs choix "
        "d'application. Le tableau suivant en dresse une synthèse complète :"
    ))
    out.append(spacer(1))

    limits_rows = [
        table_row([
            th_cell("Limite", 3200),
            th_cell("Explication et impact industriel", 5826),
        ]),
    ]
    for i, (lim, exp) in enumerate([
        ("Coût matière élevé",
         "Les fibres de carbone coûtent 15 à 80 €/kg contre 1 à 3 €/kg pour "
         "l'acier. Le coût total (matière + mise en œuvre) freine la "
         "démocratisation."),
        ("Anisotropie",
         "Les propriétés varient selon la direction : excellentes dans l'axe "
         "des fibres, très faibles perpendiculairement. Une conception "
         "inadaptée peut conduire à une ruine prématurée."),
        ("Difficulté de recyclage",
         "Les thermodurcissables ne peuvent être refondus. Le recyclage par "
         "pyrolyse ou solvolyse est coûteux et dégrade partiellement les "
         "fibres récupérées."),
        ("Rupture fragile",
         "Absence de déformation plastique macroscopique avant rupture : la "
         "ruine est souvent soudaine, sans avertissement visible, "
         "contrairement aux métaux."),
        ("Assemblage complexe",
         "Le collage et le boulonnage des composites sont délicats : les "
         "trous de fixation concentrent les contraintes et les adhésifs "
         "exigent une préparation de surface soignée."),
        ("Sensibilité hors-plan",
         "Peu résistants aux chargements perpendiculaires au plan des fibres "
         "(arrachement, impact sévère, effort de pelage). L'âme des "
         "sandwichs peut s'écraser."),
        ("Contrôle qualité exigeant",
         "La détection des défauts internes (porosités, délaminages) "
         "nécessite des techniques CND spécialisées (ultrasons, radiographie "
         "X, thermographie IR)."),
    ]):
        fill = ACCENT if i % 2 == 0 else WHITE
        limits_rows.append(table_row([
            td_cell(paragraph(
                run(lim, font="Arial", size=20, bold=True, color=NAVY),
            ), 3200, fill=fill),
            td_cell(paragraph(
                run(exp, font="Arial", size=20, color=BLACK),
                alignment="both",
            ), 5826, fill=fill),
        ]))
    out.append(table(limits_rows, widths=[3200, 5826]))
    out.append(figure_caption(
        "Tableau V-02 — Synthèse des limites intrinsèques des matériaux "
        "composites"
    ))
    out.append(spacer(1))
    out.append(image_placeholder(
        "Fig. V-09 — Diagramme araignée : comparatif composites vs matériaux "
        "métalliques classiques"
    ))
    out.append(figure_caption(
        "Fig. V-09 — Diagramme araignée comparant les propriétés des "
        "composites et des matériaux métalliques classiques"
    ))

    # 5.6
    out.append(heading2("5.6  Techniques de Contrôle Non Destructif (CND)"))
    out.append(body(
        "Face à la complexité des mécanismes d'endommagement et à "
        "l'impossibilité de détecter visuellement la plupart des défauts "
        "internes, le contrôle non destructif (CND) constitue un outil "
        "indispensable, aussi bien en production qu'en maintenance. Les "
        "principales méthodes adaptées aux composites sont :"
    ))
    out.append(spacer(1))
    out.append(bullet(
        "Contrôle par ultrasons C-Scan : méthode la plus répandue. Détecte "
        "les délaminages, porosités et zones mal imprégnées. Automatisable "
        "pour grandes pièces."
    ))
    out.append(bullet(
        "Thermographie infrarouge active : un flux de chaleur est appliqué "
        "et la caméra IR révèle les anomalies de diffusivité thermique — "
        "méthode rapide, sans contact."
    ))
    out.append(bullet(
        "Radiographie X et tomographie : visualisation des variations de "
        "densité et reconstruction 3D du volume pour détecter fissures, "
        "porosités et inclusions."
    ))
    out.append(bullet(
        "Émission acoustique : les microfissures émettent des ondes "
        "élastiques captées par des piézocapteurs — utile pour le suivi en "
        "temps réel lors d'essais mécaniques."
    ))
    out.append(bullet(
        "Inspection visuelle et ressuage : limitées aux défauts de surface, "
        "mais rapides et économiques pour un premier contrôle."
    ))
    out.append(spacer(1))
    out.append(image_placeholder(
        "Fig. V-10 — CND : contrôle ultrasons C-Scan (gauche) et "
        "thermographie IR active (droite)"
    ))
    out.append(figure_caption(
        "Fig. V-10 — Techniques de contrôle non destructif : C-Scan "
        "ultrasonore et thermographie infrarouge active"
    ))
    out.append(spacer(1))
    out.append(info_box(
        "Synthèse du chapitre 5 : Les matériaux composites présentent des "
        "mécanismes d'endommagement spécifiques et complexes — fissuration "
        "matricielle, délaminage, décohésion fibre-matrice, rupture de "
        "fibres — qui s'accumulent progressivement. Leurs limites "
        "intrinsèques (coût, anisotropie, fragilité, recyclage) "
        "conditionnent leur emploi rationnel. Le CND est incontournable "
        "pour garantir la sécurité des structures composites en service."
    ))
    out.append(page_break())
    return out


# ═══════════════════════════════════════════════════════════════════════════
#  CHAPITRE 6 — LES STRUCTURES DES PIÈCES COMPOSITES
# ═══════════════════════════════════════════════════════════════════════════


def build_chap6():
    out = []
    out.extend(chapter_title_pages(
        "6", "Les Structures des Pièces Composites",
        "Monocouches · Stratifiés · Sandwiches · Conception"
    ))

    out.append(heading1("6. LES STRUCTURES DES PIÈCES COMPOSITES"))

    out.append(body(
        "La structure d'une pièce composite désigne son organisation "
        "architecturale interne : comment les constituants (fibres, matrice) "
        "sont arrangés dans l'espace pour répondre au mieux aux "
        "sollicitations mécaniques imposées. Cette organisation est le "
        "résultat d'un choix de conception délibéré, ce qui constitue l'une "
        "des grandes forces des matériaux composites par rapport aux "
        "matériaux isotropes classiques."
    ))
    out.append(spacer(1))
    out.append(body(
        "Les structures en matériaux composites peuvent être classées en "
        "trois types fondamentaux :"
    ))
    out.append(spacer(1))
    out.append(bullet("Les monocouches (monolithiques) — élément de base"))
    out.append(bullet("Les stratifiées — empilement ordonné de plis"))
    out.append(bullet("Les sandwiches — peaux rigides + âme légère"))
    out.append(spacer(1))

    # 6.1
    out.append(heading2("6.1  Les Monocouches"))
    out.append(body(
        "Les monocouches sont les éléments de base des structures "
        "composites. Des fibres unidirectionnelles placées dans le plan "
        "médian sont emprisonnées dans une matrice polymère. Le monocouche "
        "est caractérisé par le type de renfort utilisé — fibres longues, "
        "fibres courtes, tissus ou rubans — ainsi que par son orientation θ "
        "par rapport à l'axe de référence de la structure."
    ))
    out.append(spacer(1))
    out.append(image_placeholder(
        "Fig. VI-01 — Structure de composite monocouche unidirectionnel "
        "(axes matériaux 1, 2, 3)"
    ))
    out.append(figure_caption(
        "Fig. VI-01 — Structure de composite monocouche unidirectionnel "
        "avec définition des axes matériaux"
    ))
    out.append(spacer(1))

    out.append(heading3("6.1.1  Propriétés du Monocouche"))
    out.append(body(
        "Le monocouche présente une forte anisotropie : ses propriétés "
        "mécaniques sont excellentes dans la direction des fibres (axe 1) "
        "et beaucoup plus faibles dans les directions transverses (axes 2 "
        "et 3). Le tableau suivant donne des valeurs typiques pour les deux "
        "systèmes composites les plus répandus :"
    ))
    out.append(spacer(1))

    mono_rows = [
        table_row([
            th_cell("Propriété", 3000),
            th_cell("Carbone/Époxyde UD", 3013),
            th_cell("Verre/Époxyde UD", 3013),
        ]),
    ]
    for i, (p, c, v) in enumerate([
        ("E₁ — Module axial",         "130 – 145 GPa",       "35 – 45 GPa"),
        ("E₂ — Module transverse",    "8 – 10 GPa",          "10 – 12 GPa"),
        ("G₁₂ — Cisaillement",        "4 – 5 GPa",           "3 – 5 GPa"),
        ("σ₁ᵗ — Résistance (traction)",   "1 500 – 2 000 MPa", "800 – 1 200 MPa"),
        ("σ₁ᶜ — Résistance (compression)","900 – 1 200 MPa",   "500 – 700 MPa"),
        ("ρ — Masse volumique",       "1 550 – 1 600 kg/m³", "1 800 – 2 000 kg/m³"),
    ]):
        fill = ACCENT if i % 2 == 0 else WHITE
        mono_rows.append(table_row([
            td_cell(paragraph(
                run(p, font="Arial", size=20, color=NAVY),
            ), 3000, fill=fill),
            td_cell(paragraph(
                run(c, font="Arial", size=20, bold=True, color=STEEL),
                alignment="center"
            ), 3013, fill=fill),
            td_cell(paragraph(
                run(v, font="Arial", size=20, color=BLACK),
                alignment="center"
            ), 3013, fill=fill),
        ]))
    out.append(table(mono_rows, widths=[3000, 3013, 3013]))
    out.append(figure_caption(
        "Tableau VI-01 — Propriétés mécaniques comparées des monocouches "
        "UD carbone/époxyde et verre/époxyde (Vf ≈ 60 %)"
    ))
    out.append(spacer(1))

    out.append(heading3("6.1.2  Types de Monocouches"))
    out.append(body(
        "Selon la forme du renfort, on distingue trois types aux propriétés "
        "distinctes :"
    ))
    out.append(spacer(1))
    out.append(bullet(
        "Monocouche UD (fibres longues unidirectionnelles) : propriétés "
        "maximales dans la direction des fibres, très anisotrope. Utilisé "
        "dans les structures sollicitées principalement dans une direction."
    ))
    out.append(bullet(
        "Monocouche mat (fibres courtes aléatoires) : propriétés isotropes "
        "dans le plan, nettement inférieures aux UD. Moins coûteux, adapté "
        "aux pièces de grande diffusion."
    ))
    out.append(bullet(
        "Monocouche tissu (sergé, satin, toile) : équilibre entre les deux "
        "sens, bonne drapabilité sur formes complexes. Très utilisé en "
        "aéronautique et en nautisme."
    ))
    out.append(spacer(1))
    out.append(image_placeholder(
        "Fig. VI-02 — Monocouche mat  |  Fig. VI-03 — Monocouche tissu "
        "bidirectionnel"
    ))
    out.append(figure_caption(
        "Fig. VI-02 — Monocouche mat (fibres courtes aléatoires)  |  "
        "Fig. VI-03 — Monocouche tissu bidirectionnel équilibré"
    ))

    # 6.2
    out.append(heading2("6.2  Les Stratifiées"))
    out.append(body(
        "On appelle stratifié un matériau composé d'un ensemble ordonné de "
        "couches d'orientation et d'épaisseur données, constituées de divers "
        "matériaux. Une couche d'un stratifié est souvent appelée une "
        "strate ou un pli. Le type de stratifié est défini par sa séquence "
        "d'empilement, qui fournit de manière synthétique l'orientation des "
        "diverses couches."
    ))
    out.append(spacer(1))
    out.append(body(
        "L'avantage que présentent les composites stratifiés est de "
        "permettre de créer des matériaux aux propriétés mécaniques "
        "orientées de manière optimale afin de mieux répondre aux "
        "sollicitations de la structure. La liberté de définir l'orientation "
        "de chaque pli en fait un matériau véritablement « conçu sur "
        "mesure »."
    ))
    out.append(spacer(1))
    out.append(image_placeholder(
        "Fig. VI-04 — Plaque stratifiée — séquence d'empilement "
        "[30°/0°/45°/90°]"
    ))
    out.append(figure_caption(
        "Fig. VI-04 — Plaque stratifiée avec sa séquence d'empilement et "
        "les orientations de chaque pli"
    ))
    out.append(spacer(1))

    out.append(heading3("6.2.1  Notation et Séquence d'Empilement"))
    out.append(body(
        "Un stratifié est entièrement défini par sa séquence d'empilement, "
        "notée entre crochets. Les angles sont donnés en degrés par rapport "
        "à l'axe de référence. Un indice s indique une symétrie par rapport "
        "au plan médian."
    ))
    out.append(spacer(1))
    out.append(info_box(
        "Exemple : [0/±45/90]s désigne un stratifié symétrique de 8 plis "
        "d'orientations : 0°, +45°, -45°, 90° | 90°, -45°, +45°, 0°. Ce "
        "stratifié est dit « quasi-isotrope » car ses propriétés en "
        "traction sont identiques dans toutes les directions du plan."
    ))
    out.append(spacer(1))
    out.append(image_placeholder(
        "Fig. VI-05 — Conventions de numérotation des plis et axe z du "
        "stratifié"
    ))
    out.append(figure_caption(
        "Fig. VI-05 — Conventions de numérotation des plis, axe z et "
        "coordonnées du milieu de chaque pli"
    ))

    out.append(heading3("6.2.2  Règles de Conception des Stratifiés"))
    out.append(body(
        "La conception d'un stratifié obéit à plusieurs règles empiriques "
        "établies par l'expérience industrielle :"
    ))
    out.append(spacer(1))
    out.append(numbered(
        "Symétrie : le stratifié doit être symétrique par rapport à son "
        "plan médian pour éviter les couplages flexion-membrane et les "
        "déformations parasites lors de la polymérisation."
    ))
    out.append(numbered(
        "Équilibre : les plis à +θ et -θ doivent être présents en "
        "proportions égales pour annuler les couplages traction-cisaillement "
        "dans le plan."
    ))
    out.append(numbered(
        "Dispersion : les plis de même orientation ne doivent pas être "
        "regroupés en blocs épais pour éviter des contraintes "
        "interlaminaires excessives."
    ))
    out.append(numbered(
        "Pourcentage minimal : prévoir au moins 10 % de plis dans chaque "
        "direction principale (0°, ±45°, 90°) pour assurer une robustesse "
        "minimale dans toutes les directions."
    ))
    out.append(numbered(
        "Plis de 0° en surface : pour les structures sollicitées en "
        "flexion, placer les plis les plus rigides en peau maximise le bras "
        "de levier et donc la rigidité."
    ))
    out.append(spacer(1))
    out.append(image_placeholder(
        "Fig. VI-06 — Stratifié quasi-isotrope [0/±45/90]s et diagramme "
        "polaire des raideurs"
    ))
    out.append(figure_caption(
        "Fig. VI-06 — Stratifié quasi-isotrope [0/±45/90]s et rose des "
        "raideurs dans le plan"
    ))

    # 6.3
    out.append(heading2("6.3  Les Sandwiches"))
    out.append(body(
        "Un matériau composite à structure sandwich est une classe spéciale "
        "de matériaux composites fabriquée en assemblant deux peaux "
        "externes minces mais rigides à une âme interne légère mais "
        "épaisse. Le matériau constituant l'âme est normalement à faible "
        "résistance mécanique, mais son épaisseur plus élevée confère au "
        "matériau sandwich une rigidité à la flexion élevée et une masse "
        "volumique globale très faible."
    ))
    out.append(spacer(1))
    out.append(info_box(
        "Analogie structurale : la structure sandwich fonctionne exactement "
        "comme une poutre en I. Les semelles (= peaux composites) "
        "reprennent les contraintes normales, et l'âme (= l'âme de la "
        "poutre) reprend les efforts tranchants. Écarter les peaux augmente "
        "le bras de levier et donc la rigidité en flexion sans augmenter la "
        "masse."
    ))
    out.append(spacer(1))
    out.append(image_placeholder(
        "Fig. VI-07 — Structure sandwich : peaux stratifiées + âme nid "
        "d'abeille Nomex®"
    ))
    out.append(figure_caption(
        "Fig. VI-07 — Architecture d'une structure sandwich composite : "
        "deux peaux stratifiées encadrant une âme légère"
    ))
    out.append(spacer(1))
    out.append(image_placeholder(
        "Fig. VI-08 — Répartition des contraintes normales σ dans un "
        "sandwich soumis à la flexion"
    ))
    out.append(figure_caption(
        "Fig. VI-08 — Répartition des contraintes normales dans une "
        "structure sandwich en flexion : les peaux reprennent l'essentiel"
    ))
    out.append(spacer(1))

    out.append(heading3("6.3.1  Les Types d'Âmes"))
    out.append(body(
        "Le choix de l'âme conditionne la rigidité au cisaillement, la "
        "résistance au flambement et la masse du sandwich. Les principaux "
        "types d'âmes utilisés dans l'industrie sont :"
    ))
    out.append(spacer(1))
    out.append(image_placeholder(
        "Fig. VI-09 — Types d'âmes : nid d'abeille aluminium, balsa naturel "
        "et mousse PVC"
    ))
    out.append(figure_caption(
        "Fig. VI-09 — Les différents types d'âmes pour structures sandwich "
        "composites"
    ))
    out.append(spacer(1))

    cores_rows = [
        table_row([
            th_cell("Type d'âme",  2500),
            th_cell("Avantages",   3263),
            th_cell("Applications", 3263),
        ]),
    ]
    for i, (t, a, app) in enumerate([
        ("Nid d'abeille aluminium",
         "Rigidité élevée, légèreté, bon comportement thermique",
         "Structures aéronautiques, planchers d'avion"),
        ("Nid d'abeille Nomex®",
         "Résistance feu, légèreté extrême (30-64 kg/m³)",
         "Intérieur cabine avion, hélicoptères, spatial"),
        ("Mousse PVC / PEI",
         "Bonne isolation thermique, formable, coût modéré",
         "Nautisme, carrosserie bus, éoliennes"),
        ("Balsa",
         "Naturel, bonne rigidité spécifique, facile à usiner",
         "Pales d'éoliennes, coques de bateaux"),
        ("Mousse PMI (Rohacell®)",
         "Tenue à 200 °C, qualité autoclave",
         "Structures aérospatiales, sport automobile"),
    ]):
        fill = ACCENT if i % 2 == 0 else WHITE
        cores_rows.append(table_row([
            td_cell(paragraph(
                run(t, font="Arial", size=20, bold=True, color=NAVY),
            ), 2500, fill=fill),
            td_cell(paragraph(
                run(a, font="Arial", size=20, color=BLACK),
                alignment="both",
            ), 3263, fill=fill),
            td_cell(paragraph(
                run(app, font="Arial", size=20, color=BLACK),
                alignment="both",
            ), 3263, fill=fill),
        ]))
    out.append(table(cores_rows, widths=[2500, 3263, 3263]))
    out.append(figure_caption(
        "Tableau VI-02 — Comparatif des différents types d'âmes pour "
        "structures sandwich composites"
    ))
    out.append(spacer(1))

    out.append(heading3("6.3.2  Utilisations et Modes de Ruine"))
    out.append(body(
        "Les matériaux sandwichs sont utilisés pour fabriquer des panneaux "
        "dans les avions, des pales d'hélicoptère, des aubes de turbines, "
        "des coques de bateaux, des planches de ski et des nacelles "
        "d'éoliennes. Leurs modes de ruine à éviter par dimensionnement "
        "approprié sont :"
    ))
    out.append(spacer(1))
    out.append(bullet(
        "Ruine des peaux en traction ou compression (contraintes normales "
        "dépassant la résistance du stratifié de peau)"
    ))
    out.append(bullet(
        "Cisaillement de l'âme (contraintes de cisaillement transverse "
        "dépassant la résistance de l'âme)"
    ))
    out.append(bullet(
        "Flambement des peaux — wrinkling : les peaux flambent localement "
        "si l'âme est trop souple"
    ))
    out.append(bullet(
        "Écrasement de l'âme sous charge concentrée au niveau des points "
        "d'appui ou de fixation"
    ))
    out.append(bullet(
        "Décollement peau-âme par défaut de collage ou effort de pelage "
        "excessif"
    ))
    out.append(spacer(1))
    out.append(image_placeholder(
        "Fig. VI-10 — Panneau sandwich composite testé en flexion 4 points "
        "(NASA)  |  Fig. VI-11 — Modes de ruine"
    ))
    out.append(figure_caption(
        "Fig. VI-10 — Panneau sandwich composite utilisé pour des tests à "
        "la NASA  |  Fig. VI-11 — Modes de ruine d'une structure sandwich"
    ))
    out.append(spacer(1))
    out.append(info_box(
        "Synthèse du chapitre 6 : Les structures composites se déclinent "
        "en trois architectures complémentaires. Le monocouche est l'unité "
        "élémentaire aux propriétés anisotropes. Le stratifié combine des "
        "plis d'orientations différentes pour créer un matériau aux "
        "propriétés optimisées dans toutes les directions de sollicitation. "
        "La structure sandwich maximise la rigidité en flexion à masse "
        "minimale en écartant deux peaux rigides par une âme légère. Ces "
        "trois architectures sont souvent combinées au sein d'une même "
        "pièce industrielle."
    ))
    out.append(page_break())
    return out


# ═══════════════════════════════════════════════════════════════════════════
#  ASSEMBLAGE FINAL
# ═══════════════════════════════════════════════════════════════════════════


def main():
    doc = Document(
        page_width_twips=11906, page_height_twips=16838,  # A4
        margin_top=1134, margin_right=1134,
        margin_bottom=1134, margin_left=1417,
    )
    doc.set_header(make_header())
    doc.set_footer(make_footer())

    # Liste des figures
    for p in build_figure_list():
        doc.add(p)
    # Chapitre 5
    for p in build_chap5():
        doc.add(p)
    # Chapitre 6
    for p in build_chap6():
        doc.add(p)

    doc.save(OUTPUT)
    size_kb = os.path.getsize(OUTPUT) / 1024
    print(f"OK Chapitres 5 et 6 (v2) generes : {OUTPUT} ({size_kb:.1f} KB)")


if __name__ == "__main__":
    main()
