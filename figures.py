"""
Generates all figures (~50) for the composites thesis as PNG files.

Two categories:
- Schematic diagrams (composites structure, processes, classifications, ...)
- Styled placeholder cards for photographic figures (so the user can later
  replace them with real photos if desired).

All output goes to assets/ directory.
"""
import os
from lib_png import Canvas, save_png, hex_color

# ============================================================================
# COLOR PALETTE (matches the docx theme)
# ============================================================================
NAVY = hex_color("1B3A6B")
STEEL = hex_color("2E6DA4")
SILVER = hex_color("D6E4F0")
ACCENT = hex_color("E8F4FD")
CREAM = hex_color("F8FBFF")
GOLD = hex_color("C8960C")
DARKGOLD = hex_color("8B6914")
BLACK = hex_color("1A1A1A")
GRAY = hex_color("555555")
LGRAY = hex_color("888888")
WHITE = (255, 255, 255)
RED = hex_color("C0392B")
GREEN = hex_color("27AE60")
ORANGE = hex_color("E67E22")
PURPLE = hex_color("8E44AD")
TEAL = hex_color("16A085")
BROWN = hex_color("8B4513")

# Standard image dimensions (Word A4 minus margins, ~158mm wide)
W = 1100
H = 600

ASSETS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")
os.makedirs(ASSETS, exist_ok=True)


# ============================================================================
# COMMON LAYOUT HELPERS
# ============================================================================


def base_canvas(w=W, h=H, bg=WHITE):
    c = Canvas(w, h, bg=bg)
    return c


def draw_frame(c, color=STEEL, thickness=3):
    c.rect(0, 0, c.w, c.h, color, thickness=thickness)


def draw_title_band(c, title, subtitle=None):
    c.gradient_rect(0, 0, c.w, 70, NAVY, STEEL)
    c.fill_rect(0, 70, c.w, 4, GOLD)
    c.text_centered(title, 0, 20, c.w, WHITE, scale=3)
    if subtitle:
        c.text_centered(subtitle, 0, 50, c.w, SILVER, scale=2)


def draw_caption_band(c, ref):
    c.fill_rect(0, c.h - 35, c.w, 35, NAVY)
    c.text(ref, 20, c.h - 27, GOLD, scale=2)


def draw_box(c, x, y, w, h, fill, border=None, radius=8, text=None,
             text_color=WHITE, text_scale=2, text_y_offset=None):
    c.rounded_rect(x, y, w, h, radius, fill, fill=True)
    if border:
        c.rounded_rect(x, y, w, h, radius, border, fill=False, thickness=2)
    if text:
        if isinstance(text, str):
            text = [text]
        n = len(text)
        line_height = (text_scale * 9) + 6
        total_h = n * line_height - 6
        ty = y + (h - total_h) // 2 if text_y_offset is None else y + text_y_offset
        for i, line in enumerate(text):
            c.text_centered(line, x, ty + i * line_height, w, text_color,
                            scale=text_scale)


def label_under(c, x, y, w, text, color=GRAY, scale=2):
    c.text_centered(text, x, y, w, color, scale=scale)


# ============================================================================
# PHOTO PLACEHOLDER CARDS (styled, informative)
# ============================================================================


def photo_placeholder(filename, ref, title, lines, accent=STEEL,
                      icon_glyph="[ PHOTO ]"):
    """A beautifully-styled placeholder card for photographic figures."""
    c = base_canvas(W, H, bg=CREAM)
    # Top accent bar
    c.gradient_rect(0, 0, W, 80, NAVY, accent)
    c.fill_rect(0, 80, W, 4, GOLD)
    c.text_centered(ref, 0, 18, W, GOLD, scale=2)
    c.text_centered(title.upper(), 0, 45, W, WHITE, scale=3)

    # Inner photo frame
    margin = 60
    fy = 110
    fh = H - fy - 100
    c.rounded_rect(margin, fy, W - 2 * margin, fh, 18, ACCENT, fill=True)
    c.rounded_rect(margin, fy, W - 2 * margin, fh, 18, accent, fill=False,
                   thickness=3)

    # "PHOTO" icon big
    c.text_centered(icon_glyph, 0, fy + 40, W, accent, scale=4)

    # Description lines
    desc_y = fy + 130
    for i, line in enumerate(lines):
        c.text_centered(line, 0, desc_y + i * 32, W, NAVY, scale=2)

    # Footer
    c.fill_rect(0, H - 50, W, 50, NAVY)
    c.text_centered("REMPLACER PAR PHOTO REELLE", 0, H - 38, W, GOLD, scale=2)
    save_png(c, os.path.join(ASSETS, filename))


# ============================================================================
# SCHEMATIC DIAGRAMS
# ============================================================================


def fig_composite_principle():
    """Fig. I-01 (informal): Schéma de principe d'un matériau composite."""
    c = base_canvas(W, H, bg=CREAM)
    draw_title_band(c, "PRINCIPE DU MATERIAU COMPOSITE",
                    "Matrice + Renfort + Additifs = Composite")

    # Three small boxes feeding into a big one (with arrows)
    box_w, box_h = 200, 110
    yy = 180
    # Matrix
    draw_box(c, 50, yy, box_w, box_h, STEEL, GOLD, 12,
             ["MATRICE", "(Polymere)"], WHITE, 2)
    # Reinforcement
    draw_box(c, 50, yy + 150, box_w, box_h, NAVY, GOLD, 12,
             ["RENFORT", "(Fibres)"], WHITE, 2)
    # Additives
    draw_box(c, 50, yy + 300, box_w, box_h, GOLD, NAVY, 12,
             ["CHARGES &", "ADDITIFS"], WHITE, 2)

    # Plus signs
    c.text("+", 280, yy + 240, NAVY, scale=4)

    # Arrows
    c.arrow(260, yy + 55, 600, yy + 230, NAVY, thickness=3, head=14)
    c.arrow(260, yy + 205, 600, yy + 230, NAVY, thickness=3, head=14)
    c.arrow(260, yy + 355, 600, yy + 290, NAVY, thickness=3, head=14)

    # Result box
    draw_box(c, 600, yy + 130, 420, 180, NAVY, GOLD, 18,
             ["MATERIAU", "COMPOSITE"], GOLD, 4)

    draw_caption_band(c, "Fig. I-01 - Principe : matrice + renfort + additifs")
    save_png(c, os.path.join(ASSETS, "fig_I_01.png"))


def fig_modulus_density():
    """Fig. I-02: Diagramme module de Young / densité."""
    c = base_canvas(W, H, bg=WHITE)
    draw_title_band(c, "DIAGRAMME MODULE DE YOUNG / DENSITE",
                    "Positionnement des composites")

    # Plot area
    plot_x, plot_y = 110, 110
    plot_w, plot_h = W - 160, H - 200
    c.rect(plot_x, plot_y, plot_w, plot_h, BLACK, thickness=2)

    # Grid
    for i in range(1, 5):
        gx = plot_x + i * plot_w // 5
        c.line(gx, plot_y, gx, plot_y + plot_h, SILVER, 1)
        gy = plot_y + i * plot_h // 5
        c.line(plot_x, gy, plot_x + plot_w, gy, SILVER, 1)

    # Axis labels
    c.text("E (GPa)", plot_x - 90, plot_y - 20, BLACK, scale=2)
    c.text("0", plot_x - 30, plot_y + plot_h + 10, BLACK, scale=2)
    c.text("rho (g/cm3)", plot_x + plot_w - 100, plot_y + plot_h + 10, BLACK, scale=2)

    # Material clouds
    def cloud(cx, cy, rx, ry, color, label):
        for r in range(min(rx, ry)):
            t = r / max(1, min(rx, ry))
            for ang in range(0, 360, 4):
                import math
                a = math.radians(ang)
                px = int(cx + (rx - r) * math.cos(a))
                py = int(cy + (ry - r) * math.sin(a))
                c._set(px, py, color)
        c.text(label, cx - 40, cy - 10, WHITE, scale=2)

    # Polymers (low E, low rho) - bottom left
    cloud(plot_x + 60, plot_y + plot_h - 50, 50, 30, ORANGE, "PLAST.")
    # Composites (high E, low-med rho) - upper-mid
    cloud(plot_x + 280, plot_y + 80, 80, 60, GREEN, "COMP.")
    # Metals (high E, high rho) - upper-right
    cloud(plot_x + 600, plot_y + 110, 100, 70, STEEL, "METAUX")
    # Ceramics (very high E, med rho)
    cloud(plot_x + 480, plot_y + 50, 60, 40, PURPLE, "CERAM.")
    # Wood (low E, very low rho)
    cloud(plot_x + 100, plot_y + plot_h - 100, 40, 25, BROWN, "BOIS")

    draw_caption_band(c, "Fig. I-02 - Diagramme E/rho - Position des composites")
    save_png(c, os.path.join(ASSETS, "fig_I_02.png"))


def fig_families_tree():
    """Fig. I-03: Les grandes familles de matériaux composites."""
    c = base_canvas(W, H + 100, bg=CREAM)
    draw_title_band(c, "LES GRANDES FAMILLES DE COMPOSITES",
                    "Classification par nature de matrice")

    # Root
    rx, ry = W // 2 - 180, 110
    draw_box(c, rx, ry, 360, 70, NAVY, GOLD, 14,
             "MATERIAUX COMPOSITES", WHITE, 3)

    # 5 children
    children = [
        ("Matrice\nORGANIQUE", STEEL),
        ("Matrice\nMETALLIQUE", PURPLE),
        ("Matrice\nMINERALE", ORANGE),
        ("Base\nELASTOMERE", TEAL),
        ("BIO-\nCOMPOSITES", GREEN),
    ]
    n = len(children)
    cy = 280
    box_w = 180
    box_h = 120
    total_w = n * box_w + (n - 1) * 20
    cx_start = (W - total_w) // 2
    parent_cx = W // 2
    parent_by = ry + 70
    for i, (label, color) in enumerate(children):
        x = cx_start + i * (box_w + 20)
        # Connector
        c.line(parent_cx, parent_by, x + box_w // 2, cy, NAVY, 2)
        c.fill_circle(x + box_w // 2, cy, 4, NAVY)
        # Box
        lines = label.split("\n")
        draw_box(c, x, cy, box_w, box_h, color, NAVY, 12, lines, WHITE, 2)

    # Sub-children of organic (3 sub-types)
    sub = [("Thermoplast.", STEEL), ("Thermodurc.", NAVY), ("Carbone-C", BLACK)]
    sx = cx_start + 0 * (box_w + 20) + box_w // 2
    sy_top = cy + box_h
    sy = sy_top + 80
    sub_w = 130
    for i, (lbl, col) in enumerate(sub):
        x = sx - 200 + i * 150
        c.line(sx, sy_top, x + sub_w // 2, sy, STEEL, 2)
        draw_box(c, x, sy, sub_w, 70, col, GOLD, 10, lbl, WHITE, 2)

    draw_caption_band(c, "Fig. I-03 - Classification des familles de composites")
    save_png(c, os.path.join(ASSETS, "fig_I_03.png"))


def fig_td_vs_tp():
    """Fig. I-08: Comparatif thermodurcissable vs thermoplastique."""
    c = base_canvas(W, H + 50, bg=WHITE)
    draw_title_band(c, "COMPARATIF TD vs TP",
                    "Thermodurcissables vs Thermoplastiques")

    rows = [
        ("Critere", "Thermodurcissable", "Thermoplastique"),
        ("Temp. service", "Elevee (>200 C)", "Moyenne (<150 C)"),
        ("Recyclabilite", "Difficile", "Bonne"),
        ("Mise en oeuvre", "Lente (cuisson)", "Rapide (fusion)"),
        ("Resistance choc", "Faible-moyenne", "Bonne"),
        ("Rigidite", "Tres bonne", "Moyenne"),
        ("Cout", "Eleve", "Variable"),
    ]
    table_x = 60
    table_y = 110
    cw = (W - 120) // 3
    rh = 60
    for r, row in enumerate(rows):
        for col, txt in enumerate(row):
            x = table_x + col * cw
            y = table_y + r * rh
            if r == 0:
                bg = NAVY
                fg = WHITE
                scale = 2
            else:
                bg = ACCENT if r % 2 else CREAM
                fg = NAVY if col == 0 else BLACK
                scale = 2
            c.fill_rect(x, y, cw, rh, bg)
            c.rect(x, y, cw, rh, STEEL, 2)
            c.text_centered(txt, x, y + rh // 2 - 9, cw, fg, scale=scale)

    draw_caption_band(c, "Fig. I-08 - Comparatif des matrices TD vs TP")
    save_png(c, os.path.join(ASSETS, "fig_I_08.png"))


def fig_biocomposite_lifecycle():
    """Fig. I-12: Cycle de vie / recyclabilité des bio-composites."""
    c = base_canvas(W, H, bg=CREAM)
    draw_title_band(c, "CYCLE DE VIE DES BIO-COMPOSITES",
                    "Production - Usage - Fin de vie")

    # Circular flow with 5 stages
    import math
    cx, cy = W // 2, H // 2 + 30
    r = 180
    stages = [
        ("CULTURE\nbiomasse", GREEN),
        ("EXTRACTION\nfibres", TEAL),
        ("FABRICATION\ncomposite", STEEL),
        ("UTILISATION\nproduits", ORANGE),
        ("COMPOSTAGE/\nRECYCLAGE", DARKGOLD),
    ]
    n = len(stages)
    box_w, box_h = 160, 80
    positions = []
    for i, (label, color) in enumerate(stages):
        ang = math.radians(-90 + 360 * i / n)
        bx = int(cx + r * math.cos(ang) - box_w // 2)
        by = int(cy + r * math.sin(ang) - box_h // 2)
        positions.append((bx + box_w // 2, by + box_h // 2))
        lines = label.split("\n")
        draw_box(c, bx, by, box_w, box_h, color, NAVY, 12, lines, WHITE, 2)

    # Arrows between stages (circular)
    for i in range(n):
        x0, y0 = positions[i]
        x1, y1 = positions[(i + 1) % n]
        # Pull arrow toward center slightly
        dx, dy = x1 - x0, y1 - y0
        length = math.hypot(dx, dy)
        ux, uy = dx / length, dy / length
        sx = int(x0 + ux * 70)
        sy = int(y0 + uy * 35)
        ex = int(x1 - ux * 70)
        ey = int(y1 - uy * 35)
        c.arrow(sx, sy, ex, ey, NAVY, thickness=3, head=12)

    # Center label
    c.fill_circle(cx, cy, 60, GOLD)
    c.text_centered("100%", 0, cy - 25, W, NAVY, scale=3)
    c.text_centered("BIO", 0, cy + 5, W, NAVY, scale=2)

    draw_caption_band(c, "Fig. I-12 - Cycle de vie des bio-composites")
    save_png(c, os.path.join(ASSETS, "fig_I_12.png"))


def fig_matrix_classification():
    """Fig. II-01: Classification des matrices."""
    c = base_canvas(W, H, bg=CREAM)
    draw_title_band(c, "CLASSIFICATION DES MATRICES",
                    "Organique - Metallique - Minerale")

    # Tree
    cx_root = W // 2 - 130
    draw_box(c, cx_root, 110, 260, 60, NAVY, GOLD, 12, "MATRICES", WHITE, 3)

    children = [("ORGANIQUE", STEEL), ("METALLIQUE", PURPLE), ("MINERALE", ORANGE)]
    box_w = 220
    spacing = 40
    total_w = len(children) * box_w + (len(children) - 1) * spacing
    start_x = (W - total_w) // 2
    cy = 230
    for i, (lbl, col) in enumerate(children):
        x = start_x + i * (box_w + spacing)
        c.line(W // 2, 170, x + box_w // 2, cy, NAVY, 2)
        draw_box(c, x, cy, box_w, 70, col, NAVY, 12, lbl, WHITE, 3)

    # Sub: Organique -> TD/TP/Elast
    org_subs = [("THERMODURC.", "Epoxy, polyester"),
                ("THERMOPLAST.", "PEEK, PA, PP"),
                ("ELASTOMERE", "Silicone, PU")]
    org_x = start_x
    sy = cy + 70
    for i, (lbl, ex) in enumerate(org_subs):
        x = org_x - 60 + i * 110
        c.line(org_x + box_w // 2, sy, x + 90, sy + 70, STEEL, 2)
        draw_box(c, x, sy + 70, 180, 80, ACCENT, STEEL, 8,
                 [lbl, ex], NAVY, 2)

    # Sub: Metallique
    met_x = start_x + box_w + spacing
    met_subs = ["Al, Mg, Ti", "Acier"]
    for i, lbl in enumerate(met_subs):
        x = met_x + i * 110
        c.line(met_x + box_w // 2, sy, x + 50, sy + 70, STEEL, 2)
        draw_box(c, x, sy + 70, 100, 80, ACCENT, PURPLE, 8, lbl, NAVY, 2)

    # Sub: Minerale
    min_x = start_x + 2 * (box_w + spacing)
    min_subs = ["SiC, Al2O3", "C-C", "Verre"]
    for i, lbl in enumerate(min_subs):
        x = min_x - 30 + i * 80
        c.line(min_x + box_w // 2, sy, x + 35, sy + 70, STEEL, 2)
        draw_box(c, x, sy + 70, 75, 80, ACCENT, ORANGE, 8, lbl, NAVY, 2)

    draw_caption_band(c, "Fig. II-01 - Classification des matrices")
    save_png(c, os.path.join(ASSETS, "fig_II_01.png"))


def fig_thermoset_structure():
    """Fig. II-02: Structure moléculaire des thermodurcissables (réseau 3D)."""
    c = base_canvas(W, H, bg=WHITE)
    draw_title_band(c, "STRUCTURE THERMODURCISSABLE",
                    "Reseau tridimensionnel reticule")

    import math
    import random
    random.seed(42)
    # Generate a random 3D-ish lattice with cross-links
    plot_x, plot_y = 70, 110
    plot_w, plot_h = W - 140, H - 200

    # Generate nodes on a perturbed grid
    nodes = []
    rows, cols = 6, 12
    for r in range(rows):
        for col in range(cols):
            jx = random.randint(-15, 15)
            jy = random.randint(-15, 15)
            x = plot_x + 40 + col * (plot_w - 80) // (cols - 1) + jx
            y = plot_y + 30 + r * (plot_h - 60) // (rows - 1) + jy
            nodes.append((x, y))

    # Draw cross-link lines (connect each node to nearby ones)
    for i, (x1, y1) in enumerate(nodes):
        for j, (x2, y2) in enumerate(nodes):
            if i < j:
                d = math.hypot(x1 - x2, y1 - y2)
                if d < 100 and random.random() < 0.45:
                    c.line(x1, y1, x2, y2, STEEL, 2)

    # Draw atoms (nodes)
    for x, y in nodes:
        c.fill_circle(x, y, 8, NAVY)
        c.circle(x, y, 8, GOLD, thickness=1)

    # Legend
    c.fill_rect(plot_x, plot_y + plot_h - 60, 280, 50, ACCENT)
    c.rect(plot_x, plot_y + plot_h - 60, 280, 50, NAVY, 2)
    c.fill_circle(plot_x + 25, plot_y + plot_h - 35, 8, NAVY)
    c.text("Monomere", plot_x + 50, plot_y + plot_h - 45, BLACK, scale=2)
    c.line(plot_x + 25 - 12, plot_y + plot_h - 15, plot_x + 25 + 12,
           plot_y + plot_h - 15, STEEL, 3)
    c.text("Liaison reticulee", plot_x + 50, plot_y + plot_h - 22, BLACK,
           scale=2)

    draw_caption_band(c, "Fig. II-02 - Structure 3D reticulee thermodurcissable")
    save_png(c, os.path.join(ASSETS, "fig_II_02.png"))


def fig_thermoplastic_structure():
    """Fig. II-03: Structure moléculaire des thermoplastiques (linéaire)."""
    c = base_canvas(W, H, bg=WHITE)
    draw_title_band(c, "STRUCTURE THERMOPLASTIQUE",
                    "Chaines lineaires - aucune reticulation")

    import random
    import math
    random.seed(7)

    # Draw 5 wavy chains
    plot_x, plot_y = 60, 130
    plot_w, plot_h = W - 120, H - 220

    colors = [NAVY, STEEL, PURPLE, TEAL, ORANGE]
    n_chains = 5
    for i in range(n_chains):
        y_base = plot_y + 50 + i * (plot_h // n_chains)
        col = colors[i % len(colors)]
        # Generate wavy path
        prev = None
        for x in range(plot_x + 20, plot_x + plot_w - 20, 8):
            phase = (x / 60) + i * 0.7
            y = int(y_base + 25 * math.sin(phase) + random.randint(-3, 3))
            if prev is not None:
                c.line(prev[0], prev[1], x, y, col, 3)
            prev = (x, y)
            # Atoms every ~30 px
            if x % 30 < 8:
                c.fill_circle(x, y, 6, col)

    # Note
    c.text_centered("Chaines paralleles non liees - peuvent glisser sous chaleur",
                    0, H - 100, W, GRAY, scale=2)

    draw_caption_band(c, "Fig. II-03 - Structure lineaire thermoplastique")
    save_png(c, os.path.join(ASSETS, "fig_II_03.png"))


def fig_reinforcement_classification():
    """Fig. II-04: Classification des renforts."""
    c = base_canvas(W, H, bg=CREAM)
    draw_title_band(c, "CLASSIFICATION DES RENFORTS",
                    "Origine - Forme - Architecture")

    # Root
    draw_box(c, W // 2 - 130, 110, 260, 60, NAVY, GOLD, 12, "RENFORTS", WHITE, 3)

    cats = [("MINERAUX", STEEL,
             ["Verre", "Carbone", "Bore", "Ceramique"]),
            ("ORGANIQUES", TEAL,
             ["Aramide", "Polyester", "Polyamide"]),
            ("METALLIQUES", PURPLE,
             ["Acier", "Bore-W"]),
            ("VEGETAUX", GREEN,
             ["Lin, jute", "Chanvre", "Bambou", "Sisal"])]

    box_w = 220
    spacing = 30
    total_w = len(cats) * box_w + (len(cats) - 1) * spacing
    start_x = (W - total_w) // 2
    cy = 220
    for i, (lbl, col, items) in enumerate(cats):
        x = start_x + i * (box_w + spacing)
        # Connector
        c.line(W // 2, 170, x + box_w // 2, cy, NAVY, 2)
        # Header box
        draw_box(c, x, cy, box_w, 50, col, NAVY, 8, lbl, WHITE, 2)
        # Body box (items)
        c.fill_rect(x, cy + 50, box_w, 30 * len(items) + 20, ACCENT)
        c.rect(x, cy + 50, box_w, 30 * len(items) + 20, col, 2)
        for k, item in enumerate(items):
            c.text("- " + item, x + 20, cy + 60 + k * 30, NAVY, scale=2)

    draw_caption_band(c, "Fig. II-04 - Classification des renforts")
    save_png(c, os.path.join(ASSETS, "fig_II_04.png"))


def fig_carbon_fiber_process():
    """Fig. II-07: Procédé de fabrication des fibres de carbone."""
    c = base_canvas(W, H, bg=WHITE)
    draw_title_band(c, "FABRICATION DES FIBRES DE CARBONE",
                    "PAN -> Oxydation -> Carbonisation -> Graphitisation")

    steps = [
        ("PAN", "Polyacrylo-\nnitrile", "20 C", STEEL),
        ("OXYDATION", "Stabilisation\nair", "200-300 C", ORANGE),
        ("CARBONISA-\nTION", "Inerte\n(N2)", "1000-1500 C", RED),
        ("GRAPHITISA-\nTION", "Inerte\n(N2)", "2000-3000 C", PURPLE),
        ("FIBRES\nC FINALES", "HR ou HM\nE > 230 GPa", "20 C", NAVY),
    ]
    n = len(steps)
    box_w = (W - 60 - (n - 1) * 30) // n
    box_h = 200
    yy = 130
    for i, (title, sub1, sub2, color) in enumerate(steps):
        x = 30 + i * (box_w + 30)
        draw_box(c, x, yy, box_w, box_h, color, NAVY, 12, [], WHITE, 2)
        c.text_centered(title.split("\n")[0], x, yy + 20, box_w, WHITE, scale=2)
        if "\n" in title:
            c.text_centered(title.split("\n")[1], x, yy + 50, box_w, WHITE,
                            scale=2)
        # Subs
        c.fill_rect(x + 10, yy + 90, box_w - 20, 100, WHITE)
        for j, line in enumerate(sub1.split("\n")):
            c.text_centered(line, x + 10, yy + 100 + j * 24, box_w - 20,
                            color, scale=2)
        c.text_centered(sub2, x + 10, yy + 160, box_w - 20, GOLD, scale=2)
        # Arrow
        if i < n - 1:
            ax = x + box_w + 5
            c.arrow(ax, yy + box_h // 2, ax + 20, yy + box_h // 2, NAVY,
                    thickness=4, head=14)

    draw_caption_band(c, "Fig. II-07 - Procede de fabrication des fibres de carbone")
    save_png(c, os.path.join(ASSETS, "fig_II_07.png"))


def fig_charges_additives():
    """Fig. II-09: Charges et additifs (icones)."""
    c = base_canvas(W, H, bg=CREAM)
    draw_title_band(c, "CHARGES ET ADDITIFS",
                    "Fonctions principales en composites")

    items = [
        ("CHARGES", "Reduction\ncout matiere", STEEL),
        ("IGNIFUGES", "Resistance\nau feu", RED),
        ("STABILISANTS", "Protection\nUV / temp.", PURPLE),
        ("LUBRIFIANTS", "Demoulage\nfacilite", GREEN),
        ("PIGMENTS", "Coloration\ndes pieces", ORANGE),
        ("ANTISTATIQUES", "Decharge\nelectrique", TEAL),
    ]
    cols = 3
    rows = 2
    pad = 30
    box_w = (W - pad * (cols + 1)) // cols
    box_h = (H - 130 - pad * (rows + 1)) // rows
    for idx, (title, desc, color) in enumerate(items):
        r = idx // cols
        col = idx % cols
        x = pad + col * (box_w + pad)
        y = 110 + pad + r * (box_h + pad)
        draw_box(c, x, y, box_w, box_h, color, NAVY, 14, [], WHITE)
        c.text_centered(title, x, y + 25, box_w, WHITE, scale=3)
        # Description
        c.fill_rect(x + 20, y + 80, box_w - 40, 80, WHITE)
        for j, line in enumerate(desc.split("\n")):
            c.text_centered(line, x + 20, y + 95 + j * 28, box_w - 40, color,
                            scale=2)

    draw_caption_band(c, "Fig. II-09 - Roles des charges et additifs")
    save_png(c, os.path.join(ASSETS, "fig_II_09.png"))


def fig_contact_lamination():
    """Fig. III-02: Stratification au contact."""
    c = base_canvas(W, H, bg=WHITE)
    draw_title_band(c, "STRATIFICATION AU CONTACT",
                    "Procede manuel - moule ouvert")

    # Mold (curve at bottom)
    mold_y = H - 180
    c.fill_rect(80, mold_y, W - 160, 60, GRAY)
    c.rect(80, mold_y, W - 160, 60, BLACK, 3)
    c.text("MOULE", 100, mold_y + 22, WHITE, scale=2)

    # Layers stacked above mold
    layers = [
        ("Gel-coat", GOLD, 12),
        ("Mat de verre 1", STEEL, 16),
        ("Resine + catalyseur", ACCENT, 8),
        ("Tissu de verre", NAVY, 16),
        ("Resine", ACCENT, 8),
        ("Mat de verre 2", STEEL, 16),
    ]
    y_top = mold_y - 8
    for label, col, h in layers:
        y_top -= h
        c.fill_rect(120, y_top, W - 240, h, col)
        c.rect(120, y_top, W - 240, h, BLACK, 1)
        c.text(label, W - 220, y_top + h // 2 - 9, BLACK, scale=2)

    # Brush + roller icons (simplified)
    # Brush: handle (stick) + bristles
    c.fill_rect(180, 130, 12, 80, BROWN)
    c.fill_rect(165, 210, 42, 25, GOLD)
    c.text("PINCEAU", 145, 245, NAVY, scale=2)

    # Roller (small pictogram)
    c.fill_rect(900, 130, 8, 80, BROWN)
    c.fill_rect(870, 200, 70, 30, NAVY)
    c.line(870, 215, 940, 215, GOLD, 2)
    c.text("ROULEAU", 880, 245, NAVY, scale=2)

    # Arrows for application
    c.arrow(220, 200, 280, mold_y - 30, RED, thickness=3, head=12)
    c.arrow(870, 220, 800, mold_y - 30, RED, thickness=3, head=12)

    draw_caption_band(c, "Fig. III-02 - Principe de la stratification au contact")
    save_png(c, os.path.join(ASSETS, "fig_III_02.png"))


def fig_spray_lamination():
    """Fig. III-05: Projection simultanée."""
    c = base_canvas(W, H, bg=WHITE)
    draw_title_band(c, "PROJECTION SIMULTANEE",
                    "Resine + catalyseur + roving coupe")

    # Gun icon
    gun_x, gun_y = 200, 150
    c.fill_rect(gun_x, gun_y, 120, 50, NAVY)
    c.fill_rect(gun_x + 100, gun_y - 10, 30, 70, NAVY)
    c.fill_rect(gun_x - 30, gun_y + 15, 30, 20, GOLD)  # trigger
    c.text("PISTOLET", gun_x + 5, gun_y + 18, WHITE, scale=2)

    # Tank (resin)
    c.fill_rect(60, 130, 100, 100, STEEL)
    c.rect(60, 130, 100, 100, BLACK, 2)
    c.text("RESINE", 70, 170, WHITE, scale=2)

    # Tank (catalyst)
    c.fill_rect(60, 250, 100, 80, GOLD)
    c.rect(60, 250, 100, 80, BLACK, 2)
    c.text("CATAL.", 75, 280, WHITE, scale=2)

    # Roving (continuous strand input)
    c.fill_rect(60, 350, 100, 70, ACCENT)
    c.rect(60, 350, 100, 70, BLACK, 2)
    c.text("ROVING", 70, 380, NAVY, scale=2)

    # Pipes from tanks to gun
    c.line(160, 180, gun_x, gun_y + 20, NAVY, 3)
    c.line(160, 290, gun_x, gun_y + 30, GOLD, 3)
    c.line(160, 385, gun_x, gun_y + 40, GREEN, 3)

    # Spray cone going to mold
    spray_x = gun_x + 130
    spray_y = gun_y + 25
    for i in range(0, 200, 4):
        sx = spray_x + i
        for off in range(-i // 6, i // 6 + 1, 3):
            c._set(sx, spray_y + off, GREEN)
            c._set(sx, spray_y + off + 1, STEEL)

    # Mold
    mold_x = spray_x + 200
    c.fill_rect(mold_x, gun_y - 30, 260, 250, GRAY)
    c.rect(mold_x, gun_y - 30, 260, 250, BLACK, 3)
    c.text("MOULE", mold_x + 100, gun_y + 90, WHITE, scale=3)

    # Layer on mold
    c.fill_rect(mold_x + 10, gun_y - 18, 240, 18, STEEL)
    c.text("Composite", mold_x + 90, gun_y - 14, WHITE, scale=2)

    draw_caption_band(c, "Fig. III-05 - Principe de la projection simultanee")
    save_png(c, os.path.join(ASSETS, "fig_III_05.png"))


def fig_rtm_process():
    """Fig. III-08: Principe du moulage RTM."""
    c = base_canvas(W, H, bg=WHITE)
    draw_title_band(c, "MOULAGE RTM",
                    "Resin Transfer Moulding - moule ferme")

    # Upper mold half
    um_x = 250
    um_y = 130
    um_w = W - 500
    c.fill_rect(um_x, um_y, um_w, 80, GRAY)
    c.rect(um_x, um_y, um_w, 80, BLACK, 3)
    c.text("MOULE SUPERIEUR", um_x + 80, um_y + 30, WHITE, scale=2)

    # Lower mold
    lm_y = um_y + 130
    c.fill_rect(um_x, lm_y, um_w, 80, GRAY)
    c.rect(um_x, lm_y, um_w, 80, BLACK, 3)
    c.text("MOULE INFERIEUR", um_x + 80, lm_y + 30, WHITE, scale=2)

    # Cavity (preform)
    cav_y = um_y + 80
    c.fill_rect(um_x + 30, cav_y, um_w - 60, 50, NAVY)
    c.text("PREFORME (renfort sec)", um_x + 60, cav_y + 18, WHITE, scale=2)

    # Resin tank
    tank_x = 60
    tank_y = 200
    c.fill_rect(tank_x, tank_y, 130, 140, STEEL)
    c.rect(tank_x, tank_y, 130, 140, BLACK, 3)
    c.text("RESINE", tank_x + 25, tank_y + 60, WHITE, scale=3)
    c.text("liquide", tank_x + 25, tank_y + 100, WHITE, scale=2)

    # Pump
    pump_x = tank_x + 140
    c.fill_circle(pump_x + 30, tank_y + 70, 30, GOLD)
    c.text("P", pump_x + 22, tank_y + 60, NAVY, scale=3)
    c.line(tank_x + 130, tank_y + 70, pump_x + 5, tank_y + 70, NAVY, 3)

    # Pipe to mold
    c.line(pump_x + 60, tank_y + 70, um_x, cav_y + 25, NAVY, 4)
    # arrow head
    c.arrow(pump_x + 60, tank_y + 70, um_x, cav_y + 25, NAVY, thickness=4,
            head=14)

    # Air vent on right
    vent_x = um_x + um_w
    c.line(vent_x, cav_y + 25, vent_x + 100, cav_y + 25, GREEN, 4)
    c.arrow(vent_x, cav_y + 25, vent_x + 100, cav_y + 25, GREEN, thickness=4,
            head=14)
    c.text("Event", vent_x + 5, cav_y - 25, GREEN, scale=2)

    # Pressure indicators
    c.text("Injection BP (1-10 bars)", um_x - 220, lm_y + 110, NAVY, scale=2)

    draw_caption_band(c, "Fig. III-08 - Principe du moulage RTM")
    save_png(c, os.path.join(ASSETS, "fig_III_08.png"))


def fig_cold_compression():
    """Fig. III-10: Compression à froid."""
    c = base_canvas(W, H, bg=WHITE)
    draw_title_band(c, "COMPRESSION A FROID",
                    "Presse mecanique - polymerisation a temp. ambiante")

    # Press structure
    # Top platen
    c.fill_rect(200, 130, W - 400, 60, GRAY)
    c.rect(200, 130, W - 400, 60, BLACK, 3)
    c.text("PLATEAU SUPERIEUR", 260, 150, WHITE, scale=3)

    # Vertical pillars
    c.fill_rect(180, 130, 20, H - 230, NAVY)
    c.fill_rect(W - 200, 130, 20, H - 230, NAVY)

    # Force arrows down
    for x in (300, 500, 700, 900):
        c.arrow(x, 50, x, 125, RED, thickness=4, head=14)
    c.text("FORCE F", 460, 30, RED, scale=3)

    # Upper mold
    c.fill_rect(280, 200, W - 560, 50, STEEL)
    c.rect(280, 200, W - 560, 50, BLACK, 2)
    c.text("Moule sup.", 320, 215, WHITE, scale=2)

    # Material in cavity
    c.fill_rect(290, 250, W - 580, 30, NAVY)
    c.text("Renfort + resine", 350, 257, WHITE, scale=2)

    # Lower mold
    c.fill_rect(280, 280, W - 560, 50, STEEL)
    c.rect(280, 280, W - 560, 50, BLACK, 2)
    c.text("Moule inf.", 320, 295, WHITE, scale=2)

    # Bottom platen
    c.fill_rect(200, 380, W - 400, 60, GRAY)
    c.rect(200, 380, W - 400, 60, BLACK, 3)
    c.text("PLATEAU INFERIEUR", 260, 400, WHITE, scale=3)

    # Force arrows up
    for x in (300, 500, 700, 900):
        c.arrow(x, H - 130, x, H - 195, RED, thickness=4, head=14)

    draw_caption_band(c, "Fig. III-10 - Principe de la compression a froid")
    save_png(c, os.path.join(ASSETS, "fig_III_10.png"))


def fig_hp_injection():
    """Fig. III-14: Moulage par injection HP."""
    c = base_canvas(W, H, bg=WHITE)
    draw_title_band(c, "INJECTION HAUTE PRESSION",
                    "Plastification - injection - maintien - ejection")

    # Hopper (granules)
    c.fill_rect(80, 130, 100, 80, GOLD)
    c.rect(80, 130, 100, 80, BLACK, 3)
    c.text("GRANULES", 85, 165, NAVY, scale=2)
    # funnel
    import math
    for i in range(40):
        c.fill_rect(80 + i, 210 + i, 100 - 2 * i, 1, GOLD)
    c.line(80, 210, 130, 250, BLACK, 2)
    c.line(180, 210, 130, 250, BLACK, 2)

    # Heated barrel
    barrel_y = 250
    c.fill_rect(120, barrel_y, 600, 60, STEEL)
    c.rect(120, barrel_y, 600, 60, BLACK, 3)
    # Heating bands
    for x in (200, 320, 440, 560, 680):
        c.fill_rect(x, barrel_y - 8, 20, 8, RED)
        c.fill_rect(x, barrel_y + 60, 20, 8, RED)

    # Screw inside
    sx = 130
    while sx < 700:
        c.line(sx, barrel_y + 10, sx + 20, barrel_y + 50, GOLD, 2)
        c.line(sx + 10, barrel_y + 10, sx + 30, barrel_y + 50, GOLD, 2)
        sx += 20
    c.text("VIS DE PLASTIFICATION", 240, barrel_y + 22, WHITE, scale=2)

    # Nozzle
    c.fill_rect(720, barrel_y + 15, 30, 30, NAVY)

    # Mold (closed)
    mold_x = 760
    c.fill_rect(mold_x, 200, 220, 160, GRAY)
    c.rect(mold_x, 200, 220, 160, BLACK, 3)
    # Cavity in middle
    c.fill_rect(mold_x + 30, 260, 160, 40, NAVY)
    c.text("CAVITE", mold_x + 70, 270, WHITE, scale=2)
    c.text("MOULE", mold_x + 80, 220, WHITE, scale=3)

    # Pressure
    c.text("HP: 150-180 bars", mold_x + 30, 380, RED, scale=2)
    c.text("T: 150-160 C", 200, 350, ORANGE, scale=2)

    draw_caption_band(c, "Fig. III-14 - Cycle de moulage par injection HP")
    save_png(c, os.path.join(ASSETS, "fig_III_14.png"))


def fig_pultrusion():
    """Fig. III-15: Principe de la pultrusion."""
    c = base_canvas(W, H, bg=WHITE)
    draw_title_band(c, "PULTRUSION",
                    "Procede continu - profiles structuraux")

    yy = 220

    # Roving spools (left)
    for i in range(3):
        cx = 80
        cy = 180 + i * 80
        c.fill_circle(cx, cy, 30, GOLD)
        c.circle(cx, cy, 30, NAVY, 3)
        c.fill_circle(cx, cy, 8, NAVY)

    c.text("BOBINES", 50, 400, NAVY, scale=2)
    c.text("ROVING", 55, 425, NAVY, scale=2)

    # Resin bath
    bath_x = 220
    c.fill_rect(bath_x, yy, 150, 100, STEEL)
    c.rect(bath_x, yy, 150, 100, BLACK, 3)
    c.fill_rect(bath_x + 10, yy + 50, 130, 40, ACCENT)  # liquid
    c.text("BAIN", bath_x + 30, yy + 20, WHITE, scale=3)
    c.text("RESINE", bath_x + 25, yy + 60, NAVY, scale=2)

    # Strands
    for i in range(3):
        c.line(110, 180 + i * 80, bath_x, yy + 50, GOLD, 2)
    # Through bath
    c.line(bath_x, yy + 70, bath_x + 150, yy + 50, GREEN, 4)

    # Heated die
    die_x = bath_x + 200
    c.fill_rect(die_x, yy, 150, 100, NAVY)
    c.rect(die_x, yy, 150, 100, BLACK, 3)
    # Heating bands
    for x in (die_x + 30, die_x + 90):
        c.fill_rect(x, yy - 8, 30, 8, RED)
        c.fill_rect(x, yy + 100, 30, 8, RED)
    c.text("FILIERE", die_x + 25, yy + 30, GOLD, scale=2)
    c.text("CHAUFFEE", die_x + 15, yy + 60, GOLD, scale=2)
    # Strands going through
    c.line(bath_x + 150, yy + 50, die_x + 150, yy + 50, NAVY, 5)

    # Pulling unit
    pull_x = die_x + 200
    c.fill_rect(pull_x, yy + 20, 100, 60, GRAY)
    c.rect(pull_x, yy + 20, 100, 60, BLACK, 3)
    c.fill_circle(pull_x + 20, yy + 50, 12, NAVY)
    c.fill_circle(pull_x + 80, yy + 50, 12, NAVY)
    c.text("TIRAGE", pull_x + 15, yy + 90, NAVY, scale=2)

    # Connecting strand to pulling
    c.line(die_x + 150, yy + 50, pull_x, yy + 50, NAVY, 5)

    # Output: profile
    out_x = pull_x + 130
    c.fill_rect(out_x, yy + 30, 200, 40, NAVY)
    c.rect(out_x, yy + 30, 200, 40, BLACK, 2)
    c.text("PROFILE", out_x + 50, yy + 42, WHITE, scale=2)
    c.line(pull_x + 100, yy + 50, out_x, yy + 50, NAVY, 5)

    # Saw
    saw_x = out_x + 220
    c.line(saw_x, yy - 20, saw_x, yy + 100, RED, 4)
    c.text("V", saw_x - 8, yy - 30, RED, scale=2)
    c.text("scie", saw_x - 15, yy + 110, RED, scale=2)

    draw_caption_band(c, "Fig. III-15 - Principe de la pultrusion")
    save_png(c, os.path.join(ASSETS, "fig_III_15.png"))


def fig_monolayer():
    """Fig. III-17: Structure monocouche unidirectionnelle."""
    c = base_canvas(W, H, bg=CREAM)
    draw_title_band(c, "STRUCTURE MONOCOUCHE",
                    "Renfort unidirectionnel - fibres paralleles")

    # Single ply with horizontal fibers
    py, ph = 180, 250
    pl_x, pl_w = 100, W - 200
    c.fill_rect(pl_x, py, pl_w, ph, ACCENT)
    c.rect(pl_x, py, pl_w, ph, NAVY, 3)
    c.text("MATRICE", pl_x + 20, py + 10, NAVY, scale=2)

    # Horizontal fibers
    for i in range(20):
        fy = py + 30 + i * 11
        c.line(pl_x + 10, fy, pl_x + pl_w - 10, fy, NAVY, 3)

    # Direction arrow
    c.arrow(pl_x + 50, py + ph + 30, pl_x + pl_w - 50, py + ph + 30, GOLD,
            thickness=4, head=14)
    c.text_centered("Direction des fibres (sens 1)", 0, py + ph + 50, W, NAVY,
                    scale=2)

    # Properties box
    pbx = 100
    pby = 480
    c.fill_rect(pbx, pby, W - 200, 70, NAVY)
    c.text("Anisotrope: rigide selon les fibres, faible perpendiculaire", pbx + 30,
           pby + 25, WHITE, scale=2)

    draw_caption_band(c, "Fig. III-17 - Structure de composite monocouche unidirectionnel")
    save_png(c, os.path.join(ASSETS, "fig_III_17.png"))


def fig_laminate():
    """Fig. III-18: Plaque stratifiée - séquence d'empilement."""
    c = base_canvas(W, H, bg=CREAM)
    draw_title_band(c, "PLAQUE STRATIFIEE",
                    "Sequence d'empilement [30/0/45/90]s")

    # 8 layers stacked, each with different orientation
    angles = [30, 0, 45, 90, 90, 45, 0, 30]
    pl_x = 150
    pl_w = W - 300
    pl_h = 38
    for i, ang in enumerate(angles):
        py = 130 + i * (pl_h + 4)
        # Background ply
        c.fill_rect(pl_x, py, pl_w, pl_h, ACCENT)
        c.rect(pl_x, py, pl_w, pl_h, NAVY, 2)
        # Draw fibers in given angle
        import math
        rad = math.radians(ang)
        for j in range(-30, 30):
            cx = pl_x + pl_w // 2 + j * 15
            x0 = int(cx - 30 * math.cos(rad))
            y0 = int(py + pl_h // 2 - 30 * math.sin(rad))
            x1 = int(cx + 30 * math.cos(rad))
            y1 = int(py + pl_h // 2 + 30 * math.sin(rad))
            c.line(x0, y0, x1, y1, STEEL, 2)
        # Label angle
        c.text(f"{ang}", pl_x - 50, py + pl_h // 2 - 9, NAVY, scale=2)

    # Symmetry axis line
    c.line(pl_x - 30, 130 + 4 * (pl_h + 4) - 2, pl_x + pl_w + 30,
           130 + 4 * (pl_h + 4) - 2, RED, 3)
    c.text("axe sym.", pl_x + pl_w + 40, 130 + 4 * (pl_h + 4) - 18, RED,
           scale=2)

    draw_caption_band(c, "Fig. III-18 - Plaque stratifiee [30/0/45/90]s")
    save_png(c, os.path.join(ASSETS, "fig_III_18.png"))


def fig_sandwich():
    """Fig. III-19: Structure sandwich."""
    c = base_canvas(W, H, bg=CREAM)
    draw_title_band(c, "STRUCTURE SANDWICH",
                    "Peaux composites + ame (mousse, nid d'abeille)")

    px = 100
    pw = W - 200

    # Top skin
    sy1 = 150
    c.fill_rect(px, sy1, pw, 30, NAVY)
    c.rect(px, sy1, pw, 30, BLACK, 2)
    c.text("PEAU SUP. (composite)", px + 20, sy1 + 7, WHITE, scale=2)

    # Honeycomb core
    cy = sy1 + 30
    ch = 200
    c.fill_rect(px, cy, pw, ch, ACCENT)
    c.rect(px, cy, pw, ch, NAVY, 2)
    # Hexagons
    import math
    hex_r = 24
    hex_h = int(hex_r * math.sqrt(3))
    nrows = ch // hex_h + 1
    ncols = pw // (hex_r * 3) + 1
    for r in range(nrows):
        for col in range(ncols):
            cx = px + 30 + col * 3 * hex_r + (1 if r % 2 else 0) * (hex_r * 3 // 2)
            cyh = cy + 30 + r * hex_h
            if cyh + hex_h // 2 > cy + ch - 5:
                continue
            # 6 vertices
            verts = []
            for k in range(6):
                a = math.radians(60 * k)
                vx = int(cx + hex_r * math.cos(a))
                vy = int(cyh + hex_r * math.sin(a))
                verts.append((vx, vy))
            for k in range(6):
                x0, y0 = verts[k]
                x1, y1 = verts[(k + 1) % 6]
                c.line(x0, y0, x1, y1, STEEL, 2)
    c.text("AME NID D'ABEILLE", px + 20, cy + 8, NAVY, scale=2)

    # Bottom skin
    sy2 = cy + ch
    c.fill_rect(px, sy2, pw, 30, NAVY)
    c.rect(px, sy2, pw, 30, BLACK, 2)
    c.text("PEAU INF. (composite)", px + 20, sy2 + 7, WHITE, scale=2)

    # Annotation: rigidite max / masse min
    c.text("Rigidite max / Masse min", 100, sy2 + 60, GOLD, scale=2)

    draw_caption_band(c, "Fig. III-19 - Structure sandwich")
    save_png(c, os.path.join(ASSETS, "fig_III_19.png"))


def fig_b787_breakdown():
    """Fig. IV-03: Répartition matériaux Boeing 787."""
    c = base_canvas(W, H, bg=WHITE)
    draw_title_band(c, "BOEING 787 DREAMLINER",
                    "Repartition des materiaux structuraux")

    # Pie chart
    import math
    cx, cy = 320, 320
    r = 180
    data = [
        ("Composites", 50, GOLD),
        ("Aluminium", 20, STEEL),
        ("Titane", 15, PURPLE),
        ("Acier", 10, GRAY),
        ("Autres", 5, GREEN),
    ]
    angle = -math.pi / 2
    for label, pct, color in data:
        end = angle + 2 * math.pi * pct / 100
        # fill sector by drawing many lines from center
        steps = int(2 * math.pi * r * pct / 100 / 2)
        for s in range(steps):
            a = angle + (end - angle) * s / max(1, steps - 1)
            x = int(cx + r * math.cos(a))
            y = int(cy + r * math.sin(a))
            c.line(cx, cy, x, y, color, 2)
        angle = end
    # Outline
    c.circle(cx, cy, r, BLACK, thickness=2)

    # Legend
    lx = 600
    ly = 160
    c.text("LEGENDE", lx, ly, NAVY, scale=3)
    for i, (label, pct, color) in enumerate(data):
        yyy = ly + 50 + i * 50
        c.fill_rect(lx, yyy, 30, 30, color)
        c.rect(lx, yyy, 30, 30, BLACK, 1)
        c.text(f"{label}: {pct}%", lx + 50, yyy + 7, BLACK, scale=2)

    draw_caption_band(c, "Fig. IV-03 - Repartition des materiaux dans le 787")
    save_png(c, os.path.join(ASSETS, "fig_IV_03.png"))


def fig_aircraft_zones():
    """Fig. IV-04: Contraintes des parties d'un avion."""
    c = base_canvas(W, H, bg=CREAM)
    draw_title_band(c, "CONTRAINTES PAR ZONE - AVION",
                    "Sollicitations specifiques de la structure")

    # Stylized airplane outline
    cx_plane = W // 2
    body_y = H // 2 + 40

    # Fuselage
    c.fill_rect(cx_plane - 250, body_y - 30, 500, 60, STEEL)
    c.rect(cx_plane - 250, body_y - 30, 500, 60, NAVY, 2)

    # Nose (triangle approximation)
    for i in range(80):
        c.fill_rect(cx_plane + 250 + i, body_y - 30 + i // 3,
                    1, 60 - 2 * (i // 3), STEEL)

    # Tail
    c.fill_rect(cx_plane - 320, body_y - 30, 70, 60, STEEL)
    c.rect(cx_plane - 320, body_y - 30, 70, 60, NAVY, 2)
    # Vertical tail
    c.fill_rect(cx_plane - 280, body_y - 100, 50, 70, STEEL)
    c.rect(cx_plane - 280, body_y - 100, 50, 70, NAVY, 2)

    # Wings
    c.fill_rect(cx_plane - 100, body_y - 80, 200, 30, STEEL)
    c.rect(cx_plane - 100, body_y - 80, 200, 30, NAVY, 2)
    c.fill_rect(cx_plane - 100, body_y + 50, 200, 30, STEEL)
    c.rect(cx_plane - 100, body_y + 50, 200, 30, NAVY, 2)

    # Engines
    c.fill_circle(cx_plane - 50, body_y - 65, 16, NAVY)
    c.fill_circle(cx_plane + 50, body_y - 65, 16, NAVY)
    c.fill_circle(cx_plane - 50, body_y + 65, 16, NAVY)
    c.fill_circle(cx_plane + 50, body_y + 65, 16, NAVY)

    # Annotations with labels
    annos = [
        ("Voilure: flexion + torsion", cx_plane - 100, body_y - 130, GOLD),
        ("Empennage: charges aero", cx_plane - 320, body_y - 140, RED),
        ("Fuselage: pression interne", cx_plane + 50, body_y + 110, GREEN),
        ("Train: chocs atterrissage", cx_plane - 50, body_y + 110, PURPLE),
    ]
    for txt, x, y, col in annos:
        c.text(txt, x, y, col, scale=2)

    draw_caption_band(c, "Fig. IV-04 - Sollicitations sur la structure d'un avion")
    save_png(c, os.path.join(ASSETS, "fig_IV_04.png"))


# ============================================================================
# MAIN GENERATOR (drives all figures)
# ============================================================================


def generate_all():
    print("Generating schematic diagrams...")
    fig_composite_principle()
    fig_modulus_density()
    fig_families_tree()
    fig_td_vs_tp()
    fig_biocomposite_lifecycle()
    fig_matrix_classification()
    fig_thermoset_structure()
    fig_thermoplastic_structure()
    fig_reinforcement_classification()
    fig_carbon_fiber_process()
    fig_charges_additives()
    fig_contact_lamination()
    fig_spray_lamination()
    fig_rtm_process()
    fig_cold_compression()
    fig_hp_injection()
    fig_pultrusion()
    fig_monolayer()
    fig_laminate()
    fig_sandwich()
    fig_b787_breakdown()
    fig_aircraft_zones()

    print("Generating photographic placeholders...")
    placeholders = [
        ("fig_I_04.png", "Fig. I-04", "Granules de TPU",
         ["Polyurethane thermoplastique sous forme de granules",
          "Forme commerciale courante pour injection",
          "Coloration variable selon application"], STEEL),
        ("fig_I_05.png", "Fig. I-05", "Reservoir compose",
         ["Reservoir sous pression en composite",
          "Matrice thermoplastique haute tenue",
          "Applications: GPL, hydrogene, stockage industriel"], NAVY),
        ("fig_I_06.png", "Fig. I-06", "Pieces thermoplastiques",
         ["Carters, capots, pieces structurelles",
          "Mise en oeuvre par injection ou compression",
          "Avantage: recyclabilite et soudage"], STEEL),
        ("fig_I_07.png", "Fig. I-07", "Pieces thermodurcissables",
         ["Pieces de carrosserie, panneaux structuraux",
          "Excellente tenue thermique et rigidite",
          "Mise en oeuvre par contact, RTM ou pultrusion"], NAVY),
        ("fig_I_09.png", "Fig. I-09", "Disques de frein C-C",
         ["Disques de frein avion et Formule 1",
          "Composite carbone-carbone (matrice + fibres C)",
          "Tenue >2000 C, masse divisee par 4 vs acier"], BLACK),
        ("fig_I_10.png", "Fig. I-10", "Composites a matrice metallique",
         ["Bielles, plateaux de frein, panneaux structuraux",
          "Matrice Al/Ti/Mg + renforts SiC ou Al2O3",
          "Aerospatial, defense, sport automobile"], PURPLE),
        ("fig_I_11.png", "Fig. I-11", "Composites elastomeres",
         ["Pneumatiques, courroies, supports antivibratoires",
          "Matrice silicone/PU + fibres acier ou Kevlar",
          "Souplesse + amortissement + resistance"], TEAL),
        ("fig_II_05.png", "Fig. II-05", "Nappe de fibres de verre",
         ["Mat de fibres E orientees aleatoirement",
          "Format pret a imprégnation (rouleaux)",
          "Largeur typique: 1m a 3m, grammage 100-900 g/m2"], GREEN),
        ("fig_II_06.png", "Fig. II-06", "Tissu de fibres de carbone",
         ["Tissu carbone HR/HM en armure sergee",
          "Aspect noir caracteristique - haute tenacite",
          "Densite ~1.8 g/cm3, E > 230 GPa"], BLACK),
        ("fig_II_08.png", "Fig. II-08", "Tissu d'aramide (Kevlar)",
         ["Tissu Kevlar - aspect dore caracteristique",
          "Excellente resistance traction (3.6 GPa)",
          "Applications: blindages, cordages, casques"], GOLD),
        ("fig_III_01.png", "Fig. III-01", "Moule pour stratification",
         ["Moule negatif rigide pour moulage au contact",
          "Surface polie + agent demoulant",
          "Materiaux moule: composite, plâtre, bois"], BROWN),
        ("fig_III_03.png", "Fig. III-03", "Machine de projection",
         ["Unite de projection simultanee fibres + resine",
          "Coupe roving + dosage resine + atomisation",
          "Cadence: 2-5 kg de stratifie / minute"], STEEL),
        ("fig_III_04.png", "Fig. III-04", "Pistolet de projection",
         ["Buse de projection avec coupe roving",
          "Air comprime + resine catalysee",
          "Manipulation manuelle par operateur"], NAVY),
        ("fig_III_06.png", "Fig. III-06", "Vue moulage RTM",
         ["Moule ferme avec preforme en place",
          "Injection sous BP de resine catalysee",
          "Pieces a deux faces d'aspect"], STEEL),
        ("fig_III_07.png", "Fig. III-07", "Machine d'injection RTM",
         ["Centrale d'injection - dosage R/C/durcisseur",
          "Tetes de melange a chocs",
          "Pression: 1-10 bars - debit: 5-50 kg/min"], NAVY),
        ("fig_III_09.png", "Fig. III-09", "Equipement de compression a froid",
         ["Presse hydraulique 100-1000 tonnes",
          "Polymerisation a temp. ambiante",
          "Pieces de carrosserie poids lourds"], STEEL),
        ("fig_III_11.png", "Fig. III-11", "Pavillon de camion",
         ["Toit de cabine en composite verre/polyester",
          "Fabrication par compression a froid",
          "Reduction de masse 25-40% vs acier"], NAVY),
        ("fig_III_12.png", "Fig. III-12", "Compression a chaud (SMC)",
         ["Presse chauffee 140-160 C",
          "Materiau pre-impregne en feuilles SMC",
          "Cadence elevee - automobile en serie"], RED),
        ("fig_III_13.png", "Fig. III-13", "Machine d'injection HP",
         ["Presse a injection thermoplastique",
          "Force fermeture: 100 a 5000 tonnes",
          "Cadence: dizaines a centaines de pieces/h"], STEEL),
        ("fig_III_16.png", "Fig. III-16", "Profiles pultrudes",
         ["Profiles structuraux en composite verre/epoxy",
          "Lames de ressort en carbone HR",
          "Vitesse de production: 0.5 a 5 m/min"], TEAL),
        ("fig_IV_01.png", "Fig. IV-01", "PRF en construction navale",
         ["Coque en composite verre/polyester",
          "Plaisance, peche, marine militaire",
          "Insensibilite a la corrosion marine"], NAVY),
        ("fig_IV_02.png", "Fig. IV-02", "M80 Stiletto",
         ["Plus grand bateau en fibre de carbone d'Amerique",
          "Coque carbone-epoxy de 27 metres",
          "Masse: 195 tonnes (-30% vs aluminium)"], BLACK),
        ("fig_IV_05.png", "Fig. IV-05", "Bombardier B-2 Spirit",
         ["Avion furtif en composites carbone-graphite",
          "Reduction signature radar + masse",
          "Stratifies absorbants + structures sandwich"], BLACK),
        ("fig_IV_06.png", "Fig. IV-06", "Carbone en automobile",
         ["Pieces structurelles caisse + capot",
          "BMW i, McLaren, Ferrari, Lamborghini",
          "Reduction masse: 30-50% sur pieces structurelles"], BLACK),
        ("fig_IV_07.png", "Fig. IV-07", "Reparation carrosserie",
         ["Mastic et tissu fibre de verre",
          "Reparation panneaux endommages",
          "Mise en oeuvre simple par stratification"], GREEN),
        ("fig_IV_08.png", "Fig. IV-08", "Plastiques en securite passive",
         ["Airbags, ceintures, habillages interieurs",
          "Polymeres techniques renforces",
          "Tenue choc + temperature + vieillissement"], ORANGE),
        ("fig_IV_09.png", "Fig. IV-09", "Renforts FRP en BTP",
         ["Lamelles CFRP collees sur poutres beton",
          "Tissus pour confinement de poteaux",
          "Renforcement structural / parasismique"], BROWN),
    ]
    for filename, ref, title, lines, accent in placeholders:
        photo_placeholder(filename, ref, title, lines, accent)

    print(f"Done. {len(os.listdir(ASSETS))} files in {ASSETS}/")


if __name__ == "__main__":
    generate_all()
