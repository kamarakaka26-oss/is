const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, HeadingLevel, BorderStyle, WidthType,
  ShadingType, VerticalAlign, PageNumber, PageBreak, LevelFormat,
  TabStopType, TabStopPosition
} = require('docx');
const fs = require('fs');
const path = require('path');

// ─── PALETTE IDENTIQUE AU MÉMOIRE PRINCIPAL ─────────────────────────────────
const NAVY   = "1B3A6B";
const STEEL  = "2E6DA4";
const SILVER = "D6E4F0";
const ACCENT = "E8F4FD";
const BLACK  = "1A1A1A";
const GRAY   = "555555";
const LGRAY  = "888888";
const WHITE  = "FFFFFF";
const GOLD   = "C8960C";
const RED    = "C0392B";

// ─── HELPERS IDENTIQUES ──────────────────────────────────────────────────────
const border    = (color=STEEL,size=6) => ({ style:BorderStyle.SINGLE, size, color });
const noBorder  = ()                   => ({ style:BorderStyle.NONE,   size:0, color:WHITE });
const allBorders= (c,s) => ({ top:border(c,s), bottom:border(c,s), left:border(c,s), right:border(c,s) });

function heading1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    spacing: { before:480, after:200 },
    border:  { bottom:{ style:BorderStyle.SINGLE, size:8, color:STEEL, space:6 } },
    shading: { type:ShadingType.CLEAR, fill:ACCENT },
    indent:  { left:200 },
    children:[new TextRun({ text, font:"Arial", size:32, bold:true, color:NAVY })]
  });
}

function heading2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before:320, after:160 },
    indent:  { left:160 },
    children:[
      new TextRun({ text:"\u25C6  ", font:"Arial", size:26, color:GOLD }),
      new TextRun({ text,      font:"Arial", size:26, bold:true, color:NAVY })
    ]
  });
}

function heading3(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_3,
    spacing: { before:240, after:120 },
    indent:  { left:360 },
    children:[
      new TextRun({ text:"\u25B8 ", font:"Arial", size:24, color:STEEL }),
      new TextRun({ text,     font:"Arial", size:24, bold:true, color:STEEL })
    ]
  });
}

function body(text, opts={}) {
  return new Paragraph({
    spacing:   { before:100, after:100, line:320 },
    alignment: AlignmentType.JUSTIFIED,
    indent:    { left:360 },
    children:  [new TextRun({ text, font:"Arial", size:22, color:BLACK, ...opts })]
  });
}

function bullet(text) {
  return new Paragraph({
    numbering: { reference:"bullets", level:0 },
    spacing:   { before:80, after:80 },
    children:  [new TextRun({ text, font:"Arial", size:22, color:BLACK })]
  });
}

function numbered(text) {
  return new Paragraph({
    numbering: { reference:"numbers", level:0 },
    spacing:   { before:80, after:80 },
    children:  [new TextRun({ text, font:"Arial", size:22, color:BLACK })]
  });
}

function pageBreak() { return new Paragraph({ children:[new PageBreak()] }); }

function spacer(n=1) {
  return new Paragraph({ spacing:{ before:80*n, after:80*n }, children:[new TextRun("")] });
}

function chapterTitle(num, title, subtitle="") {
  return [
    spacer(2),
    new Paragraph({
      alignment:AlignmentType.CENTER,
      shading:{ type:ShadingType.CLEAR, fill:NAVY },
      spacing:{ before:0, after:0 },
      border:{ top:border(GOLD,12), left:border(GOLD,12), right:border(GOLD,12) },
      children:[new TextRun({ text:`CHAPITRE ${num}`, font:"Arial", size:20, color:GOLD, bold:true, allCaps:true })]
    }),
    new Paragraph({
      alignment:AlignmentType.CENTER,
      shading:{ type:ShadingType.CLEAR, fill:NAVY },
      spacing:{ before:0, after:0 },
      border:{ left:border(GOLD,12), right:border(GOLD,12) },
      children:[new TextRun({ text:title.toUpperCase(), font:"Arial", size:34, color:WHITE, bold:true })]
    }),
    new Paragraph({
      alignment:AlignmentType.CENTER,
      shading:{ type:ShadingType.CLEAR, fill:NAVY },
      spacing:{ before:0, after:0 },
      border:{ bottom:border(GOLD,12), left:border(GOLD,12), right:border(GOLD,12) },
      children:[new TextRun({ text:subtitle, font:"Arial", size:22, color:SILVER, italics:true })]
    }),
    spacer(2),
  ];
}

function infoBox(text, fillColor=ACCENT) {
  return new Table({
    width:{ size:9026, type:WidthType.DXA },
    columnWidths:[9026],
    rows:[new TableRow({ children:[new TableCell({
      borders:{ top:border(STEEL,6), bottom:border(STEEL,6), left:border(NAVY,18), right:noBorder() },
      shading:{ fill:fillColor, type:ShadingType.CLEAR },
      margins:{ top:140, bottom:140, left:200, right:140 },
      width:{ size:9026, type:WidthType.DXA },
      children:[new Paragraph({
        alignment:AlignmentType.JUSTIFIED,
        children:[new TextRun({ text, font:"Arial", size:22, color:BLACK })]
      })]
    })]})],
  });
}

// ─── IMAGE PLACEHOLDER identique au mémoire original ─────────────────────────
function imagePlaceholder(label, width=6000) {
  return new Table({
    width:{ size:width, type:WidthType.DXA },
    columnWidths:[width],
    rows:[new TableRow({ children:[new TableCell({
      borders:allBorders("AACCEE",4),
      shading:{ fill:"EEF5FC", type:ShadingType.CLEAR },
      margins:{ top:300, bottom:300, left:200, right:200 },
      width:{ size:width, type:WidthType.DXA },
      verticalAlign:VerticalAlign.CENTER,
      children:[
        new Paragraph({
          alignment:AlignmentType.CENTER,
          children:[new TextRun({ text:"[ IMAGE ]", font:"Arial", size:24, bold:true, color:"AAAAAA" })]
        }),
        new Paragraph({
          alignment:AlignmentType.CENTER,
          children:[new TextRun({ text:label, font:"Arial", size:20, color:LGRAY, italics:true })]
        })
      ]
    })]})],
  });
}

function figureCaption(text) {
  return new Paragraph({
    alignment:AlignmentType.CENTER,
    spacing:{ before:100, after:200 },
    children:[
      new TextRun({ text:"\uD83D\uDCCC ", font:"Arial", size:20 }),
      new TextRun({ text, font:"Arial", size:20, italics:true, color:GRAY })
    ]
  });
}

function warningBox(text) {
  return new Table({
    width:{ size:9026, type:WidthType.DXA },
    columnWidths:[9026],
    rows:[new TableRow({ children:[new TableCell({
      borders:{ top:border(RED,6), bottom:border(RED,6), left:border(RED,18), right:noBorder() },
      shading:{ fill:"FDF2F0", type:ShadingType.CLEAR },
      margins:{ top:140, bottom:140, left:200, right:140 },
      width:{ size:9026, type:WidthType.DXA },
      children:[new Paragraph({
        alignment:AlignmentType.JUSTIFIED,
        children:[new TextRun({ text:"\u26A0\uFE0F  "+text, font:"Arial", size:22, color:RED })]
      })]
    })]})],
  });
}

// ─── HEADER / FOOTER (identiques) ─────────────────────────────────────────────
function makeHeader() {
  return new Header({ children:[
    new Paragraph({
      border:{ bottom:border(NAVY,6) },
      tabStops:[{ type:TabStopType.RIGHT, position:9000 }],
      spacing:{ before:0, after:120 },
      children:[
        new TextRun({ text:"M\u00E9moire de Licence  \u2014  Mat\u00E9riaux Composites", font:"Arial", size:18, color:GRAY }),
        new TextRun({ text:"\t", font:"Arial", size:18 }),
        new TextRun({ text:"Universit\u00E9 M. Boudiaf \u2013 M'Sila  |  2023/2024", font:"Arial", size:18, color:LGRAY }),
      ]
    })
  ]});
}

function makeFooter() {
  return new Footer({ children:[
    new Paragraph({
      border:{ top:border(STEEL,4) },
      tabStops:[{ type:TabStopType.RIGHT, position:9000 }],
      spacing:{ before:120, after:0 },
      alignment:AlignmentType.LEFT,
      children:[
        new TextRun({ text:"D\u00E9partement de G\u00E9nie M\u00E9canique  \u2014  Fili\u00E8re : Construction M\u00E9canique", font:"Arial", size:18, color:LGRAY }),
        new TextRun({ text:"\t", font:"Arial", size:18 }),
        new TextRun({ text:"Page ", font:"Arial", size:18, color:GRAY }),
        new TextRun({ children:[PageNumber.CURRENT], font:"Arial", size:18, color:GRAY }),
      ]
    })
  ]});
}

// ═══════════════════════════════════════════════════════════════════════════════
//  LISTE DES FIGURES — CHAPITRES 5 ET 6
// ═══════════════════════════════════════════════════════════════════════════════
const figureListPage = [
  new Paragraph({
    alignment:AlignmentType.CENTER,
    spacing:{ before:400, after:400 },
    children:[new TextRun({ text:"LISTE DES FIGURES \u2014 CHAPITRES 5 ET 6", font:"Arial", size:32, bold:true, color:NAVY, allCaps:true })]
  }),
  new Paragraph({ border:{ bottom:border(GOLD,8) }, spacing:{ before:0, after:400 }, children:[new TextRun("")] }),
];

const figList = [
  ["Fig. V-01","M\u00E9canismes de fissuration matricielle dans un composite unidirectionnel","Chap. 5"],
  ["Fig. V-02","D\u00E9laminage inter-laminaire entre deux plis de nature diff\u00E9rente","Chap. 5"],
  ["Fig. V-03","D\u00E9coh\u00E9sion fibre-matrice \u2014 observation au microscope \u00E9lectronique","Chap. 5"],
  ["Fig. V-04","Rupture des fibres de carbone en traction","Chap. 5"],
  ["Fig. V-05","Flambement local (microbuckling) des fibres sous compression axiale","Chap. 5"],
  ["Fig. V-06","Cartographie des dommages par impact (thermographie infrarouge)","Chap. 5"],
  ["Fig. V-07","\u00C9volution de la raideur normalis\u00E9e E/E\u2080 en fonction des cycles de fatigue","Chap. 5"],
  ["Fig. V-08","Absorption d'humidit\u00E9 et chute de Tg d'une r\u00E9sine \u00E9poxyde","Chap. 5"],
  ["Fig. V-09","Diagramme araign\u00E9e \u2014 comparatif composites vs mat\u00E9riaux m\u00E9talliques","Chap. 5"],
  ["Fig. V-10","CND par ultrasons (C-Scan) et thermographie infrarouge active","Chap. 5"],
  ["Fig. VI-01","Monocouche unidirectionnel \u2014 axes mat\u00E9riaux (1, 2, 3)","Chap. 6"],
  ["Fig. VI-02","Monocouche \u00E0 fibres courtes orient\u00E9es al\u00E9atoirement (mat)","Chap. 6"],
  ["Fig. VI-03","Monocouche tissu bidirectionnel \u00E9quilibr\u00E9 \u2014 notations d'orientation","Chap. 6"],
  ["Fig. VI-04","S\u00E9quence d'empilement d'un stratifi\u00E9 sym\u00E9trique \u00E9quilibr\u00E9","Chap. 6"],
  ["Fig. VI-05","Conventions de num\u00E9rotation des plis et axe z du stratifi\u00E9","Chap. 6"],
  ["Fig. VI-06","Stratifi\u00E9 quasi-isotrope [0/\u00B145/90]s \u2014 diagramme polaire des raideurs","Chap. 6"],
  ["Fig. VI-07","Structure sandwich : peaux stratifi\u00E9es + \u00E2me nid d'abeille Nomex\u00AE","Chap. 6"],
  ["Fig. VI-08","R\u00E9partition des contraintes normales \u03C3 dans un sandwich en flexion","Chap. 6"],
  ["Fig. VI-09","Types d'\u00E2mes : nid d'abeille aluminium, balsa, mousse PVC","Chap. 6"],
  ["Fig. VI-10","Panneau sandwich composite test\u00E9 en flexion 4 points (NASA)","Chap. 6"],
  ["Fig. VI-11","Modes de ruine d'une structure sandwich","Chap. 6"],
];

figList.forEach(([ref,caption,chap]) => {
  figureListPage.push(new Paragraph({
    spacing:{ before:80, after:80 },
    tabStops:[{ type:TabStopType.RIGHT, position:8500 }],
    border:{ bottom:{ style:BorderStyle.DOTTED, size:2, color:"CCCCCC" } },
    children:[
      new TextRun({ text:`${ref}  \u2014 `, font:"Arial", size:20, bold:true, color:NAVY }),
      new TextRun({ text:caption,        font:"Arial", size:20, color:BLACK }),
      new TextRun({ text:"\t",           font:"Arial", size:20 }),
      new TextRun({ text:chap,           font:"Arial", size:20, bold:true, color:STEEL }),
    ]
  }));
});
figureListPage.push(pageBreak());

// ═══════════════════════════════════════════════════════════════════════════════
//  CHAPITRE 5 — LES ENDOMMAGEMENTS ET LES LIMITES DES COMPOSITES
// ═══════════════════════════════════════════════════════════════════════════════
const chap5 = [
  ...chapterTitle("5","Les Endommagements et les Limites des Composites",
                      "M\u00E9canismes \u00B7 Fatigue \u00B7 Vieillissement \u00B7 Contr\u00F4le non destructif"),

  heading1("5. LES ENDOMMAGEMENTS ET LES LIMITES DES COMPOSITES"),

  body("La compr\u00E9hension des m\u00E9canismes d'endommagement est au c\u0153ur de la conception fiable des structures composites. Contrairement aux mat\u00E9riaux m\u00E9talliques dont la rupture est pr\u00E9c\u00E9d\u00E9e d'une d\u00E9formation plastique visible, les composites peuvent accumuler des dommages internes diffus sans signe ext\u00E9rieur apparent, jusqu'\u00E0 une rupture soudaine. Cette sp\u00E9cificit\u00E9 impose des approches de conception et de contr\u00F4le radicalement diff\u00E9rentes."),
  spacer(1),
  infoBox("D\u00E9finition : L'endommagement d'un mat\u00E9riau composite est tout processus irr\u00E9versible qui d\u00E9grade ses propri\u00E9t\u00E9s m\u00E9caniques (rigidit\u00E9, r\u00E9sistance, dur\u00E9e de vie). On distingue quatre classes : la fissuration matricielle, la d\u00E9coh\u00E9sion fibre-matrice, le d\u00E9laminage inter-laminaire et la rupture des fibres."),
  spacer(1),

  heading2("5.1  Les M\u00E9canismes \u00C9l\u00E9mentaires d'Endommagement"),
  body("Les composites pr\u00E9sentent une hi\u00E9rarchie de m\u00E9canismes qui s'activent progressivement avec l'augmentation de la charge ou du nombre de cycles. Ces m\u00E9canismes sont interd\u00E9pendants : l'un initie et aggrave l'autre, conduisant \u00E0 une ruine progressive."),
  spacer(1),

  heading3("5.1.1  Fissuration Matricielle"),
  body("La fissuration matricielle est g\u00E9n\u00E9ralement le premier m\u00E9canisme \u00E0 s'enclencher. Des microfissures se d\u00E9veloppent perpendiculairement \u00E0 la direction de chargement dans les plis dont les fibres sont mal orient\u00E9es par rapport \u00E0 l'effort. Ces fissures n'entra\u00EEnent pas une rupture imm\u00E9diate, mais elles cr\u00E9ent des chemins de diffusion pour l'humidit\u00E9, d\u00E9gradent la rigidit\u00E9 transversale et amorcent les autres m\u00E9canismes d'endommagement."),
  spacer(1),

  imagePlaceholder("Fig. V-01 \u2014 Fissuration matricielle dans un composite unidirectionnel"),
  figureCaption("Fig. V-01 \u2014 M\u00E9canismes de fissuration matricielle dans un composite unidirectionnel (fibres + matrice)"),

  heading3("5.1.2  D\u00E9coh\u00E9sion Fibre-Matrice"),
  body("Lorsque les contraintes d'interface d\u00E9passent la r\u00E9sistance d'adh\u00E9rence, une d\u00E9coh\u00E9sion se produit \u00E0 l'interphase fibre-matrice. Ce ph\u00E9nom\u00E8ne annule le transfert de charge entre les deux constituants, r\u00E9duisant drastiquement la r\u00E9sistance en compression et en cisaillement interlaminaire. Il est favoris\u00E9 par une mauvaise compatibilit\u00E9 chimique fibre-matrice ou par une humidit\u00E9 \u00E9lev\u00E9e en service."),
  spacer(1),

  imagePlaceholder("Fig. V-03 \u2014 D\u00E9coh\u00E9sion fibre-matrice au microscope \u00E9lectronique \u00E0 balayage (MEB)"),
  figureCaption("Fig. V-03 \u2014 D\u00E9coh\u00E9sion fibre-matrice observ\u00E9e au MEB \u2014 l'interface est rompue le long de la fibre"),

  heading3("5.1.3  D\u00E9laminage Inter-laminaire"),
  body("Le d\u00E9laminage est la s\u00E9paration de deux plis adjacents le long de leur interface. C'est l'un des modes les plus critiques car il provoque une perte brutale de rigidit\u00E9 en flexion et en compression hors-plan. Il est amorc\u00E9 au voisinage des bords libres, des trous ou des zones d'impact, par des contraintes de pelage (mode I) ou de cisaillement (modes II et III)."),
  spacer(1),

  imagePlaceholder("Fig. V-02 \u2014 D\u00E9laminage inter-laminaire entre deux plis de s\u00E9quences diff\u00E9rentes"),
  figureCaption("Fig. V-02 \u2014 D\u00E9laminage inter-laminaire entre deux plis d'orientations diff\u00E9rentes"),
  spacer(1),

  new Table({
    width:{ size:9026, type:WidthType.DXA }, columnWidths:[1800,3613,3613],
    rows:[
      new TableRow({ children:[
        new TableCell({ borders:allBorders(STEEL,4), shading:{ fill:NAVY, type:ShadingType.CLEAR },
          margins:{ top:100, bottom:100, left:120, right:120 }, width:{ size:1800, type:WidthType.DXA },
          children:[new Paragraph({ alignment:AlignmentType.CENTER, children:[new TextRun({ text:"Mode", font:"Arial", size:20, bold:true, color:WHITE })]})]
        }),
        new TableCell({ borders:allBorders(STEEL,4), shading:{ fill:NAVY, type:ShadingType.CLEAR },
          margins:{ top:100, bottom:100, left:120, right:120 }, width:{ size:3613, type:WidthType.DXA },
          children:[new Paragraph({ alignment:AlignmentType.CENTER, children:[new TextRun({ text:"Type de contrainte", font:"Arial", size:20, bold:true, color:WHITE })]})]
        }),
        new TableCell({ borders:allBorders(STEEL,4), shading:{ fill:NAVY, type:ShadingType.CLEAR },
          margins:{ top:100, bottom:100, left:120, right:120 }, width:{ size:3613, type:WidthType.DXA },
          children:[new Paragraph({ alignment:AlignmentType.CENTER, children:[new TextRun({ text:"Situation typique", font:"Arial", size:20, bold:true, color:WHITE })]})]
        }),
      ]}),
      ...[
        ["Mode I","Ouverture \u2014 traction hors-plan","Zone d'impact, bord libre"],
        ["Mode II","Glissement \u2014 cisaillement dans le plan","Flambage, compression axiale"],
        ["Mode III","D\u00E9chirure \u2014 cisaillement anti-plan","Torsion, chargement combin\u00E9"],
      ].map(([m,t,s],i)=>new TableRow({ children:[
        new TableCell({ borders:allBorders(STEEL,4), shading:{ fill:i%2===0?ACCENT:WHITE, type:ShadingType.CLEAR },
          margins:{ top:80, bottom:80, left:120, right:120 }, width:{ size:1800, type:WidthType.DXA },
          children:[new Paragraph({ alignment:AlignmentType.CENTER, children:[new TextRun({ text:m, font:"Arial", size:20, bold:true, color:NAVY })]})]
        }),
        new TableCell({ borders:allBorders(STEEL,4), shading:{ fill:i%2===0?ACCENT:WHITE, type:ShadingType.CLEAR },
          margins:{ top:80, bottom:80, left:120, right:120 }, width:{ size:3613, type:WidthType.DXA },
          children:[new Paragraph({ children:[new TextRun({ text:t, font:"Arial", size:20, color:BLACK })]})]
        }),
        new TableCell({ borders:allBorders(STEEL,4), shading:{ fill:i%2===0?ACCENT:WHITE, type:ShadingType.CLEAR },
          margins:{ top:80, bottom:80, left:120, right:120 }, width:{ size:3613, type:WidthType.DXA },
          children:[new Paragraph({ children:[new TextRun({ text:s, font:"Arial", size:20, color:BLACK })]})]
        }),
      ]})),
    ]
  }),
  figureCaption("Tableau V-01 \u2014 Les trois modes de d\u00E9laminage inter-laminaire et leurs situations d'occurrence"),
  spacer(1),

  heading3("5.1.4  Rupture des Fibres"),
  body("La rupture des fibres est le m\u00E9canisme ultime menant \u00E0 la ruine de la structure. En traction, elle se produit de fa\u00E7on statistique : les fibres les plus d\u00E9fectueuses rompent en premier, redistribuant la charge sur les voisines jusqu'\u00E0 une rupture en cascade. En compression, les fibres peuvent flamber localement (microbuckling) lorsque le soutien lat\u00E9ral de la matrice est insuffisant ou d\u00E9grad\u00E9."),
  spacer(1),

  imagePlaceholder("Fig. V-04 \u2014 Rupture des fibres en traction  |  Fig. V-05 \u2014 Microbuckling en compression"),
  figureCaption("Fig. V-04 \u2014 Rupture de fibres de carbone en traction  |  Fig. V-05 \u2014 Flambement local (microbuckling) en compression"),

  heading2("5.2  Endommagement par Impact"),
  body("L'impact est l'une des menaces les plus redout\u00E9es pour les structures composites en service : chute d'outils lors de la maintenance, impact d'oiseaux, gr\u00EAle, d\u00E9bris de piste. Sa dangerosit\u00E9 r\u00E9side dans le fait que les dommages internes peuvent \u00EAtre tr\u00E8s \u00E9tendus alors que la surface reste apparemment intacte \u2014 ph\u00E9nom\u00E8ne d\u00E9sign\u00E9 BVID (Barely Visible Impact Damage)."),
  spacer(1),
  body("Un impact g\u00E9n\u00E8re une s\u00E9quence caract\u00E9ristique : indentation de surface et fissuration matricielle locale, puis r\u00E9seau de d\u00E9laminages en forme de \u00AB pin oak \u00BB (ch\u00EAne invers\u00E9), et enfin ruptures de fibres pour des \u00E9nergies \u00E9lev\u00E9es. L'aire d\u00E9lamin\u00E9e peut repr\u00E9senter plusieurs dizaines de fois l'aire de la zone d'indentation visible."),
  spacer(1),

  imagePlaceholder("Fig. V-06 \u2014 Cartographie des dommages par impact (thermographie infrarouge active)"),
  figureCaption("Fig. V-06 \u2014 Carte d'endommagement par impact obtenue par thermographie infrarouge active"),
  spacer(1),
  warningBox("R\u00E8gle de conception (tol\u00E9rance aux dommages) : toute structure composite a\u00E9ronautique doit conserver une r\u00E9sistance r\u00E9siduelle suffisante en pr\u00E9sence d'un BVID (\u00E9nergie d'impact \u2264 35 J selon EASA CS-25). Ce crit\u00E8re est int\u00E9gr\u00E9 d\u00E8s la phase de pr\u00E9-dimensionnement."),
  spacer(1),

  heading2("5.3  Fatigue des Mat\u00E9riaux Composites"),
  body("Le comportement en fatigue des composites diff\u00E8re profond\u00E9ment de celui des m\u00E9taux. L\u00E0 o\u00F9 les m\u00E9taux pr\u00E9sentent une propagation de fissure unique bien d\u00E9finie, les composites accumulent des endommagements diffus et multi-sites qui se traduisent par une d\u00E9gradation progressive et continue de la rigidit\u00E9. On distingue trois phases :"),
  spacer(1),
  numbered("Phase I \u2014 Initiation rapide : multiplication des fissures matricielles d\u00E8s les premiers cycles jusqu'\u00E0 saturation (\u00E9tat CDS). La rigidit\u00E9 chute de 5 \u00E0 15 %."),
  numbered("Phase II \u2014 Propagation stable : croissance lente des d\u00E9laminages et d\u00E9gradation de l'interface fibre-matrice. La rigidit\u00E9 d\u00E9cro\u00EEt quasi-lin\u00E9airement."),
  numbered("Phase III \u2014 Rupture finale : accumulation des ruptures de fibres conduisant \u00E0 la ruine catastrophique. Chute brutale de la rigidit\u00E9."),
  spacer(1),

  imagePlaceholder("Fig. V-07 \u2014 \u00C9volution de la raideur normalis\u00E9e E/E\u2080 en fonction du nombre de cycles"),
  figureCaption("Fig. V-07 \u2014 D\u00E9gradation de la raideur normalis\u00E9e E/E\u2080 au cours de la fatigue cyclique d'un stratifi\u00E9 carbone/\u00E9poxyde"),

  heading2("5.4  Vieillissement et Effets Environnementaux"),
  body("Les matrices polym\u00E8res sont sensibles aux conditions environnementales au long cours. Les principaux agents de vieillissement \u00E0 consid\u00E9rer dans la conception sont :"),
  spacer(1),

  heading3("5.4.1  Absorption d'Humidit\u00E9"),
  body("Les matrices \u00E9poxyde peuvent absorber jusqu'\u00E0 3 \u00E0 6 % d'eau en masse dans des conditions saturantes. Cette absorption provoque un gonflement hygroscopique, une plastification de la matrice et une chute significative de la temp\u00E9rature de transition vitreuse Tg de 10 \u00E0 30 \u00B0C. La r\u00E9sistance en compression et le cisaillement interlaminaire \u00E0 chaud-humide peuvent \u00EAtre r\u00E9duits de 20 \u00E0 40 % par rapport \u00E0 l'\u00E9tat sec."),
  spacer(1),

  imagePlaceholder("Fig. V-08 \u2014 Cin\u00E9tique d'absorption d'humidit\u00E9 et chute de Tg d'une r\u00E9sine \u00E9poxyde"),
  figureCaption("Fig. V-08 \u2014 Absorption d'humidit\u00E9 et chute de la temp\u00E9rature de transition vitreuse Tg d'une r\u00E9sine \u00E9poxyde"),

  heading3("5.4.2  Vieillissement Thermique"),
  body("Une exposition prolong\u00E9e \u00E0 des temp\u00E9ratures \u00E9lev\u00E9es provoque une post-r\u00E9ticulation ou une oxydation thermo-chimique de la matrice. Des cycles thermiques r\u00E9p\u00E9t\u00E9s g\u00E9n\u00E8rent des contraintes r\u00E9siduelles internes par dilatations diff\u00E9rentielles entre fibres et matrice, pouvant initier des microfissures m\u00EAme sans chargement m\u00E9canique."),

  heading3("5.4.3  Rayonnement Ultraviolet et Fluage"),
  body("L'exposition aux UV d\u00E9grade la matrice en surface par photo-oxydation : fragilisation, microfissures superficielles, jaunissement. Une protection par gel-coat ou film polyur\u00E9thane est syst\u00E9matique. Sous charge statique maintenue, les matrices polym\u00E8res se d\u00E9forment lentement dans le temps (fluage), ph\u00E9nom\u00E8ne \u00E0 prendre en compte pour les structures soumises \u00E0 des charges permanentes."),

  heading2("5.5  Limites Intrins\u00E8ques des Mat\u00E9riaux Composites"),
  body("Malgr\u00E9 leurs performances remarquables, les mat\u00E9riaux composites pr\u00E9sentent des limitations qui conditionnent leurs choix d'application. Le tableau suivant en dresse une synth\u00E8se compl\u00E8te :"),
  spacer(1),

  new Table({
    width:{ size:9026, type:WidthType.DXA }, columnWidths:[3200,5826],
    rows:[
      new TableRow({ children:[
        new TableCell({ borders:allBorders(STEEL,4), shading:{ fill:NAVY, type:ShadingType.CLEAR },
          margins:{ top:100, bottom:100, left:140, right:140 }, width:{ size:3200, type:WidthType.DXA },
          children:[new Paragraph({ alignment:AlignmentType.CENTER, children:[new TextRun({ text:"Limite", font:"Arial", size:20, bold:true, color:WHITE })]})]
        }),
        new TableCell({ borders:allBorders(STEEL,4), shading:{ fill:NAVY, type:ShadingType.CLEAR },
          margins:{ top:100, bottom:100, left:140, right:140 }, width:{ size:5826, type:WidthType.DXA },
          children:[new Paragraph({ alignment:AlignmentType.CENTER, children:[new TextRun({ text:"Explication et impact industriel", font:"Arial", size:20, bold:true, color:WHITE })]})]
        }),
      ]}),
      ...[
        ["Co\u00FBt mati\u00E8re \u00E9lev\u00E9","Les fibres de carbone co\u00FBtent 15 \u00E0 80 \u20AC/kg contre 1 \u00E0 3 \u20AC/kg pour l'acier. Le co\u00FBt total (mati\u00E8re + mise en \u0153uvre) freine la d\u00E9mocratisation."],
        ["Anisotropie","Les propri\u00E9t\u00E9s varient selon la direction : excellentes dans l'axe des fibres, tr\u00E8s faibles perpendiculairement. Une conception inadapt\u00E9e peut conduire \u00E0 une ruine pr\u00E9matur\u00E9e."],
        ["Difficult\u00E9 de recyclage","Les thermodurcissables ne peuvent \u00EAtre refondus. Le recyclage par pyrolyse ou solvolyse est co\u00FBteux et d\u00E9grade partiellement les fibres r\u00E9cup\u00E9r\u00E9es."],
        ["Rupture fragile","Absence de d\u00E9formation plastique macroscopique avant rupture : la ruine est souvent soudaine, sans avertissement visible, contrairement aux m\u00E9taux."],
        ["Assemblage complexe","Le collage et le boulonnage des composites sont d\u00E9licats : les trous de fixation concentrent les contraintes et les adh\u00E9sifs exigent une pr\u00E9paration de surface soign\u00E9e."],
        ["Sensibilit\u00E9 hors-plan","Peu r\u00E9sistants aux chargements perpendiculaires au plan des fibres (arrachement, impact s\u00E9v\u00E8re, effort de pelage). L'\u00E2me des sandwichs peut s'\u00E9craser."],
        ["Contr\u00F4le qualit\u00E9 exigeant","La d\u00E9tection des d\u00E9fauts internes (porosit\u00E9s, d\u00E9laminages) n\u00E9cessite des techniques CND sp\u00E9cialis\u00E9es (ultrasons, radiographie X, thermographie IR)."],
      ].map(([lim,exp],i)=>new TableRow({ children:[
        new TableCell({ borders:allBorders(STEEL,4), shading:{ fill:i%2===0?ACCENT:WHITE, type:ShadingType.CLEAR },
          margins:{ top:100, bottom:100, left:140, right:140 }, width:{ size:3200, type:WidthType.DXA },
          children:[new Paragraph({ children:[new TextRun({ text:lim, font:"Arial", size:20, bold:true, color:NAVY })]})]
        }),
        new TableCell({ borders:allBorders(STEEL,4), shading:{ fill:i%2===0?ACCENT:WHITE, type:ShadingType.CLEAR },
          margins:{ top:100, bottom:100, left:140, right:140 }, width:{ size:5826, type:WidthType.DXA },
          children:[new Paragraph({ alignment:AlignmentType.JUSTIFIED, children:[new TextRun({ text:exp, font:"Arial", size:20, color:BLACK })]})]
        }),
      ]})),
    ]
  }),
  figureCaption("Tableau V-02 \u2014 Synth\u00E8se des limites intrins\u00E8ques des mat\u00E9riaux composites"),
  spacer(1),

  imagePlaceholder("Fig. V-09 \u2014 Diagramme araign\u00E9e : comparatif composites vs mat\u00E9riaux m\u00E9talliques classiques"),
  figureCaption("Fig. V-09 \u2014 Diagramme araign\u00E9e comparant les propri\u00E9t\u00E9s des composites et des mat\u00E9riaux m\u00E9talliques classiques"),

  heading2("5.6  Techniques de Contr\u00F4le Non Destructif (CND)"),
  body("Face \u00E0 la complexit\u00E9 des m\u00E9canismes d'endommagement et \u00E0 l'impossibilit\u00E9 de d\u00E9tecter visuellement la plupart des d\u00E9fauts internes, le contr\u00F4le non destructif (CND) constitue un outil indispensable, aussi bien en production qu'en maintenance. Les principales m\u00E9thodes adapt\u00E9es aux composites sont :"),
  spacer(1),
  bullet("Contr\u00F4le par ultrasons C-Scan : m\u00E9thode la plus r\u00E9pandue. D\u00E9tecte les d\u00E9laminages, porosit\u00E9s et zones mal impr\u00E9gn\u00E9es. Automatisable pour grandes pi\u00E8ces."),
  bullet("Thermographie infrarouge active : un flux de chaleur est appliqu\u00E9 et la cam\u00E9ra IR r\u00E9v\u00E8le les anomalies de diffusivit\u00E9 thermique \u2014 m\u00E9thode rapide, sans contact."),
  bullet("Radiographie X et tomographie : visualisation des variations de densit\u00E9 et reconstruction 3D du volume pour d\u00E9tecter fissures, porosit\u00E9s et inclusions."),
  bullet("\u00C9mission acoustique : les microfissures \u00E9mettent des ondes \u00E9lastiques capt\u00E9es par des pi\u00E9zocapteurs \u2014 utile pour le suivi en temps r\u00E9el lors d'essais m\u00E9caniques."),
  bullet("Inspection visuelle et ressuage : limit\u00E9es aux d\u00E9fauts de surface, mais rapides et \u00E9conomiques pour un premier contr\u00F4le."),
  spacer(1),

  imagePlaceholder("Fig. V-10 \u2014 CND : contr\u00F4le ultrasons C-Scan (gauche) et thermographie IR active (droite)"),
  figureCaption("Fig. V-10 \u2014 Techniques de contr\u00F4le non destructif : C-Scan ultrasonore et thermographie infrarouge active"),
  spacer(1),
  infoBox("Synth\u00E8se du chapitre 5 : Les mat\u00E9riaux composites pr\u00E9sentent des m\u00E9canismes d'endommagement sp\u00E9cifiques et complexes \u2014 fissuration matricielle, d\u00E9laminage, d\u00E9coh\u00E9sion fibre-matrice, rupture de fibres \u2014 qui s'accumulent progressivement. Leurs limites intrins\u00E8ques (co\u00FBt, anisotropie, fragilit\u00E9, recyclage) conditionnent leur emploi rationnel. Le CND est incontournable pour garantir la s\u00E9curit\u00E9 des structures composites en service."),
  pageBreak(),
];

// ═══════════════════════════════════════════════════════════════════════════════
//  CHAPITRE 6 — LES STRUCTURES DES PIÈCES COMPOSITES
// ═══════════════════════════════════════════════════════════════════════════════
const chap6 = [
  ...chapterTitle("6","Les Structures des Pi\u00E8ces Composites",
                      "Monocouches \u00B7 Stratifi\u00E9s \u00B7 Sandwiches \u00B7 Conception"),

  heading1("6. LES STRUCTURES DES PI\u00C8CES COMPOSITES"),

  body("La structure d'une pi\u00E8ce composite d\u00E9signe son organisation architecturale interne : comment les constituants (fibres, matrice) sont arrang\u00E9s dans l'espace pour r\u00E9pondre au mieux aux sollicitations m\u00E9caniques impos\u00E9es. Cette organisation est le r\u00E9sultat d'un choix de conception d\u00E9lib\u00E9r\u00E9, ce qui constitue l'une des grandes forces des mat\u00E9riaux composites par rapport aux mat\u00E9riaux isotropes classiques."),
  spacer(1),
  body("Les structures en mat\u00E9riaux composites peuvent \u00EAtre class\u00E9es en trois types fondamentaux :"),
  spacer(1),
  bullet("Les monocouches (monolithiques) \u2014 \u00E9l\u00E9ment de base"),
  bullet("Les stratifi\u00E9es \u2014 empilement ordonn\u00E9 de plis"),
  bullet("Les sandwiches \u2014 peaux rigides + \u00E2me l\u00E9g\u00E8re"),
  spacer(1),

  heading2("6.1  Les Monocouches"),
  body("Les monocouches sont les \u00E9l\u00E9ments de base des structures composites. Des fibres unidirectionnelles plac\u00E9es dans le plan m\u00E9dian sont emprisonn\u00E9es dans une matrice polym\u00E8re. Le monocouche est caract\u00E9ris\u00E9 par le type de renfort utilis\u00E9 \u2014 fibres longues, fibres courtes, tissus ou rubans \u2014 ainsi que par son orientation \u03B8 par rapport \u00E0 l'axe de r\u00E9f\u00E9rence de la structure."),
  spacer(1),

  imagePlaceholder("Fig. VI-01 \u2014 Structure de composite monocouche unidirectionnel (axes mat\u00E9riaux 1, 2, 3)"),
  figureCaption("Fig. VI-01 \u2014 Structure de composite monocouche unidirectionnel avec d\u00E9finition des axes mat\u00E9riaux"),
  spacer(1),

  heading3("6.1.1  Propri\u00E9t\u00E9s du Monocouche"),
  body("Le monocouche pr\u00E9sente une forte anisotropie : ses propri\u00E9t\u00E9s m\u00E9caniques sont excellentes dans la direction des fibres (axe 1) et beaucoup plus faibles dans les directions transverses (axes 2 et 3). Le tableau suivant donne des valeurs typiques pour les deux syst\u00E8mes composites les plus r\u00E9pandus :"),
  spacer(1),

  new Table({
    width:{ size:9026, type:WidthType.DXA }, columnWidths:[3000,3013,3013],
    rows:[
      new TableRow({ children:[
        new TableCell({ borders:allBorders(STEEL,4), shading:{ fill:NAVY, type:ShadingType.CLEAR },
          margins:{ top:80, bottom:80, left:120, right:120 }, width:{ size:3000, type:WidthType.DXA },
          children:[new Paragraph({ alignment:AlignmentType.CENTER, children:[new TextRun({ text:"Propri\u00E9t\u00E9", font:"Arial", size:20, bold:true, color:WHITE })]})]
        }),
        new TableCell({ borders:allBorders(STEEL,4), shading:{ fill:NAVY, type:ShadingType.CLEAR },
          margins:{ top:80, bottom:80, left:120, right:120 }, width:{ size:3013, type:WidthType.DXA },
          children:[new Paragraph({ alignment:AlignmentType.CENTER, children:[new TextRun({ text:"Carbone/\u00C9poxyde UD", font:"Arial", size:20, bold:true, color:WHITE })]})]
        }),
        new TableCell({ borders:allBorders(STEEL,4), shading:{ fill:NAVY, type:ShadingType.CLEAR },
          margins:{ top:80, bottom:80, left:120, right:120 }, width:{ size:3013, type:WidthType.DXA },
          children:[new Paragraph({ alignment:AlignmentType.CENTER, children:[new TextRun({ text:"Verre/\u00C9poxyde UD", font:"Arial", size:20, bold:true, color:WHITE })]})]
        }),
      ]}),
      ...[
        ["E\u2081 \u2014 Module axial","130 \u2013 145 GPa","35 \u2013 45 GPa"],
        ["E\u2082 \u2014 Module transverse","8 \u2013 10 GPa","10 \u2013 12 GPa"],
        ["G\u2081\u2082 \u2014 Cisaillement","4 \u2013 5 GPa","3 \u2013 5 GPa"],
        ["\u03C3\u2081\u1D57 \u2014 R\u00E9sistance (traction)","1 500 \u2013 2 000 MPa","800 \u2013 1 200 MPa"],
        ["\u03C3\u2081\u1D9C \u2014 R\u00E9sistance (compression)","900 \u2013 1 200 MPa","500 \u2013 700 MPa"],
        ["\u03C1 \u2014 Masse volumique","1 550 \u2013 1 600 kg/m\u00B3","1 800 \u2013 2 000 kg/m\u00B3"],
      ].map(([p,c,v],i)=>new TableRow({ children:[
        new TableCell({ borders:allBorders(STEEL,4), shading:{ fill:i%2===0?ACCENT:WHITE, type:ShadingType.CLEAR },
          margins:{ top:80, bottom:80, left:120, right:120 }, width:{ size:3000, type:WidthType.DXA },
          children:[new Paragraph({ children:[new TextRun({ text:p, font:"Arial", size:20, color:NAVY })]})]
        }),
        new TableCell({ borders:allBorders(STEEL,4), shading:{ fill:i%2===0?ACCENT:WHITE, type:ShadingType.CLEAR },
          margins:{ top:80, bottom:80, left:120, right:120 }, width:{ size:3013, type:WidthType.DXA },
          children:[new Paragraph({ alignment:AlignmentType.CENTER, children:[new TextRun({ text:c, font:"Arial", size:20, bold:true, color:STEEL })]})]
        }),
        new TableCell({ borders:allBorders(STEEL,4), shading:{ fill:i%2===0?ACCENT:WHITE, type:ShadingType.CLEAR },
          margins:{ top:80, bottom:80, left:120, right:120 }, width:{ size:3013, type:WidthType.DXA },
          children:[new Paragraph({ alignment:AlignmentType.CENTER, children:[new TextRun({ text:v, font:"Arial", size:20, color:BLACK })]})]
        }),
      ]})),
    ]
  }),
  figureCaption("Tableau VI-01 \u2014 Propri\u00E9t\u00E9s m\u00E9caniques compar\u00E9es des monocouches UD carbone/\u00E9poxyde et verre/\u00E9poxyde (Vf \u2248 60 %)"),
  spacer(1),

  heading3("6.1.2  Types de Monocouches"),
  body("Selon la forme du renfort, on distingue trois types aux propri\u00E9t\u00E9s distinctes :"),
  spacer(1),
  bullet("Monocouche UD (fibres longues unidirectionnelles) : propri\u00E9t\u00E9s maximales dans la direction des fibres, tr\u00E8s anisotrope. Utilis\u00E9 dans les structures sollicit\u00E9es principalement dans une direction."),
  bullet("Monocouche mat (fibres courtes al\u00E9atoires) : propri\u00E9t\u00E9s isotropes dans le plan, nettement inf\u00E9rieures aux UD. Moins co\u00FBteux, adapt\u00E9 aux pi\u00E8ces de grande diffusion."),
  bullet("Monocouche tissu (serg\u00E9, satin, toile) : \u00E9quilibre entre les deux sens, bonne drapabilit\u00E9 sur formes complexes. Tr\u00E8s utilis\u00E9 en a\u00E9ronautique et en nautisme."),
  spacer(1),

  imagePlaceholder("Fig. VI-02 \u2014 Monocouche mat  |  Fig. VI-03 \u2014 Monocouche tissu bidirectionnel"),
  figureCaption("Fig. VI-02 \u2014 Monocouche mat (fibres courtes al\u00E9atoires)  |  Fig. VI-03 \u2014 Monocouche tissu bidirectionnel \u00E9quilibr\u00E9"),

  heading2("6.2  Les Stratifi\u00E9es"),
  body("On appelle stratifi\u00E9 un mat\u00E9riau compos\u00E9 d'un ensemble ordonn\u00E9 de couches d'orientation et d'\u00E9paisseur donn\u00E9es, constitu\u00E9es de divers mat\u00E9riaux. Une couche d'un stratifi\u00E9 est souvent appel\u00E9e une strate ou un pli. Le type de stratifi\u00E9 est d\u00E9fini par sa s\u00E9quence d'empilement, qui fournit de mani\u00E8re synth\u00E9tique l'orientation des diverses couches."),
  spacer(1),
  body("L'avantage que pr\u00E9sentent les composites stratifi\u00E9s est de permettre de cr\u00E9er des mat\u00E9riaux aux propri\u00E9t\u00E9s m\u00E9caniques orient\u00E9es de mani\u00E8re optimale afin de mieux r\u00E9pondre aux sollicitations de la structure. La libert\u00E9 de d\u00E9finir l'orientation de chaque pli en fait un mat\u00E9riau v\u00E9ritablement \u00AB con\u00E7u sur mesure \u00BB."),
  spacer(1),

  imagePlaceholder("Fig. VI-04 \u2014 Plaque stratifi\u00E9e \u2014 s\u00E9quence d'empilement [30\u00B0/0\u00B0/45\u00B0/90\u00B0]"),
  figureCaption("Fig. VI-04 \u2014 Plaque stratifi\u00E9e avec sa s\u00E9quence d'empilement et les orientations de chaque pli"),
  spacer(1),

  heading3("6.2.1  Notation et S\u00E9quence d'Empilement"),
  body("Un stratifi\u00E9 est enti\u00E8rement d\u00E9fini par sa s\u00E9quence d'empilement, not\u00E9e entre crochets. Les angles sont donn\u00E9s en degr\u00E9s par rapport \u00E0 l'axe de r\u00E9f\u00E9rence. Un indice s indique une sym\u00E9trie par rapport au plan m\u00E9dian."),
  spacer(1),
  infoBox("Exemple : [0/\u00B145/90]s d\u00E9signe un stratifi\u00E9 sym\u00E9trique de 8 plis d'orientations : 0\u00B0, +45\u00B0, -45\u00B0, 90\u00B0 | 90\u00B0, -45\u00B0, +45\u00B0, 0\u00B0. Ce stratifi\u00E9 est dit \u00AB quasi-isotrope \u00BB car ses propri\u00E9t\u00E9s en traction sont identiques dans toutes les directions du plan."),
  spacer(1),

  imagePlaceholder("Fig. VI-05 \u2014 Conventions de num\u00E9rotation des plis et axe z du stratifi\u00E9"),
  figureCaption("Fig. VI-05 \u2014 Conventions de num\u00E9rotation des plis, axe z et coordonn\u00E9es du milieu de chaque pli"),

  heading3("6.2.2  R\u00E8gles de Conception des Stratifi\u00E9s"),
  body("La conception d'un stratifi\u00E9 ob\u00E9it \u00E0 plusieurs r\u00E8gles empiriques \u00E9tablies par l'exp\u00E9rience industrielle :"),
  spacer(1),
  numbered("Sym\u00E9trie : le stratifi\u00E9 doit \u00EAtre sym\u00E9trique par rapport \u00E0 son plan m\u00E9dian pour \u00E9viter les couplages flexion-membrane et les d\u00E9formations parasites lors de la polym\u00E9risation."),
  numbered("\u00C9quilibre : les plis \u00E0 +\u03B8 et -\u03B8 doivent \u00EAtre pr\u00E9sents en proportions \u00E9gales pour annuler les couplages traction-cisaillement dans le plan."),
  numbered("Dispersion : les plis de m\u00EAme orientation ne doivent pas \u00EAtre regroup\u00E9s en blocs \u00E9pais pour \u00E9viter des contraintes interlaminaires excessives."),
  numbered("Pourcentage minimal : pr\u00E9voir au moins 10 % de plis dans chaque direction principale (0\u00B0, \u00B145\u00B0, 90\u00B0) pour assurer une robustesse minimale dans toutes les directions."),
  numbered("Plis de 0\u00B0 en surface : pour les structures sollicit\u00E9es en flexion, placer les plis les plus rigides en peau maximise le bras de levier et donc la rigidit\u00E9."),
  spacer(1),

  imagePlaceholder("Fig. VI-06 \u2014 Stratifi\u00E9 quasi-isotrope [0/\u00B145/90]s et diagramme polaire des raideurs"),
  figureCaption("Fig. VI-06 \u2014 Stratifi\u00E9 quasi-isotrope [0/\u00B145/90]s et rose des raideurs dans le plan"),

  heading2("6.3  Les Sandwiches"),
  body("Un mat\u00E9riau composite \u00E0 structure sandwich est une classe sp\u00E9ciale de mat\u00E9riaux composites fabriqu\u00E9e en assemblant deux peaux externes minces mais rigides \u00E0 une \u00E2me interne l\u00E9g\u00E8re mais \u00E9paisse. Le mat\u00E9riau constituant l'\u00E2me est normalement \u00E0 faible r\u00E9sistance m\u00E9canique, mais son \u00E9paisseur plus \u00E9lev\u00E9e conf\u00E8re au mat\u00E9riau sandwich une rigidit\u00E9 \u00E0 la flexion \u00E9lev\u00E9e et une masse volumique globale tr\u00E8s faible."),
  spacer(1),
  infoBox("Analogie structurale : la structure sandwich fonctionne exactement comme une poutre en I. Les semelles (= peaux composites) reprennent les contraintes normales, et l'\u00E2me (= l'\u00E2me de la poutre) reprend les efforts tranchants. \u00C9carter les peaux augmente le bras de levier et donc la rigidit\u00E9 en flexion sans augmenter la masse."),
  spacer(1),

  imagePlaceholder("Fig. VI-07 \u2014 Structure sandwich : peaux stratifi\u00E9es + \u00E2me nid d'abeille Nomex\u00AE"),
  figureCaption("Fig. VI-07 \u2014 Architecture d'une structure sandwich composite : deux peaux stratifi\u00E9es encadrant une \u00E2me l\u00E9g\u00E8re"),
  spacer(1),

  imagePlaceholder("Fig. VI-08 \u2014 R\u00E9partition des contraintes normales \u03C3 dans un sandwich soumis \u00E0 la flexion"),
  figureCaption("Fig. VI-08 \u2014 R\u00E9partition des contraintes normales dans une structure sandwich en flexion : les peaux reprennent l'essentiel"),
  spacer(1),

  heading3("6.3.1  Les Types d'\u00C2mes"),
  body("Le choix de l'\u00E2me conditionne la rigidit\u00E9 au cisaillement, la r\u00E9sistance au flambement et la masse du sandwich. Les principaux types d'\u00E2mes utilis\u00E9s dans l'industrie sont :"),
  spacer(1),

  imagePlaceholder("Fig. VI-09 \u2014 Types d'\u00E2mes : nid d'abeille aluminium, balsa naturel et mousse PVC"),
  figureCaption("Fig. VI-09 \u2014 Les diff\u00E9rents types d'\u00E2mes pour structures sandwich composites"),
  spacer(1),

  new Table({
    width:{ size:9026, type:WidthType.DXA }, columnWidths:[2500,3263,3263],
    rows:[
      new TableRow({ children:[
        new TableCell({ borders:allBorders(STEEL,4), shading:{ fill:NAVY, type:ShadingType.CLEAR },
          margins:{ top:80, bottom:80, left:120, right:120 }, width:{ size:2500, type:WidthType.DXA },
          children:[new Paragraph({ alignment:AlignmentType.CENTER, children:[new TextRun({ text:"Type d'\u00E2me", font:"Arial", size:20, bold:true, color:WHITE })]})]
        }),
        new TableCell({ borders:allBorders(STEEL,4), shading:{ fill:NAVY, type:ShadingType.CLEAR },
          margins:{ top:80, bottom:80, left:120, right:120 }, width:{ size:3263, type:WidthType.DXA },
          children:[new Paragraph({ alignment:AlignmentType.CENTER, children:[new TextRun({ text:"Avantages", font:"Arial", size:20, bold:true, color:WHITE })]})]
        }),
        new TableCell({ borders:allBorders(STEEL,4), shading:{ fill:NAVY, type:ShadingType.CLEAR },
          margins:{ top:80, bottom:80, left:120, right:120 }, width:{ size:3263, type:WidthType.DXA },
          children:[new Paragraph({ alignment:AlignmentType.CENTER, children:[new TextRun({ text:"Applications", font:"Arial", size:20, bold:true, color:WHITE })]})]
        }),
      ]}),
      ...[
        ["Nid d'abeille aluminium","Rigidit\u00E9 \u00E9lev\u00E9e, l\u00E9g\u00E8ret\u00E9, bon comportement thermique","Structures a\u00E9ronautiques, planchers d'avion"],
        ["Nid d'abeille Nomex\u00AE","R\u00E9sistance feu, l\u00E9g\u00E8ret\u00E9 extr\u00EAme (30-64 kg/m\u00B3)","Int\u00E9rieur cabine avion, h\u00E9licopt\u00E8res, spatial"],
        ["Mousse PVC / PEI","Bonne isolation thermique, formable, co\u00FBt mod\u00E9r\u00E9","Nautisme, carrosserie bus, \u00E9oliennes"],
        ["Balsa","Naturel, bonne rigidit\u00E9 sp\u00E9cifique, facile \u00E0 usiner","Pales d'\u00E9oliennes, coques de bateaux"],
        ["Mousse PMI (Rohacell\u00AE)","Tenue \u00E0 200 \u00B0C, qualit\u00E9 autoclave","Structures a\u00E9rospatiales, sport automobile"],
      ].map(([t,a,app],i)=>new TableRow({ children:[
        new TableCell({ borders:allBorders(STEEL,4), shading:{ fill:i%2===0?ACCENT:WHITE, type:ShadingType.CLEAR },
          margins:{ top:80, bottom:80, left:120, right:120 }, width:{ size:2500, type:WidthType.DXA },
          children:[new Paragraph({ children:[new TextRun({ text:t, font:"Arial", size:20, bold:true, color:NAVY })]})]
        }),
        new TableCell({ borders:allBorders(STEEL,4), shading:{ fill:i%2===0?ACCENT:WHITE, type:ShadingType.CLEAR },
          margins:{ top:80, bottom:80, left:120, right:120 }, width:{ size:3263, type:WidthType.DXA },
          children:[new Paragraph({ alignment:AlignmentType.JUSTIFIED, children:[new TextRun({ text:a, font:"Arial", size:20, color:BLACK })]})]
        }),
        new TableCell({ borders:allBorders(STEEL,4), shading:{ fill:i%2===0?ACCENT:WHITE, type:ShadingType.CLEAR },
          margins:{ top:80, bottom:80, left:120, right:120 }, width:{ size:3263, type:WidthType.DXA },
          children:[new Paragraph({ alignment:AlignmentType.JUSTIFIED, children:[new TextRun({ text:app, font:"Arial", size:20, color:BLACK })]})]
        }),
      ]})),
    ]
  }),
  figureCaption("Tableau VI-02 \u2014 Comparatif des diff\u00E9rents types d'\u00E2mes pour structures sandwich composites"),
  spacer(1),

  heading3("6.3.2  Utilisations et Modes de Ruine"),
  body("Les mat\u00E9riaux sandwichs sont utilis\u00E9s pour fabriquer des panneaux dans les avions, des pales d'h\u00E9licopt\u00E8re, des aubes de turbines, des coques de bateaux, des planches de ski et des nacelles d'\u00E9oliennes. Leurs modes de ruine \u00E0 \u00E9viter par dimensionnement appropri\u00E9 sont :"),
  spacer(1),
  bullet("Ruine des peaux en traction ou compression (contraintes normales d\u00E9passant la r\u00E9sistance du stratifi\u00E9 de peau)"),
  bullet("Cisaillement de l'\u00E2me (contraintes de cisaillement transverse d\u00E9passant la r\u00E9sistance de l'\u00E2me)"),
  bullet("Flambement des peaux \u2014 wrinkling : les peaux flambent localement si l'\u00E2me est trop souple"),
  bullet("\u00C9crasement de l'\u00E2me sous charge concentr\u00E9e au niveau des points d'appui ou de fixation"),
  bullet("D\u00E9collement peau-\u00E2me par d\u00E9faut de collage ou effort de pelage excessif"),
  spacer(1),

  imagePlaceholder("Fig. VI-10 \u2014 Panneau sandwich composite test\u00E9 en flexion 4 points (NASA)  |  Fig. VI-11 \u2014 Modes de ruine"),
  figureCaption("Fig. VI-10 \u2014 Panneau sandwich composite utilis\u00E9 pour des tests \u00E0 la NASA  |  Fig. VI-11 \u2014 Modes de ruine d'une structure sandwich"),
  spacer(1),
  infoBox("Synth\u00E8se du chapitre 6 : Les structures composites se d\u00E9clinent en trois architectures compl\u00E9mentaires. Le monocouche est l'unit\u00E9 \u00E9l\u00E9mentaire aux propri\u00E9t\u00E9s anisotropes. Le stratifi\u00E9 combine des plis d'orientations diff\u00E9rentes pour cr\u00E9er un mat\u00E9riau aux propri\u00E9t\u00E9s optimis\u00E9es dans toutes les directions de sollicitation. La structure sandwich maximise la rigidit\u00E9 en flexion \u00E0 masse minimale en \u00E9cartant deux peaux rigides par une \u00E2me l\u00E9g\u00E8re. Ces trois architectures sont souvent combin\u00E9es au sein d'une m\u00EAme pi\u00E8ce industrielle."),
  pageBreak(),
];

// ═══════════════════════════════════════════════════════════════════════════════
//  ASSEMBLAGE FINAL
// ═══════════════════════════════════════════════════════════════════════════════
const doc = new Document({
  numbering:{
    config:[
      { reference:"bullets",  levels:[{ level:0, format:LevelFormat.BULLET,  text:"\u2022",   alignment:AlignmentType.LEFT, style:{ paragraph:{ indent:{ left:720, hanging:360 } } } }] },
      { reference:"numbers",  levels:[{ level:0, format:LevelFormat.DECIMAL, text:"%1.", alignment:AlignmentType.LEFT, style:{ paragraph:{ indent:{ left:720, hanging:360 } } } }] },
    ]
  },
  styles:{
    default:{ document:{ run:{ font:"Arial", size:22 } } },
    paragraphStyles:[
      { id:"Heading1", name:"Heading 1", basedOn:"Normal", next:"Normal", quickFormat:true,
        run:{ size:32, bold:true, font:"Arial", color:NAVY },
        paragraph:{ spacing:{ before:480, after:200 }, outlineLevel:0 } },
      { id:"Heading2", name:"Heading 2", basedOn:"Normal", next:"Normal", quickFormat:true,
        run:{ size:26, bold:true, font:"Arial", color:NAVY },
        paragraph:{ spacing:{ before:320, after:160 }, outlineLevel:1 } },
      { id:"Heading3", name:"Heading 3", basedOn:"Normal", next:"Normal", quickFormat:true,
        run:{ size:24, bold:true, font:"Arial", color:STEEL },
        paragraph:{ spacing:{ before:240, after:120 }, outlineLevel:2 } },
    ]
  },
  sections:[{
    properties:{
      page:{
        size:{ width:11906, height:16838 },
        margin:{ top:1134, right:1134, bottom:1134, left:1417 }
      }
    },
    headers:{ default:makeHeader() },
    footers:{ default:makeFooter() },
    children:[
      ...figureListPage,
      ...chap5,
      ...chap6,
    ]
  }]
});

const outputPath = path.join(__dirname, "Chapitres_5_et_6_v2.docx");
Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync(outputPath, buf);
  console.log("\u2705 Chapitres 5 et 6 (v2) g\u00E9n\u00E9r\u00E9s avec succ\u00E8s !");
  console.log("\u2192 " + outputPath);
}).catch(e => { console.error(e); process.exit(1); });
