const pptxgen = require("pptxgenjs");

let pres = new pptxgen();
pres.layout = 'LAYOUT_16x9';
pres.author = 'INDUS 2 S4 - Marketing';
pres.title = 'Stratégie Marketing OCP Group';

// Color palette: Industrial / Professional
const C = {
  primary:   "1A3A5C",   // deep navy
  accent:    "E8A020",   // gold/amber
  light:     "EBF2FA",   // very light blue
  white:     "FFFFFF",
  dark:      "1C1C1C",
  muted:     "6B7A8D",
  green:     "2E7D32",
  red:       "B71C1C",
  teal:      "00695C",
  cardBg:    "F4F7FB",
  border:    "D0DCE8",
};

function makeShadow() {
  return { type: "outer", blur: 5, offset: 2, angle: 135, color: "000000", opacity: 0.10 };
}

// ─── Helper: slide header bar ───────────────────────────────────────────────
function addHeader(slide, title, subtitle) {
  // dark top bar
  slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.85, fill: { color: C.primary }, line: { color: C.primary } });
  slide.addText(title, { x: 0.35, y: 0, w: 8.5, h: 0.85, fontSize: 22, bold: true, color: C.white, valign: "middle", margin: 0 });
  if (subtitle) {
    slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0.85, w: 10, h: 0.28, fill: { color: C.accent }, line: { color: C.accent } });
    slide.addText(subtitle, { x: 0.35, y: 0.85, w: 9, h: 0.28, fontSize: 11, color: C.white, valign: "middle", margin: 0, italic: true });
  }
}

// ─── Helper: section divider card ───────────────────────────────────────────
function addCard(slide, x, y, w, h, title, bullets, opts = {}) {
  slide.addShape(pres.shapes.RECTANGLE, {
    x, y, w, h,
    fill: { color: opts.bg || C.white },
    line: { color: opts.border || C.border, pt: 1 },
    shadow: makeShadow()
  });
  // accent left stripe
  slide.addShape(pres.shapes.RECTANGLE, { x, y, w: 0.07, h, fill: { color: opts.stripe || C.accent }, line: { color: opts.stripe || C.accent } });
  if (title) {
    slide.addText(title, { x: x + 0.15, y: y + 0.06, w: w - 0.2, h: 0.32, fontSize: 12, bold: true, color: opts.titleColor || C.primary, margin: 0 });
  }
  if (bullets && bullets.length) {
    const items = bullets.map((b, i) => ({
      text: b,
      options: { bullet: true, breakLine: i < bullets.length - 1, fontSize: 10.5, color: C.dark }
    }));
    slide.addText(items, { x: x + 0.18, y: y + (title ? 0.4 : 0.1), w: w - 0.25, h: h - (title ? 0.5 : 0.2), valign: "top", margin: 0 });
  }
}

function addSmallLabel(slide, x, y, w, h, label, value, stripe) {
  slide.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: C.cardBg }, line: { color: C.border, pt: 1 }, shadow: makeShadow() });
  slide.addShape(pres.shapes.RECTANGLE, { x, y, w: 0.06, h, fill: { color: stripe || C.accent }, line: { color: stripe || C.accent } });
  slide.addText(label, { x: x + 0.12, y: y + 0.04, w: w - 0.15, h: 0.22, fontSize: 8.5, bold: true, color: C.muted, margin: 0 });
  slide.addText(value, { x: x + 0.12, y: y + 0.24, w: w - 0.15, h: h - 0.3, fontSize: 10, color: C.dark, margin: 0 });
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 1 — TITLE
// ═══════════════════════════════════════════════════════════════════════════
{
  let sl = pres.addSlide();
  sl.background = { color: C.primary };

  // decorative shapes
  sl.addShape(pres.shapes.RECTANGLE, { x: 0, y: 4.5, w: 10, h: 1.125, fill: { color: C.accent }, line: { color: C.accent } });
  sl.addShape(pres.shapes.RECTANGLE, { x: 7.5, y: 0, w: 2.5, h: 4.5, fill: { color: "0D2640" }, line: { color: "0D2640" } });

  sl.addText("ANALYSE MARKETING", { x: 0.5, y: 0.5, w: 7, h: 0.5, fontSize: 13, color: C.accent, bold: true, charSpacing: 4 });
  sl.addText("OCP Group", { x: 0.5, y: 1.0, w: 7, h: 1.5, fontSize: 52, bold: true, color: C.white });
  sl.addText("Office Chérifien des Phosphates", { x: 0.5, y: 2.5, w: 7, h: 0.5, fontSize: 18, color: "A8C4DC", italic: true });

  sl.addText([
    { text: "Marketing Stratégique & Opérationnel", options: { breakLine: true, fontSize: 13, color: C.primary, bold: true } },
    { text: "Secteur Industriel – Maroc", options: { fontSize: 11, color: C.primary } }
  ], { x: 0.5, y: 4.55, w: 9, h: 0.9, valign: "middle", margin: 0 });

  sl.addText([
    { text: "INDUS 2 (S4) — Activités Pratiques en Marketing", options: { breakLine: true, fontSize: 9.5, color: "A8C4DC" } },
    { text: "ENSA Fès – Université Sidi Mohamed Ben Abdallah", options: { fontSize: 9, color: "7FA8C4" } }
  ], { x: 0.5, y: 5.0, w: 9, h: 0.5, margin: 0 });

  // right panel content
  sl.addText("Secteur", { x: 7.6, y: 0.3, w: 2.2, h: 0.3, fontSize: 8, color: C.accent, bold: true, align: "center" });
  sl.addText("MINES &\nCHIMIE", { x: 7.6, y: 0.6, w: 2.2, h: 0.8, fontSize: 14, color: C.white, bold: true, align: "center" });

  sl.addText("Fondé en", { x: 7.6, y: 1.6, w: 2.2, h: 0.3, fontSize: 8, color: C.accent, bold: true, align: "center" });
  sl.addText("1920", { x: 7.6, y: 1.9, w: 2.2, h: 0.6, fontSize: 28, color: C.white, bold: true, align: "center" });

  sl.addText("PDM monde", { x: 7.6, y: 2.7, w: 2.2, h: 0.3, fontSize: 8, color: C.accent, bold: true, align: "center" });
  sl.addText("#1\nPhosphate", { x: 7.6, y: 3.0, w: 2.2, h: 0.8, fontSize: 16, color: C.white, bold: true, align: "center" });
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 2 — TABLE OF CONTENTS
// ═══════════════════════════════════════════════════════════════════════════
{
  let sl = pres.addSlide();
  addHeader(sl, "Plan de la Présentation", "Structure du rapport marketing – OCP Group");

  const parts = [
    { num: "01", title: "Fiche Technique", sub: "Présentation de l'entreprise" },
    { num: "02", title: "Analyse de l'Environnement", sub: "Macro / Méso / Micro – PESTEL & Porter" },
    { num: "03", title: "Analyse de la Demande", sub: "Clientèle actuelle & potentielle" },
    { num: "04", title: "Analyse de la Concurrence", sub: "Acuité & attributs de l'offre concurrente" },
    { num: "05", title: "Stratégie Marketing", sub: "SCP – Segmentation, Ciblage, Positionnement" },
    { num: "06", title: "Marketing Opérationnel", sub: "Mix 4P – Produit, Prix, Communication, Distribution" },
    { num: "07", title: "Évaluation Concurrentielle", sub: "Benchmarking & Recommandations" },
  ];

  const cols = [
    [0, 1, 2, 3],
    [4, 5, 6],
  ];

  const leftX = [0.3, 5.15];
  const leftW = [4.7, 4.7];
  const startY = 1.25;
  const cardH = 0.92;
  const gap = 0.1;

  cols.forEach((indices, col) => {
    indices.forEach((idx, row) => {
      const p = parts[idx];
      const x = leftX[col];
      const y = startY + row * (cardH + gap);
      const w = leftW[col];

      sl.addShape(pres.shapes.RECTANGLE, { x, y, w, h: cardH, fill: { color: C.white }, line: { color: C.border, pt: 1 }, shadow: makeShadow() });
      sl.addShape(pres.shapes.RECTANGLE, { x, y, w: 0.62, h: cardH, fill: { color: C.primary }, line: { color: C.primary } });
      sl.addText(p.num, { x: x + 0.01, y: y + 0.18, w: 0.6, h: 0.55, fontSize: 18, bold: true, color: C.accent, align: "center", margin: 0 });
      sl.addText(p.title, { x: x + 0.7, y: y + 0.08, w: w - 0.8, h: 0.38, fontSize: 12, bold: true, color: C.primary, margin: 0 });
      sl.addText(p.sub, { x: x + 0.7, y: y + 0.48, w: w - 0.8, h: 0.36, fontSize: 9.5, color: C.muted, margin: 0, italic: true });
    });
  });

  sl.addText("PARTIE 1 — Marketing Stratégique", { x: 0.3, y: 5.15, w: 4.7, h: 0.28, fontSize: 9, bold: true, color: C.white, align: "center", fill: { color: C.primary } });
  sl.addText("PARTIE 2 — Marketing Opérationnel", { x: 5.15, y: 5.15, w: 4.7, h: 0.28, fontSize: 9, bold: true, color: C.white, align: "center", fill: { color: C.teal } });
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 3 — SECTION DIVIDER PARTIE 1
// ═══════════════════════════════════════════════════════════════════════════
{
  let sl = pres.addSlide();
  sl.background = { color: C.primary };
  sl.addShape(pres.shapes.RECTANGLE, { x: 0, y: 2.5, w: 10, h: 0.08, fill: { color: C.accent }, line: { color: C.accent } });
  sl.addText("PARTIE 1", { x: 1, y: 0.8, w: 8, h: 0.7, fontSize: 14, color: C.accent, bold: true, charSpacing: 6, align: "center" });
  sl.addText("Marketing Stratégique", { x: 1, y: 1.5, w: 8, h: 1.0, fontSize: 40, bold: true, color: C.white, align: "center" });
  sl.addText("Diagnostic • Segmentation • Ciblage • Positionnement", { x: 1, y: 2.7, w: 8, h: 0.5, fontSize: 14, color: "A8C4DC", align: "center", italic: true });

  const bullets = ["Fiche Technique de l'entreprise", "Analyse de l'environnement (PESTEL / Porter / Micro)", "Analyse de la demande", "Analyse de la concurrence", "Stratégie Marketing (SCP)"];
  const bItems = bullets.map((b, i) => ({ text: b, options: { bullet: true, breakLine: i < bullets.length - 1, fontSize: 12, color: "A8C4DC" } }));
  sl.addText(bItems, { x: 2, y: 3.3, w: 6, h: 2, valign: "top" });
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 4 — FICHE TECHNIQUE
// ═══════════════════════════════════════════════════════════════════════════
{
  let sl = pres.addSlide();
  sl.background = { color: "F7FAFD" };
  addHeader(sl, "1 — Fiche Technique de l'Entreprise", "Partie 1 : Marketing Stratégique");

  const rows = [
    ["Dénomination",    "OCP S.A. (Office Chérifien des Phosphates)"],
    ["Activité principale", "Extraction, transformation et commercialisation des phosphates et dérivés (acides phosphoriques, engrais)"],
    ["Statut juridique",   "Société Anonyme (S.A.) – Participation de l'État marocain"],
    ["Capital social",     "8 287 500 000 MAD"],
    ["Siège social",       "Route d'El Jadida, km 6 – Casablanca, Maroc"],
    ["Téléphone / Fax",    "+212 5 22 23 10 25 / +212 5 22 23 14 00"],
    ["Courriel",           "contact@ocpgroup.ma"],
    ["Site web",           "www.ocpgroup.ma"],
    ["Effectif",           "≈ 23 000 collaborateurs (Groupe OCP)"],
    ["Chiffre d'affaires", "≈ 97 milliards MAD (2022)"],
    ["Présence",           "Extraction : Khouribga, Benguerir, Youssoufia, Bou Craa – Export mondial via Casablanca & Jorf Lasfar"],
  ];

  const tableData = [
    [{ text: "Attribut", options: { bold: true, color: C.white, fill: { color: C.primary } } },
     { text: "Détails", options: { bold: true, color: C.white, fill: { color: C.primary } } }],
    ...rows.map(([k, v], i) => [
      { text: k, options: { bold: true, color: C.primary, fill: { color: i % 2 === 0 ? C.white : C.light } } },
      { text: v, options: { color: C.dark, fill: { color: i % 2 === 0 ? C.white : C.light } } }
    ])
  ];

  sl.addTable(tableData, {
    x: 0.3, y: 1.2, w: 9.4,
    colW: [2.6, 6.8],
    border: { pt: 0.5, color: C.border },
    rowH: 0.36,
    fontSize: 10.5,
  });
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 5 — ANALYSE MACRO (PESTEL)
// ═══════════════════════════════════════════════════════════════════════════
{
  let sl = pres.addSlide();
  sl.background = { color: "F7FAFD" };
  addHeader(sl, "2.1 — Analyse du Macro-environnement (PESTEL)", "Partie 1 : Marketing Stratégique");

  const items = [
    { letter: "P", label: "Politique", color: "1A3A5C", pts: ["Soutien de l'État marocain (actionnaire)", "Diplomatie économique : partenariats Afrique, Asie", "Plan Maroc Vert & stratégie d'autosuffisance alimentaire"] },
    { letter: "E", label: "Économique", color: "C7700A", pts: ["Cours mondiaux des phosphates volatils (600–900 $/t)", "Forte croissance Afrique sub-saharienne = marché cible", "Inflation & coûts énergétiques (logistique, soufre)"] },
    { letter: "S", label: "Social", color: "2E7D32", pts: ["Demande mondiale d'engrais croissante (+2%/an)", "Insécurité alimentaire mondiale accélère les commandes", "RSE et emploi local (23 000 emplois directs)"] },
    { letter: "T", label: "Technologique", color: "6A1B9A", pts: ["Digitisation des mines (IoT, drones)", "Innovation : engrais NP, NPK, MAP/DAP", "Plateforme Jorf Lasfar : complexe intégré mondial"] },
    { letter: "E", label: "Écologique", color: "00695C", pts: ["Réhabilitation des terres minières", "Engagement neutralité carbone 2040", "Gestion de l'eau (dessalement, recyclage)"] },
    { letter: "L", label: "Légal", color: "B71C1C", pts: ["Réglementation REACH (UE) sur les produits chimiques", "Normes ISO 9001 / 14001", "Conventions internationales sur les ressources minières"] },
  ];

  const positions = [
    [0.25, 1.2], [3.45, 1.2], [6.65, 1.2],
    [0.25, 3.1], [3.45, 3.1], [6.65, 3.1],
  ];

  items.forEach((item, i) => {
    const [x, y] = positions[i];
    sl.addShape(pres.shapes.RECTANGLE, { x, y, w: 3.0, h: 1.75, fill: { color: C.white }, line: { color: C.border, pt: 1 }, shadow: makeShadow() });
    sl.addShape(pres.shapes.RECTANGLE, { x, y, w: 0.42, h: 1.75, fill: { color: item.color }, line: { color: item.color } });
    sl.addText(item.letter, { x: x + 0.01, y: y + 0.55, w: 0.4, h: 0.55, fontSize: 18, bold: true, color: C.white, align: "center", margin: 0 });
    sl.addText(item.label, { x: x + 0.5, y: y + 0.05, w: 2.4, h: 0.3, fontSize: 11, bold: true, color: item.color, margin: 0 });
    const bItems = item.pts.map((p, j) => ({ text: p, options: { bullet: true, breakLine: j < item.pts.length - 1, fontSize: 9, color: C.dark } }));
    sl.addText(bItems, { x: x + 0.5, y: y + 0.35, w: 2.4, h: 1.3, valign: "top", margin: 0 });
  });
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 6 — ANALYSE MÉSO (PORTER 5 FORCES)
// ═══════════════════════════════════════════════════════════════════════════
{
  let sl = pres.addSlide();
  sl.background = { color: "F7FAFD" };
  addHeader(sl, "2.2 — Analyse du Méso-environnement (5 Forces de Porter)", "Partie 1 : Marketing Stratégique");

  const forces = [
    { title: "Nouveaux entrants", intensity: "FAIBLE", color: "2E7D32", x: 3.5, y: 1.2, w: 3, h: 1.1, pts: ["Capital et infra immenses requis", "Ressources rares et localisées"] },
    { title: "Fournisseurs", intensity: "MODÉRÉE", color: "E8A020", x: 0.2, y: 2.5, w: 2.7, h: 1.1, pts: ["Soufre, ammoniac : peu de substituts", "Contrats long-terme atténuent le risque"] },
    { title: "Concurrence Sectorielle", intensity: "MODÉRÉE+", color: "B71C1C", x: 3.7, y: 2.5, w: 2.6, h: 1.1, pts: ["Mosaic (USA), Ma'aden (KSA)", "OCP leader mondial (≈38% réserves)"] },
    { title: "Acheteurs", intensity: "MODÉRÉE", color: "E8A020", x: 7.1, y: 2.5, w: 2.7, h: 1.1, pts: ["Grandes coopératives agricoles, états", "Dépendance aux contrats d'État"] },
    { title: "Substituts", intensity: "FAIBLE", color: "2E7D32", x: 3.5, y: 3.8, w: 3, h: 1.1, pts: ["Engrais organiques : volumes limités", "Pas de substitut direct au phosphate"] },
  ];

  // Center label
  sl.addShape(pres.shapes.OVAL, { x: 4.1, y: 2.3, w: 1.8, h: 1.5, fill: { color: C.primary }, line: { color: C.primary } });
  sl.addText("OCP\nGroup", { x: 4.1, y: 2.3, w: 1.8, h: 1.5, fontSize: 14, bold: true, color: C.white, align: "center", valign: "middle" });

  forces.forEach(f => {
    sl.addShape(pres.shapes.RECTANGLE, { x: f.x, y: f.y, w: f.w, h: f.h, fill: { color: C.white }, line: { color: C.border, pt: 1 }, shadow: makeShadow() });
    sl.addShape(pres.shapes.RECTANGLE, { x: f.x, y: f.y, w: f.w, h: 0.28, fill: { color: f.color }, line: { color: f.color } });
    sl.addText(`${f.title} — ${f.intensity}`, { x: f.x + 0.05, y: f.y + 0.02, w: f.w - 0.1, h: 0.26, fontSize: 8.5, bold: true, color: C.white, margin: 0 });
    const bItems = f.pts.map((p, j) => ({ text: p, options: { bullet: true, breakLine: j < f.pts.length - 1, fontSize: 9, color: C.dark } }));
    sl.addText(bItems, { x: f.x + 0.08, y: f.y + 0.3, w: f.w - 0.1, h: f.h - 0.35, valign: "top", margin: 0 });
  });
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 7 — ANALYSE MICRO
// ═══════════════════════════════════════════════════════════════════════════
{
  let sl = pres.addSlide();
  sl.background = { color: "F7FAFD" };
  addHeader(sl, "2.3 — Analyse du Micro-environnement", "Partie 1 : Marketing Stratégique");

  addCard(sl, 0.25, 1.2, 2.95, 2.0, "Marché & Segments", [
    "Marché : phosphates & engrais mondial",
    "Segment 1 : Engrais agricoles (DAP, MAP, TSP)",
    "Segment 2 : Acide phosphorique industriel",
    "Segment 3 : Produit roche phosphatée brute",
  ], { stripe: C.primary });

  addCard(sl, 3.4, 1.2, 2.95, 2.0, "Clients Ciblés", [
    "Importateurs publics (Inde, Brésil, Afrique)",
    "Coopératives agricoles africaines",
    "Firmes agro-chimiques (Yara, Nutrien)",
    "Distributeurs d'engrais locaux (Maghreb)",
  ], { stripe: C.accent });

  addCard(sl, 6.8, 1.2, 2.95, 2.0, "Concurrents Directs", [
    "Mosaic Co. (USA) – 2e mondial",
    "Ma'aden (Arabie Saoudite) – en montée",
    "PhosAgro (Russie) – marché eurasien",
    "ICL Group (Israël) – spécialités",
  ], { stripe: C.red });

  addCard(sl, 0.25, 3.35, 2.95, 2.0, "Prescripteurs", [
    "FAO (Food & Agriculture Org.)",
    "Ministères de l'agriculture",
    "Organisations régionales africaines",
    "Experts agronomiques et ingénieurs",
  ], { stripe: C.teal });

  addCard(sl, 3.4, 3.35, 2.95, 2.0, "Principaux Fournisseurs", [
    "Soufre : fournisseurs moyen-orient",
    "Ammoniac : contrats Yara, CF Inds.",
    "Énergie : ONE (réseau national)",
    "Équipements miniers : Caterpillar, Komatsu",
  ], { stripe: "6A1B9A" });

  addCard(sl, 6.8, 3.35, 2.95, 2.0, "Sous-traitants", [
    "Transport ferroviaire (ONCF)",
    "Logistique portuaire (Jorf Lasfar)",
    "BTP & construction minière",
    "Services IT & maintenance industrielle",
  ], { stripe: "1A6B50" });
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 8 — ANALYSE DE LA DEMANDE
// ═══════════════════════════════════════════════════════════════════════════
{
  let sl = pres.addSlide();
  sl.background = { color: "F7FAFD" };
  addHeader(sl, "3 — Analyse de la Demande (Produit principal : Engrais DAP/MAP)", "Partie 1 : Marketing Stratégique");

  // Left column: clientèle actuelle
  sl.addShape(pres.shapes.RECTANGLE, { x: 0.25, y: 1.15, w: 4.7, h: 0.32, fill: { color: C.primary }, line: { color: C.primary } });
  sl.addText("3.1 — Clientèle Actuelle", { x: 0.3, y: 1.15, w: 4.6, h: 0.32, fontSize: 11, bold: true, color: C.white, valign: "middle", margin: 0 });

  const actuelle = [
    ["Attributs techniques", "Teneur en P₂O₅ ≥ 46%, granulométrie contrôlée, solubilité rapide"],
    ["Attributs relationnels", "Contrats long-terme, support agronomique, livraison CIF/FOB"],
    ["Attributs expérientiels", "Fiabilité des livraisons, réputation OCP, traçabilité"],
    ["Sensibilité-qualité", "Très élevée – certification ISO et conformité REACH exigées"],
    ["Sensibilité-prix", "Élevée – indexation sur le marché spot + contrats fixes"],
    ["Satisfaction client", "Élevée (85%+) selon enquêtes internes OCP"],
    ["Fidélité", "Forte – contrats pluriannuels avec l'Inde, Brésil, Europe"],
  ];
  actuelle.forEach(([k, v], i) => {
    sl.addShape(pres.shapes.RECTANGLE, { x: 0.25, y: 1.5 + i * 0.53, w: 4.7, h: 0.5, fill: { color: i % 2 === 0 ? C.white : C.light }, line: { color: C.border, pt: 0.5 } });
    sl.addText(k, { x: 0.32, y: 1.52 + i * 0.53, w: 1.55, h: 0.45, fontSize: 9.5, bold: true, color: C.primary, margin: 0 });
    sl.addText(v, { x: 1.9, y: 1.52 + i * 0.53, w: 2.95, h: 0.45, fontSize: 9, color: C.dark, margin: 0 });
  });

  // Right column: clientèle potentielle
  sl.addShape(pres.shapes.RECTANGLE, { x: 5.2, y: 1.15, w: 4.55, h: 0.32, fill: { color: C.teal }, line: { color: C.teal } });
  sl.addText("3.2 — Clientèle Potentielle", { x: 5.25, y: 1.15, w: 4.4, h: 0.32, fontSize: 11, bold: true, color: C.white, valign: "middle", margin: 0 });

  const potentielle = [
    ["Habitudes de conso.", "Engrais traditionnels locaux, faibles doses phosphatées"],
    ["Sources d'insatisf.", "Délais de livraison, prix élevé, manque de conseil agro"],
    ["Prédisposition", "Modérée – croissante grâce aux programmes FAO"],
    ["Sensibilité-qualité", "Croissante – demande de certifications, traçabilité"],
    ["Sensibilité-prix", "Très élevée – marchés Afrique sub-saharienne"],
    ["Marchés visés", "Éthiopie, Nigeria, Tanzania, Sénégal, Côte d'Ivoire"],
    ["Stratégie prospection", "Partenariats OCP Africa, crédit agricole subventionné"],
  ];
  potentielle.forEach(([k, v], i) => {
    sl.addShape(pres.shapes.RECTANGLE, { x: 5.2, y: 1.5 + i * 0.53, w: 4.55, h: 0.5, fill: { color: i % 2 === 0 ? C.white : "EAF7F5" }, line: { color: C.border, pt: 0.5 } });
    sl.addText(k, { x: 5.27, y: 1.52 + i * 0.53, w: 1.5, h: 0.45, fontSize: 9.5, bold: true, color: C.teal, margin: 0 });
    sl.addText(v, { x: 6.8, y: 1.52 + i * 0.53, w: 2.85, h: 0.45, fontSize: 9, color: C.dark, margin: 0 });
  });
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 9 — ANALYSE CONCURRENCE
// ═══════════════════════════════════════════════════════════════════════════
{
  let sl = pres.addSlide();
  sl.background = { color: "F7FAFD" };
  addHeader(sl, "4 — Analyse de la Concurrence (Concurrent de référence : Mosaic Co.)", "Partie 1 : Marketing Stratégique");

  // Acuité
  sl.addShape(pres.shapes.RECTANGLE, { x: 0.25, y: 1.15, w: 4.7, h: 0.3, fill: { color: C.primary }, line: { color: C.primary } });
  sl.addText("4.1 — Acuité de la Concurrence", { x: 0.3, y: 1.15, w: 4.5, h: 0.3, fontSize: 11, bold: true, color: C.white, valign: "middle", margin: 0 });

  const acuite = [
    ["Conc. directs", "Mosaic (USA), Ma'aden (KSA), PhosAgro (Russie)"],
    ["Conc. indirects", "Engrais azotés (urée) ; engrais potassiques"],
    ["Attractivité marché", "Très élevée – croissance 4%/an (FAO 2030)"],
    ["Barrières à l'entrée", "Très hautes : géologie, capex (>10 Mds$), logistique"],
    ["Évolution concurrence", "Montée en puissance du Moyen-Orient (Ma'aden)"],
  ];
  acuite.forEach(([k, v], i) => {
    sl.addShape(pres.shapes.RECTANGLE, { x: 0.25, y: 1.5 + i * 0.55, w: 4.7, h: 0.52, fill: { color: i % 2 === 0 ? C.white : C.light }, line: { color: C.border, pt: 0.5 } });
    sl.addText(k, { x: 0.32, y: 1.52 + i * 0.55, w: 1.45, h: 0.47, fontSize: 9.5, bold: true, color: C.primary, margin: 0 });
    sl.addText(v, { x: 1.8, y: 1.52 + i * 0.55, w: 3.05, h: 0.47, fontSize: 9, color: C.dark, margin: 0 });
  });

  // Attributs Mosaic
  sl.addShape(pres.shapes.RECTANGLE, { x: 5.2, y: 1.15, w: 4.55, h: 0.3, fill: { color: C.red }, line: { color: C.red } });
  sl.addText("4.2 — Attributs de l'offre : Mosaic Co.", { x: 5.25, y: 1.15, w: 4.4, h: 0.3, fontSize: 11, bold: true, color: C.white, valign: "middle", margin: 0 });

  const mosaic = [
    ["CA (2022)", "≈ 19,6 milliards USD (vs OCP ≈ 9,7 Mds USD)"],
    ["Part de marché", "≈ 18% mondial (DAP/MAP)"],
    ["Politique produit", "DAP, MAP, MES, potasse – gamme large"],
    ["Politique prix", "Prix spot + contrats annuels, marges élevées"],
    ["Communication", "B2B : salons, sponsoring agro, digital ciblé"],
    ["Distribution", "Réseau Amérique du Nord + Asie-Pacifique"],
    ["Évolution offre", "Investissement en potasse canadienne & Brésil"],
  ];
  mosaic.forEach(([k, v], i) => {
    sl.addShape(pres.shapes.RECTANGLE, { x: 5.2, y: 1.5 + i * 0.55, w: 4.55, h: 0.52, fill: { color: i % 2 === 0 ? C.white : "FDECEA" }, line: { color: C.border, pt: 0.5 } });
    sl.addText(k, { x: 5.27, y: 1.52 + i * 0.55, w: 1.4, h: 0.47, fontSize: 9.5, bold: true, color: C.red, margin: 0 });
    sl.addText(v, { x: 6.7, y: 1.52 + i * 0.55, w: 2.95, h: 0.47, fontSize: 9, color: C.dark, margin: 0 });
  });
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 10 — STRATÉGIE MARKETING (SCP)
// ═══════════════════════════════════════════════════════════════════════════
{
  let sl = pres.addSlide();
  sl.background = { color: "F7FAFD" };
  addHeader(sl, "5 — Stratégie Marketing : Segmentation – Ciblage – Positionnement", "Partie 1 : Marketing Stratégique");

  // Segmentation
  sl.addShape(pres.shapes.RECTANGLE, { x: 0.25, y: 1.15, w: 3.0, h: 0.32, fill: { color: C.primary }, line: { color: C.primary } });
  sl.addText("Segmentation", { x: 0.3, y: 1.15, w: 2.9, h: 0.32, fontSize: 12, bold: true, color: C.white, valign: "middle", margin: 0 });

  const segs = [
    { title: "Géographique", pts: ["Afrique sub-saharienne (priorité)", "Asie du Sud (Inde, Pakistan)", "Amérique Latine (Brésil)", "Europe & Proche-Orient"] },
    { title: "Type client", pts: ["États / Importateurs publics", "Agro-industriels privés", "Coopératives agricoles", "Traders spécialisés"] },
    { title: "Produit", pts: ["Roche phosphatée brute", "Acide phosphorique", "Engrais DAP/MAP/TSP", "Engrais spéciaux NPK"] },
  ];
  segs.forEach((s, i) => {
    addCard(sl, 0.25, 1.52 + i * 1.28, 3.0, 1.2, s.title, s.pts, { stripe: C.primary });
  });

  // Ciblage
  sl.addShape(pres.shapes.RECTANGLE, { x: 3.55, y: 1.15, w: 3.0, h: 0.32, fill: { color: C.accent }, line: { color: C.accent } });
  sl.addText("Ciblage", { x: 3.6, y: 1.15, w: 2.9, h: 0.32, fontSize: 12, bold: true, color: C.white, valign: "middle", margin: 0 });

  const cibles = [
    { title: "Cible principale", pts: ["Inde, Brésil, Afrique (gvts)", "Engrais DAP/MAP en vrac", "Approvisionnement stratégique"] },
    { title: "Cible secondaire", pts: ["Coopératives Afrique (OCP Africa)", "Petits agriculteurs subsahariens", "Engrais conditionnés localement"] },
    { title: "Stratégie de ciblage", pts: ["Multi-segments différenciée", "Offre personnalisée par zone", "Partenariats public-privé (PPP)"] },
  ];
  cibles.forEach((s, i) => {
    addCard(sl, 3.55, 1.52 + i * 1.28, 3.0, 1.2, s.title, s.pts, { stripe: C.accent });
  });

  // Positionnement
  sl.addShape(pres.shapes.RECTANGLE, { x: 6.8, y: 1.15, w: 3.0, h: 0.32, fill: { color: C.teal }, line: { color: C.teal } });
  sl.addText("Positionnement", { x: 6.85, y: 1.15, w: 2.9, h: 0.32, fontSize: 12, bold: true, color: C.white, valign: "middle", margin: 0 });

  sl.addShape(pres.shapes.RECTANGLE, { x: 6.8, y: 1.52, w: 3.0, h: 3.8, fill: { color: C.white }, line: { color: C.border, pt: 1 }, shadow: makeShadow() });
  sl.addShape(pres.shapes.RECTANGLE, { x: 6.8, y: 1.52, w: 0.07, h: 3.8, fill: { color: C.teal }, line: { color: C.teal } });

  sl.addText("« Leader mondial de confiance en nutrition minérale des sols, combinant réserves géologiques exceptionnelles, innovation agronomique et engagement pour la sécurité alimentaire mondiale »", {
    x: 6.95, y: 1.6, w: 2.75, h: 1.5, fontSize: 10, italic: true, color: C.primary, margin: 0
  });

  const pos = [
    ["Axe qualité", "Produits certifiés ISO, conformité REACH"],
    ["Axe prix", "Compétitif sur le marché mondial"],
    ["Axe service", "Conseil agronomique, logistique intégrée"],
    ["Axe RSE", "Durabilité, réhabilitation minière"],
  ];
  pos.forEach(([k, v], i) => {
    sl.addText(`▸ ${k} :`, { x: 6.95, y: 3.18 + i * 0.54, w: 1.1, h: 0.5, fontSize: 9.5, bold: true, color: C.teal, margin: 0 });
    sl.addText(v, { x: 8.0, y: 3.18 + i * 0.54, w: 1.65, h: 0.5, fontSize: 9, color: C.dark, margin: 0 });
  });
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 11 — SECTION DIVIDER PARTIE 2
// ═══════════════════════════════════════════════════════════════════════════
{
  let sl = pres.addSlide();
  sl.background = { color: C.teal };
  sl.addShape(pres.shapes.RECTANGLE, { x: 0, y: 2.5, w: 10, h: 0.08, fill: { color: C.white }, line: { color: C.white } });
  sl.addText("PARTIE 2", { x: 1, y: 0.8, w: 8, h: 0.7, fontSize: 14, color: C.white, bold: true, charSpacing: 6, align: "center" });
  sl.addText("Marketing Opérationnel", { x: 1, y: 1.5, w: 8, h: 1.0, fontSize: 38, bold: true, color: C.white, align: "center" });
  sl.addText("Produit  •  Prix  •  Communication  •  Distribution", { x: 1, y: 2.6, w: 8, h: 0.5, fontSize: 14, color: "A8E8DA", align: "center", italic: true });

  const pts = ["Politique de Produit (gamme, cycle de vie, packaging, marque)", "Politique de Prix (méthode, qualité-prix, sensibilité)", "Politique de Communication (médias, hors-médias)", "Politique de Distribution (canaux, méthodes de vente, merchandising)"];
  const bItems = pts.map((p, i) => ({ text: p, options: { bullet: true, breakLine: i < pts.length - 1, fontSize: 12, color: "A8E8DA" } }));
  sl.addText(bItems, { x: 2, y: 3.3, w: 6, h: 2, valign: "top" });
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 12 — POLITIQUE PRODUIT
// ═══════════════════════════════════════════════════════════════════════════
{
  let sl = pres.addSlide();
  sl.background = { color: "F7FAFD" };
  addHeader(sl, "1 — Politique de Produit (Engrais DAP/MAP – OCP Group)", "Partie 2 : Marketing Opérationnel");

  addCard(sl, 0.25, 1.2, 4.7, 1.55, "Gamme & Nomenclature", [
    "Roche phosphatée (60+ Mt/an extraites)",
    "Acide phosphorique (H₃PO₄ – 54% P₂O₅)",
    "DAP (Diammonium Phosphate – 18-46-0)",
    "MAP (Monoammonium Phosphate – 12-61-0)",
    "TSP (Triple Super Phosphate – 0-46-0)",
    "Engrais NPK sur-mesure (OCP Agri)",
  ], { stripe: C.teal });

  addCard(sl, 0.25, 2.88, 4.7, 1.55, "Qualité, Normes & Labellisation", [
    "Certification ISO 9001 (Management qualité)",
    "ISO 14001 (Management environnemental)",
    "Conformité REACH (règlement européen)",
    "Label OCP Agri pour engrais sur-mesure africain",
    "Accréditations IFDC et FAO",
  ], { stripe: C.teal });

  addCard(sl, 5.25, 1.2, 4.5, 1.55, "Cycle de Vie du Produit", [
    "DAP/MAP : Phase de maturité (marché mondial établi)",
    "Engrais NPK OCP Agri : Phase de croissance (Africa)",
    "Engrais liquides : Phase de lancement (R&D active)",
    "Roche brute : Phase de maturité / légère décroissance",
    "Stratégie : innovation pour renouveler le cycle",
  ], { stripe: C.primary });

  addCard(sl, 5.25, 2.88, 4.5, 1.55, "Packaging, Marque & Perspectives", [
    "Vrac maritime (Panamax, Handymax) – B2B",
    "Big bags 500–1000 kg pour distributeurs Afrique",
    "Sacs 50 kg brandés OCP Agri (retail Afrique)",
    "Marque OCP forte – logo vert & bleu reconnu",
    "Perspectives : engrais intelligents, biostimulants, nano-engrais",
  ], { stripe: C.primary });

  // Cycle de vie mini chart data – indicative
  sl.addChart(pres.charts.LINE, [
    { name: "DAP/MAP", labels: ["Lancement", "Croissance", "Maturité", "Déclin"], values: [20, 65, 90, 80] },
    { name: "OCP Agri NPK", labels: ["Lancement", "Croissance", "Maturité", "Déclin"], values: [10, 55, 0, 0] },
  ], {
    x: 0.25, y: 4.5, w: 9.5, h: 1.0,
    chartColors: [C.teal, C.accent],
    lineSize: 2,
    showLegend: true,
    legendPos: "r",
    catAxisLabelColor: C.muted,
    valAxisLabelColor: C.muted,
    valGridLine: { color: "E2E8F0", size: 0.5 },
    catGridLine: { style: "none" },
    chartArea: { fill: { color: C.white }, roundedCorners: true },
    showTitle: true,
    title: "Cycle de Vie indicatif des produits OCP",
    titleFontSize: 10,
  });
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 13 — POLITIQUE PRIX
// ═══════════════════════════════════════════════════════════════════════════
{
  let sl = pres.addSlide();
  sl.background = { color: "F7FAFD" };
  addHeader(sl, "2 — Politique de Prix", "Partie 2 : Marketing Opérationnel");

  addCard(sl, 0.25, 1.15, 3.0, 2.2, "Objectifs de la politique de prix", [
    "Maximiser les recettes d'exportation",
    "Rester compétitif face à Mosaic et Ma'aden",
    "Financer les investissements R&D et mine",
    "Soutenir l'accès aux engrais en Afrique (subventions)",
    "Protéger les marges en période de volatilité",
  ], { stripe: C.accent });

  addCard(sl, 3.45, 1.15, 3.0, 2.2, "Méthode de fixation des prix", [
    "Méthode coût + marge (prix de revient + 25-35%)",
    "Alignement sur le prix spot CFR Inde (référence marché)",
    "Contrats long-terme (prix fixe annuel / semestriel)",
    "Prix différenciés selon zone et volume",
    "Remises volume pour grands comptes (≥ 50 000 t)",
  ], { stripe: C.accent });

  addCard(sl, 6.65, 1.15, 3.1, 2.2, "Contraintes de fixation des prix", [
    "Volatilité des intrants (soufre, ammoniac, énergie)",
    "Cours mondiaux très cycliques (280–950 $/t sur 10 ans)",
    "Pression des gouvernements importateurs sur le prix",
    "Concurrence en Asie & Amérique Latine (Mosaic, ICL)",
    "Taux de change USD/MAD (exposition forex)",
  ], { stripe: C.red });

  addCard(sl, 0.25, 3.5, 4.7, 1.95, "Rapport Qualité-Prix & Sensibilité-prix", [
    "Positionnement qualité-prix optimal : OCP offre une qualité certifiée à prix compétitif",
    "Sensibilité-prix forte chez les agriculteurs africains → engrais subventionnés via OCP Africa",
    "Clients institutionnels (Inde, Brésil) : sensibilité modérée si qualité garantie",
    "Marge brute moyenne : 30–45% selon les périodes de marché",
  ], { stripe: C.primary });

  addCard(sl, 5.2, 3.5, 4.55, 1.95, "Perspectives d'évolution de la politique de prix", [
    "Développer des contrats d'indexation dynamique (prix flottant sur index CRU)",
    "Augmenter la part des engrais formulés (valeur ajoutée > roche brute)",
    "Créer des instruments de couverture (hedging) des intrants",
    "Maintenir un mécanisme de prix préférentiel pour les pays africains partenaires",
  ], { stripe: C.teal });
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 14 — POLITIQUE COMMUNICATION
// ═══════════════════════════════════════════════════════════════════════════
{
  let sl = pres.addSlide();
  sl.background = { color: "F7FAFD" };
  addHeader(sl, "3 — Politique de Communication", "Partie 2 : Marketing Opérationnel");

  // Objectifs
  sl.addShape(pres.shapes.RECTANGLE, { x: 0.25, y: 1.15, w: 9.5, h: 0.3, fill: { color: C.primary }, line: { color: C.primary } });
  sl.addText("Objectifs : Renforcer la notoriété mondiale d'OCP, valoriser l'innovation & la RSE, fidéliser les clients B2B et conquérir l'Afrique", {
    x: 0.3, y: 1.15, w: 9.3, h: 0.3, fontSize: 9.5, color: C.white, valign: "middle", margin: 0
  });

  const medias = [
    { title: "Communication Institutionnelle", color: C.primary, pts: ["Rapports annuels & publications OCP Group", "Site web multilingue ocpgroup.ma", "Conférences de presse et communiqués"], icon: "▣" },
    { title: "Salons Professionnels", color: C.teal, pts: ["Participation aux salons IFA, Fertilizers Europe", "Mawazine & Africa CEO Forum (Afrique)", "SIAM – Salon International Agro Maroc"], icon: "▣" },
    { title: "Relations Publiques (RP)", color: "6A1B9A", pts: ["Partenariats universités & centres agro", "Publications académiques OCP Policy Center", "Lobbying auprès des organisations FAO/UA"], icon: "▣" },
  ];

  const horsmedias = [
    { title: "Communication Digitale", color: C.accent, pts: ["LinkedIn, Twitter/X, YouTube corporate", "Webinaires agronomiques OCP Africa", "Plateforme e-commerce OCP Direct (B2B)"], icon: "▣" },
    { title: "Marketing Terrain (Africa)", color: "2E7D32", pts: ["Démos champs & journées portes ouvertes", "Kits de formation pour distributeurs locaux", "OCP Africa Soil Initiative (diagnostic gratuit)"], icon: "▣" },
    { title: "Mécénat & RSE", color: C.red, pts: ["Fondation OCP : éducation & agriculture", "Programme Mohammed VI Polytechnic Univ.", "Réhabilitation mines & développement local"], icon: "▣" },
  ];

  const all = [...medias, ...horsmedias];
  const positions2 = [
    [0.25, 1.55], [3.45, 1.55], [6.65, 1.55],
    [0.25, 3.45], [3.45, 3.45], [6.65, 3.45],
  ];
  const labels = ["MÉDIAS", "MÉDIAS", "MÉDIAS", "HORS-MÉDIAS", "HORS-MÉDIAS", "HORS-MÉDIAS"];

  all.forEach((item, i) => {
    const [x, y] = positions2[i];
    sl.addShape(pres.shapes.RECTANGLE, { x, y, w: 3.0, h: 1.8, fill: { color: C.white }, line: { color: C.border, pt: 1 }, shadow: makeShadow() });
    sl.addShape(pres.shapes.RECTANGLE, { x, y, w: 3.0, h: 0.3, fill: { color: item.color }, line: { color: item.color } });
    sl.addText(`${labels[i]}  |  ${item.title}`, { x: x + 0.07, y: y + 0.03, w: 2.85, h: 0.25, fontSize: 9, bold: true, color: C.white, margin: 0 });
    const bItems = item.pts.map((p, j) => ({ text: p, options: { bullet: true, breakLine: j < item.pts.length - 1, fontSize: 9, color: C.dark } }));
    sl.addText(bItems, { x: x + 0.1, y: y + 0.35, w: 2.8, h: 1.35, valign: "top", margin: 0 });
  });

  sl.addText("Perspectives : Renforcer le marketing digital, développer une application OCP Agri pour agriculteurs africains, créer des campagnes de sensibilisation à la fertilisation raisonnée.", {
    x: 0.25, y: 5.3, w: 9.5, h: 0.3, fontSize: 9, italic: true, color: C.muted
  });
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 15 — POLITIQUE DISTRIBUTION
// ═══════════════════════════════════════════════════════════════════════════
{
  let sl = pres.addSlide();
  sl.background = { color: "F7FAFD" };
  addHeader(sl, "4 — Politique de Distribution", "Partie 2 : Marketing Opérationnel");

  addCard(sl, 0.25, 1.15, 3.0, 1.85, "Objectifs de la politique de distribution", [
    "Assurer la disponibilité mondiale des produits OCP",
    "Réduire les délais de livraison (CIF/FOB < 30 jours)",
    "Développer la distribution de proximité en Afrique",
    "Optimiser la chaîne logistique intégrée",
    "Garantir la traçabilité des engrais (du mine au champ)",
  ], { stripe: C.teal });

  addCard(sl, 3.45, 1.15, 3.0, 1.85, "Méthodes de vente & Organisation commerciale", [
    "Vente directe B2B : contrats bilatéraux avec États",
    "Vente via traders et négociants internationaux",
    "OCP Direct : plateforme numérique B2B de commande",
    "OCP Africa : réseau de 30+ pays africains",
    "Force de vente dédiée par zone géographique",
  ], { stripe: C.teal });

  addCard(sl, 6.65, 1.15, 3.1, 1.85, "Circuits de Distribution", [
    "Circuit court : OCP → client final (gvts, coopératives)",
    "Circuit long : OCP → trader → distributeur → agriculteur",
    "Canal maritime : ports Jorf Lasfar & Casablanca (export)",
    "Canal terrestre : ONCF (réseau ferré mines → port)",
    "Entrepôts OCP en Inde, Brésil, Afrique de l'Ouest",
  ], { stripe: C.primary });

  addCard(sl, 0.25, 3.12, 4.7, 1.9, "Stratégies de distribution", [
    "Distribution intensive : roche brute & acide phosphorique → marchés de commodités mondiaux",
    "Distribution sélective : engrais DAP/MAP → distributeurs agréés par pays",
    "Distribution exclusive : OCP Agri NPK → partenaires OCP Africa certifiés (Afrique sub-saharienne)",
    "Stratégie push : logistique agressive auprès des distributeurs",
    "Stratégie pull : campagnes agriculteurs pour créer la demande aval",
  ], { stripe: C.primary });

  addCard(sl, 5.2, 3.12, 4.55, 1.9, "Merchandising & Perspectives", [
    "Merchandising : packaging brandé OCP Agri en sacs 50 kg (couleurs verte & bleue visibles en champ)",
    "PLV (Point de Vente) : présentoirs dans coopératives africaines, kakémonos, kakémonos d'usage",
    "Perspectives : logistique last-mile (dernier km) en Afrique via partenariats locaux",
    "Digitalisation : suivi de commande en temps réel, e-contracting, livraison trackée",
  ], { stripe: C.accent });
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 16 — ÉVALUATION CONCURRENTIELLE STRATÉGIE
// ═══════════════════════════════════════════════════════════════════════════
{
  let sl = pres.addSlide();
  sl.background = { color: "F7FAFD" };
  addHeader(sl, "5 — Évaluation Concurrentielle : Marketing Stratégique (OCP vs Mosaic)", "Évaluation & Recommandations");

  // Radar chart data
  sl.addChart(pres.charts.RADAR, [
    { name: "OCP Group", labels: ["Réserves mondiales", "Segmentation", "Ciblage Afrique", "Positionnement RSE", "Innovation produit", "Veille concurrentielle"], values: [95, 80, 90, 85, 70, 65] },
    { name: "Mosaic Co.", labels: ["Réserves mondiales", "Segmentation", "Ciblage Afrique", "Positionnement RSE", "Innovation produit", "Veille concurrentielle"], values: [45, 85, 30, 55, 80, 90] },
  ], {
    x: 0.25, y: 1.15, w: 4.5, h: 4.1,
    chartColors: [C.primary, C.red],
    showLegend: true,
    legendPos: "b",
    chartArea: { fill: { color: C.white }, roundedCorners: true },
    showTitle: true,
    title: "Comparaison stratégie marketing (score /100)",
    titleFontSize: 10,
  });

  // Analysis cards
  sl.addShape(pres.shapes.RECTANGLE, { x: 5.0, y: 1.15, w: 4.75, h: 0.3, fill: { color: "2E7D32" }, line: { color: "2E7D32" } });
  sl.addText("✓ Avantages concurrentiels OCP", { x: 5.05, y: 1.15, w: 4.6, h: 0.3, fontSize: 10.5, bold: true, color: C.white, valign: "middle", margin: 0 });
  addCard(sl, 5.0, 1.48, 4.75, 1.5, null, [
    "1er réserves mondiales de phosphate (≈ 70% des réserves mondiales)",
    "Leadership africain unique : OCP Africa dans 30+ pays",
    "Soutien étatique (stabilité financière, investissements massifs)",
    "Positionnement RSE & sécurité alimentaire différenciant",
  ], { stripe: "2E7D32", bg: "F1FBF3" });

  sl.addShape(pres.shapes.RECTANGLE, { x: 5.0, y: 3.1, w: 4.75, h: 0.3, fill: { color: C.red }, line: { color: C.red } });
  sl.addText("✗ Points de faiblesse vs Mosaic", { x: 5.05, y: 3.1, w: 4.6, h: 0.3, fontSize: 10.5, bold: true, color: C.white, valign: "middle", margin: 0 });
  addCard(sl, 5.0, 3.43, 4.75, 1.3, null, [
    "CA encore inférieur à Mosaic (9,7 vs 19,6 Mds USD)",
    "Moindre présence en Amérique du Nord et Asie-Pacifique",
    "Capacité de veille concurrentielle à renforcer",
  ], { stripe: C.red, bg: "FFF5F5" });

  sl.addShape(pres.shapes.RECTANGLE, { x: 5.0, y: 4.85, w: 4.75, h: 0.3, fill: { color: C.accent }, line: { color: C.accent } });
  sl.addText("→ Recommandations Stratégiques", { x: 5.05, y: 4.85, w: 4.6, h: 0.3, fontSize: 10.5, bold: true, color: C.white, valign: "middle", margin: 0 });
  addCard(sl, 5.0, 5.18, 4.75, 0.3, null, [
    "Accélérer la diversification produit (NPK, biostimulants)",
  ], { stripe: C.accent, bg: "FFFBF0" });
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 17 — ÉVALUATION CONCURRENTIELLE OPÉRATIONNEL
// ═══════════════════════════════════════════════════════════════════════════
{
  let sl = pres.addSlide();
  sl.background = { color: "F7FAFD" };
  addHeader(sl, "6 — Évaluation Concurrentielle : Marketing Opérationnel (OCP vs Mosaic)", "Évaluation & Recommandations");

  // Bar chart comparison
  sl.addChart(pres.charts.BAR, [
    { name: "OCP Group", labels: ["Politique Produit", "Politique Prix", "Communication", "Distribution"], values: [78, 75, 70, 82] },
    { name: "Mosaic Co.", labels: ["Politique Produit", "Politique Prix", "Communication", "Distribution"], values: [88, 80, 85, 72] },
  ], {
    x: 0.25, y: 1.15, w: 4.5, h: 4.0,
    barDir: "col",
    barGrouping: "clustered",
    chartColors: [C.primary, C.red],
    showLegend: true,
    legendPos: "b",
    showValue: true,
    dataLabelColor: "1E293B",
    dataLabelPosition: "outEnd",
    chartArea: { fill: { color: C.white }, roundedCorners: true },
    valGridLine: { color: "E2E8F0", size: 0.5 },
    catGridLine: { style: "none" },
    catAxisLabelColor: C.muted,
    valAxisLabelColor: C.muted,
    showTitle: true,
    title: "Benchmark Mix Marketing 4P (score /100)",
    titleFontSize: 10,
  });

  // Recommendations
  const recs = [
    { title: "Produit", color: C.primary, pts: ["Accélérer la R&D en engrais intelligents (libération lente, NutriSmart)", "Élargir la gamme NPK OCP Agri pour l'Afrique de l'Est"] },
    { title: "Prix", color: C.accent, pts: ["Mettre en place un système d'indexation dynamique lié aux indices CRU", "Développer des facilités de paiement pour les petits agriculteurs africains"] },
    { title: "Communication", color: "6A1B9A", pts: ["Investir massivement dans le digital (LinkedIn Ads, webinaires, SEO)", "Renforcer la présence dans les médias agricoles spécialisés (Agriafrique, etc.)"] },
    { title: "Distribution", color: C.teal, pts: ["Développer des hubs logistiques en Afrique sub-saharienne (Ghana, Éthiopie)", "Digitaliser la chaîne de distribution avec tracking temps réel"] },
  ];

  recs.forEach((r, i) => {
    addCard(sl, 5.0, 1.15 + i * 1.12, 4.75, 1.05, `Recommandation — ${r.title}`, r.pts, { stripe: r.color });
  });
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 18 — CONCLUSION
// ═══════════════════════════════════════════════════════════════════════════
{
  let sl = pres.addSlide();
  sl.background = { color: C.primary };

  sl.addShape(pres.shapes.RECTANGLE, { x: 0, y: 4.0, w: 10, h: 1.625, fill: { color: C.accent }, line: { color: C.accent } });

  sl.addText("CONCLUSION", { x: 0.5, y: 0.35, w: 9, h: 0.45, fontSize: 13, color: C.accent, bold: true, charSpacing: 5, align: "center" });
  sl.addText("OCP Group — Un Champion Mondial au Service de la Sécurité Alimentaire", {
    x: 0.5, y: 0.8, w: 9, h: 0.8, fontSize: 20, bold: true, color: C.white, align: "center"
  });

  const pts = [
    "OCP occupe une position stratégique unique : 1er réserves mondiales, intégration verticale complète, ambition africaine forte",
    "Sa stratégie marketing différenciée (SCP) lui permet de servir aussi bien les marchés de commodités que les marchés africains de proximité",
    "Le mix 4P est cohérent : produits certifiés, prix compétitifs, communication B2B soutenue, distribution intégrée mine-port-client",
    "Face à Mosaic, OCP doit renforcer son marketing digital, sa R&D produits à valeur ajoutée et sa logistique africaine last-mile",
    "La trajectoire 2030 d'OCP (12 Mt d'engrais, neutralité carbone, OCP Africa 50 pays) en fait un acteur incontournable du marché mondial",
  ];

  const bItems = pts.map((p, i) => ({ text: p, options: { bullet: true, breakLine: i < pts.length - 1, fontSize: 11, color: "D4E9F7" } }));
  sl.addText(bItems, { x: 0.5, y: 1.65, w: 9, h: 2.2, valign: "top" });

  sl.addText([
    { text: "ENSA Fès  |  INDUS 2 (S4)  |  Module : Marketing & GRH  |  ", options: { fontSize: 9.5, color: C.primary } },
    { text: "Rendu : 10 mai 2026", options: { fontSize: 9.5, bold: true, color: C.primary } },
  ], { x: 0.5, y: 4.1, w: 9, h: 1.3, valign: "middle", margin: 0, align: "center" });
}

// ═══════════════════════════════════════════════════════════════════════════
// WRITE FILE
// ═══════════════════════════════════════════════════════════════════════════
pres.writeFile({ fileName: "/mnt/user-data/outputs/OCP_Marketing_INDUS2_S4.pptx" })
  .then(() => console.log("✅ Presentation written successfully!"))
  .catch(err => { console.error("❌ Error:", err); process.exit(1); });