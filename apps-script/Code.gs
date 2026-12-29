/**
 * Aerosoin – programme du Google Sheets (base de données de la boutique).
 * Installation : menu « Aerosoin » > « Installer / réinstaller », puis Déployer > Application Web.
 * Le code admin est gardé dans les propriétés du script, jamais dans ce fichier.
 */

const SITE = "https://giscardgb-oss.github.io/aerosoin/";
const P_COLS = ["ID", "Nom", "Prix", "Coût d'achat", "Actif", "Étiquette", "Points forts", "Note", "Photos", "Ordre", "Catégorie"];
const O_COLS = ["Numéro", "Date", "Statut", "Produit ID", "Produit", "Quantité", "Prix unitaire", "Total", "Coût unitaire",
  "Nom", "Téléphone", "Pays", "Ville", "Quartier", "Paiement", "Source", "Note"];
const STATUTS = ["Nouvelle", "Confirmée", "Livrée", "Annulée", "Injoignable"];
const R_COLS = ["ID", "Date", "Produit ID", "Nom", "Téléphone", "Note", "Commentaire", "Statut", "Achat vérifié"];
const R_STATUTS = ["En attente", "Publié", "Refusé"];
const V_COLS = ["Date", "Visiteur", "Page", "Produit ID", "Source", "Appareil"];
const V_PAGES = ["accueil", "produit", "categorie", "recherche", "panier", "merci"];
const C_COLS = ["ID", "Créé le", "Mis à jour", "Nom", "Téléphone", "Pays", "Ville", "Quartier", "Articles", "Total", "Statut", "Produits"];
const C_STATUTS = ["Abandonné", "Relancé", "Commandé", "Ignoré"];
// Le Bon Gadget (affiliation Amazon)
const A_COLS = ["ID", "Nom", "Catégorie", "Lien Amazon", "Photos", "Accroche", "Points forts", "Mon avis", "Pour qui", "Étiquette", "Visible", "Ordre", "Créé le"];
const K_COLS = ["Date", "Produit ID", "Source", "Visiteur", "Appareil"];
const BG_PAGES = ["accueil", "produit", "categorie", "recherche"];

// ---------- menu et installation ----------
function onOpen() {
  SpreadsheetApp.getUi().createMenu("Aerosoin")
    .addItem("Installer / réinstaller", "installer")
    .addItem("Changer le code admin", "changerCode")
    .addItem("Activer l'ajout automatique", "activerAjoutAutomatique")
    .addToUi();
}

function installer() {
  const ss = SpreadsheetApp.getActive();
  const p = ensureSheet_(ss, "Produits", P_COLS);
  ensureSheet_(ss, "Commandes", O_COLS);
  ensureSheet_(ss, "Avis", R_COLS);
  ensureSheet_(ss, "Visites", V_COLS);
  ensureSheet_(ss, "Paniers", C_COLS);
  const c = ss.getSheetByName("Commandes");
  c.getRange(2, 3, c.getMaxRows() - 1, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(STATUTS, true).build());
  if (p.getLastRow() < 2) seedProducts_(p);
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty("EMAIL")) props.setProperty("EMAIL", Session.getEffectiveUser().getEmail());
  if (!props.getProperty("ADMIN_CODE")) changerCode();
  SpreadsheetApp.getUi().alert("Installation terminée. Dernière étape : Déployer > Nouveau déploiement > Application Web.");
}

function changerCode() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt("Code admin", "Choisissez un code secret (au moins 6 caractères) pour entrer dans l'espace admin :", ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const code = r.getResponseText().trim();
  if (code.length < 6) { ui.alert("Code trop court, recommencez."); return; }
  PropertiesService.getScriptProperties().setProperty("ADMIN_CODE", code);
  ui.alert("Code admin enregistré.");
}

function ensureSheet_(ss, name, cols) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight("bold").setBackground("#0f2147").setFontColor("#ffffff");
  sh.setFrozenRows(1);
  return sh;
}

function seedProducts_(sh) {
  const img = n => SITE + "produits/" + n;
  const rows = [
    ["mini-climatiseur", "Mini climatiseur & humidificateur portable USB", 7500, 3000, true, "Spécial chaleur",
      "Air frais + brume fraîche devant vous\nGlaçons et eau dans le réservoir, et c'est prêt\nBranché en USB : prise, ordinateur ou power bank\nPlusieurs vitesses, poignée de transport",
      "Il rafraîchit l'air devant vous : ce n'est pas un climatiseur de pièce.",
      [1, 2, 3].map(i => img("mini-climatiseur-" + i + ".jpg")).join("\n"), 1, "Électroménager"],
    ["ampoule-led-rgb", "Ampoule LED couleurs avec télécommande – 9 W", 5000, 900, true, "Nouveau",
      "Changez la couleur de la pièce en un clic\nTélécommande incluse : couleurs, blanc, luminosité\nSe visse comme une ampoule normale (culot E27)\nBasse consommation : 9 W",
      "", [1, 2, 3, 4].map(i => img("ampoule-led-rgb-" + i + ".jpg")).join("\n"), 2, "Maison"],
    ["bain-de-pieds", "Bain de pieds massant pliable", "", "", true, "Idée cadeau",
      "Bulles et rouleaux de massage\nSe plie à plat pour le rangement\nUn moment de détente après la journée",
      "", [1, 2, 3].map(i => img("bain-de-pieds-" + i + ".jpg")).join("\n"), 3, "Bien-être"],
    ["mini-humidificateur", "Mini humidificateur USB avec veilleuse", "", "", true, "Spécial harmattan",
      "Brume fine contre l'air sec\nVeilleuse douce pour la nuit\nBranché en USB, tient dans la main",
      "Utilisez de l'eau propre uniquement.", [1, 2, 3].map(i => img("mini-humidificateur-" + i + ".jpg")).join("\n"), 4, "Maison"],
  ];
  sh.getRange(2, 1, rows.length, P_COLS.length).setValues(rows);
}

// ---------- mise à niveau automatique ----------
function upgrade_() {
  if (!sheet_("Avis") && sheet_("Produits")) ensureSheet_(SpreadsheetApp.getActive(), "Avis", R_COLS);
  if (!sheet_("Visites") && sheet_("Produits")) ensureSheet_(SpreadsheetApp.getActive(), "Visites", V_COLS);
  if (!sheet_("Paniers") && sheet_("Produits")) ensureSheet_(SpreadsheetApp.getActive(), "Paniers", C_COLS);
  if (!sheet_("Affiliation") && sheet_("Produits")) ensureSheet_(SpreadsheetApp.getActive(), "Affiliation", A_COLS);
  if (!sheet_("Clics Amazon") && sheet_("Produits")) ensureSheet_(SpreadsheetApp.getActive(), "Clics Amazon", K_COLS);
  if (!sheet_("Visites Bon Gadget") && sheet_("Produits")) ensureSheet_(SpreadsheetApp.getActive(), "Visites Bon Gadget", V_COLS);
  const sh = sheet_("Produits");
  if (!sh || sh.getLastColumn() >= P_COLS.length) return;
  sh.getRange(1, 1, 1, P_COLS.length).setValues([P_COLS]).setFontWeight("bold").setBackground("#0f2147").setFontColor("#ffffff");
  const cats = { "mini-climatiseur": "Électroménager", "ampoule-led-rgb": "Maison", "bain-de-pieds": "Bien-être", "mini-humidificateur": "Maison" };
  rows_(sh).forEach(r => { const c = cats[String(r["ID"])]; if (c) sh.getRange(r._row, P_COLS.indexOf("Catégorie") + 1).setValue(c); });
}

// ---------- utilitaires ----------
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function sheet_(n) { return SpreadsheetApp.getActive().getSheetByName(n); }
function rows_(sh) {
  const v = sh.getDataRange().getValues(), h = v.shift();
  return v.map((r, i) => { const o = { _row: i + 2 }; h.forEach((k, j) => o[k] = r[j]); return o; });
}
function lines_(s) { return String(s || "").split("\n").map(x => x.trim()).filter(Boolean); }
function num_(x) { const n = Number(String(x).replace(/[^\d.-]/g, "")); return isFinite(n) && String(x).trim() !== "" ? n : null; }
function product_(r, admin) {
  const p = { id: String(r["ID"]), name: String(r["Nom"]), price: num_(r["Prix"]), active: r["Actif"] === true || r["Actif"] === "TRUE" || r["Actif"] === "Oui",
    tag: String(r["Étiquette"] || ""), points: lines_(r["Points forts"]), note: String(r["Note"] || ""), images: lines_(r["Photos"]), order: num_(r["Ordre"]) || 999, category: String(r["Catégorie"] || "") };
  if (admin) p.cost = num_(r["Coût d'achat"]);
  return p;
}
function total_(price, q) { return price * q - (q >= 2 ? 500 : 0); }
function fcfa_(n) { return String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, " ") + " FCFA"; }
function esc_(s) { return String(s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]); }
function slug_(s) { return String(s).toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[^a-z0-9]+/g, "-").replace(/^-|-$/g, "").slice(0, 60) || "produit"; }

// ---------- ajout automatique des produits publiés sur GitHub ----------
// Le fichier nouveaux-produits.json du site contient { produits: [{ id, rev, name, price, ... }] }.
// Chaque « rev » n'est lue qu'une fois : une modification ou une suppression faite dans l'admin n'est donc jamais écrasée.
const SYNC_URL = SITE + "nouveaux-produits.json";

// À exécuter une fois à la main : Google demande alors l'autorisation de lire le fichier du site.
function activerAjoutAutomatique() {
  UrlFetchApp.fetch(SYNC_URL + "?t=" + Date.now());
  const n = syncProducts_();
  console.log("Ajout automatique activé. Produits ajoutés ou mis à jour : " + n);
}

function autoSync_() {
  const cache = CacheService.getScriptCache();
  if (cache.get("sync")) return;
  cache.put("sync", "1", 60);
  syncProducts_();
}

function syncProducts_() {
  const res = UrlFetchApp.fetch(SYNC_URL + "?t=" + Date.now(), { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) return 0;
  const list = JSON.parse(res.getContentText()).produits;
  if (!Array.isArray(list) || !list.length) return 0;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(3000)) return 0;
  let n = 0;
  try {
    const props = PropertiesService.getScriptProperties(), done = JSON.parse(props.getProperty("SYNC_REVS") || "{}");
    for (const x of list.slice(0, 500)) {
      const id = String(x && x.id || ""), rev = Number(x && x.rev);
      if (!/^[a-z0-9-]{2,60}$/.test(id) || !(rev > 0) || done[id] >= rev) continue;
      if (x.price !== undefined && x.price !== null && !(Number(x.price) > 0)) continue;
      const row = rows_(sheet_("Produits")).find(r => String(r["ID"]) === id);
      if (!row && done[id]) { done[id] = rev; continue; }   // supprimé dans l'admin : on ne le remet pas
      const base = row ? product_(row, true) : { active: true, cost: null, price: null };
      const p = Object.assign({}, base);
      ["name", "price", "tag", "points", "note", "images", "order", "category"].forEach(k => { if (x[k] !== undefined) p[k] = x[k]; });
      p.id = id;
      if (!saveProduct_(p).ok) continue;
      done[id] = rev; n++;
    }
    props.setProperty("SYNC_REVS", JSON.stringify(done));
  } finally { lock.releaseLock(); }
  return n;
}

// ---------- points d'entrée ----------
function doGet(e) {
  upgrade_();
  const action = (e && e.parameter && e.parameter.action) || "products";
  if (action === "products") {
    try { autoSync_(); } catch (err) { console.error("ajout automatique", err); }   // jamais bloquant pour la boutique
    const rev = publicReviews_();
    const list = rows_(sheet_("Produits")).map(r => product_(r, false)).filter(p => p.active && p.id && p.name)
      .sort((a, b) => a.order - b.order)
      .map(p => { const rs = rev[p.id] || []; p.reviews = rs.slice(0, 30); p.rating = rs.length ? Math.round(rs.reduce((n, x) => n + x.rating, 0) / rs.length * 10) / 10 : 0; p.reviewCount = rs.length; return p; });
    return json_({ ok: true, version: 7, products: list });
  }
  if (action === "aff") return json_({ ok: true, version: 7, products: affProducts_(false) });
  return json_({ ok: false, error: "Action inconnue" });
}

function doPost(e) {
  upgrade_();
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: "Requête illisible" }); }
  try {
    if (d.action === "order") return json_(order_(d));
    if (d.action === "review") return json_(review_(d));
    if (d.action === "visit") return json_(visit_(d));
    if (d.action === "cart") return json_(cart_(d));
    if (d.action === "affClick") return json_(affClick_(d));
    if (d.action === "affVisit") return json_(affVisit_(d));
    const code = PropertiesService.getScriptProperties().getProperty("ADMIN_CODE");
    if (!code || d.code !== code) return json_({ ok: false, error: "Code admin incorrect", auth: false });
    switch (d.action) {
      case "login": return json_({ ok: true });
      case "data": return json_({ ok: true, products: rows_(sheet_("Produits")).map(r => product_(r, true)), orders: orders_(), reviews: allReviews_(), visits: visits_(), carts: carts_() });
      case "setReview": return json_(setReview_(d.id, d.status));
      case "deleteReview": return json_(deleteReview_(d.id));
      case "setStatus": return json_(setStatus_(d.number, d.status));
      case "deleteOrder": return json_(deleteOrder_(d.number));
      case "setCart": return json_(setCart_(d.id, d.status));
      case "saveProduct": return json_(saveProduct_(d.product));
      case "deleteProduct": return json_(deleteProduct_(d.id));
      case "upload": return json_(upload_(d));
      case "importOrders": return json_(importOrders_(d.orders));
      case "affData": return json_({ ok: true, version: 7, products: affProducts_(true), clicks: affLog_("Clics Amazon", K_COLS.length), visits: affLog_("Visites Bon Gadget", V_COLS.length) });
      case "affSave": return json_(affSave_(d.product));
      case "affDelete": return json_(affDelete_(d.id));
    }
    return json_({ ok: false, error: "Action inconnue" });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

// ---------- e-mail de commande ----------
function orderText_(o) {
  return "Nouvelle commande " + o.number + "\n\n" + o.lines.map(l => "- " + l.name + " x" + l.q + " : " + fcfa_(l.total)).join("\n") +
    "\nTotal : " + fcfa_(o.total) + "\n\nClient : " + o.name + "\nTéléphone : " + o.phone + "\nAdresse : " + o.city + (o.country && o.country !== "Bénin" ? ", " + o.country : "") +
    " – " + o.district + "\nPaiement : " + o.payment + "\n\nAdmin : " + SITE + "admin.html";
}
function orderEmail_(o) {
  const navy = "#0f1b33", gold = "#f2b705", muted = "#6b7280", line = "#e5e7eb";
  const date = Utilities.formatDate(o.date, "Africa/Porto-Novo", "dd/MM/yyyy 'à' HH:mm");
  const first = o.name.split(" ")[0];
  const cod = !o.country || o.country === "Bénin";
  const waMsg = "Bonjour " + first + ", ici Aerosoin 👋\nNous avons bien reçu votre commande " + o.number + " :\n" +
    o.lines.map(l => "• " + l.name + " × " + l.q + " : " + fcfa_(l.total)).join("\n") +
    "\nTotal : " + fcfa_(o.total) +
    "\nLivraison : " + o.city + (o.district ? " – " + o.district : "") +
    (cod ? "\n💵 Paiement à la livraison : vous payez seulement quand vous recevez votre colis." : "\nPaiement : " + (o.payment || "à convenir ensemble")) +
    "\nQuand pouvons-nous vous livrer ?";
  const btn = (href, label, bg, fg) => "<a href='" + href + "' style='display:inline-block;background:" + bg + ";color:" + fg +
    ";text-decoration:none;font-weight:700;font-size:14px;padding:12px 18px;border-radius:8px;margin:4px 6px 4px 0'>" + label + "</a>";
  const row = (k, v) => "<tr><td style='padding:6px 0;color:" + muted + ";font-size:13px;width:110px;vertical-align:top'>" + k + "</td><td style='padding:6px 0;font-size:14px;color:#111827'>" + v + "</td></tr>";
  const abroad = o.country && o.country !== "Bénin";
  return "<div style='background:#f3f4f6;padding:24px 12px;font-family:Arial,Helvetica,sans-serif'>" +
    "<table role='presentation' width='100%' cellpadding='0' cellspacing='0' style='max-width:560px;margin:auto;background:#ffffff;border-radius:12px;overflow:hidden'>" +
    // en-tête
    "<tr><td style='background:" + navy + ";padding:20px 24px'><span style='color:#ffffff;font-size:22px;font-weight:900;letter-spacing:.5px'>AERO</span><span style='color:" + gold + ";font-size:22px;font-weight:900'>SOIN</span>" +
    "<div style='color:#cbd5e1;font-size:12px;margin-top:2px'>Nouvelle commande sur la boutique</div></td></tr>" +
    // résumé
    "<tr><td style='padding:24px 24px 8px'><div style='font-size:13px;color:" + muted + "'>Commande <b style='color:#111827'>" + esc_(o.number) + "</b> · " + date + "</div>" +
    "<div style='font-size:30px;font-weight:800;color:#111827;margin:8px 0 2px'>" + fcfa_(o.total) + "</div>" +
    "<div style='display:inline-block;background:" + (abroad ? "#fff7e6;color:#9a5b00" : "#e7f7ee;color:#0b7a43") + ";font-size:12px;font-weight:700;padding:4px 10px;border-radius:99px'>" +
    esc_(o.payment || "À la livraison") + "</div></td></tr>" +
    // articles
    "<tr><td style='padding:16px 24px 0'><div style='font-size:12px;font-weight:700;color:" + muted + ";text-transform:uppercase;letter-spacing:.6px;margin-bottom:6px'>Articles</div>" +
    "<table role='presentation' width='100%' cellpadding='0' cellspacing='0'>" +
    o.lines.map(l => "<tr><td style='padding:10px 0;border-bottom:1px solid " + line + ";font-size:14px;color:#111827'>" + esc_(l.name) +
      "<div style='font-size:12px;color:" + muted + "'>" + l.q + " × " + fcfa_(l.unit) + (l.q >= 2 ? " · remise 500 FCFA" : "") + "</div></td>" +
      "<td align='right' style='padding:10px 0;border-bottom:1px solid " + line + ";font-size:14px;font-weight:700;white-space:nowrap'>" + fcfa_(l.total) + "</td></tr>").join("") +
    "<tr><td style='padding:12px 0;font-size:15px;font-weight:700'>Total</td><td align='right' style='padding:12px 0;font-size:16px;font-weight:800;white-space:nowrap'>" + fcfa_(o.total) + "</td></tr></table></td></tr>" +
    // client et livraison
    "<tr><td style='padding:8px 24px 0'><table role='presentation' width='100%' cellpadding='0' cellspacing='0' style='background:#f9fafb;border-radius:10px'><tr><td style='padding:14px 16px'>" +
    "<div style='font-size:12px;font-weight:700;color:" + muted + ";text-transform:uppercase;letter-spacing:.6px;margin-bottom:4px'>Client et livraison</div>" +
    "<table role='presentation' width='100%' cellpadding='0' cellspacing='0'>" +
    row("Nom", "<b>" + esc_(o.name) + "</b>") + row("Téléphone", "<a href='tel:" + esc_(o.phone) + "' style='color:#2563eb;text-decoration:none'>" + esc_(o.phone) + "</a>") +
    row("Ville", esc_(o.city) + (abroad ? ", " + esc_(o.country) : "")) + row("Adresse", esc_(o.district || "–")) +
    "</table></td></tr></table></td></tr>" +
    // actions
    "<tr><td style='padding:18px 24px 6px'>" +
    btn("https://wa.me/" + o.phone.replace("+", "") + "?text=" + encodeURIComponent(waMsg).replace(/'/g, "%27"), "Confirmer sur WhatsApp", "#1faa59", "#ffffff") +
    btn("tel:" + o.phone, "Appeler le client", navy, "#ffffff") + btn(SITE + "admin.html", "Ouvrir l'admin", "#f3f4f6", "#111827") + "</td></tr>" +
    "<tr><td style='padding:14px 24px 22px;font-size:12px;color:" + muted + "'>Pensez à passer la commande en « Confirmée » puis « Livrée » dans l'admin pour suivre votre chiffre d'affaires.</td></tr>" +
    "</table><div style='text-align:center;font-size:11px;color:#9ca3af;margin-top:12px'>Aerosoin · Cotonou, Bénin · e-mail envoyé automatiquement par votre boutique</div></div>";
}

// ---------- commandes ----------
function order_(d) {
  const name = String(d.name || "").trim().slice(0, 100), phone = String(d.phone || "").trim().slice(0, 25);
  if (name.length < 2 || !/^\+\d{7,15}$/.test(phone)) return { ok: false, error: "Nom ou téléphone invalide" };
  const asked = Array.isArray(d.items) ? d.items : [{ productId: d.productId, quantity: d.quantity }];
  const catalog = rows_(sheet_("Produits")).map(r => product_(r, true));
  const lines = [];
  for (const it of asked.slice(0, 30)) {
    const p = catalog.find(x => x.id === String(it.productId) && x.active);
    if (!p || p.price === null) return { ok: false, error: "Produit indisponible : " + String(it.productId) };
    const q = Math.max(1, Math.min(20, Math.floor(Number(it.quantity) || 1)));
    lines.push({ p: p, q: q, total: total_(p.price, q) });
  }
  if (!lines.length) return { ok: false, error: "Panier vide" };
  const total = lines.reduce((n, l) => n + l.total, 0);
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  let number;
  try {
    const tz = "Africa/Porto-Novo", now = new Date(), sh = sheet_("Commandes");
    number = "AE-" + Utilities.formatDate(now, tz, "yyMMdd") + "-" + Math.floor(1000 + Math.random() * 9000);
    const rows = lines.map(l => [number, now, "Nouvelle", l.p.id, l.p.name, l.q, l.p.price, l.total, l.p.cost === null ? "" : l.p.cost,
      name, phone, String(d.country || "").slice(0, 60), String(d.city || "").slice(0, 80), String(d.district || "").slice(0, 120),
      String(d.payment || "").slice(0, 60), "site", ""]);
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, O_COLS.length).setValues(rows);
  } finally { lock.releaseLock(); }
  try { cartDone_(d.cartId, phone); } catch (err) { console.error("panier", err); }
  try {
    const to = PropertiesService.getScriptProperties().getProperty("EMAIL");
    const o = { number: number, date: new Date(), name: name, phone: phone, country: String(d.country || ""), city: String(d.city || ""),
      district: String(d.district || ""), payment: String(d.payment || ""), total: total, lines: lines.map(l => ({ name: l.p.name, q: l.q, unit: l.p.price, total: l.total })) };
    MailApp.sendEmail({ to: to, name: "Aerosoin – Boutique", subject: "Nouvelle commande " + number + " · " + fcfa_(total) + " · " + name,
      htmlBody: orderEmail_(o), body: orderText_(o) });
  } catch (err) { console.error("email", err); }
  return { ok: true, number: number, total: total };
}

function orders_() {
  return rows_(sheet_("Commandes")).filter(r => r["Numéro"]).map(r => ({
    number: String(r["Numéro"]), date: r["Date"] instanceof Date ? r["Date"].toISOString() : String(r["Date"]), status: String(r["Statut"] || "Nouvelle"),
    productId: String(r["Produit ID"]), product: String(r["Produit"]), quantity: num_(r["Quantité"]) || 1, unitPrice: num_(r["Prix unitaire"]),
    total: num_(r["Total"]) || 0, unitCost: num_(r["Coût unitaire"]), name: String(r["Nom"]), phone: String(r["Téléphone"]),
    country: String(r["Pays"]), city: String(r["Ville"]), district: String(r["Quartier"]), payment: String(r["Paiement"]), source: String(r["Source"]), note: String(r["Note"]) }));
}

function setStatus_(number, status) {
  if (STATUTS.indexOf(status) < 0) return { ok: false, error: "Statut inconnu" };
  const sh = sheet_("Commandes"), rs = rows_(sh).filter(x => String(x["Numéro"]) === String(number));
  if (!rs.length) return { ok: false, error: "Commande introuvable" };
  rs.forEach(r => sh.getRange(r._row, O_COLS.indexOf("Statut") + 1).setValue(status));
  return { ok: true };
}

function deleteOrder_(number) {
  const sh = sheet_("Commandes"), rs = rows_(sh).filter(x => String(x["Numéro"]) === String(number));
  if (!rs.length) return { ok: false, error: "Commande introuvable" };
  rs.map(r => r._row).sort((a, b) => b - a).forEach(n => sh.deleteRow(n));
  return { ok: true, deleted: rs.length };
}

// ---------- paniers abandonnés ----------
// Le site envoie le panier dès que le client a tapé un numéro complet, puis à chaque changement.
function cart_(d) {
  const id = String(d.id || "").replace(/[^\w-]/g, "").slice(0, 40); if (!id) return { ok: false, error: "Panier sans identifiant" };
  const phone = String(d.phone || "").trim().slice(0, 25); if (!/^\+\d{7,15}$/.test(phone)) return { ok: false, error: "Téléphone incomplet" };
  const catalog = rows_(sheet_("Produits")).map(r => product_(r, true)), items = [];
  for (const it of (Array.isArray(d.items) ? d.items : []).slice(0, 30)) {
    const p = catalog.find(x => x.id === String(it.productId)); if (!p) continue;
    const q = Math.max(1, Math.min(20, Math.floor(Number(it.quantity) || 1)));
    items.push({ id: p.id, name: p.name, q: q, total: p.price === null ? 0 : total_(p.price, q) });
  }
  if (!items.length) return { ok: false, error: "Panier vide" };
  const cut = (s, n) => String(s || "").replace(/[\r\n\t]/g, " ").slice(0, n), now = new Date(), sh = sheet_("Paniers");
  const row = [id, now, now, cut(d.name, 100), phone, cut(d.country, 60), cut(d.city, 80), cut(d.district, 120),
    items.map(i => i.name + " × " + i.q).join(", "), items.reduce((n, i) => n + i.total, 0), "Abandonné", JSON.stringify(items.map(i => ({ id: i.id, q: i.q })))];
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const ex = rows_(sh).find(r => String(r["ID"]) === id);
    if (ex) {
      if (String(ex["Statut"]) === "Commandé") return { ok: true };
      row[1] = ex["Créé le"]; row[10] = String(ex["Statut"]) === "Relancé" ? "Relancé" : "Abandonné";
      sh.getRange(ex._row, 1, 1, C_COLS.length).setValues([row]);
    } else sh.appendRow(row);
  } finally { lock.releaseLock(); }
  return { ok: true };
}
function cartDone_(id, phone) {
  const sh = sheet_("Paniers"); if (!sh) return;
  const col = C_COLS.indexOf("Statut") + 1, tail = p => String(p || "").replace(/\D/g, "").slice(-8), since = Date.now() - 3 * 86400000;
  rows_(sh).forEach(r => {
    const same = (id && String(r["ID"]) === String(id)) || (tail(r["Téléphone"]) && tail(r["Téléphone"]) === tail(phone) && r["Mis à jour"] instanceof Date && r["Mis à jour"].getTime() >= since);
    if (same && String(r["Statut"]) !== "Commandé") sh.getRange(r._row, col).setValue("Commandé");
  });
}
function carts_() {
  const sh = sheet_("Paniers"); if (!sh) return [];
  const since = Date.now() - 30 * 86400000, iso = x => x && typeof x.getTime === "function" ? x.toISOString() : String(x || "");
  return rows_(sh).filter(r => r["ID"] && r["Mis à jour"] && typeof r["Mis à jour"].getTime === "function" && r["Mis à jour"].getTime() >= since).map(r => ({
    id: String(r["ID"]), created: iso(r["Créé le"]), updated: iso(r["Mis à jour"]), name: String(r["Nom"]), phone: String(r["Téléphone"]),
    country: String(r["Pays"]), city: String(r["Ville"]), district: String(r["Quartier"]), items: String(r["Articles"]), total: num_(r["Total"]) || 0,
    status: String(r["Statut"] || "Abandonné"), products: (() => { try { return JSON.parse(r["Produits"]); } catch (e) { return []; } })() }));
}
function setCart_(id, status) {
  if (C_STATUTS.indexOf(status) < 0) return { ok: false, error: "Statut inconnu" };
  const sh = sheet_("Paniers"), r = sh && rows_(sh).find(x => String(x["ID"]) === String(id));
  if (!r) return { ok: false, error: "Panier introuvable" };
  sh.getRange(r._row, C_COLS.indexOf("Statut") + 1).setValue(status);
  return { ok: true };
}

// ---------- visites ----------
function visit_(d) {
  const page = V_PAGES.indexOf(d.page) >= 0 ? d.page : "accueil", cut = (s, n) => String(s || "").replace(/[\r\n\t]/g, " ").slice(0, n);
  sheet_("Visites").appendRow([new Date(), cut(d.visitor, 40), page, page === "produit" ? cut(d.productId, 80) : "", cut(d.source, 30) || "Direct", d.device === "Ordinateur" ? "Ordinateur" : "Mobile"]);
  return { ok: true };
}
// 90 derniers jours, au format compact [date, visiteur, page, produit, source, appareil]
function visits_() {
  const sh = sheet_("Visites"); if (!sh) return [];
  const last = sh.getLastRow(); if (last < 2) return [];
  const from = Math.max(2, last - 30000 + 1), since = Date.now() - 90 * 86400000;
  return sh.getRange(from, 1, last - from + 1, V_COLS.length).getValues()
    .filter(r => r[0] && typeof r[0].getTime === "function" && r[0].getTime() >= since)
    .map(r => [r[0].getTime(), String(r[1]), String(r[2]), String(r[3]), String(r[4]), String(r[5])]);
}

// ---------- produits ----------
function saveProduct_(p) {
  if (!p || String(p.name || "").trim().length < 2) return { ok: false, error: "Nom du produit manquant" };
  const sh = sheet_("Produits"), all = rows_(sh);
  let id = String(p.id || "").trim();
  if (!id) { id = slug_(p.name); let n = 2; while (all.some(r => String(r["ID"]) === id)) id = slug_(p.name) + "-" + n++; }
  const row = [id, String(p.name).trim(), p.price === null || p.price === "" ? "" : Number(p.price), p.cost === null || p.cost === "" ? "" : Number(p.cost),
    p.active !== false, String(p.tag || ""), (p.points || []).join("\n"), String(p.note || ""), (p.images || []).join("\n"),
    p.order === undefined || p.order === null ? all.length + 1 : Number(p.order), String(p.category || "").trim()];
  const ex = all.find(r => String(r["ID"]) === id);
  if (ex) sh.getRange(ex._row, 1, 1, P_COLS.length).setValues([row]); else sh.appendRow(row);
  return { ok: true, id: id };
}

function deleteProduct_(id) {
  const r = rows_(sheet_("Produits")).find(x => String(x["ID"]) === String(id));
  if (!r) return { ok: false, error: "Produit introuvable" };
  sheet_("Produits").deleteRow(r._row);
  return { ok: true };
}

function upload_(d) {
  const m = /^data:(image\/(?:jpeg|png|webp));base64,(.+)$/.exec(String(d.data || ""));
  if (!m) return { ok: false, error: "Image non reconnue" };
  const bytes = Utilities.base64Decode(m[2]);
  if (bytes.length > 3 * 1024 * 1024) return { ok: false, error: "Image trop lourde" };
  const dir = d.folder === "bongadget" ? "Le Bon Gadget photos" : "Aerosoin photos";
  const it = DriveApp.getFoldersByName(dir);
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder(dir);
  const f = folder.createFile(Utilities.newBlob(bytes, m[1], slug_(d.name || "photo") + "-" + Date.now()));
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return { ok: true, url: "https://drive.google.com/thumbnail?id=" + f.getId() + "&sz=w1000" };
}

// ---------- reprise de l'historique (fichier fourni par Claude) ----------
function importOrders_(list) {
  if (!Array.isArray(list) || !list.length) return { ok: false, error: "Fichier vide" };
  const sh = sheet_("Commandes"), seen = {};
  rows_(sh).forEach(r => seen[String(r["Numéro"])] = true);
  const rows = [];
  list.forEach(o => {
    const n = String(o.number || "").trim();
    if (!n || seen[n]) return;
    seen[n] = true;
    rows.push([n, new Date(o.date), STATUTS.indexOf(o.status) >= 0 ? o.status : "Nouvelle", String(o.productId || ""), String(o.product || ""),
      Number(o.quantity) || 1, num_(o.unitPrice) === null ? "" : num_(o.unitPrice), Number(o.total) || 0, num_(o.unitCost) === null ? "" : num_(o.unitCost),
      String(o.name || ""), String(o.phone || ""), String(o.country || ""), String(o.city || ""), String(o.district || ""),
      String(o.payment || ""), String(o.source || "ancien site"), String(o.note || "")]);
  });
  if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, O_COLS.length).setValues(rows);
  return { ok: true, added: rows.length, skipped: list.length - rows.length };
}

// ---------- avis clients ----------
function shortName_(n) { const w = String(n).trim().split(/\s+/); return w[0] + (w[1] ? " " + w[1][0].toUpperCase() + "." : ""); }
function reviewRows_() { const sh = sheet_("Avis"); return sh ? rows_(sh).filter(r => r["ID"]) : []; }
function publicReviews_() {
  const out = {};
  reviewRows_().filter(r => r["Statut"] === "Publié").forEach(r => {
    const id = String(r["Produit ID"]);
    (out[id] = out[id] || []).push({ name: shortName_(r["Nom"]), rating: Number(r["Note"]) || 0, comment: String(r["Commentaire"] || ""),
      date: r["Date"] instanceof Date ? r["Date"].toISOString() : String(r["Date"]), verified: r["Achat vérifié"] === true || r["Achat vérifié"] === "Oui" });
  });
  Object.keys(out).forEach(k => out[k].sort((a, b) => String(b.date).localeCompare(String(a.date))));
  return out;
}
function allReviews_() {
  return reviewRows_().map(r => ({ id: String(r["ID"]), date: r["Date"] instanceof Date ? r["Date"].toISOString() : String(r["Date"]), productId: String(r["Produit ID"]),
    name: String(r["Nom"]), phone: String(r["Téléphone"] || ""), rating: Number(r["Note"]) || 0, comment: String(r["Commentaire"] || ""),
    status: String(r["Statut"] || "En attente"), verified: r["Achat vérifié"] === true || r["Achat vérifié"] === "Oui" }));
}
function review_(d) {
  if (d.website) return { ok: true };  // piège à robots
  const name = String(d.name || "").trim().slice(0, 60), comment = String(d.comment || "").trim().slice(0, 1000);
  const rating = Math.floor(Number(d.rating)), pid = String(d.productId || "");
  if (name.length < 2) return { ok: false, error: "Indiquez votre prénom" };
  if (!(rating >= 1 && rating <= 5)) return { ok: false, error: "Choisissez une note de 1 à 5 étoiles" };
  if (comment.length < 5) return { ok: false, error: "Écrivez quelques mots sur le produit" };
  if (!rows_(sheet_("Produits")).some(r => String(r["ID"]) === pid)) return { ok: false, error: "Produit introuvable" };
  const phone = /^\+\d{7,15}$/.test(String(d.phone || "")) ? String(d.phone) : "";
  if (phone && reviewRows_().some(r => String(r["Téléphone"]) === phone && String(r["Produit ID"]) === pid)) return { ok: false, error: "Vous avez déjà donné votre avis sur ce produit" };
  const verified = !!phone && rows_(sheet_("Commandes")).some(r => String(r["Téléphone"]) === phone && String(r["Produit ID"]) === pid && r["Statut"] === "Livrée");
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    sheet_("Avis").appendRow(["AV-" + Date.now() + "-" + Math.floor(Math.random() * 1000), new Date(), pid, name, phone, rating, comment, "En attente", verified ? "Oui" : "Non"]);
  } finally { lock.releaseLock(); }
  try {
    const pname = (rows_(sheet_("Produits")).find(r => String(r["ID"]) === pid) || {})["Nom"] || pid;
    MailApp.sendEmail({ to: PropertiesService.getScriptProperties().getProperty("EMAIL"), name: "Aerosoin – Boutique", subject: "Nouvel avis à valider · " + rating + "/5 · " + pname,
      body: name + " (" + rating + "/5) sur " + pname + " : " + comment + "\nValider : " + SITE + "admin.html",
      htmlBody: "<div style='background:#f3f4f6;padding:24px 12px;font-family:Arial,sans-serif'><div style='max-width:560px;margin:auto;background:#fff;border-radius:12px;overflow:hidden'>" +
        "<div style='background:#0f1b33;padding:18px 24px;color:#fff;font-weight:900;font-size:20px'>AERO<span style='color:#f2b705'>SOIN</span></div><div style='padding:22px 24px'>" +
        "<div style='font-size:13px;color:#6b7280'>Nouvel avis sur <b style='color:#111827'>" + esc_(pname) + "</b></div>" +
        "<div style='font-size:26px;color:#ffa41c;margin:8px 0'>" + "★★★★★".slice(0, rating) + "<span style='color:#d1d5db'>" + "★★★★★".slice(0, 5 - rating) + "</span></div>" +
        "<div style='font-size:15px;color:#111827;background:#f9fafb;border-radius:10px;padding:14px 16px'>« " + esc_(comment) + " »</div>" +
        "<div style='font-size:13px;color:#6b7280;margin-top:10px'>Par <b>" + esc_(name) + "</b>" + (verified ? " · <span style='color:#c45500;font-weight:700'>Achat vérifié</span>" : "") + "</div>" +
        "<a href='" + SITE + "admin.html' style='display:inline-block;margin-top:18px;background:#0f1b33;color:#fff;text-decoration:none;font-weight:700;padding:12px 18px;border-radius:8px'>Publier ou refuser</a>" +
        "</div></div></div>" });
  } catch (err) { console.error("email avis", err); }
  return { ok: true, verified: verified };
}
function setReview_(id, status) {
  if (R_STATUTS.indexOf(status) < 0) return { ok: false, error: "Statut inconnu" };
  const r = reviewRows_().find(x => String(x["ID"]) === String(id));
  if (!r) return { ok: false, error: "Avis introuvable" };
  sheet_("Avis").getRange(r._row, R_COLS.indexOf("Statut") + 1).setValue(status);
  return { ok: true };
}
function deleteReview_(id) {
  const r = reviewRows_().find(x => String(x["ID"]) === String(id));
  if (!r) return { ok: false, error: "Avis introuvable" };
  sheet_("Avis").deleteRow(r._row);
  return { ok: true };
}

// ---------- Le Bon Gadget : produits d'affiliation Amazon ----------
function amazonLink_(u) {
  u = String(u || "").trim();
  return /^https:\/\/(www\.)?(amazon\.(fr|com|co\.uk|de|es|it|ca|com\.be)|amzn\.(to|eu)|([a-z0-9-]+\.)?link\.amazon|a\.co)\//i.test(u) ? u : "";
}
function affProducts_(admin) {
  const sh = sheet_("Affiliation"); if (!sh) return [];
  return rows_(sh).filter(r => r["ID"] && r["Nom"]).map(r => ({
    id: String(r["ID"]), name: String(r["Nom"]), category: String(r["Catégorie"] || ""), link: amazonLink_(r["Lien Amazon"]), images: lines_(r["Photos"]),
    hook: String(r["Accroche"] || ""), points: lines_(r["Points forts"]), review: String(r["Mon avis"] || ""), forWho: String(r["Pour qui"] || ""),
    tag: String(r["Étiquette"] || ""), visible: !(r["Visible"] === false || r["Visible"] === "FALSE" || r["Visible"] === "Non"), order: num_(r["Ordre"]) || 999,
    created: r["Créé le"] && r["Créé le"].getTime ? r["Créé le"].getTime() : 0
  })).filter(p => admin || (p.visible && p.link)).sort((a, b) => a.order - b.order);
}
function affSave_(p) {
  if (!p || String(p.name || "").trim().length < 2) return { ok: false, error: "Nom du produit manquant" };
  const link = amazonLink_(p.link);
  if (!link) return { ok: false, error: "Lien Amazon invalide (il doit venir d'Amazon : https://amzn.to/, https://link.amazon/ ou https://www.amazon.fr/)" };
  const sh = sheet_("Affiliation"), all = rows_(sh);
  let id = String(p.id || "").trim();
  if (!id) { id = slug_(p.name); let n = 2; while (all.some(r => String(r["ID"]) === id)) id = slug_(p.name) + "-" + n++; }
  const ex = all.find(r => String(r["ID"]) === id), cut = (x, n) => String(x || "").slice(0, n);
  const row = [id, cut(p.name, 150).trim(), cut(p.category, 60).trim(), link, (p.images || []).slice(0, 8).join("\n"), cut(p.hook, 200), (p.points || []).slice(0, 8).map(x => cut(x, 200)).join("\n"),
    cut(p.review, 2000), cut(p.forWho, 300), cut(p.tag, 30), p.visible !== false, p.order === undefined || p.order === null || p.order === "" ? all.length + 1 : Number(p.order), ex ? ex["Créé le"] : new Date()];
  if (ex) sh.getRange(ex._row, 1, 1, A_COLS.length).setValues([row]); else sh.appendRow(row);
  return { ok: true, id: id };
}
function affDelete_(id) {
  const r = rows_(sheet_("Affiliation")).find(x => String(x["ID"]) === String(id));
  if (!r) return { ok: false, error: "Produit introuvable" };
  sheet_("Affiliation").deleteRow(r._row);
  return { ok: true };
}
function affClick_(d) {
  const cut = (s, n) => String(s || "").replace(/[\r\n\t]/g, " ").slice(0, n);
  sheet_("Clics Amazon").appendRow([new Date(), cut(d.productId, 80), cut(d.source, 30) || "Direct", cut(d.visitor, 40), d.device === "Ordinateur" ? "Ordinateur" : "Mobile"]);
  return { ok: true };
}
function affVisit_(d) {
  const page = BG_PAGES.indexOf(d.page) >= 0 ? d.page : "accueil", cut = (s, n) => String(s || "").replace(/[\r\n\t]/g, " ").slice(0, n);
  sheet_("Visites Bon Gadget").appendRow([new Date(), cut(d.visitor, 40), page, page === "produit" ? cut(d.productId, 80) : "", cut(d.source, 30) || "Direct", d.device === "Ordinateur" ? "Ordinateur" : "Mobile"]);
  return { ok: true };
}
// 90 derniers jours : [date, ...colonnes suivantes]
function affLog_(name, ncol) {
  const sh = sheet_(name); if (!sh) return [];
  const last = sh.getLastRow(); if (last < 2) return [];
  const from = Math.max(2, last - 30000 + 1), since = Date.now() - 90 * 86400000;
  return sh.getRange(from, 1, last - from + 1, ncol).getValues()
    .filter(r => r[0] && typeof r[0].getTime === "function" && r[0].getTime() >= since)
    .map(r => [r[0].getTime()].concat(r.slice(1).map(String)));
}
