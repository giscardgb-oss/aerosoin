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

// ---------- menu et installation ----------
function onOpen() {
  SpreadsheetApp.getUi().createMenu("Aerosoin")
    .addItem("Installer / réinstaller", "installer")
    .addItem("Changer le code admin", "changerCode")
    .addToUi();
}

function installer() {
  const ss = SpreadsheetApp.getActive();
  const p = ensureSheet_(ss, "Produits", P_COLS);
  ensureSheet_(ss, "Commandes", O_COLS);
  ensureSheet_(ss, "Avis", R_COLS);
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

// ---------- points d'entrée ----------
function doGet(e) {
  upgrade_();
  const action = (e && e.parameter && e.parameter.action) || "products";
  if (action === "products") {
    const rev = publicReviews_();
    const list = rows_(sheet_("Produits")).map(r => product_(r, false)).filter(p => p.active && p.id && p.name)
      .sort((a, b) => a.order - b.order)
      .map(p => { const rs = rev[p.id] || []; p.reviews = rs.slice(0, 30); p.rating = rs.length ? Math.round(rs.reduce((n, x) => n + x.rating, 0) / rs.length * 10) / 10 : 0; p.reviewCount = rs.length; return p; });
    return json_({ ok: true, products: list });
  }
  return json_({ ok: false, error: "Action inconnue" });
}

function doPost(e) {
  upgrade_();
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: "Requête illisible" }); }
  try {
    if (d.action === "order") return json_(order_(d));
    if (d.action === "review") return json_(review_(d));
    const code = PropertiesService.getScriptProperties().getProperty("ADMIN_CODE");
    if (!code || d.code !== code) return json_({ ok: false, error: "Code admin incorrect", auth: false });
    switch (d.action) {
      case "login": return json_({ ok: true });
      case "data": return json_({ ok: true, products: rows_(sheet_("Produits")).map(r => product_(r, true)), orders: orders_(), reviews: allReviews_() });
      case "setReview": return json_(setReview_(d.id, d.status));
      case "deleteReview": return json_(deleteReview_(d.id));
      case "setStatus": return json_(setStatus_(d.number, d.status));
      case "saveProduct": return json_(saveProduct_(d.product));
      case "deleteProduct": return json_(deleteProduct_(d.id));
      case "upload": return json_(upload_(d));
      case "importOrders": return json_(importOrders_(d.orders));
    }
    return json_({ ok: false, error: "Action inconnue" });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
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
  try {
    const to = PropertiesService.getScriptProperties().getProperty("EMAIL");
    const info = [["Nom", name], ["Téléphone", phone], ["Pays", d.country], ["Ville", d.city], ["Quartier / adresse", d.district], ["Paiement", d.payment]];
    const td = "style='border:1px solid #ddd;padding:6px'";
    MailApp.sendEmail({ to: to, subject: "🛒 Nouvelle commande " + number + " – " + fcfa_(total), htmlBody:
      "<h2>Nouvelle commande " + esc_(number) + "</h2><table style='border-collapse:collapse'><tr><th " + td + ">Produit</th><th " + td + ">Qté</th><th " + td + ">Total</th></tr>" +
      lines.map(l => "<tr><td " + td + ">" + esc_(l.p.name) + "</td><td " + td + ">" + l.q + "</td><td " + td + ">" + fcfa_(l.total) + "</td></tr>").join("") +
      "<tr><td " + td + " colspan='2'><b>Total</b></td><td " + td + "><b>" + fcfa_(total) + "</b></td></tr></table><br><table style='border-collapse:collapse'>" +
      info.map(r => "<tr><td " + td + "><b>" + esc_(r[0]) + "</b></td><td " + td + ">" + esc_(r[1] || "") + "</td></tr>").join("") +
      "</table><p><a href='https://wa.me/" + phone.replace("+", "") + "'>Écrire au client sur WhatsApp</a> · <a href='" + SITE + "admin.html'>Ouvrir l'admin</a></p>" });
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
  const it = DriveApp.getFoldersByName("Aerosoin photos");
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder("Aerosoin photos");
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
    MailApp.sendEmail({ to: PropertiesService.getScriptProperties().getProperty("EMAIL"), subject: "⭐ Nouvel avis à valider (" + rating + "/5)",
      htmlBody: "<p><b>" + esc_(name) + "</b> – " + rating + "/5 sur <b>" + esc_(pid) + "</b>" + (verified ? " (achat vérifié)" : "") + "</p><p>" + esc_(comment) +
        "</p><p><a href='" + SITE + "admin.html'>Valider ou refuser dans l'admin</a></p>" });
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
