// ═══════════════════════════════════════════════════════
// CATALOGUE GRANDE SURFACE — Google Apps Script v2
// Formulaire mobile + Scanner code-barres
// ═══════════════════════════════════════════════════════

function doGet(e) {
  var action = e.parameter.action || "form";
  if (action === "submit") return handleSubmit(e);
  return HtmlService.createHtmlOutput(getFormHTML())
    .setTitle("Catalogue")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

var RAYONS = [
  "🍎 Fruits","🥦 Légumes","🥤 Boissons","🧀 Crémerie","🥫 Épicerie",
  "🧴 Hygiène","👶 Bébé","⚽ Football","🎾 Raquettes","🏋️ Fitness",
  "🎿 Glisse","🏊 Aquatique","🚴 Vélo","🥾 Chaussures Sport",
  "👟 Chaussons","👕 Textile Sport","🎒 Bagagerie"
];

function ajouterProduit(data) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ws = ss.getSheetByName(data.rayon);
  if (!ws) return { success: false, message: "Onglet introuvable : " + data.rayon };

  var lastRow = ws.getLastRow();
  var newRow = lastRow + 1;
  var prefix = data.rayon.replace(/[^a-zA-Z]/g, "").substring(0, 2).toUpperCase();
  var id = prefix + String(newRow - 5).padStart(3, "0");
  var marge = "";
  if (data.prixVente > 0) marge = ((data.prixVente - data.prixAchat) / data.prixVente * 100).toFixed(1) + "%";
  var statut = data.stock <= data.stockMini ? "⚠️ Faible" : "✅ OK";
  if (data.stock == 0) statut = "❌ Rupture";

  ws.getRange(newRow, 1, 1, 14).setValues([[
    id, data.nom, data.marque || "", data.taille || "", data.origine || "",
    parseFloat(data.prixAchat) || 0, parseFloat(data.prixVente) || 0, marge,
    parseInt(data.stock) || 0, parseInt(data.stockMini) || 0,
    data.fournisseur || "", data.codeBarres || "", statut, ""
  ]]);

  var range = ws.getRange(newRow, 1, 1, 14);
  range.setFontFamily("Calibri").setFontSize(9).setHorizontalAlignment("center");
  range.setBorder(true,true,true,true,true,true,"#E0E0E0",SpreadsheetApp.BorderStyle.SOLID);
  ws.getRange(newRow, 2).setHorizontalAlignment("left");

  return { success: true, message: "Produit ajouté !", id: id, rayon: data.rayon };
}

function handleSubmit(e) {
  var data = {
    rayon: e.parameter.rayon, nom: e.parameter.nom,
    marque: e.parameter.marque, taille: e.parameter.taille,
    origine: e.parameter.origine, prixAchat: e.parameter.prixAchat,
    prixVente: e.parameter.prixVente, stock: e.parameter.stock,
    stockMini: e.parameter.stockMini, fournisseur: e.parameter.fournisseur,
    codeBarres: e.parameter.codeBarres
  };
  var result = ajouterProduit(data);
  return HtmlService.createHtmlOutput(getConfirmHTML(result))
    .setTitle("Catalogue")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getFormHTML() {
  var scriptUrl = ScriptApp.getService().getUrl();
  var rayonsOptions = RAYONS.map(function(r) {
    return '<option value="' + r + '">' + r + '</option>';
  }).join("");

  return '<!DOCTYPE html><html><head>' +
    '<meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0">' +
    '<meta charset="UTF-8">' +
    '<title>Catalogue</title>' +
    '<script src="https://cdnjs.cloudflare.com/ajax/libs/quagga/0.12.1/quagga.min.js"></scr' + 'ipt>' +
    '<style>' +
    '* { box-sizing: border-box; margin: 0; padding: 0; }' +
    'body { font-family: -apple-system, sans-serif; background: #0D1117; color: #fff; }' +
    '.header { background: #0D1117; padding: 18px 16px 10px; border-bottom: 3px solid #F0A500; }' +
    '.header h1 { font-size: 20px; color: #F0A500; font-weight: bold; }' +
    '.header p { font-size: 12px; color: #888; margin-top: 3px; }' +
    '.form { padding: 16px; }' +
    '.section { font-size: 10px; font-weight: bold; color: #F0A500; text-transform: uppercase; letter-spacing: 1px; margin: 16px 0 10px; padding-bottom: 5px; border-bottom: 1px solid #21262D; }' +
    '.field { margin-bottom: 12px; }' +
    '.field label { display: block; font-size: 10px; font-weight: bold; color: #888; text-transform: uppercase; letter-spacing: 0.5px; margin-bottom: 5px; }' +
    '.field input, .field select { width: 100%; padding: 13px 12px; background: #161B22; border: 1.5px solid #30363D; border-radius: 8px; color: #fff; font-size: 15px; -webkit-appearance: none; }' +
    '.field input:focus, .field select:focus { outline: none; border-color: #F0A500; }' +
    '.row2 { display: grid; grid-template-columns: 1fr 1fr; gap: 10px; }' +
    '.marge-box { background: #161B22; border: 1.5px solid #30363D; border-radius: 8px; padding: 10px; text-align: center; margin-bottom: 12px; }' +
    '.marge-box .val { font-size: 22px; font-weight: bold; color: #10B981; }' +
    '.marge-box .lbl { font-size: 10px; color: #888; }' +

    /* Scanner */
    '.scan-btn { width: 100%; padding: 14px; background: #21262D; color: #F0A500; font-size: 15px; font-weight: bold; border: 2px solid #F0A500; border-radius: 8px; cursor: pointer; margin-bottom: 10px; display: flex; align-items: center; justify-content: center; gap: 8px; }' +
    '.scan-zone { display: none; position: relative; width: 100%; border-radius: 10px; overflow: hidden; background: #000; margin-bottom: 12px; }' +
    '.scan-zone video { width: 100%; display: block; }' +
    '.scan-overlay { position: absolute; top: 50%; left: 50%; transform: translate(-50%,-50%); width: 80%; height: 2px; background: #F0A500; box-shadow: 0 0 8px #F0A500; animation: scan 2s linear infinite; }' +
    '@keyframes scan { 0%,100% { top: 30%; } 50% { top: 70%; } }' +
    '.scan-close { position: absolute; top: 8px; right: 8px; background: rgba(0,0,0,0.7); color: #fff; border: none; border-radius: 50%; width: 32px; height: 32px; font-size: 16px; cursor: pointer; }' +
    '.scan-status { background: #161B22; border: 1px solid #30363D; border-radius: 8px; padding: 10px 12px; font-size: 13px; color: #888; margin-bottom: 10px; text-align: center; display: none; }' +
    '.scan-status.found { color: #10B981; border-color: #10B981; background: #0D2818; display: block; }' +
    '.scan-status.searching { color: #F0A500; border-color: #F0A500; background: #1A1200; display: block; animation: pulse 1s infinite; }' +
    '.scan-status.notfound { color: #EF4444; border-color: #EF4444; background: #1A0505; display: block; }' +
    '@keyframes pulse { 0%,100% { opacity: 1; } 50% { opacity: 0.5; } }' +

    '.btn-submit { width: 100%; padding: 16px; background: #F0A500; color: #0D1117; font-size: 16px; font-weight: bold; border: none; border-radius: 10px; cursor: pointer; margin-top: 8px; }' +
    '.required { color: #EF4444; }' +
    '.safe { height: 40px; }' +
    '.code-field { position: relative; }' +
    '.code-field input { padding-right: 44px; }' +
    '</style>' +
    '</head><body>' +

    '<div class="header"><h1>🏪 Catalogue</h1><p>Ajouter un nouveau produit</p></div>' +

    '<form class="form" action="' + scriptUrl + '" method="get">' +
    '<input type="hidden" name="action" value="submit">' +

    /* SCANNER SECTION */
    '<div class="section">📷 Scanner un code-barres</div>' +
    '<button type="button" class="scan-btn" onclick="startScan()">📷  Scanner le code-barres</button>' +
    '<div class="scan-zone" id="scanZone">' +
    '  <div id="interactive" class="viewport"></div>' +
    '  <div class="scan-overlay"></div>' +
    '  <button type="button" class="scan-close" onclick="stopScan()">✕</button>' +
    '</div>' +
    '<div class="scan-status" id="scanStatus"></div>' +

    /* RAYON */
    '<div class="section">📌 Rayon <span class="required">*</span></div>' +
    '<div class="field"><label>Choisir le rayon</label>' +
    '<select name="rayon" id="rayon" required>' +
    '<option value="">— Sélectionner —</option>' + rayonsOptions +
    '</select></div>' +

    /* PRODUIT */
    '<div class="section">🏷️ Produit <span class="required">*</span></div>' +
    '<div class="field"><label>Nom du produit <span class="required">*</span></label>' +
    '<input type="text" name="nom" id="nom" placeholder="ex: Pomme Golden" required></div>' +

    '<div class="row2">' +
    '<div class="field"><label>Marque / Variété</label>' +
    '<input type="text" name="marque" id="marque" placeholder="ex: Golden"></div>' +
    '<div class="field"><label>Taille / Unité</label>' +
    '<input type="text" name="taille" id="taille" placeholder="ex: kg"></div>' +
    '</div>' +
    '<div class="field"><label>Origine / Couleur</label>' +
    '<input type="text" name="origine" id="origine" placeholder="ex: France"></div>' +

    /* CODE BARRES */
    '<div class="field"><label>Code-barres</label>' +
    '<div class="code-field"><input type="text" name="codeBarres" id="codeBarres" placeholder="ex: 3017620422003"></div></div>' +

    /* PRIX */
    '<div class="section">💶 Prix <span class="required">*</span></div>' +
    '<div class="row2">' +
    '<div class="field"><label>Prix achat € <span class="required">*</span></label>' +
    '<input type="number" name="prixAchat" id="prixAchat" placeholder="0.00" step="0.01" min="0" oninput="calcMarge()"></div>' +
    '<div class="field"><label>Prix vente € <span class="required">*</span></label>' +
    '<input type="number" name="prixVente" id="prixVente" placeholder="0.00" step="0.01" min="0" oninput="calcMarge()"></div>' +
    '</div>' +
    '<div class="marge-box"><div class="val" id="margeVal">—</div><div class="lbl">Marge calculée</div></div>' +

    /* STOCK */
    '<div class="section">📦 Stock <span class="required">*</span></div>' +
    '<div class="row2">' +
    '<div class="field"><label>Stock initial <span class="required">*</span></label>' +
    '<input type="number" name="stock" placeholder="0" min="0" required></div>' +
    '<div class="field"><label>Stock minimum</label>' +
    '<input type="number" name="stockMini" placeholder="5" min="0"></div>' +
    '</div>' +

    /* FOURNISSEUR */
    '<div class="section">🚛 Fournisseur</div>' +
    '<div class="field"><label>Nom du fournisseur</label>' +
    '<input type="text" name="fournisseur" placeholder="ex: Primeur Lyon"></div>' +

    '<button type="submit" class="btn-submit">✅ AJOUTER AU CATALOGUE</button>' +
    '<div class="safe"></div>' +
    '</form>' +

    '<script>' +
    'var scanning = false;' +

    'function startScan() {' +
    '  var zone = document.getElementById("scanZone");' +
    '  zone.style.display = "block";' +
    '  setStatus("searching", "📷 Pointez la caméra vers le code-barres...");' +
    '  Quagga.init({' +
    '    inputStream: { name: "Live", type: "LiveStream",' +
    '      target: document.getElementById("interactive"),' +
    '      constraints: { facingMode: "environment", width: { min: 320 }, height: { min: 240 } }' +
    '    },' +
    '    decoder: { readers: ["ean_reader","ean_8_reader","upc_reader","code_128_reader","code_39_reader"] },' +
    '    locate: true' +
    '  }, function(err) {' +
    '    if (err) { setStatus("notfound", "❌ Caméra indisponible"); return; }' +
    '    Quagga.start();' +
    '    scanning = true;' +
    '  });' +
    '  Quagga.onDetected(function(result) {' +
    '    if (!scanning) return;' +
    '    var code = result.codeResult.code;' +
    '    document.getElementById("codeBarres").value = code;' +
    '    setStatus("searching", "🔍 Code " + code + " — Recherche du produit...");' +
    '    stopScan();' +
    '    fetchProduct(code);' +
    '  });' +
    '}' +

    'function stopScan() {' +
    '  scanning = false;' +
    '  try { Quagga.stop(); } catch(e) {}' +
    '  document.getElementById("scanZone").style.display = "none";' +
    '}' +

    'function fetchProduct(code) {' +
    '  fetch("https://world.openfoodfacts.org/api/v0/product/" + code + ".json")' +
    '  .then(function(r) { return r.json(); })' +
    '  .then(function(data) {' +
    '    if (data.status === 1 && data.product) {' +
    '      var p = data.product;' +
    '      var nom = p.product_name_fr || p.product_name || "";' +
    '      var marque = p.brands || "";' +
    '      var quantite = p.quantity || "";' +
    '      var origine = p.origins || p.manufacturing_places || p.countries_tags && p.countries_tags[0] && p.countries_tags[0].replace("en:","") || "";' +
    '      if (nom) document.getElementById("nom").value = nom;' +
    '      if (marque) document.getElementById("marque").value = marque;' +
    '      if (quantite) document.getElementById("taille").value = quantite;' +
    '      if (origine) document.getElementById("origine").value = origine;' +
    '      setStatus("found", "✅ Produit trouvé : " + nom + (marque ? " · " + marque : ""));' +
    '    } else {' +
    '      setStatus("notfound", "⚠️ Produit non trouvé — remplissez manuellement");' +
    '    }' +
    '  })' +
    '  .catch(function() {' +
    '    setStatus("notfound", "⚠️ Erreur réseau — remplissez manuellement");' +
    '  });' +
    '}' +

    'function setStatus(type, msg) {' +
    '  var el = document.getElementById("scanStatus");' +
    '  el.className = "scan-status " + type;' +
    '  el.textContent = msg;' +
    '}' +

    'function calcMarge() {' +
    '  var a = parseFloat(document.getElementById("prixAchat").value) || 0;' +
    '  var v = parseFloat(document.getElementById("prixVente").value) || 0;' +
    '  var el = document.getElementById("margeVal");' +
    '  if (v > 0) {' +
    '    var m = ((v-a)/v*100).toFixed(1);' +
    '    el.textContent = m + "%";' +
    '    el.style.color = m>=50 ? "#10B981" : m>=30 ? "#F59E0B" : "#EF4444";' +
    '  } else { el.textContent = "—"; el.style.color = "#888"; }' +
    '}' +
    '</script>' +
    '</body></html>';
}

function getConfirmHTML(result) {
  var scriptUrl = ScriptApp.getService().getUrl();
  var ok = result.success;
  return '<!DOCTYPE html><html><head>' +
    '<meta name="viewport" content="width=device-width, initial-scale=1.0">' +
    '<meta charset="UTF-8">' +
    '<style>' +
    '* { box-sizing: border-box; margin: 0; padding: 0; }' +
    'body { font-family: -apple-system, sans-serif; background: #0D1117; color: #fff; min-height: 100vh; display: flex; flex-direction: column; align-items: center; justify-content: center; padding: 24px; text-align: center; }' +
    '.icon { font-size: 64px; margin-bottom: 16px; }' +
    '.title { font-size: 22px; font-weight: bold; color: ' + (ok?"#10B981":"#EF4444") + '; margin-bottom: 8px; }' +
    '.msg { font-size: 14px; color: #888; margin-bottom: 6px; }' +
    '.info { font-size: 13px; color: #F0A500; margin-bottom: 28px; }' +
    '.btn { display: block; width: 100%; padding: 16px; background: #F0A500; color: #0D1117; font-size: 16px; font-weight: bold; border: none; border-radius: 10px; text-decoration: none; margin-bottom: 10px; }' +
    '.btn2 { display: block; width: 100%; padding: 14px; background: #161B22; color: #888; font-size: 14px; border: 1px solid #30363D; border-radius: 10px; text-decoration: none; }' +
    '</style></head><body>' +
    '<div class="icon">' + (ok?"✅":"❌") + '</div>' +
    '<div class="title">' + (ok?"Produit ajouté !":"Erreur") + '</div>' +
    '<div class="msg">' + result.message + '</div>' +
    (ok ? '<div class="info">Réf. ' + result.id + ' · ' + result.rayon + '</div>' : '') +
    '<a href="' + scriptUrl + '" class="btn">➕ Ajouter un autre produit</a>' +
    '<a href="https://docs.google.com/spreadsheets" class="btn2">📊 Ouvrir Google Sheets</a>' +
    '</body></html>';
}
