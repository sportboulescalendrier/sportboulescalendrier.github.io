/* =====================================================================
   Import d'une saison (onglet « Import / Export » de l'administration)
   Formats acceptés : CSV (Excel, point-virgule ou virgule, UTF-8 ou
   Windows-1252), tableau collé depuis Excel, fichier .xlsx.
   Rien n'est enregistré avant la confirmation de l'aperçu.
   ===================================================================== */
const IMPORT_COLS = [
  ["date", "Date"], ["fin", "Date de fin"], ["nom", "Nom de l'épreuve"], ["cat", "Catégorie"],
  ["club", "Club / lieu"], ["dept", "Département"], ["type", "Type"], ["nb", "Équipes"],
  ["formule", "Formule"], ["division", "Division"], ["systeme", "Déroulement"], ["challenge", "Challenge"],
  ["heure", "Heure"], ["tel", "Téléphone"], ["info", "Infos"], ["statut", "Statut"],
];
const normTxt = v => String(v ?? "").normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
const HEADER_ALIASES = (() => {
  const m = {};
  IMPORT_COLS.forEach(([k, l]) => { m[normTxt(l)] = k; m[normTxt(k)] = k; });
  Object.assign(m, {
    "jour": "date", "date debut": "date", "debut": "date", "date de debut": "date",
    "fin": "fin", "date fin": "fin", "jusqu au": "fin",
    "epreuve": "nom", "nom": "nom", "intitule": "nom", "titre": "nom",
    "categorie": "cat", "cat": "cat",
    "club": "club", "lieu": "club", "club organisateur": "club", "organisateur": "club", "ville": "club",
    "dep": "dept", "dept": "dept", "departement": "dept", "dpt": "dept",
    "nb": "nb", "nb equipes": "nb", "nombre d equipes": "nb", "equipes": "nb", "nbre": "nb",
    "formule": "formule", "format": "formule",
    "division": "division", "div": "division",
    "deroulement": "systeme", "systeme": "systeme", "parties": "systeme",
    "challenge": "challenge", "chal": "challenge",
    "heure": "heure", "horaire": "heure", "debut a": "heure",
    "telephone": "tel", "tel": "tel", "contact": "tel",
    "infos": "info", "info": "info", "remarques": "info", "commentaire": "info", "observations": "info",
    "statut": "statut", "etat": "statut",
  });
  return m;
})();

/* ---------- Lecture des fichiers ---------- */
function decodeText(buf){
  const utf8 = new TextDecoder("utf-8").decode(buf);
  if (!utf8.includes("�")) return utf8.replace(/^﻿/, "");
  return new TextDecoder("windows-1252").decode(buf);          // CSV « point-virgule » d'Excel en français
}
function parseDelimited(text){
  const first = text.split(/\r?\n/).find(l => l.trim()) || "";
  const counts = { "\t": first.split("\t").length, ";": first.split(";").length, ",": first.split(",").length };
  const sep = Object.entries(counts).sort((a, b) => b[1] - a[1])[0][0];
  const rows = []; let row = [], cell = "", q = false;
  for (let i = 0; i < text.length; i++){
    const ch = text[i];
    if (q){
      if (ch === '"' && text[i + 1] === '"'){ cell += '"'; i++; }
      else if (ch === '"') q = false;
      else cell += ch;
    } else if (ch === '"' && cell === "") q = true;
    else if (ch === sep){ row.push(cell); cell = ""; }
    else if (ch === "\n" || ch === "\r"){
      if (ch === "\r" && text[i + 1] === "\n") i++;
      row.push(cell); rows.push(row); row = []; cell = "";
    } else cell += ch;
  }
  if (cell !== "" || row.length){ row.push(cell); rows.push(row); }
  return rows.filter(r => r.some(c => String(c).trim()));
}
function loadScript(src){
  return new Promise((ok, ko) => { const s = document.createElement("script"); s.src = src; s.onload = ok; s.onerror = ko; document.head.appendChild(s); });
}
async function readXlsx(buf){
  if (!window.XLSX) await loadScript("https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js");
  const wb = XLSX.read(buf, { type: "array", cellDates: true });
  const ws = wb.Sheets[wb.SheetNames[0]];
  return XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, dateNF: "yyyy-mm-dd", defval: "" })
    .map(r => r.map(c => String(c ?? ""))).filter(r => r.some(c => c.trim()));
}

/* ---------- Interprétation des valeurs ---------- */
function parseDateFr(v){
  const s = String(v ?? "").trim();
  if (!s) return "";
  let m;
  if ((m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(s))) return `${m[1]}-${pad(+m[2])}-${pad(+m[3])}`;
  if ((m = /^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{2,4})$/.exec(s))){
    const y = m[3].length === 2 ? 2000 + +m[3] : +m[3];
    const d = new Date(y, +m[2] - 1, +m[1]);
    if (d.getMonth() !== +m[2] - 1) return null;
    return dkey(d);
  }
  if ((m = /^(\d{5})(?:[.,]\d+)?$/.exec(s))){                // numéro de date Excel
    const d = new Date(Date.UTC(1899, 11, 30) + +m[1] * 86400000);
    return `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`;
  }
  return null;
}
function parseCat(v, type){
  const t = normTxt(v);
  if (!t) return normTxt(type) === "loisir" ? "loisir" : "pmo";
  if (/^(pmo|promo|promotion)/.test(t)) return "pmo";
  if (/^loisir/.test(t)) return "loisir";
  if (/^m ?3/.test(t)) return "m3";
  if (/femin|open f|tradi/.test(t)) return "feminin";
  if (/champ|departemental|regional|federa|qualif/.test(t)) return "championnat";
  if (/national|cdf|france|omnium|interregional/.test(t)) return "national";
  return null;
}
const normType = v => { const t = normTxt(v); return t === "promotion" || t === "promo" ? "Pmo" : t === "loisir" ? "Loisir" : String(v ?? "").trim(); };
const normDept = v => { const s = String(v ?? "").replace(/[()]/g, "").trim(); return /^\d$/.test(s) ? "0" + s : s; };
const clubNameKey = n => normTxt(n).replace(/^(le|la|les|l) /, "");

/* ---------- Analyse du tableau ---------- */
let IMPORT = null;   // résultat de l'analyse en attente de confirmation
function analyser(rows){
  if (rows.length < 2) throw new Error("Le tableau est vide ou n'a pas de ligne d'en-tête.");
  const header = rows[0].map(h => HEADER_ALIASES[normTxt(h)] || null);
  if (!header.includes("date")) throw new Error("Colonne « Date » introuvable dans la première ligne. Utilisez le modèle.");
  if (!header.includes("club") && !header.includes("nom")) throw new Error("Il faut au moins une colonne « Club / lieu » ou « Nom de l'épreuve ».");
  const inconnues = rows[0].filter((h, i) => String(h).trim() && !header[i]);

  const clubsParCle = {};
  CLUBS.forEach(c => (clubsParCle[clubNameKey(c.nom)] ||= []).push(c));
  const existants = new Set(ROWS.map(r => [r.date, r.db.club_id || normTxt(r.db.lieu), normTxt(r.formule), normTxt(r.nom)].join("|")));
  const vus = new Set(), nouveaux = {};
  const lignes = rows.slice(1).map((r, i) => {
    const v = {}; header.forEach((k, j) => { if (k) v[k] = String(r[j] ?? "").trim(); });
    const L = { n: i + 2, brut: v, erreurs: [], statut: "ok" };
    const date = parseDateFr(v.date), fin = v.fin ? parseDateFr(v.fin) : "";
    if (!v.date) L.erreurs.push("date manquante"); else if (date === null) L.erreurs.push(`date illisible « ${v.date} »`);
    if (v.fin && fin === null) L.erreurs.push(`date de fin illisible « ${v.fin} »`);
    const cat = parseCat(v.cat, v.type);
    if (cat === null) L.erreurs.push(`catégorie inconnue « ${v.cat} »`);
    const dept = normDept(v.dept);
    const nomClub = v.club || "";
    if (!nomClub && !v.nom) L.erreurs.push("ni club ni nom d'épreuve");
    // club
    let club_id = "", lieu = "", clubLabel = "", nouveau = false;
    if (nomClub){
      const cands = clubsParCle[clubNameKey(nomClub)] || [];
      const cl = cands.find(c => !dept || c.dept === dept) || (cands.length === 1 ? cands[0] : null);
      if (cl){ club_id = cl.id; clubLabel = cl.nom; }
      else if (DEPTS.includes(dept)){
        const key = clubNameKey(nomClub) + "|" + dept;
        nouveaux[key] ||= { nom: nomClub, dept, tel: v.tel || "" };
        L.nouveauClub = key; clubLabel = nomClub; nouveau = true;
      } else { lieu = nomClub; clubLabel = nomClub; }
    }
    L.club = clubLabel; L.nouveau = nouveau;
    L.row = { date: date || "", fin: fin && fin > date ? fin : "", nom: v.nom || "", cat: cat || "pmo", club_id, lieu,
      dept: club_id || nouveau ? "" : dept, type: normType(v.type), nb: v.nb || "", formule: v.formule || "", division: v.division || "",
      systeme: v.systeme || "", challenge: v.challenge || "", heure: v.heure || "", tel: v.tel || "", info: v.info || "", statut: v.statut || "" };
    if (L.erreurs.length){ L.statut = "erreur"; return L; }
    const cle = [date, club_id || (nouveau ? "new:" + L.nouveauClub : normTxt(lieu)), normTxt(v.formule), normTxt(v.nom)].join("|");
    if (existants.has(cle)) L.statut = "doublon";
    else if (vus.has(cle)) L.statut = "double";
    vus.add(cle);
    return L;
  });
  // téléphone d'un nouveau club : le plus fréquent de ses concours
  Object.entries(nouveaux).forEach(([k, c]) => {
    const tels = {}; lignes.filter(l => l.nouveauClub === k && l.row.tel).forEach(l => tels[l.row.tel] = (tels[l.row.tel] || 0) + 1);
    c.tel = Object.entries(tels).sort((a, b) => b[1] - a[1])[0]?.[0] || "";
  });
  const ok = lignes.filter(l => l.statut === "ok");
  // Calendrier précédent = concours des saisons antérieures à celle qu'on importe (une saison commence le 1er septembre)
  const today = dkey(new Date());
  const premiere = ok.map(l => l.row.date).sort()[0];
  let anciens = [], saisonsAnciennes = "";
  if (premiere){
    const [y, m] = premiere.split("-").map(Number);
    const debutSaison = `${m >= 9 ? y : y - 1}-09-01`;
    anciens = ROWS.filter(r => r.date < debutSaison);
    saisonsAnciennes = [...new Set(anciens.map(r => saisonDe([r])))].sort().join(", ");
  }
  const aVenir = anciens.filter(r => (r.fin || r.date) >= today).length;
  IMPORT = { lignes, ok, nouveaux, inconnues, anciens, saisonsAnciennes, aVenir };
  return IMPORT;
}

/* ---------- Aperçu ---------- */
const STATUT_LABEL = { ok: ["À importer", "#2a8a5f"], doublon: ["Déjà présent", "#6b7280"], double: ["En double dans le fichier", "#6b7280"], erreur: ["À corriger", "#c0392b"] };
function afficherApercu(){
  const I = IMPORT, nb = s => I.lignes.filter(l => l.statut === s).length;
  const nouveauxClubs = Object.values(I.nouveaux).filter(c => I.ok.some(l => l.nouveauClub === clubNameKey(c.nom) + "|" + c.dept));
  const lignes = [...I.lignes].sort((a, b) => (a.statut === "erreur" ? -1 : 0) - (b.statut === "erreur" ? -1 : 0) || a.n - b.n);
  const dates = I.ok.map(l => l.row.date).sort();
  $("impPreview").innerHTML = `
    <div class="imp-sum">
      <span class="imp-chip" style="background:#e3f3ea;color:#1d6644">✅ ${I.ok.length} à importer</span>
      ${nouveauxClubs.length ? `<span class="imp-chip" style="background:#e7edf4;color:#16324f">➕ ${nouveauxClubs.length} nouveau(x) club(s)</span>` : ""}
      ${nb("doublon") + nb("double") ? `<span class="imp-chip" style="background:#eee;color:#555">⏭️ ${nb("doublon") + nb("double")} ignoré(s), déjà présent(s)</span>` : ""}
      ${nb("erreur") ? `<span class="imp-chip" style="background:#fbe5e2;color:#8e2a1f">⚠️ ${nb("erreur")} à corriger (non importé)</span>` : ""}
    </div>
    ${dates.length ? `<p class="help">Du ${esc(parseD(dates[0]).toLocaleDateString("fr-FR"))} au ${esc(parseD(dates[dates.length - 1]).toLocaleDateString("fr-FR"))}.</p>` : ""}
    ${I.inconnues.length ? `<p class="help">Colonnes ignorées : ${I.inconnues.map(esc).join(", ")}.</p>` : ""}
    ${nouveauxClubs.length ? `<p class="help"><b>Nouveaux clubs</b> (ils seront créés, adresse à compléter ensuite dans l'onglet Clubs) : ${nouveauxClubs.map(c => esc(c.nom) + " (" + esc(c.dept) + ")").join(", ")}.<br>Si l'un d'eux existe déjà sous un autre nom, corrigez le nom dans le fichier pour qu'il soit reconnu.</p>` : ""}
    ${I.anciens.length ? `<div class="imp-choice"><b>Que faire du calendrier précédent (saison ${esc(I.saisonsAnciennes)}, ${I.anciens.length} concours) ?</b>
      <label class="imp-opt"><input type="radio" name="impOld" value="garder" checked> Le garder : il reste visible sur le site (concours passés consultables)</label>
      <label class="imp-opt"><input type="radio" name="impOld" value="supprimer"> Le supprimer : seule la nouvelle saison restera sur le site</label>
      ${I.aVenir ? `<p class="help" style="margin:4px 0 0">⚠️ Attention : ${I.aVenir} de ces concours ne sont pas encore passés.</p>` : ""}
      <p class="help" style="margin:4px 0 0">Les concours supprimés restent récupérables depuis l'Historique.</p></div>` : ""}
    <div class="row-btns"><button class="btn primary" id="impGo" ${I.ok.length ? "" : "disabled"}>📥 Importer ${I.ok.length} concours</button><button class="btn" id="impCancel">Annuler</button></div>
    <div class="imp-list">${lignes.slice(0, 400).map(l => {
      const [lab, col] = STATUT_LABEL[l.statut];
      const d = l.row.date ? parseD(l.row.date).toLocaleDateString("fr-FR") : (l.brut.date || "—");
      return `<div class="imp-row ${l.statut}"><span class="imp-n">L${l.n}</span>
        <div class="imp-main"><b>${esc(d)} · ${esc(l.row.nom || l.club || "—")}</b>${l.nouveau ? ` <span class="warn">nouveau club</span>` : ""}
        <span>${esc(CATS[l.row.cat]?.label || "")}${l.row.nom && l.club ? " · " + esc(l.club) : ""}${l.row.formule ? " · " + esc([l.row.nb, l.row.formule].filter(Boolean).join(" ")) : ""}${l.row.heure ? " · " + esc(l.row.heure) : ""}</span>
        ${l.erreurs.length ? `<span class="imp-err">${esc(l.erreurs.join(" · "))}</span>` : ""}</div>
        <span class="imp-st" style="color:${col}">${lab}</span></div>`;
    }).join("")}${lignes.length > 400 ? `<p class="help">… et ${lignes.length - 400} autres lignes.</p>` : ""}</div>`;
  $("impCancel").onclick = () => { IMPORT = null; $("impPreview").innerHTML = ""; };
  $("impGo").onclick = lancerImport;
}

/* ---------- Enregistrement ---------- */
async function lancerImport(){
  const I = IMPORT; if (!I || !I.ok.length) return;
  const choix = document.querySelector('input[name="impOld"]:checked');
  const delPast = !!choix && choix.value === "supprimer";
  const btn = $("impGo"); btn.disabled = true; $("impCancel").disabled = true;
  const etape = t => btn.textContent = t;
  try {
    // 1. nouveaux clubs
    const aCreer = Object.entries(I.nouveaux).filter(([k]) => I.ok.some(l => l.nouveauClub === k));
    const ids = {};
    if (aCreer.length){
      etape("Création des clubs…");
      const { data, error } = await sb.from("clubs").insert(aCreer.map(([, c]) => clubToDb({ nom: c.nom, dept: c.dept, tel: c.tel }))).select();
      if (error) throw error;
      aCreer.forEach(([k, c]) => { const cl = data.find(x => x.nom === c.nom.trim() && x.dept === c.dept); if (cl) ids[k] = cl.id; });
    }
    // 2. anciens concours (optionnel)
    if (delPast && I.anciens.length){
      etape("Suppression du calendrier précédent…");
      const passes = I.anciens.map(r => r.id);
      for (let i = 0; i < passes.length; i += 100){
        const { error } = await sb.from("concours").delete().in("id", passes.slice(i, i + 100));
        if (error) throw error;
      }
    }
    // 3. nouveaux concours, par lots de 100
    const rows = I.ok.map(l => {
      const v = { ...l.row }; if (l.nouveauClub) v.club_id = ids[l.nouveauClub] || "";
      const cl = CLUBS.find(c => c.id === v.club_id);
      if (cl && v.tel === cl.tel) v.tel = "";              // même numéro que le club : on garde le lien
      if (l.nouveauClub && v.tel === (I.nouveaux[l.nouveauClub] || {}).tel) v.tel = "";
      return toDb(v);
    });
    for (let i = 0; i < rows.length; i += 100){
      etape(`Import ${Math.min(i + 100, rows.length)} / ${rows.length}…`);
      const { error } = await sb.from("concours").insert(rows.slice(i, i + 100));
      if (error) throw error;
    }
    IMPORT = null;
    await reload();
    $("impPreview").innerHTML = `<div class="msg ok">✅ ${rows.length} concours importés${aCreer.length ? `, ${aCreer.length} club(s) créé(s)` : ""}${delPast ? `, calendrier ${esc(I.saisonsAnciennes)} supprimé (${I.anciens.length} concours)` : ""}. Ils sont déjà visibles sur le site.</div>`;
    toast("✅ Import terminé", 4000);
  } catch (e){
    $("impPreview").insertAdjacentHTML("afterbegin", `<div class="msg err">❌ Import interrompu : ${esc(errText(e))}. Ce qui a déjà été enregistré apparaît dans l'Historique.</div>`);
    btn.disabled = false; $("impCancel").disabled = false; etape("Réessayer");
    await reload();
  }
}

/* ---------- Modèle & export ---------- */
function csvCell(v){ const s = String(v ?? ""); return /[;"\n\r]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s; }
function telechargerCsv(nom, lignes){
  const txt = "﻿" + lignes.map(r => r.map(csvCell).join(";")).join("\r\n") + "\r\n";
  const a = document.createElement("a");
  a.href = URL.createObjectURL(new Blob([txt], { type: "text/csv;charset=utf-8" })); a.download = nom;
  document.body.appendChild(a); a.click(); a.remove();
}
const frDate = d => d ? d.split("-").reverse().join("/") : "";
function modele(){
  telechargerCsv("modele-calendrier.csv", [IMPORT_COLS.map(c => c[1]),
    ["05/09/2027", "", "", "Promotion", "Nangis", "77", "Pmo", "16", "Doub", "3&4+1", "", "Chal. Titine", "8h30", "06 10 39 33 81", "", ""],
    ["26/09/2027", "", "Concours dédié M3 – N°1", "M3", "Etampes", "91", "", "", "", "", "3 parties", "", "", "07 50 91 49 05", "", ""],
    ["11/09/2027", "12/09/2027", "CDF Quadrettes Vétérans", "National", "Moulins", "03", "", "", "", "", "", "", "", "", "", ""]]);
}
function exporterSaison(){
  telechargerCsv(`calendrier-${dkey(new Date())}.csv`, [IMPORT_COLS.map(c => c[1]),
    ...trier(ROWS).map(r => [frDate(r.date), frDate(r.fin), r.nom, CATS[r.cat]?.label || r.cat, r.club, r.dept, r.type, r.nb, r.formule,
      r.division, r.systeme, r.challenge, r.heure, r.db.tel, r.info, r.statut])]);
}

/* ---------- Branchements de l'interface ---------- */
async function lireEntree(rowsPromise){
  $("impPreview").innerHTML = `<p class="help">Analyse…</p>`;
  try { analyser(await rowsPromise); afficherApercu(); }
  catch (e){ IMPORT = null; $("impPreview").innerHTML = `<div class="msg err">❌ ${esc(e.message || String(e))}</div>`; }
}
$("impModele").onclick = modele;
$("impExport").onclick = exporterSaison;
$("impFile").onchange = e => {
  const f = e.target.files[0]; if (!f) return;
  lireEntree((async () => {
    const buf = new Uint8Array(await f.arrayBuffer());
    if (/\.xlsx?$/i.test(f.name)){
      try { return await readXlsx(buf); }
      catch { throw new Error("Lecture du fichier Excel impossible. Dans Excel : Fichier → Enregistrer sous → « CSV UTF-8 », puis déposez le .csv."); }
    }
    return parseDelimited(decodeText(buf));
  })());
  e.target.value = "";
};
$("impPasteGo").onclick = () => {
  const t = $("impPaste").value;
  if (!t.trim()) return toast("Collez d'abord le tableau (avec sa ligne d'en-tête)");
  lireEntree(Promise.resolve(parseDelimited(t)));
};
