/**
 * GESTION DE PRÉSENCE & ABSENCES
 * Google Apps Script API — JSONP
 * Hébergement frontend : GitHub Pages / Cloudflare Pages
 * Aucun Cloudflare Worker n'est utilisé.
 */

const CONFIG = {
  SPREADSHEET_ID: "1qOPtJiDc8gBTWlqm9-pnUwoqJDC1nClZmIrdpxcLzqU",
  PERSONNEL_SHEET: "Personnel",
  ATTENDANCE_SHEET: "Pointages",
  TIMEZONE: "Africa/Algiers",
  SESSIONS_SHEET: "Sessions",
  TOKEN_TTL_SECONDS: 21600
};

// Identité de l’utilisateur authentifié pendant l’exécution courante.
var REQUEST_USER_ = "";
var REQUEST_ROLE_ = "";
var REQUEST_SERVICE_ = "";

/** Point d'entrée appelé par index.html via JSONP. */
function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  const callback = params.callback || "";

  try {
    const action = String(params.action || "");
    let payload = {};
    if (params.payload) {
      payload = JSON.parse(params.payload);
      if (!payload || typeof payload !== "object" || Array.isArray(payload)) payload = {};
    }

    let result;
    // Seules l’authentification initiale et la définition du premier mot de passe
    // d’une session sont accessibles sans jeton.
    if (action === "login") {
      result = login_(payload);
      return output_(callback, { success: true, result: result });
    }
    if (action === "setSessionPassword") {
      result = setSessionPassword_(payload);
      return output_(callback, { success: true, result: result });
    }

    const auth = requireAuth_(payload.authToken);
    REQUEST_USER_ = auth.name;
    REQUEST_ROLE_ = auth.role || "ENTRY";
    REQUEST_SERVICE_ = auth.service || "";
    switch (action) {
      case "getPersonnelData":
        result = getPersonnelData();
        break;
      case "admGetEntryReturns":
        requireRole_(auth, ["MANAGER"]);
        result = admGetEntryReturns_(payload);
        break;
      case "admGetAbsenceWorkspace":
        requireRole_(auth, ["MANAGER"]);
        result = admGetAbsenceWorkspace_(payload);
        break;
      case "admValidateEntryReturn":
        requireRole_(auth, ["MANAGER"]);
        result = admValidateEntryReturn_(payload); // classification du type d’absence par le Manager du service
        break;
      case "admApproveEntryReturn":
        requireRole_(auth, ["MANAGER"]);
        result = admApproveEntryReturn_(payload); // validation formelle du retour par le Manager du service
        break;
      case "getManagerAbsQueue":
      case "confirmManagerAbs":
        requireRole_(auth, ["MANAGER"]);
        throw new Error("Ce parcours a été remplacé. Les absences sont créées par ADM puis traitées dans Gestion des Absences.");
      case "managerCreateModificationRequest":
        requireRole_(auth, ["MANAGER"]);
        result = managerCreateModificationRequest_(payload);
        break;
      case "admListModificationRequests":
        requireRole_(auth, ["ADM"]);
        result = admListModificationRequests_();
        break;
      case "admResolveModificationRequest":
        requireRole_(auth, ["ADM"]);
        result = admResolveModificationRequest_(payload);
        break;
      case "admListManagers":
        requireRole_(auth, ["ADM"]);
        result = admListManagers_();
        break;
      case "admCreateManager":
        requireRole_(auth, ["ADM"]);
        result = admCreateManager_(payload);
        break;
      case "admDeleteManager":
        requireRole_(auth, ["ADM"]);
        result = admDeleteManager_(payload);
        break;
      case "admSetManagerStatus":
        requireRole_(auth, ["ADM"]);
        result = admSetManagerStatus_(payload);
        break;
      case "admResetManagerPassword":
        requireRole_(auth, ["ADM"]);
        result = admResetManagerPassword_(payload);
        break;
      case "getServices":
        requireRole_(auth, ["ADMIN", "ADM"]);
        result = getServices_();
        break;
      case "getDashboard":
        result = getDashboard(payload.date);
        break;
      case "saveAttendance":
        requireCanWrite_(auth);
        result = saveAttendance(payload);
        break;
      case "updateAttendance":
        requireCanWrite_(auth);
        result = updateAttendance(payload);
        break;
      case "deleteAttendance":
        requireCanWrite_(auth);
        result = deleteAttendance(payload);
        break;
      case "getAttendanceHistory":
        result = getAttendanceHistory(payload);
        break;
      case "getReportData":
        // يجب أن تكون النتيجة مصفوفة مباشرة لأن index.html يعالجها كقائمة.
        result = getReportData(payload);
        break;
      case "adminListSessions":
        requireAdmin_(auth);
        result = adminListSessions_();
        break;
      case "adminCreateSession":
        requireAdmin_(auth);
        result = adminCreateSession_(payload);
        break;
      case "adminDeleteSession":
        requireAdmin_(auth);
        result = adminDeleteSession_(payload);
        break;
      case "adminResetSessionPassword":
        requireAdmin_(auth);
        result = adminResetSessionPassword_(payload);
        break;
      case "adminSetSessionWritePermission":
        requireAdmin_(auth);
        result = adminSetSessionWritePermission_(payload);
        break;
      case "adminSetSessionStatus":
        requireAdmin_(auth);
        result = adminSetSessionStatus_(payload);
        break;
      default:
        throw new Error("Action API inconnue : " + action);
    }

    return output_(callback, { success: true, result: result });
  } catch (err) {
    return output_(callback, {
      success: false,
      error: String(err && err.message ? err.message : err)
    });
  }
}

/** إخراج JSONP مع التحقق من اسم callback. */
function output_(callback, data) {
  const json = JSON.stringify(data);
  if (callback && /^[A-Za-z_$][0-9A-Za-z_$]*$/.test(callback)) {
    return ContentService.createTextOutput(callback + "(" + json + ");")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * INITIALISATION ADMIN :
 * 1) Dans les paramètres du projet Apps Script > Propriétés du script,
 *    ajouter ADMIN_INITIAL_PASSWORD avec le mot de passe choisi par le propriétaire.
 * 2) Exécuter une seule fois initializeAdminAccount() depuis l’éditeur.
 * 3) La propriété temporaire est supprimée après création du hash.
 */
function initializeAdminAccount() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty("ADMIN_PASSWORD_HASH")) {
    throw new Error("Le compte ADMIN est déjà initialisé.");
  }
  const initialPassword = props.getProperty("ADMIN_INITIAL_PASSWORD");
  if (!initialPassword || initialPassword.length < 10) {
    throw new Error("Définissez ADMIN_INITIAL_PASSWORD (10 caractères minimum) dans les propriétés du script.");
  }
  const salt = Utilities.getUuid() + Utilities.getUuid();
  props.setProperties({
    ADMIN_PASSWORD_SALT: salt,
    ADMIN_PASSWORD_HASH: passwordHash_(initialPassword, salt)
  });
  props.deleteProperty("ADMIN_INITIAL_PASSWORD");
  return "Compte ADMIN initialisé. Vous pouvez déployer la nouvelle version.";
}

function passwordHash_(password, salt) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(salt) + ":" + String(password), Utilities.Charset.UTF_8);
  return Utilities.base64Encode(bytes);
}

function ensureSessionsSheet_() {
  const ss = getSpreadsheet_();
  let sh = ss.getSheetByName(CONFIG.SESSIONS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(CONFIG.SESSIONS_SHEET);
    sh.appendRow(["Nom de session", "Salt", "PasswordHash", "Statut", "Date création", "Dernière modification", "Autorisation de saisie", "Rôle", "Service", "Créé par"]);
    sh.setFrozenRows(1);
  }
  const headers = ["Nom de session", "Salt", "PasswordHash", "Statut", "Date création", "Dernière modification", "Autorisation de saisie", "Rôle", "Service", "Créé par"];
  if (sh.getLastColumn() < headers.length) sh.insertColumnsAfter(sh.getLastColumn(), headers.length - sh.getLastColumn());
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold").setBackground("#172554").setFontColor("#ffffff");
  const last = sh.getLastRow();
  if (last >= 2) {
    const rows = sh.getRange(2, 1, last - 1, 10).getDisplayValues();
    rows.forEach((r, i) => {
      const row = i + 2;
      if (!r[6]) sh.getRange(row, 7).setValue("OUI");
      // Migration sans perte : tous les comptes existants deviennent des sessions de saisie initiale.
      if (!r[7]) sh.getRange(row, 8).setValue("ENTRY");
      if (!r[9]) sh.getRange(row, 10).setValue("ADMIN");
    });
  }
  return sh;
}

function issueToken_(name, role) {
  const token = Utilities.getUuid().replace(/-/g, "") + Utilities.getUuid().replace(/-/g, "");
  CacheService.getScriptCache().put("AUTH_" + token, JSON.stringify({ name: name, role: role }), CONFIG.TOKEN_TTL_SECONDS);
  return token;
}

function requireAuth_(token) {
  token = String(token || "");
  if (!token) throw new Error("Session expirée. Veuillez vous reconnecter.");
  const raw = CacheService.getScriptCache().get("AUTH_" + token);
  if (!raw) throw new Error("Session expirée. Veuillez vous reconnecter.");
  const auth = JSON.parse(raw);
  if (auth.role !== "ADMIN") {
    const rows = ensureSessionsSheet_().getDataRange().getDisplayValues();
    const row = rows.slice(1).find(r => normalize_(r[0]) === normalize_(auth.name));
    if (!row || String(row[3]).toUpperCase() !== "ACTIVE" || !row[2]) throw new Error("Session révoquée ou réinitialisée. Veuillez vous reconnecter.");
    auth.role = row[7] || "ENTRY";
    if (["ENTRY", "ADM", "MANAGER"].indexOf(auth.role) < 0) throw new Error("Rôle de session invalide. Contactez ADMIN.");
    auth.service = row[8] || "";
    auth.canWrite = String(row[6] || "OUI").toUpperCase() !== "NON";
    CacheService.getScriptCache().put("AUTH_" + token, JSON.stringify(auth), CONFIG.TOKEN_TTL_SECONDS);
  }
  return auth;
}
function requireRole_(auth, roles) {
  if (!auth || roles.indexOf(auth.role) < 0) throw new Error("Accès non autorisé pour ce profil.");
}

function sessionCanWrite_(sessionName) {
  if (String(sessionName || "").toUpperCase() === "ADMIN") return true;
  const rows = ensureSessionsSheet_().getDataRange().getDisplayValues();
  const row = rows.slice(1).find(r => normalize_(r[0]) === normalize_(sessionName));
  return !!row && String(row[3]).toUpperCase() === "ACTIVE" && String(row[6] || "OUI").toUpperCase() !== "NON";
}

function attendanceOwnerRole_(row) {
  const explicit = String((row && row[9]) || "").trim().toUpperCase();
  if (explicit) return explicit;
  const owner = String((row && row[8]) || "").trim();
  if (!owner) return "ENTRY";
  const sessions = ensureSessionsSheet_().getDataRange().getDisplayValues();
  const found = sessions.slice(1).find(r => normalize_(r[0]) === normalize_(owner));
  return found ? String(found[7] || "ENTRY").toUpperCase() : "ENTRY";
}
function assertAttendanceOwnership_(row, action) {
  if (REQUEST_ROLE_ === "ADMIN") return;
  const ownerRole = attendanceOwnerRole_(row);
  const ownerSession = String((row && row[8]) || "").trim();
  if ((REQUEST_ROLE_ === "ADM" && ownerRole === "ENTRY") || (REQUEST_ROLE_ === "ENTRY" && ownerRole === "ADM")) {
    throw new Error(action + " refusée : les pointages de l'autre type de session sont en lecture seule.");
  }
  // Une session ne peut modifier/supprimer que ses propres lignes, même si
  // une autre session possède le même rôle (ADM ou ENTRY).
  if (REQUEST_ROLE_ !== ownerRole || normalize_(ownerSession) !== normalize_(REQUEST_USER_)) {
    throw new Error(action + " refusée : seule la session qui a créé ce pointage peut le modifier ou le supprimer.");
  }
}

function requireCanWrite_(auth) {
  if (auth && auth.role === "ADMIN" && auth.name === "ADMIN") return;
  if (auth && auth.role === "MANAGER") throw new Error("Le Manager dispose uniquement du droit de traitement des absences de son service.");
  const rows = ensureSessionsSheet_().getDataRange().getDisplayValues();
  const row = rows.slice(1).find(r => normalize_(r[0]) === normalize_(auth && auth.name));
  if (!row || String(row[3]).toUpperCase() !== "ACTIVE") throw new Error("Session inactive.");
  if (String(row[6] || "OUI").toUpperCase() === "NON") throw new Error("Accès en lecture seule : l’administrateur n’a pas autorisé la saisie pour cette session.");
  const currentRole = String(row[7] || auth.role || "ENTRY").toUpperCase();
  if (["ENTRY", "ADM"].indexOf(currentRole) < 0) throw new Error("Rôle de session non autorisé à saisir.");
}

function requireAdmin_(auth) {
  if (!auth || auth.role !== "ADMIN" || auth.name !== "ADMIN") throw new Error("Accès réservé à l’administrateur.");
}

function login_(payload) {
  const name = String(payload.sessionName || "").trim();
  const password = String(payload.password || "");
  if (!name) throw new Error("Nom de session obligatoire.");
  if (normalize_(name) === "admin") {
    if (!password) throw new Error("Mot de passe ADMIN obligatoire.");
    const props = PropertiesService.getScriptProperties();
    const salt = props.getProperty("ADMIN_PASSWORD_SALT");
    const hash = props.getProperty("ADMIN_PASSWORD_HASH");
    if (!salt || !hash) throw new Error("Le compte ADMIN n’est pas encore initialisé. Consultez les instructions de configuration.");
    if (passwordHash_(password, salt) !== hash) throw new Error("Mot de passe incorrect.");
    return { token: issueToken_("ADMIN", "ADMIN"), name: "ADMIN", role: "ADMIN" };
  }
  const sh = ensureSessionsSheet_();
  const rows = sh.getDataRange().getDisplayValues();
  for (let i = 1; i < rows.length; i++) {
    if (normalize_(rows[i][0]) !== normalize_(name)) continue;
    if (String(rows[i][3]).toUpperCase() !== "ACTIVE") throw new Error("Cette session est désactivée.");
    if (!rows[i][2]) return { mustSetPassword: true, sessionName: rows[i][0] };
    if (passwordHash_(password, rows[i][1]) !== rows[i][2]) throw new Error("Mot de passe incorrect.");
    const role = rows[i][7] || "ENTRY";
    if (["ENTRY", "ADM", "MANAGER"].indexOf(role) < 0) throw new Error("Rôle de session invalide. Contactez ADMIN.");
    const service = rows[i][8] || "";
    return { token: issueToken_(rows[i][0], role), name: rows[i][0], role: role, service: service, canWrite: String(rows[i][6] || "OUI").toUpperCase() !== "NON" };
  }
  throw new Error("Nom de session introuvable. Contactez l’administrateur.");
}

function setSessionPassword_(payload) {
  const name = String(payload.sessionName || "").trim();
  const password = String(payload.password || "");
  if (!name || normalize_(name) === "admin") throw new Error("Nom de session invalide.");
  if (password.length < 8) throw new Error("Le mot de passe doit contenir au moins 8 caractères.");
  const sh = ensureSessionsSheet_();
  const rows = sh.getDataRange().getDisplayValues();
  for (let i = 1; i < rows.length; i++) {
    if (normalize_(rows[i][0]) !== normalize_(name)) continue;
    if (String(rows[i][3]).toUpperCase() !== "ACTIVE") throw new Error("Cette session est désactivée.");
    if (rows[i][2]) throw new Error("Le mot de passe est déjà défini. Connectez-vous normalement ou contactez l’administrateur pour le réinitialiser.");
    const salt = Utilities.getUuid() + Utilities.getUuid();
    const now = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, "yyyy-MM-dd HH:mm:ss");
    sh.getRange(i + 1, 2, 1, 5).setValues([[salt, passwordHash_(password, salt), "ACTIVE", rows[i][4] || now, now]]);
    const role = rows[i][7] || "ENTRY";
    const service = rows[i][8] || "";
    return { token: issueToken_(rows[i][0], role), name: rows[i][0], role: role, service: service, canWrite: String(rows[i][6] || "OUI").toUpperCase() !== "NON" };
  }
  throw new Error("Nom de session introuvable. Contactez l’administrateur.");
}

function adminListSessions_() {
  const rows = ensureSessionsSheet_().getDataRange().getDisplayValues();
  return rows.slice(1).filter(r => r[0]).map(r => ({ name: r[0], role: r[7] || "ENTRY", service: r[8] || "", status: r[3] || "ACTIVE", passwordSet: !!r[2], createdAt: r[4] || "", canWrite: String(r[6] || "OUI").toUpperCase() !== "NON" }));
}

function adminCreateSession_(payload) {
  const name = String(payload.sessionName || "").trim();
  if (!name || name.length > 80 || normalize_(name) === "admin") throw new Error("Nom de session invalide (1 à 80 caractères). ADMIN est réservé.");
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = ensureSessionsSheet_();
    const rows = sh.getDataRange().getDisplayValues();
    if (rows.slice(1).some(r => normalize_(r[0]) === normalize_(name))) throw new Error("Cette session existe déjà.");
    const now = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, "yyyy-MM-dd HH:mm:ss");
    const canWrite = payload.canWrite !== false;
    const role = String(payload.role || "ENTRY").toUpperCase();
    if (["ENTRY", "ADM"].indexOf(role) < 0) throw new Error("Rôle invalide.");
    sh.appendRow([name, "", "", "ACTIVE", now, now, canWrite ? "OUI" : "NON", role, "", "ADMIN"]);
    return { message: "Session créée. Son titulaire pourra choisir son mot de passe à la première connexion." };
  } finally { lock.releaseLock(); }
}

function adminSetSessionStatus_(payload) {
  const name = String(payload.sessionName || "").trim();
  if (!name || normalize_(name) === "admin") throw new Error("Le compte ADMIN ne peut pas être désactivé.");
  const active = payload.active === true;
  const sh = ensureSessionsSheet_();
  const rows = sh.getDataRange().getDisplayValues();
  for (let i = 1; i < rows.length; i++) {
    if (normalize_(rows[i][0]) === normalize_(name)) {
      sh.getRange(i + 1, 4).setValue(active ? "ACTIVE" : "INACTIVE");
      sh.getRange(i + 1, 6).setValue(Utilities.formatDate(new Date(), CONFIG.TIMEZONE, "yyyy-MM-dd HH:mm:ss"));
      return { message: active ? "Session activée. L’utilisateur peut se reconnecter." : "Session désactivée. Les accès sont immédiatement bloqués." };
    }
  }
  throw new Error("Session introuvable.");
}

function adminSetSessionWritePermission_(payload) {
  const name = String(payload.sessionName || "").trim();
  if (!name || normalize_(name) === "admin") throw new Error("Nom de session invalide.");
  const sh = ensureSessionsSheet_();
  const rows = sh.getDataRange().getDisplayValues();
  for (let i = 1; i < rows.length; i++) {
    if (normalize_(rows[i][0]) === normalize_(name)) {
      const canWrite = payload.canWrite === true;
      sh.getRange(i + 1, 7).setValue(canWrite ? "OUI" : "NON");
      return { message: canWrite ? "Saisie activée pour cette session." : "Session passée en lecture seule." };
    }
  }
  throw new Error("Session introuvable.");
}

function adminDeleteSession_(payload) {
  const name = String(payload.sessionName || "").trim();
  if (!name || normalize_(name) === "admin") throw new Error("Le compte ADMIN ne peut pas être supprimé.");
  const sh = ensureSessionsSheet_(); const rows = sh.getDataRange().getDisplayValues();
  for (let i = 1; i < rows.length; i++) {
    if (normalize_(rows[i][0]) === normalize_(name)) { sh.deleteRow(i + 1); return { message: "Session supprimée." }; }
  }
  throw new Error("Session introuvable.");
}

function adminResetSessionPassword_(payload) {
  const name = String(payload.sessionName || "").trim();
  if (!name || normalize_(name) === "admin") throw new Error("Nom de session invalide.");
  const sh = ensureSessionsSheet_(); const rows = sh.getDataRange().getDisplayValues();
  for (let i = 1; i < rows.length; i++) {
    if (normalize_(rows[i][0]) === normalize_(name)) {
      const now = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, "yyyy-MM-dd HH:mm:ss");
      sh.getRange(i + 1, 2, 1, 5).setValues([["", "", rows[i][3] || "ACTIVE", rows[i][4] || now, now]]);
      return { message: "Mot de passe réinitialisé. Le titulaire devra en choisir un nouveau." };
    }
  }
  throw new Error("Session introuvable.");
}

function getServices_() {
  const data = getPersonnelData_();
  const set = {};
  data.forEach(e => { if (e.service) set[String(e.service).trim()] = true; });
  return Object.keys(set).sort();
}
function getPersonnelData_() {
  const sh = getSpreadsheet_().getSheetByName(CONFIG.PERSONNEL_SHEET);
  if (!sh) throw new Error("Onglet Personnel introuvable.");
  const v = sh.getDataRange().getDisplayValues(); if (v.length < 2) return [];
  const h = headerMap_(v[0]); const cm = findColumn_(h,["Mat.","Mat","N° Matricule","Numero matricule"]);
  const cn = findColumn_(h,["Matricule","Nom et Prénom","Nom et Prenom","Nom complet","Nom"]);
  const cs = findColumn_(h,["Service"]); const ca = findColumn_(h,["Aéroport","Aeroport"]);
  const cf = findColumn_(h,["Fonction","Poste"]); const out=[];
  for(let i=1;i<v.length;i++){ if(cm<0||!v[i][cm])continue; out.push({matricule:String(v[i][cm]).trim(),nomPrenom:cn>=0?v[i][cn]:"",service:cs>=0?v[i][cs]:"",aeroport:ca>=0?v[i][ca]:"",fonction:cf>=0?v[i][cf]:""}); }
  return out;
}
function admListManagers_() {
  return ensureSessionsSheet_().getDataRange().getDisplayValues().slice(1).filter(r=>r[0]&&(r[7]||"")==="MANAGER").map(r=>({name:r[0],service:r[8]||"",status:r[3]||"ACTIVE",passwordSet:!!r[2]}));
}
function admCreateManager_(payload) {
  const name=String(payload.sessionName||"").trim(), service=String(payload.service||"").trim();
  if(!name||name.length>80||normalize_(name)==="admin")throw new Error("Nom du Manager invalide.");
  if(!service||getServices_().every(s=>normalize_(s)!==normalize_(service)))throw new Error("Service invalide : choisissez un service existant dans Personnel.");
  const sh=ensureSessionsSheet_(), rows=sh.getDataRange().getDisplayValues();
  if(rows.slice(1).some(r=>normalize_(r[0])===normalize_(name)))throw new Error("Ce compte existe déjà.");
  const now=Utilities.formatDate(new Date(),CONFIG.TIMEZONE,"yyyy-MM-dd HH:mm:ss");
  sh.appendRow([name,"","","ACTIVE",now,now,"NON","MANAGER",service,REQUEST_USER_]);
  return {message:"Compte Manager créé et rattaché au service « "+service+" ». Il définira son mot de passe à la première connexion."};
}
function admDeleteManager_(payload) {
  const name=String(payload.sessionName||"").trim(), sh=ensureSessionsSheet_(), rows=sh.getDataRange().getDisplayValues();
  for(let i=1;i<rows.length;i++)if(normalize_(rows[i][0])===normalize_(name)&&rows[i][7]==="MANAGER"){sh.deleteRow(i+1);return {message:"Compte Manager supprimé."};}
  throw new Error("Manager introuvable.");
}
function admSetManagerStatus_(payload) {
  const name=String(payload.sessionName||"").trim(), sh=ensureSessionsSheet_(), rows=sh.getDataRange().getDisplayValues();
  for(let i=1;i<rows.length;i++)if(normalize_(rows[i][0])===normalize_(name)&&rows[i][7]==="MANAGER"){
    const active=payload.active===true;
    sh.getRange(i+1,4).setValue(active?"ACTIVE":"INACTIVE");
    sh.getRange(i+1,6).setValue(Utilities.formatDate(new Date(),CONFIG.TIMEZONE,"yyyy-MM-dd HH:mm:ss"));
    return {message:active?"Compte Manager activé.":"Compte Manager désactivé. Son accès est bloqué."};
  }
  throw new Error("Manager introuvable.");
}
function admResetManagerPassword_(payload) {
  const name=String(payload.sessionName||"").trim(), sh=ensureSessionsSheet_(), rows=sh.getDataRange().getDisplayValues();
  for(let i=1;i<rows.length;i++)if(normalize_(rows[i][0])===normalize_(name)&&rows[i][7]==="MANAGER"){
    const now=Utilities.formatDate(new Date(),CONFIG.TIMEZONE,"yyyy-MM-dd HH:mm:ss");
    sh.getRange(i+1,2,1,5).setValues([["","",rows[i][3]||"ACTIVE",rows[i][4]||now,now]]);
    return {message:"Mot de passe Manager réinitialisé. Il devra en choisir un nouveau à sa prochaine connexion."};
  }
  throw new Error("Manager introuvable.");
}
// Google Sheets peut renvoyer une case cochée sous TRUE, VRAI, 1 ou booléen.
function isTrueFlag_(value) {
  if (value === true || value === 1) return true;
  const v = String(value == null ? "" : value).trim().toUpperCase();
  return ["TRUE", "VRAI", "1", "YES", "OUI"].includes(v);
}

function admGetAbsenceWorkspace_(payload){
  // One JSONP/API call and one attendance-sheet read for both Manager tables.
  const values=ensureAttendanceSheet_().getDataRange().getDisplayValues();
  const people=getPersonnelIndex_();
  const sessionRows=ensureSessionsSheet_().getDataRange().getDisplayValues();
  const sessionRoles={};
  for(let i=1;i<sessionRows.length;i++) sessionRoles[normalize_(sessionRows[i][0])]=String(sessionRows[i][7]||"ENTRY").toUpperCase();
  const shared={values:values,people:people,sessionRoles:sessionRoles};
  const date=normalizeDate_(payload.date||getToday_());
  return {
    absences:admGetEntryReturns_({date:date},shared),
    presence:getAttendanceHistory({date:date},shared)
  };
}

function admGetEntryReturns_(payload, shared){
  const target=normalizeDate_(payload.date||getToday_());
  const values=shared&&shared.values?shared.values:ensureAttendanceSheet_().getDataRange().getDisplayValues();
  const rows=values.slice(1);
  const people=shared&&shared.people?shared.people:getPersonnelIndex_();

  // Build role lookup once. Legacy rows without an explicit creator role
  // previously caused a Sessions-sheet read for every inspected row.
  const sessionRoles=(shared&&shared.sessionRoles)?shared.sessionRoles:(()=>{
    const sessionRows=ensureSessionsSheet_().getDataRange().getDisplayValues();
    const map={};
    for(let i=1;i<sessionRows.length;i++) map[normalize_(sessionRows[i][0])]=String(sessionRows[i][7]||"ENTRY").toUpperCase();
    return map;
  })();
  const ownerRole=row=>{
    const explicit=String(row[9]||"").trim().toUpperCase();
    if(explicit)return explicit;
    const owner=String(row[8]||"").trim();
    return owner?(sessionRoles[normalize_(owner)]||"ENTRY"):"ENTRY";
  };

  // Index ABS and IMP rows by matricule in one pass: O(n), not repeated O(n²) scans.
  const absByMat={}, impByMat={};
  rows.forEach(r=>{
    const mat=normalizeMatricule_(r[1]);
    if(!mat)return;
    const status=String(r[6]||"").toUpperCase(), role=ownerRole(r), date=normalizeDate_(r[0]);
    if(status==="ABS"&&role==="ADM") (absByMat[mat]||(absByMat[mat]=[])).push({row:r,date});
    if(status==="IMP"&&role==="ENTRY") (impByMat[mat]||(impByMat[mat]=[])).push({row:r,date});
  });
  Object.keys(absByMat).forEach(k=>absByMat[k].sort((a,b)=>a.date.localeCompare(b.date)));
  Object.keys(impByMat).forEach(k=>impByMat[k].sort((a,b)=>a.date.localeCompare(b.date)));

  const out=[];
  Object.keys(absByMat).forEach(keyMat=>{
    const person=people[keyMat];
    if(!person||normalize_(person.service||"")!==normalize_(REQUEST_SERVICE_))return;
    const absences=absByMat[keyMat], returns=impByMat[keyMat]||[];
    absences.forEach((entry,index)=>{
      const r=entry.row,start=entry.date;
      if(!start||start>target)return;
      const nextAbsence=absences[index+1]?absences[index+1].date:"9999-12-31";
      let ret=null;
      for(let j=0;j<returns.length;j++){
        if(returns[j].date>start&&returns[j].date<nextAbsence&&returns[j].date<=target){ret=returns[j];break;}
      }
      const returnDate=ret?ret.date:"";
      const endDate=returnDate?(()=>{const d=new Date(returnDate+"T00:00:00Z");d.setUTCDate(d.getUTCDate()-1);return Utilities.formatDate(d,"UTC","yyyy-MM-dd");})():"";
      out.push({startDate:start,endDate:endDate,returnDate: returnDate,matricule:String(r[1]||"").trim(),name:r[2]||"",
        absenceType:r[14]||"",typeValidated:isTrueFlag_(r[16]),typeValidatedAt:r[17]||"",
        returnValidated:isTrueFlag_(r[18]),returnValidatedAt:r[19]||"",returnValidatedBy:r[20]||""});
    });
  });
  return out.sort((a,b)=>b.startDate.localeCompare(a.startDate));
}
function admValidateEntryReturn_(payload){
  const start=normalizeDate_(payload.absenceDate||""),mat=String(payload.matricule||"").trim();
  const type=String(payload.absenceType||"").trim();
  const allowed=["Prolongation Accordée","Maladie","Absence irrégulière","Formation/mission","Retour sans passer par la réception"];
  if(!start||!mat||allowed.indexOf(type)<0) throw new Error("Données de classification invalides.");
  const person=getPersonnelIndex_()[normalizeMatricule_(mat)];
  if(!person || normalize_(person.service||"")!==normalize_(REQUEST_SERVICE_)) throw new Error("Cet agent n’appartient pas au service affecté à ce Manager.");
  const lock=LockService.getScriptLock();lock.waitLock(10000);
  try{
    const sh=ensureAttendanceSheet_(),rows=sh.getDataRange().getDisplayValues();
    for(let i=1;i<rows.length;i++){
      const r=rows[i];
      if(normalizeDate_(r[0])===start&&normalizeMatricule_(r[1])===normalizeMatricule_(mat)&&String(r[6]||"").toUpperCase()==="ABS"&&attendanceOwnerRole_(r)==="ADM"){
        const processed=Utilities.formatDate(new Date(),CONFIG.TIMEZONE,"yyyy-MM-dd HH:mm:ss");
        sh.getRange(i+1,15,1,4).setValues([[type,"","TRUE",processed]]);
        SpreadsheetApp.flush();
        const saved=sh.getRange(i+1,15,1,4).getDisplayValues()[0];
        if(String(saved[0]||"").trim()!==type || !isTrueFlag_(saved[2])){
          throw new Error("La classification n’a pas été enregistrée correctement dans la feuille Pointages.");
        }
        return {message:"Type d’absence initial enregistré et validé.",typeValidated:true};
      }
    }
    throw new Error("Enregistrement ABS d'origine introuvable.");
  } finally {lock.releaseLock();}
}
function admApproveEntryReturn_(payload){
  const start=normalizeDate_(payload.absenceDate||""),mat=String(payload.matricule||"").trim(),keyMat=normalizeMatricule_(mat);
  if(!start||!mat||!keyMat) throw new Error("Date d’absence et matricule obligatoires.");
  const person=getPersonnelIndex_()[keyMat];
  if(!person || normalize_(person.service||"")!==normalize_(REQUEST_SERVICE_)) throw new Error("Cet agent n’appartient pas au service affecté à ce Manager.");
  const lock=LockService.getScriptLock();lock.waitLock(10000);
  try{
    const sh=ensureAttendanceSheet_(),rows=sh.getDataRange().getDisplayValues();
    let absenceRow=-1, absenceValues=null;
    for(let i=1;i<rows.length;i++){
      const r=rows[i];
      if(normalizeDate_(r[0])===start&&normalizeMatricule_(r[1])===keyMat&&String(r[6]||"").toUpperCase()==="ABS"&&attendanceOwnerRole_(r)==="ADM"){
        absenceRow=i+1;absenceValues=r;break;
      }
    }
    if(absenceRow<0) throw new Error("Enregistrement ABS d'origine introuvable.");
    if(!String(absenceValues[14]||"").trim() || !isTrueFlag_(absenceValues[16])) throw new Error("Veuillez d’abord choisir et valider le type d’absence initial.");
    const nextAbsence=rows.slice(1).filter(r=>normalizeMatricule_(r[1])===keyMat&&String(r[6]||"").toUpperCase()==="ABS"&&attendanceOwnerRole_(r)==="ADM"&&normalizeDate_(r[0])>start)
      .map(r=>normalizeDate_(r[0])).sort()[0]||"9999-12-31";
    const entryReturn=rows.slice(1).filter(r=>normalizeMatricule_(r[1])===keyMat&&String(r[6]||"").toUpperCase()==="IMP"&&attendanceOwnerRole_(r)==="ENTRY"&&normalizeDate_(r[0])>start&&normalizeDate_(r[0])<nextAbsence)
      .sort((a,b)=>normalizeDate_(a[0]).localeCompare(normalizeDate_(b[0])))[0];
    if(!entryReturn) throw new Error("Aucun retour IMP saisi par ENTRY pour cette période d’absence.");
    const returnDate=normalizeDate_(entryReturn[0]);
    const processed=Utilities.formatDate(new Date(),CONFIG.TIMEZONE,"yyyy-MM-dd HH:mm:ss");
    if(isTrueFlag_(absenceValues[18])){
      return {message:"Ce retour est déjà validé.",returnValidated:true,returnDate:returnDate,alreadyValidated:true};
    }
    sh.getRange(absenceRow,19,1,3).setValues([["TRUE",processed,REQUEST_USER_]]);
    SpreadsheetApp.flush();
    const check=sh.getRange(absenceRow,19,1,3).getDisplayValues()[0];
    if(!isTrueFlag_(check[0]) || String(check[2]||"").trim()!==String(REQUEST_USER_||"").trim()){
      throw new Error("Échec de vérification : la validation du retour n’a pas été écrite dans les colonnes S:U de la ligne ABS.");
    }
    return {message:"Retour de l’agent validé par le Manager. Date de reprise : "+returnDate,returnValidated:true,returnDate:returnDate};
  } finally {lock.releaseLock();}
}

function ensureConfirmationsSheet_(){
  const ss=getSpreadsheet_();let sh=ss.getSheetByName("Confirmations ABS");
  if(!sh){sh=ss.insertSheet("Confirmations ABS");sh.appendRow(["Date","Matricule","Service","Manager","Date confirmation"]);sh.setFrozenRows(1);}
  return sh;
}
function getManagerAbsQueue_(payload){
  const date=normalizeDate_(payload.date||getToday_()), personnel=getPersonnelIndex_();
  const rows=ensureAttendanceSheet_().getDataRange().getDisplayValues();
  const attendance=rows.slice(1);
  return attendance.filter(r=>String(r[6]).toUpperCase()==="ABS" && attendanceOwnerRole_(r)==="ADM" && normalizeDate_(r[0])<=date && normalize_(personnel[normalizeMatricule_(r[1])]?.service||"")===normalize_(REQUEST_SERVICE_)).map(r=>{
    const absenceDate=normalizeDate_(r[0]);
    // La reprise est saisie par ENTRY avec le code IMP. Cette saisie est prioritaire
    // sur une date de retour éventuellement renseignée manuellement par Manager.
    const entryReturn=attendance.filter(x=>String(x[1]).trim()===String(r[1]).trim() && String(x[6]).toUpperCase()==="IMP" && attendanceOwnerRole_(x)==="ENTRY" && normalizeDate_(x[0])>absenceDate && normalizeDate_(x[0])<=date)
      .sort((a,b)=>normalizeDate_(a[0]).localeCompare(normalizeDate_(b[0])))[0];
    const entryReturnDate=entryReturn?normalizeDate_(entryReturn[0]):"";
    return {
      date:absenceDate,matricule:r[1],nomPrenom:r[2],service:REQUEST_SERVICE_,
      managerStatus:entryReturnDate?"PRESENT_ON_SITE":(r[10]||""),
      returnDate:entryReturnDate||normalizeDate_(r[11]||""),
      returnSource:entryReturnDate?"ENTRY":"MANAGER",
      returnMarker:entryReturnDate?"IMP":"",
      manager:r[12]||""
    };
  });
}
function confirmManagerAbs_(payload){
  const date=normalizeDate_(payload.date||""), mat=String(payload.matricule||"").trim();
  const choice=String(payload.managerStatus||"ABSENCE_CONFIRMED").toUpperCase();
  const returnDate=normalizeDate_(payload.returnDate||"");
  if(!date||!mat)throw new Error("Date et matricule obligatoires.");
  if(["ABSENCE_CONFIRMED","PRESENT_ON_SITE"].indexOf(choice)<0)throw new Error("Choix Manager invalide.");
  if(choice==="PRESENT_ON_SITE" && !returnDate)throw new Error("Veuillez saisir la date de retour sur site.");
  if(choice==="PRESENT_ON_SITE" && returnDate<date)throw new Error("La date de retour ne peut pas précéder la date d'absence.");
  const info=getPersonnelIndex_()[normalizeMatricule_(mat)];if(!info||normalize_(info.service)!==normalize_(REQUEST_SERVICE_))throw new Error("Employé hors du service affecté à ce Manager.");
  const lock=LockService.getScriptLock();lock.waitLock(10000);
  try {
    const sh=ensureAttendanceSheet_(), rows=sh.getDataRange().getDisplayValues();
    for(let i=1;i<rows.length;i++){
      if(normalizeDate_(rows[i][0])===date&&String(rows[i][1]).trim()===mat&&String(rows[i][6]).toUpperCase()==="ABS"){
        const processedAt=Utilities.formatDate(new Date(),CONFIG.TIMEZONE,"yyyy-MM-dd HH:mm:ss");
        sh.getRange(i+1,11,1,4).setValues([[choice,choice==="PRESENT_ON_SITE"?returnDate:"",REQUEST_USER_,processedAt]]);
        if(choice==="PRESENT_ON_SITE") {
          const existing={};
          rows.slice(1).forEach(r=>{if(String(r[1]).trim()===mat)existing[normalizeDate_(r[0])]=true;});
          const start=new Date(date+"T00:00:00Z");
          const end=new Date(returnDate+"T00:00:00Z");
          const toAdd=[];
          for(let cursor=new Date(start.getTime()+86400000);cursor<end;cursor=new Date(cursor.getTime()+86400000)){
            const day=Utilities.formatDate(cursor,"UTC","yyyy-MM-dd");
            if(!existing[day]) toAdd.push([day,mat,rows[i][2],rows[i][3],rows[i][4],rows[i][5],"ABS",processedAt,"MANAGER:"+REQUEST_USER_,"MANAGER","","",REQUEST_USER_,processedAt]);
          }
          if(toAdd.length) sh.getRange(sh.getLastRow()+1,1,toAdd.length,14).setValues(toAdd);
        }
        return {message:choice==="PRESENT_ON_SITE"?"Retour sur site enregistré. Les journées entre le début de l'absence et la veille du retour ont été enregistrées comme ABS (sans écraser les pointages déjà existants).":"Absence confirmée avec succès."};
      }
    }
    throw new Error("Aucune absence ABS trouvée pour cet employé à cette date.");
  } finally {lock.releaseLock();}
}

function ensureModificationRequestsSheet_(){
  const ss=getSpreadsheet_(); let sh=ss.getSheetByName("Demandes modification");
  if(!sh){sh=ss.insertSheet("Demandes modification");sh.appendRow(["ID","Date","Matricule","Nom et Prénom","Service","Manager","Motif","Statut","Date demande","Traité par","Date traitement"]);sh.setFrozenRows(1);}
  return sh;
}
function managerCreateModificationRequest_(p){
  const date=normalizeDate_(p.date||getToday_()),mat=String(p.matricule||"").trim(),reason=String(p.reason||"").trim();
  if(!mat||reason.length<5)throw new Error("Motif obligatoire (5 caractères minimum).");
  const info=getPersonnelIndex_()[normalizeMatricule_(mat)]; if(!info||normalize_(info.service)!==normalize_(REQUEST_SERVICE_))throw new Error("Employé hors du service affecté.");
  const a=ensureAttendanceSheet_().getDataRange().getDisplayValues(), rec=a.slice(1).find(r=>normalizeDate_(r[0])===date&&String(r[1]).trim()===mat);
  if(!rec)throw new Error("Aucun pointage trouvé pour cet employé à cette date.");
  ensureModificationRequestsSheet_().appendRow([Utilities.getUuid(),date,mat,rec[2],REQUEST_SERVICE_,REQUEST_USER_,reason,"EN ATTENTE",Utilities.formatDate(new Date(),CONFIG.TIMEZONE,"yyyy-MM-dd HH:mm:ss"),"",""]);
  return {message:"Demande transmise à la session ADM."};
}
function admListModificationRequests_(){
  return ensureModificationRequestsSheet_().getDataRange().getDisplayValues().slice(1).filter(r=>r[0]).reverse().map(r=>({id:r[0],date:r[1],matricule:r[2],nomPrenom:r[3],service:r[4],manager:r[5],reason:r[6],status:r[7]}));
}
function admResolveModificationRequest_(p){
  const id=String(p.id||""),sh=ensureModificationRequestsSheet_(),rows=sh.getDataRange().getDisplayValues();
  for(let i=1;i<rows.length;i++)if(rows[i][0]===id){if(rows[i][7]!=="EN ATTENTE")return {message:"Demande déjà traitée."};sh.getRange(i+1,8,1,3).setValues([["TRAITÉ",REQUEST_USER_,Utilities.formatDate(new Date(),CONFIG.TIMEZONE,"yyyy-MM-dd HH:mm:ss")]]);return {message:"Demande clôturée. Effectuez toute correction nécessaire dans les pointages."};}
  throw new Error("Demande introuvable.");
}

function getSpreadsheet_() {
  return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
}

function normalize_(value) {
  return String(value == null ? "" : value).trim().toLowerCase()
    .normalize("NFD").replace(/[\u0300-\u036f]/g, "");
}

function headerMap_(headers) {
  const map = {};
  headers.forEach(function (header, index) {
    map[normalize_(header)] = index;
  });
  return map;
}

function findColumn_(map, aliases) {
  for (let i = 0; i < aliases.length; i++) {
    const key = normalize_(aliases[i]);
    if (Object.prototype.hasOwnProperty.call(map, key)) return map[key];
  }
  return -1;
}

/** قراءة قاعدة الموظفين من ورقة Personnel. */
function getPersonnelData() {
  const sheet = getSpreadsheet_().getSheetByName(CONFIG.PERSONNEL_SHEET);
  if (!sheet) throw new Error('Onglet "' + CONFIG.PERSONNEL_SHEET + '" introuvable.');

  const values = sheet.getDataRange().getDisplayValues();
  if (values.length < 2) return { employees: [], count: 0 };

  const headers = headerMap_(values[0]);
  const cMat = findColumn_(headers, ["Mat.", "Mat", "N° Matricule", "Numero matricule"]);
  // Dans cet onglet, la colonne B est intitulée « Matricule » mais contient le nom complet.
  const cName = findColumn_(headers, ["Matricule", "Nom et Prénom", "Nom et Prenom", "Nom & Prénom", "Nom complet", "Nom"]);
  const cFirst = findColumn_(headers, ["Prénom", "Prenom"]);
  const cFunction = findColumn_(headers, ["Fonction", "Poste", "Emploi"]);
  const cAirport = findColumn_(headers, ["Aéroport", "Aeroport", "Airport"]);
  const cService = findColumn_(headers, ["Service"]);

  if (cMat < 0) throw new Error('Colonne "Mat." introuvable dans Personnel.');
  if (cName < 0) throw new Error('Colonne "Nom" ou "Nom et Prénom" introuvable dans Personnel.');

  const employees = [];
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const matricule = String(row[cMat] || "").trim();
    if (!matricule) continue;

    let fullName = String(row[cName] || "").trim();
    if (cFirst >= 0 && cFirst !== cName) {
      fullName = [fullName, String(row[cFirst] || "").trim()].filter(Boolean).join(" ");
    }

    employees.push({
      matricule: matricule,
      nomPrenom: fullName,
      fonction: cFunction >= 0 ? row[cFunction] : "",
      aeroport: cAirport >= 0 ? row[cAirport] : "",
      service: cService >= 0 ? row[cService] : ""
    });
  }
  const scoped = REQUEST_ROLE_ === "MANAGER" ? employees.filter(e => normalize_(e.service) === normalize_(REQUEST_SERVICE_)) : employees;
  return { employees: scoped, count: scoped.length };
}

/** إنشاء ورقة Pointages عند أول استعمال. */
function ensureAttendanceSheet_() {
  const ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(CONFIG.ATTENDANCE_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.ATTENDANCE_SHEET);
    sheet.appendRow([
      "Date", "Matricule", "Nom et Prénom", "Fonction", "Aéroport",
      "Division", "Statut", "Dernière modification", "Utilisateur", "Rôle créateur",
      "Statut Manager", "Date retour sur site", "Manager", "Date traitement Manager"
    ]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, 13)
      .setFontWeight("bold")
      .setBackground("#172554")
      .setFontColor("#ffffff");
  }
  const requiredHeaders = ["Rôle créateur", "Statut Manager", "Date retour sur site", "Manager", "Date traitement Manager", "Type absence", "Motif autre absence", "Type absence validé par ADM", "Date validation type absence", "Retour validé par ADM", "Date validation retour", "Session ADM validation retour"];
  requiredHeaders.forEach((header, i) => {
    const col = 10 + i;
    if (!String(sheet.getRange(1, col).getDisplayValue() || "").trim()) sheet.getRange(1, col).setValue(header);
  });
  return sheet;
}

function getToday_() {
  return Utilities.formatDate(new Date(), CONFIG.TIMEZONE, "yyyy-MM-dd");
}

/** إحصائيات لوحة التحكم لتاريخ محدد. */
function getDashboard(date) {
  const targetDate = normalizeDate_(date || getToday_());
  const values = ensureAttendanceSheet_().getDataRange().getDisplayValues();
  const personnel = getPersonnelIndex_();
  const records = values.slice(1).filter(function (row) {
    if (normalizeDate_(row[0]) !== targetDate) return false;
    if (REQUEST_ROLE_ === "MANAGER") return normalize_(personnel[normalizeMatricule_(row[1])]?.service || "") === normalize_(REQUEST_SERVICE_);
    return true;
  });

  const stats = { total: records.length, ok: 0, abs: 0, imp: 0, managerConfirmed: 0, managerPresent: 0 };
  const allRows = values.slice(1);
  records.forEach(function (row) {
    let status = String(row[6] || "").trim().toUpperCase();
    // Le retour IMP saisi par ENTRY n'est compté comme reprise effective
    // qu'après validation explicite par ADM sur la fiche ABS d'origine.
    if (status === "IMP" && attendanceOwnerRole_(row) === "ENTRY") {
      const returnDate = normalizeDate_(row[0]), mat = String(row[1] || "").trim();
      const approved = allRows.some(function(absRow) {
        if (normalizeMatricule_(absRow[1]) !== normalizeMatricule_(mat) ||
            String(absRow[6] || "").toUpperCase() !== "ABS" ||
            attendanceOwnerRole_(absRow) !== "ADM") return false;
        const absenceDate = normalizeDate_(absRow[0]);
        if (!absenceDate || absenceDate >= returnDate) return false;
        const nextAbsence = allRows.filter(function(other) {
          return normalizeMatricule_(other[1]) === normalizeMatricule_(mat) &&
            String(other[6] || "").toUpperCase() === "ABS" &&
            attendanceOwnerRole_(other) === "ADM" &&
            normalizeDate_(other[0]) > absenceDate;
        }).map(function(other) { return normalizeDate_(other[0]); }).sort()[0] || "9999-12-31";
        return returnDate < nextAbsence && isTrueFlag_(absRow[18]);
      });
      if (!approved) status = "ABS";
    }
    if (status === "OK") stats.ok++;
    else if (status === "ABS") stats.abs++;
    else if (status === "IMP") stats.imp++;
    if (row[10] === "ABSENCE_CONFIRMED") stats.managerConfirmed++;
    if (row[10] === "PRESENT_ON_SITE") stats.managerPresent++;
  });
  if (REQUEST_ROLE_ !== "ADMIN" && REQUEST_ROLE_ !== "ADM") { stats.managerConfirmed = 0; stats.managerPresent = 0; }
  return { date: targetDate, stats: stats };
}

/** تسجيل الحضور أو تحديث سجل الموظف في اليوم نفسه دون تكرار. */
function saveAttendance(payload) {
  payload = payload || {};
  const matricule = String(payload.matricule || "").trim();
  if (!matricule) throw new Error("Matricule obligatoire.");

  const status = String(payload.statut || "").trim().toUpperCase();
  if (["ABS", "IMP", "OK"].indexOf(status) === -1) {
    throw new Error("Statut invalide. Valeurs autorisées : ABS, IMP, OK.");
  }
  // Une absence ABS ne peut être créée que par une session ADM.
  if (status === "ABS" && REQUEST_ROLE_ !== "ADM") {
    throw new Error("Le statut ABS est réservé exclusivement aux sessions ADM.");
  }

  const date = normalizeDate_(payload.date || getToday_());
  const employee = getPersonnelData().employees.find(function (item) {
    return normalizeMatricule_(item.matricule) === normalizeMatricule_(matricule);
  });
  if (!employee) throw new Error("Matricule introuvable dans la base du personnel.");

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = ensureAttendanceSheet_();
    const values = sheet.getDataRange().getDisplayValues();
    let targetRow = -1;

    for (let i = 1; i < values.length; i++) {
      if (normalizeDate_(values[i][0]) === date && normalizeMatricule_(values[i][1]) === normalizeMatricule_(matricule)) {
        targetRow = i + 1;
        break;
      }
    }

    const now = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, "yyyy-MM-dd HH:mm:ss");
    let user = REQUEST_USER_ || "";
    if (!user) { try { user = Session.getActiveUser().getEmail() || ""; } catch (ignore) {} }

    const row = [
      date, employee.matricule, employee.nomPrenom, employee.fonction,
      employee.aeroport, employee.division, status, now, user, REQUEST_ROLE_
    ];

    if (targetRow > 0) {
      if (date !== getToday_()) {
        throw new Error("Modification refusée : seuls les pointages du jour peuvent être modifiés.");
      }
      assertAttendanceOwnership_(values[targetRow - 1], "Modification");
      sheet.getRange(targetRow, 1, 1, row.length).setValues([row]);
      return { success: true, action: "updated", message: "Le pointage du jour a été mis à jour." };
    }

    sheet.appendRow(row);
    return { success: true, action: "created", message: "Pointage enregistré avec succès." };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Modifier le statut d'un pointage : uniquement pour la date du jour.
 * La règle est vérifiée côté serveur, pas seulement dans l'interface.
 */
function updateAttendance(payload) {
  payload = payload || {};
  const matricule = String(payload.matricule || "").trim();
  const date = normalizeDate_(payload.date || "");
  const status = String(payload.statut || "").trim().toUpperCase();
  if (!matricule || !date) throw new Error("Matricule et date obligatoires.");
  if (date !== getToday_()) throw new Error("Modification refusée : seuls les pointages du jour sont modifiables.");
  if (["ABS", "IMP", "OK"].indexOf(status) === -1) throw new Error("Statut invalide.");
  if (status === "ABS" && REQUEST_ROLE_ !== "ADM") throw new Error("Le statut ABS est réservé exclusivement aux sessions ADM.");

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = ensureAttendanceSheet_();
    const values = sheet.getDataRange().getDisplayValues();
    for (let i = 1; i < values.length; i++) {
      if (normalizeDate_(values[i][0]) === date && normalizeMatricule_(values[i][1]) === normalizeMatricule_(matricule)) {
        assertAttendanceOwnership_(values[i], "Modification");
        const rowNumber = i + 1;
        const now = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, "yyyy-MM-dd HH:mm:ss");
        let user = REQUEST_USER_ || "";
        if (!user) { try { user = Session.getActiveUser().getEmail() || ""; } catch (ignore) {} }
        sheet.getRange(rowNumber, 7).setValue(status);
        sheet.getRange(rowNumber, 8).setValue(now);
        sheet.getRange(rowNumber, 9).setValue(user);
        return { success: true, message: "Le pointage du jour a été modifié avec succès." };
      }
    }
    throw new Error("Pointage du jour introuvable pour ce matricule.");
  } finally {
    lock.releaseLock();
  }
}

/** Supprimer un pointage : uniquement pour la date du jour. */
function deleteAttendance(payload) {
  payload = payload || {};
  const matricule = String(payload.matricule || "").trim();
  const date = normalizeDate_(payload.date || "");
  if (!matricule || !date) throw new Error("Matricule et date obligatoires.");
  if (date !== getToday_()) throw new Error("Suppression refusée : seuls les pointages du jour sont supprimables.");

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = ensureAttendanceSheet_();
    const values = sheet.getDataRange().getDisplayValues();
    for (let i = values.length - 1; i >= 1; i--) {
      if (normalizeDate_(values[i][0]) === date && normalizeMatricule_(values[i][1]) === normalizeMatricule_(matricule)) {
        assertAttendanceOwnership_(values[i], "Suppression");
        sheet.deleteRow(i + 1);
        return { success: true, message: "Le pointage du jour a été supprimé." };
      }
    }
    throw new Error("Pointage du jour introuvable pour ce matricule.");
  } finally {
    lock.releaseLock();
  }
}

/** Index du personnel : Mat. (colonne A) -> Aéroport (C) et Service (D). */
function normalizeMatricule_(value) {
  // Matricule is an employee numeric identifier; ignore spaces and formatting characters.
  return String(value == null ? "" : value).replace(/\D/g, "");
}

function getPersonnelIndex_() {
  const sheet = getSpreadsheet_().getSheetByName(CONFIG.PERSONNEL_SHEET);
  if (!sheet) throw new Error('Onglet "Personnel" introuvable.');
  const values = sheet.getDataRange().getDisplayValues();
  if (values.length < 2) return {};

  const headers = headerMap_(values[0]);
  // Dans Personnel : A = Mat. (identifiant numérique), C = Aéroport, D = service.
  const cMat = findColumn_(headers, ["Mat.", "Mat", "Matricule"]);
  const cAirport = findColumn_(headers, ["Aéroport", "Aeroport", "Airport"]);
  const cService = findColumn_(headers, ["Service"]);

  if (cMat < 0) throw new Error('Colonne "Mat." introuvable dans Personnel.');
  if (cAirport < 0) throw new Error('Colonne "Aéroport" introuvable dans Personnel.');
  if (cService < 0) throw new Error('Colonne "service" introuvable dans Personnel.');

  const index = {};
  for (let i = 1; i < values.length; i++) {
    const key = normalizeMatricule_(values[i][cMat]);
    if (!key) continue;
    index[key] = {
      aeroport: String(values[i][cAirport] || "").trim(),
      service: String(values[i][cService] || "").trim()
    };
  }
  return index;
}

/** سجل تاريخي مع المرشحات. */
function getAttendanceHistory(filters, shared) {
  filters = filters || {};
  const values = shared&&shared.values?shared.values:ensureAttendanceSheet_().getDataRange().getDisplayValues();
  if(values.length<=1)return [];
  const personnel = shared&&shared.people?shared.people:getPersonnelIndex_();
  const sheetHeaders = (values[0] || []).map(h=>normalize_(h));
  const allRows = values.slice(1);

  // Resolve legacy creator roles with one Sessions read, not one read per row.
  const sessionRoles=(shared&&shared.sessionRoles)?shared.sessionRoles:(()=>{
    const sessionRows=ensureSessionsSheet_().getDataRange().getDisplayValues();
    const map={};
    for(let i=1;i<sessionRows.length;i++)map[normalize_(sessionRows[i][0])]=String(sessionRows[i][7]||"ENTRY").toUpperCase();
    return map;
  })();
  const roleOf=row=>{
    const explicit=String(row[9]||"").trim().toUpperCase();
    if(explicit)return explicit;
    const owner=String(row[8]||"").trim();
    return owner?(sessionRoles[normalize_(owner)]||"ENTRY"):"ENTRY";
  };

  // Pre-index absences and ENTRY returns by employee and sort once.
  const absByMat={}, impByMat={};
  allRows.forEach(row=>{
    const key=normalizeMatricule_(row[1]);if(!key)return;
    const status=String(row[6]||"").toUpperCase(),role=roleOf(row),date=normalizeDate_(row[0]);
    if(status==="ABS"&&role==="ADM")(absByMat[key]||(absByMat[key]=[])).push({row,date});
    if(status==="IMP"&&role==="ENTRY")(impByMat[key]||(impByMat[key]=[])).push({row,date});
  });
  Object.keys(absByMat).forEach(k=>absByMat[k].sort((a,b)=>a.date.localeCompare(b.date)));
  Object.keys(impByMat).forEach(k=>impByMat[k].sort((a,b)=>a.date.localeCompare(b.date)));

  const filtered=allRows.filter(row=>{
    const key=normalizeMatricule_(row[1]),info=personnel[key]||{};
    if(REQUEST_ROLE_==="MANAGER"&&normalize_(info.service||"")!==normalize_(REQUEST_SERVICE_))return false;
    if(REQUEST_ROLE_==="ENTRY"&&String(row[6]||"").toUpperCase()==="ABS")return false;
    if(filters.date&&normalizeDate_(row[0])!==normalizeDate_(filters.date))return false;
    if(filters.statut&&String(row[6]||"").toUpperCase()!==String(filters.statut).toUpperCase())return false;
    if(filters.service&&normalize_(info.service||"").indexOf(normalize_(filters.service))===-1)return false;
    if(filters.search&&normalize_([row[1],row[2],info.aeroport||"",info.service||""].join(" ")).indexOf(normalize_(filters.search))===-1)return false;
    return true;
  }).reverse().slice(0,500);

  return filtered.map(row=>{
    const key=normalizeMatricule_(row[1]),info=personnel[key]||{};
    const status=String(row[6]||"").toUpperCase(),owner=roleOf(row);
    const absences=absByMat[key]||[],returns=impByMat[key]||[];
    let sourceAbsence=null,isLinkedReturn=false,isAdmAbsence=false;
    if(status==="ABS"&&owner==="ADM"){
      sourceAbsence=row;isAdmAbsence=true;
    }else if(status==="IMP"&&owner==="ENTRY"){
      const recordDate=normalizeDate_(row[0]);
      // The most recent ADM absence before this return owns it; the next absence
      // naturally closes the previous interval.
      for(let i=absences.length-1;i>=0;i--){
        if(absences[i].date<recordDate){sourceAbsence=absences[i].row;isLinkedReturn=true;break;}
      }
    }

    let absenceStartDate="",absenceEndDate="",returnDate="";
    if(sourceAbsence){
      absenceStartDate=normalizeDate_(sourceAbsence[0]);
      const absIndex=absences.findIndex(a=>a.row===sourceAbsence);
      const nextAbsence=absIndex>=0&&absences[absIndex+1]?absences[absIndex+1].date:"9999-12-31";
      if(isLinkedReturn){
        returnDate=normalizeDate_(row[0]);
        const end=new Date(returnDate+"T00:00:00Z");end.setUTCDate(end.getUTCDate()-1);
        absenceEndDate=Utilities.formatDate(end,"UTC","yyyy-MM-dd");
      }else if(isAdmAbsence){
        for(let i=0;i<returns.length;i++)if(returns[i].date>absenceStartDate&&returns[i].date<nextAbsence){
          returnDate=returns[i].date;
          const end=new Date(returnDate+"T00:00:00Z");end.setUTCDate(end.getUTCDate()-1);
          absenceEndDate=Utilities.formatDate(end,"UTC","yyyy-MM-dd");break;
        }
      }
    }
    const metadataRow=sourceAbsence||row;
    return {
      date:normalizeDate_(row[0]),matricule:row[1],nomPrenom:row[2],fonction:row[3],
      aeroport:info.aeroport||row[4]||"",service:info.service||"",statut:row[6],modification:row[7],
      utilisateur:row[8],roleCreateur:owner,
      statutOrigine:sourceAbsence?"Absent":(status==="OK"?"Présent":""),
      dateDebutAbsence:absenceStartDate,dateFinAbsence:absenceEndDate,dateRetourTravail:returnDate,
      statutManager:(REQUEST_ROLE_==="ADMIN"||REQUEST_ROLE_==="ADM"||REQUEST_ROLE_==="MANAGER")?(metadataRow[10]||""):"",
      dateRetour:(REQUEST_ROLE_==="ADMIN"||REQUEST_ROLE_==="ADM"||REQUEST_ROLE_==="MANAGER")?(metadataRow[11]||""):"",
      manager:(REQUEST_ROLE_==="ADMIN"||REQUEST_ROLE_==="ADM"||REQUEST_ROLE_==="MANAGER")?(metadataRow[12]||""):"",
      absenceType:(REQUEST_ROLE_==="ADMIN"||REQUEST_ROLE_==="ADM")?String(metadataRow[14]||""):"",
      typeValidated:(REQUEST_ROLE_==="ADMIN"||REQUEST_ROLE_==="ADM")?isTrueFlag_(metadataRow[16]):false,
      returnValidated:(REQUEST_ROLE_==="ADMIN"||REQUEST_ROLE_==="ADM")?isTrueFlag_(metadataRow[18]):false,
      returnValidatedBy:(REQUEST_ROLE_==="ADMIN"||REQUEST_ROLE_==="ADM")?String(metadataRow[20]||""):"",
      modifiable:normalizeDate_(row[0])===getToday_()&&(REQUEST_ROLE_==="ADMIN"||((REQUEST_ROLE_==="ADM"||REQUEST_ROLE_==="ENTRY")&&owner===REQUEST_ROLE_&&normalize_(String(row[8]||""))===normalize_(REQUEST_USER_)))
    };
  });
}
function getReportData(filters) {
  filters = filters || {};
  const dateFrom = filters.dateFrom ? normalizeDate_(filters.dateFrom) : "";
  const dateTo = filters.dateTo ? normalizeDate_(filters.dateTo) : "";
  const service = normalize_(filters.service || "");
  const airport = normalize_(filters.aeroport || "");
  const status = String(filters.statut || "").trim().toUpperCase();

  const values = ensureAttendanceSheet_().getDataRange().getDisplayValues();
  if (values.length <= 1) return [];

  // Pour la feuille imprimée, Aéroport et Service proviennent de l'onglet Personnel.
  const personnelSheet = getSpreadsheet_().getSheetByName(CONFIG.PERSONNEL_SHEET);
  const personnelByMatricule = {};
  if (personnelSheet) {
    const personnelValues = personnelSheet.getDataRange().getDisplayValues();
    if (personnelValues.length > 1) {
      const personnelHeaders = headerMap_(personnelValues[0]);
      const cPersonnelMat = findColumn_(personnelHeaders, ["Mat.", "Mat", "Matricule", "N° Matricule", "Numero matricule"]);
      const cPersonnelAirport = findColumn_(personnelHeaders, ["Aéroport", "Aeroport", "Airport"]);
      const cPersonnelService = findColumn_(personnelHeaders, ["Service"]);
      if (cPersonnelMat >= 0) {
        for (let p = 1; p < personnelValues.length; p++) {
          const personnelRow = personnelValues[p];
          const personnelMatricule = String(personnelRow[cPersonnelMat] || "").trim();
          if (!personnelMatricule) continue;
          personnelByMatricule[personnelMatricule] = {
            aeroport: cPersonnelAirport >= 0 ? String(personnelRow[cPersonnelAirport] || "") : "",
            service: cPersonnelService >= 0 ? String(personnelRow[cPersonnelService] || "") : ""
          };
        }
      }
    }
  }

  const reportRows = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const date = normalizeDate_(row[0]);
    const rowStatus = String(row[6] || "").trim().toUpperCase();

    if (!date || !String(row[1] || "").trim()) continue;
    const managerInfo = personnelByMatricule[String(row[1] || "").trim()] || null;
    if (REQUEST_ROLE_ === "MANAGER" && normalize_(managerInfo ? managerInfo.service : "") !== normalize_(REQUEST_SERVICE_)) continue;
    if (REQUEST_ROLE_ === "ENTRY" && rowStatus === "ABS") continue;
    const isDirectReturn = rowStatus === "ABS" && isTrueFlag_(row[16]) &&
      normalize_(String(row[14] || "")) === normalize_("Retour sans passer par la réception");
    const directReturnDate = isDirectReturn ? normalizeDate_(row[17] || "") : "";
    const rowInRange = (!dateFrom || date >= dateFrom) && (!dateTo || date <= dateTo);
    const returnInRange = !!directReturnDate && (!dateFrom || directReturnDate >= dateFrom) && (!dateTo || directReturnDate <= dateTo);
    if (!rowInRange && !returnInRange) continue;
    if (status && rowStatus !== status) continue;
    const personnelInfo = personnelByMatricule[String(row[1] || "").trim()] || null;
    if (service && normalize_(personnelInfo ? personnelInfo.service : "").indexOf(service) === -1) continue;
    const reportAirport = personnelInfo ? personnelInfo.aeroport : String(row[4] || "");
    if (airport && normalize_(reportAirport).indexOf(airport) === -1) continue;

    const keyMat = normalizeMatricule_(row[1]);
    let sourceAbsence = null;
    if (rowStatus === "ABS" && attendanceOwnerRole_(row) === "ADM") {
      sourceAbsence = row;
    } else if (rowStatus === "IMP" && attendanceOwnerRole_(row) === "ENTRY") {
      const linked = values.slice(1).filter(function(absRow) {
        if (normalizeMatricule_(absRow[1]) !== keyMat ||
            String(absRow[6] || "").toUpperCase() !== "ABS" ||
            attendanceOwnerRole_(absRow) !== "ADM") return false;
        const absenceDate = normalizeDate_(absRow[0]);
        if (!absenceDate || absenceDate >= date) return false;
        const nextAbsence = values.slice(1).filter(function(other) {
          return normalizeMatricule_(other[1]) === keyMat &&
            String(other[6] || "").toUpperCase() === "ABS" &&
            attendanceOwnerRole_(other) === "ADM" &&
            normalizeDate_(other[0]) > absenceDate;
        }).map(function(other) { return normalizeDate_(other[0]); }).sort()[0] || "9999-12-31";
        return date < nextAbsence;
      }).sort(function(a,b) { return normalizeDate_(b[0]).localeCompare(normalizeDate_(a[0])); });
      sourceAbsence = linked.length ? linked[0] : null;
    }
    const sourceStart = sourceAbsence ? normalizeDate_(sourceAbsence[0]) : "";
    const nextAbsenceForSource = sourceAbsence ? values.slice(1).filter(function(other) {
      return normalizeMatricule_(other[1]) === keyMat &&
        String(other[6] || "").toUpperCase() === "ABS" &&
        attendanceOwnerRole_(other) === "ADM" &&
        normalizeDate_(other[0]) > sourceStart;
    }).map(function(other) { return normalizeDate_(other[0]); }).sort()[0] || "9999-12-31" : "";
    const linkedReturn = sourceAbsence ? values.slice(1).filter(function(other) {
      return normalizeMatricule_(other[1]) === keyMat &&
        String(other[6] || "").toUpperCase() === "IMP" &&
        attendanceOwnerRole_(other) === "ENTRY" &&
        normalizeDate_(other[0]) > sourceStart &&
        normalizeDate_(other[0]) < nextAbsenceForSource;
    }).sort(function(a,b) { return normalizeDate_(a[0]).localeCompare(normalizeDate_(b[0])); })[0] : null;
    const absenceReturnDate = linkedReturn ? normalizeDate_(linkedReturn[0]) : "";
    const absenceEndDate = absenceReturnDate ? (function() {
      const d = new Date(absenceReturnDate + "T00:00:00Z");
      d.setUTCDate(d.getUTCDate() - 1);
      return Utilities.formatDate(d, "UTC", "yyyy-MM-dd");
    })() : "";
    const metadataRow = sourceAbsence || row;
    const observationIndex = (values[0] || []).map(normalize_).findIndex(function(h) {
      return h.indexOf("observation") !== -1 && h.indexOf("manager") !== -1;
    });

    reportRows.push({
      date: date,
      matricule: String(row[1] || ""),
      nomPrenom: String(row[2] || ""),
      fonction: String(row[3] || ""),
      aeroport: reportAirport,
      service: personnelInfo ? personnelInfo.service : "",
      division: String(row[5] || ""),
      statut: rowStatus,
      statutOrigine: sourceAbsence ? "Absent" : (rowStatus === "OK" ? "Présent" : ""),
      dateDebutAbsence: sourceAbsence ? normalizeDate_(sourceAbsence[0]) : "",
      dateFinAbsence: absenceEndDate,
      dateRetourTravail: absenceReturnDate,
      // Métadonnées d'audit enregistrées dans les colonnes H et I.
      dateHeure: String(row[7] || ""),
      session: String(row[8] || ""),
      utilisateur: String(row[8] || ""),
      roleCreateur: attendanceOwnerRole_(row),
      statutManager: (REQUEST_ROLE_ === "ADMIN" || REQUEST_ROLE_ === "ADM" || REQUEST_ROLE_ === "MANAGER") ? String(metadataRow[10] || "") : "",
      dateRetour: (REQUEST_ROLE_ === "ADMIN" || REQUEST_ROLE_ === "ADM" || REQUEST_ROLE_ === "MANAGER") ? (absenceReturnDate || String(metadataRow[11] || "")) : "",
      manager: (REQUEST_ROLE_ === "ADMIN" || REQUEST_ROLE_ === "ADM" || REQUEST_ROLE_ === "MANAGER") ? String(metadataRow[12] || "") : "",
      // Ces métadonnées sont nécessaires à l'agenda : un retour direct
      // est compté comme présence à la date de validation, y compris côté Manager.
      absenceType: String(metadataRow[14] || ""),
      typeValidated: isTrueFlag_(metadataRow[16]),
      typeValidatedAt: normalizeDate_(metadataRow[17] || ""),
      returnValidated: (REQUEST_ROLE_ === "ADMIN" || REQUEST_ROLE_ === "ADM") ? isTrueFlag_(metadataRow[18]) : false,
      returnValidatedBy: (REQUEST_ROLE_ === "ADMIN" || REQUEST_ROLE_ === "ADM") ? String(metadataRow[20] || "") : ""
    });
  }

  reportRows.reverse();
  return reportRows;
}

/** توحيد التاريخ إلى yyyy-MM-dd سواء جاء كنص أو كتاريخ من Sheets. */
function normalizeDate_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, CONFIG.TIMEZONE, "yyyy-MM-dd");
  }
  const text = String(value == null ? "" : value).trim();
  if (!text) return "";

  // yyyy-MM-dd أو yyyy-MM-dd HH:mm:ss
  let match = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (match) return match[1] + "-" + String(match[2]).padStart(2, "0") + "-" + String(match[3]).padStart(2, "0");

  // dd/MM/yyyy
  match = text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (match) return match[3] + "-" + String(match[2]).padStart(2, "0") + "-" + String(match[1]).padStart(2, "0");

  return text;
}
