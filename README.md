# literate-fortnight
Site officiel de l’interdit 
/**
 * L'INTERDIT — Réception des réservations du site web
 * Feuille : "Réservations"
 */
const SHEET_NAME = "Réservations";
const HEADERS = [
  "Référence","Date","Nom","WhatsApp","Email","Code parrain",
  "Offre","Catégorie","Quantité","Transport",
  "Total (FCFA)","À payer (FCFA)","Moyen de paiement","Statut","Source"
];

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.getRange(1,1,1,HEADERS.length)
      .setBackground("#050505").setFontColor("#d4af37").setFontWeight("bold");
    sh.setFrozenRows(1);
  }
  return sh;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const p = (e && e.parameter) ? e.parameter : {};
    // Anti-doublon sur la référence
    const sh = getSheet();
    const refs = sh.getRange(2,1,Math.max(sh.getLastRow()-1,1),1).getValues().flat();
    if (p.reference && refs.indexOf(p.reference) === -1) {
      sh.appendRow([
        p.reference || "", p.date || new Date().toISOString(),
        p.nom || "", p.whatsapp || "", p.email || "", p.parrain || "",
        p.offre || "", p.categorie || "", Number(p.quantite)||1, p.transport || "NON",
        Number(p.total)||0, Number(p.montant_a_payer)||0,
        p.moyen_paiement || "", p.statut || "EN ATTENTE DE PAIEMENT", p.source || "Site web"
      ]);
    }
    return ContentService.createTextOutput(JSON.stringify({ok:true, ref:p.reference}))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ok:false, error:String(err)}))
      .setMimeType(ContentService.MimeType.JSON);
  } finally { lock.releaseLock(); }
}

function doGet() {
  return ContentService.createTextOutput("L'INTERDIT — endpoint actif.")
    .setMimeType(ContentService.MimeType.TEXT);
}

/** À lancer une fois pour créer la feuille + les en-têtes */
function setup() { getSheet(); }
