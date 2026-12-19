/**
 * DÉMO (données fictives) – RÉCEPTION + SUIVI TRACTION
 * Code adapté de l'outil réel : noms anonymisés, aucune donnée réelle.
 */
var NOM_ONGLET_DATA = "Data volumes";
var NOM_ONGLET_LIVE = "Réception live";
var NOM_FEUILLE_DESTINATION = "EditReporting";
var DOSSIER_EXTRACTIONS_DEMO = "1vWeQ6C524RsQ6NiD9UrlCxZ0CtD7-EXS"; // extractions fictives du logiciel RDV

function recalculerToutesLesSemaines() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. Mise à jour de l'onglet "Data volumes" (Semaine en colonne AA = 27ème colonne)
  const sheetData = ss.getSheetByName("Data volumes");
  if (sheetData && sheetData.getLastRow() > 1) {
    const headersData = sheetData.getRange(1, 1, 1, sheetData.getLastColumn()).getValues()[0]
      .map(h => String(h).trim().toLowerCase());

    let colDateData = headersData.findIndex(h => h.includes("date prévue") || h.includes("date prevue"));
    if (colDateData === -1) colDateData = headersData.findIndex(h => h.includes("date"));
    if (colDateData === -1) colDateData = 12; // Colonne M (index 12 -> 13ème colonne) par défaut

    const numRowsData = sheetData.getLastRow() - 1;
    const datesData = sheetData.getRange(2, colDateData + 1, numRowsData, 1).getValues();
    const semsData = sheetData.getRange(2, 27, numRowsData, 1).getValues(); // Colonne AA = 27

    const newSemData = datesData.map((r, i) => {
      const d = r[0];
      if (d instanceof Date && !isNaN(d)) {
        return [getWeekNumber(d)];
      } else if (typeof d === 'string' && d.includes('/')) {
        const parts = d.split('/');
        if (parts.length === 3) {
          return [getWeekNumber(new Date(parts[2], parts[1] - 1, parts[0], 12, 0, 0))];
        }
      }
      return [semsData[i][0]];
    });

    sheetData.getRange(2, 27, newSemData.length, 1).setValues(newSemData);
  }

  // 2. Mise à jour de l'onglet "EditReporting" (Date prévue en colonne M = index 12)
  const sheetEdit = ss.getSheetByName("EditReporting");
  if (sheetEdit && sheetEdit.getLastRow() > 1) {
    const headers = sheetEdit.getRange(1, 1, 1, sheetEdit.getLastColumn()).getValues()[0];
    const colSemIdx = headers.findIndex(h => String(h).trim().toLowerCase().includes("semaine"));
    
    if (colSemIdx !== -1) {
      const numRows = sheetEdit.getLastRow() - 1;
      const datesEdit = sheetEdit.getRange(2, 13, numRows, 1).getValues(); // Colonne M (13ème colonne)
      const semsEdit = sheetEdit.getRange(2, colSemIdx + 1, numRows, 1).getValues();
      
      const newSemEdit = datesEdit.map((r, i) => {
        const d = r[0];
        if (d instanceof Date && !isNaN(d)) {
          return [getWeekNumber(d)];
        }
        return [semsEdit[i][0]];
      });
      sheetEdit.getRange(2, colSemIdx + 1, newSemEdit.length, 1).setValues(newSemEdit);
    }
  }
}

function extraireJour(val) {
  if (val === "" || val === null || val === undefined) return "";

  // 1. Cas objet Date natif
  if (val instanceof Date && !isNaN(val.getTime())) {
    const y = val.getFullYear();
    const m = String(val.getMonth() + 1).padStart(2, '0');
    const d = String(val.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }

  const str = String(val).trim();

  // 2. Cas format brut à 8 chiffres : AAAAMMJJ (ex: 20261123)
  const matchRaw = str.match(/^(\d{4})(\d{2})(\d{2})$/);
  if (matchRaw) {
    return `${matchRaw[1]}-${matchRaw[2]}-${matchRaw[3]}`;
  }

  // 3. Cas format européen : JJ/MM/AAAA (gère aussi JJ/MM/AAAA HH:MM)
  const matchFR = str.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (matchFR) {
    return `${matchFR[3]}-${matchFR[2].padStart(2, '0')}-${matchFR[1].padStart(2, '0')}`;
  }

  // 4. Cas format ISO : AAAA-MM-JJ
  const matchISO = str.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (matchISO) {
    return `${matchISO[1]}-${matchISO[2].padStart(2, '0')}-${matchISO[3].padStart(2, '0')}`;
  }

  return "";
}

function getLogoBase64() {
  // Démo : pas de logo d'entreprise
  return null;
}

function getDashboardData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("EditReporting");
  if (!sheet) {
    throw new Error("L'onglet 'EditReporting' est introuvable.");
  }
  const idxDate = 12; // Colonne M (Date prévue)
  const data = sheet.getDataRange().getValues();
  const displayData = sheet.getDataRange().getDisplayValues();
  if (data.length <= 1) return [];

  const headers = data[0].map(h => String(h).trim().toLowerCase());
  const rows = data.slice(1)
    .map((r, i) => ({ raw: r, disp: displayData[i + 1] }))
    .filter(item => item.raw.join("").trim() !== "");

  const findIdx = (terms) => headers.findIndex(h => terms.some(t => h === t.toLowerCase() || h.includes(t.toLowerCase())));

  const idxExp = findIdx(["n° d'expédition", "expédition"]); 
  const idxSem = findIdx(["semaines", "semaine"]); 
  const idxEntrepot = findIdx(["entrepôt continental", "entrepot"]); 
  const idxTransporteur = findIdx(["transporteur"]); 
  
  const idxTraction = 18; // Colonne S : Respect RDV souhaités (Loading type)
  const idxSlots = 20;    // Colonne U : Respect RDV souhaités
  const idxTypeRdv = 11; // Colonne L : Type de chargement logiciel RDV
  const idxTypeReel = 17;  // Colonne R : Type de chargement réel

  const idxR15 = findIdx(["30-45", "15-45"]); 
  const idxR45 = findIdx(["45-1h30", "45-90"]); 
  const idxR90 = findIdx(["+1h30", "+ 90", "+90"]); 

  const idxHeurePrevue = findIdx(["heure prévue", "heure prevue"]); 
  const idxHeureArrivee = findIdx(["heure d'arrivée", "heure arrivee", "heure arrivée"]); 
  let idxRefCamion = findIdx(["référence camion", "ref camion", "référence"]);
  if (idxRefCamion === -1) idxRefCamion = 15; // Colonne P

  const idxBooking = 25;     // Colonne Z : N° Booking
  const idxRaisonSlots = 26; // Colonne AA : Raison Delivery Wishes
  const idxRaisonReel = 27;  // Colonne AB : Raison Loading type

  return rows.map(item => {
    const r = item.raw;
    const disp = item.disp;
    const entrepot = idxEntrepot !== -1 ? String(r[idxEntrepot]).trim() : 'Inconnu';
    const exp = idxExp !== -1 ? String(r[idxExp]) : '';
    const transporteur = idxTransporteur !== -1 && r[idxTransporteur] ? String(r[idxTransporteur]).trim() : 'Non assigné';

    const dispDate = idxDate !== -1 ? String(disp[idxDate]).trim() : '';
    const hasDate = dispDate !== '';

    let dTimestamp = 0;
    let sem = idxSem !== -1 && r[idxSem] !== '' ? String(r[idxSem]).replace(/^s/i, '').trim() : '';
    let mois = '';
    let dateStr = dispDate;
    let jourIso = '';
    let dayOfWeek = -1;

    if (hasDate && dispDate.includes('/')) {
      const parts = dispDate.split('/');
      if (parts.length === 3) {
        const jj = parseInt(parts[0], 10);
        const mm = parseInt(parts[1], 10);
        const aaaa = parseInt(parts[2], 10);

        const utcNoon = new Date(Date.UTC(aaaa, mm - 1, jj, 12, 0, 0));
        dTimestamp = utcNoon.getTime();
        dayOfWeek = utcNoon.getUTCDay();
        jourIso = aaaa + "-" + ("0" + mm).slice(-2) + "-" + ("0" + jj).slice(-2);

        const nomsMois = ['janv.', 'févr.', 'mars', 'avr.', 'mai', 'juin', 'juil.', 'août', 'sept.', 'oct.', 'nov.', 'déc.'];
        mois = nomsMois[mm - 1] + " " + aaaa;
        sem = String(getWeekNumber(utcNoon));
      }
    }

    const parseHeure = (rawVal) => {
      if (rawVal instanceof Date && !isNaN(rawVal)) {
        return ("0" + rawVal.getHours()).slice(-2) + ":" + ("0" + rawVal.getMinutes()).slice(-2);
      } else if (typeof rawVal === 'number' && rawVal >= 0 && rawVal <= 1) {
        let totalMins = Math.round(rawVal * 24 * 60);
        let h = Math.floor(totalMins / 60) % 24;
        let m = totalMins % 60;
        return ("0" + h).slice(-2) + ":" + ("0" + m).slice(-2);
      } else if (rawVal) {
        let str = String(rawVal).trim();
        if (/^\d{1,2}:\d{2}/.test(str)) return str.substring(0, 5);
        return str;
      }
      return "";
    };

    let heureStr = parseHeure(idxHeurePrevue !== -1 ? r[idxHeurePrevue] : '');
    let heureArriveeStr = parseHeure(idxHeureArrivee !== -1 ? r[idxHeureArrivee] : '');
    let refCamion = String(r[idxRefCamion] || '').trim();
    let booking = r[idxBooking] !== undefined && r[idxBooking] !== null ? String(r[idxBooking]).trim() : '';
    let raisonSlots = r[idxRaisonSlots] !== undefined && r[idxRaisonSlots] !== null ? String(r[idxRaisonSlots]).trim() : '';
    let raisonReel = r[idxRaisonReel] !== undefined && r[idxRaisonReel] !== null ? String(r[idxRaisonReel]).trim() : '';

    let dureeExacteStr = "";
    if (heureStr && heureArriveeStr && heureStr.includes(':') && heureArriveeStr.includes(':')) {
      const partsP = heureStr.split(':');
      const partsA = heureArriveeStr.split(':');
      if (partsP.length >= 2 && partsA.length >= 2) {
        let minsP = parseInt(partsP[0], 10) * 60 + parseInt(partsP[1], 10);
        let minsA = parseInt(partsA[0], 10) * 60 + parseInt(partsA[1], 10);
        if (minsA < minsP) minsA += 24 * 60;
        let diff = minsA - minsP;
        if (diff > 0) {
          let diffH = Math.floor(diff / 60);
          let diffM = diff % 60;
          dureeExacteStr = diffH > 0 ? (diffH + "h" + ("0" + diffM).slice(-2)) : (diffM + " min");
        }
      }
    }

    const isR15 = idxR15 !== -1 && Number(r[idxR15]) === 1;
    const isR45 = idxR45 !== -1 && Number(r[idxR45]) === 1;
    const isR90 = idxR90 !== -1 && Number(r[idxR90]) === 1;
    const isRetard = isR15 || isR45 || isR90;

    const parseTractionVal = (val) => {
      if (val === "" || val === null || val === undefined || String(val).trim() === "") return 0; 
      return Number(val);
    };

    const valTraction = idxTraction !== -1 ? parseTractionVal(r[idxTraction]) : 1;
    const valSlots = idxSlots !== -1 ? parseTractionVal(r[idxSlots]) : 1;

    const isSlotsOk = (valSlots === 1);
    const isReelOk = (valTraction === 1);

    let typeRdv = r[idxTypeRdv] ? String(r[idxTypeRdv]).trim().toUpperCase() : '-';
    if (typeRdv === 'STD') typeRdv = 'PAL';

    let typeReel = r[idxTypeReel] ? String(r[idxTypeReel]).trim().toUpperCase() : '-';
    if (typeReel === 'STD') typeReel = 'PAL';

    return {
      entrepot: (entrepot || 'Inconnu'),
      transporteur: transporteur,
      semaine: sem ? 'S' + sem : 'N/A',
      mois: mois || 'N/A',
      dateTimestamp: dTimestamp,
      dateStr: dateStr,
      jour: jourIso,
      dayOfWeek: dayOfWeek,
      heureStr: heureStr,
      heureArriveeStr: heureArriveeStr,
      dureeExacteStr: dureeExacteStr,
      refCamion: refCamion,
      booking: booking,
      raisonSlots: raisonSlots,
      raisonReel: raisonReel,
      expedition: exp,
      hasDate: hasDate,
      typeReel: typeReel,
      typeRdv: typeRdv,
      slotsOk: isSlotsOk,
      reelOk: isReelOk,
      retard15: isR15,
      retard45: isR45,
      retard90: isR90,
      isRetard: isRetard
    };
  });
}

function doGet(e) {
  // Ouvre le Suivi Traction
  if (e.parameter.page === "site2") {
    return HtmlService.createHtmlOutputFromFile('site2')
      .setTitle('Suivi traction – démo')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } 
  // Ouvre votre Tableau de bord principal
  else {
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('Réception – démo')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
}

function formaterValeurCellule(valeur, timeZone) {
  if (valeur === undefined || valeur === null) {
    return "";
  }

  if (valeur instanceof Date) {
    // Si l'année est 1899 ou 1900, il s'agit d'une heure pure
    if (valeur.getFullYear() <= 1900) {
      return Utilities.formatDate(valeur, timeZone, "HH:mm");
    }
    // Sinon, c'est une vraie date complète
    return Utilities.formatDate(valeur, timeZone, "dd/MM/yyyy HH:mm");
  }

  // Cas où la valeur arrive déjà sous forme de texte brut avec la date 1899
  const texte = String(valeur).trim();
  if (/1899/.test(texte)) {
    const matchHeure = texte.match(/(\d{1,2}:\d{2})/);
    if (matchHeure) {
      return matchHeure[1];
    }
  }

  return texte;
}

function reconstruireHistoriqueComplet() {
  executerConsolidationExcelSheets(true);
}

function normaliserCleExp_(val) {
  return String(val === undefined || val === null ? "" : val)
    .trim()
    .replace(/\s+/g, "")
    .replace(/\.0$/, "")
    .toLowerCase();
}

function sauvegarderSnapshotEditReporting_(ss, feuilleCible) {
  if (!feuilleCible || feuilleCible.getLastRow() <= 1) return;
  const nomBackup = "_BACKUP_EditReporting";
  let backup = ss.getSheetByName(nomBackup);
  if (!backup) {
    backup = ss.insertSheet(nomBackup);
    backup.hideSheet();
  }
  backup.clearContents();
  const lastRow = feuilleCible.getLastRow();
  const lastCol = feuilleCible.getLastColumn();
  const values = feuilleCible.getRange(1, 1, lastRow, lastCol).getValues();
  backup.getRange(1, 1, lastRow, lastCol).setValues(values);
}

function executerConsolidationExcelSheets(forcerRelectureComplete) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    Logger.log("⚠️ Consolidation ignorée : un autre traitement est déjà en cours.");
    return;
  }

  try {
    // DÉMO : chargement unique du jeu de données fictif (sept.-nov.)
    const propsDemo = PropertiesService.getScriptProperties();
    if (propsDemo.getProperty('demoV3') !== 'ok') { chargerDonneesDemo(); propsDemo.setProperty('demoV3', 'ok'); }
    if (propsDemo.getProperty('demoRaq2') !== 'ok') { chargerRaqDemo(); propsDemo.setProperty('demoRaq2', 'ok'); }

    const FEUILLE_LOCAL_NOM = "Data volumes";
    const FEUILLE_CIBLE_NOM = "EditReporting";
    const LIGNE_ENTETES_EXCEL = 20;

    const INDEX_COLONNES_SHEETS_A_GARDER = [2, 5, 6, 7, 8, 10, 26, 17, 20, 21];
    const INDEX_CLE_SHEETS = 2;
    const INDEX_SECOURS_HEURE_SHEETS = 12;
    const REGEX_EXCLUSION = /^(51|52|53|54|55|56|589)/; // préfixes fictifs exclus (un par entrepôt)

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const timeZone = ss.getSpreadsheetTimeZone();
    const feuilleLocal = ss.getSheetByName(FEUILLE_LOCAL_NOM);
    let feuilleCible = ss.getSheetByName(FEUILLE_CIBLE_NOM);

    if (!feuilleLocal) throw new Error("L'onglet source '" + FEUILLE_LOCAL_NOM + "' est introuvable.");
    if (!feuilleCible) feuilleCible = ss.insertSheet(FEUILLE_CIBLE_NOM);

    // A. Lecture du cache existant dans EditReporting (L:Q et Z)
    const cacheExistant = new Map();
    let nbLignesAvecRdvAvant = 0;
    const lastRowCible = feuilleCible.getLastRow();

    if (lastRowCible > 1) {
      const maxCol = Math.max(feuilleCible.getLastColumn(), 26);
      const dataExistante = feuilleCible.getRange(2, 1, lastRowCible - 1, maxCol).getValues();
      for (let i = 0; i < dataExistante.length; i++) {
        const r = dataExistante[i];
        const cle = normaliserCleExp_(r[0]);
        if (cle !== "" && cle !== "-") {
          const cols = [
            formaterValeurCellule(r[11], timeZone),
            formaterValeurCellule(r[12], timeZone),
            formaterValeurCellule(r[13], timeZone),
            formaterValeurCellule(r[14], timeZone),
            formaterValeurCellule(r[15], timeZone),
            formaterValeurCellule(r[16], timeZone)
          ];
          const booking = formaterValeurCellule(r[25], timeZone).replace(/\.0$/, "");
          if (cols.some(function(v) { return v !== "" && v !== "-"; }) || (booking !== "" && booking !== "-")) {
            nbLignesAvecRdvAvant++;
          }
          cacheExistant.set(cle, { cols: cols, booking: booking });
        }
      }
    }

    // B + C. DÉMO : lecture des extractions fictives du dossier de démo,
    // puis fusion stricte (une valeur existante n'est jamais écrasée par du vide ou "-")
    const props = PropertiesService.getScriptProperties();
    const nouveauRegistre = {};
    const extraction = lireTousLesFichiersExcelDuDossier(DOSSIER_EXTRACTIONS_DEMO, LIGNE_ENTETES_EXCEL);
    const nouvellesDonneesExcel = indexerExtractions(extraction.donnees, timeZone);

    if (extraction.donnees.length > 0 && nouvellesDonneesExcel.size === 0) {
      throw new Error("Aucune donnée extraite des fichiers d'extraction. Écriture annulée par sécurité.");
    }

    nouvellesDonneesExcel.forEach(function(info, cle) {
      if (cacheExistant.has(cle)) {
        const ancien = cacheExistant.get(cle);
        const fusionCols = info.cols.map(function(val, pos) {
          return (val !== "" && val !== "-") ? val : ancien.cols[pos];
        });
        const fusionBooking = (info.booking !== "" && info.booking !== "-") ? info.booking : ancien.booking;
        cacheExistant.set(cle, { cols: fusionCols, booking: fusionBooking });
      } else {
        cacheExistant.set(cle, info);
      }
    });

    // D. Consolidation avec Data volumes
    const donneesSheets = feuilleLocal.getDataRange().getValues();
    if (donneesSheets.length <= 1) return;

    const blocSheets = [];
    const blocExcel = [];
    const blocBookingZ = [];
    let lignesAvecRdvApres = 0;

    for (let i = 1; i < donneesSheets.length; i++) {
      const ligneSheets = donneesSheets[i];
      const cleSheets = normaliserCleExp_(ligneSheets[INDEX_CLE_SHEETS]);

      if (cleSheets === "" || cleSheets === "-" || REGEX_EXCLUSION.test(cleSheets)) continue;

      const ligneSheetsFiltree = INDEX_COLONNES_SHEETS_A_GARDER.map(function(idx) {
        return formaterValeurCellule(ligneSheets[idx], timeZone);
      });

      let valeursExcel = new Array(6).fill("");
      let bookingVal = "";

      if (cacheExistant.has(cleSheets)) {
        const info = cacheExistant.get(cleSheets);
        valeursExcel = info.cols.slice();
        bookingVal = info.booking;
      }

      const heureSheets = formaterValeurCellule(ligneSheets[INDEX_SECOURS_HEURE_SHEETS], timeZone);
      if (heureSheets !== "") {
        valeursExcel[3] = heureSheets;
      }

      const datePrevueExcel = String(valeursExcel[1] || "").trim().split(" ")[0];
      if (datePrevueExcel && datePrevueExcel.includes("/")) {
        const parts = datePrevueExcel.split("/");
        if (parts.length === 3) {
          const dPrev = new Date(Number(parts[2]), Number(parts[1]) - 1, Number(parts[0]), 12, 0, 0);
          if (!isNaN(dPrev)) ligneSheetsFiltree[6] = getWeekNumber(dPrev);
        }
      }

      if (valeursExcel.some(function(v) { return v !== "" && v !== "-"; }) || (bookingVal !== "" && bookingVal !== "-")) {
        lignesAvecRdvApres++;
      }

      blocSheets.push(ligneSheetsFiltree);
      blocExcel.push(valeursExcel);
      blocBookingZ.push([bookingVal]);
    }

    // Garde-fou final : refuse d'écraser si on perd les données du logiciel RDV existantes
    if (nbLignesAvecRdvAvant > 20 && lignesAvecRdvApres === 0) {
      throw new Error("ABORT : perte totale des données du logiciel RDV détectée (0/" + nbLignesAvecRdvAvant + "). Écriture annulée.");
    }

    sauvegarderSnapshotEditReporting_(ss, feuilleCible);

    const entetesConsolidees = [
      "N° d'expédition", "Standard", "Hétéroclytes", "Vélo", "Volu", "Transit",
      "Semaines", "Palettes Annoncées", "Palettes Réelles", "PAL non-conforme (- de B)",
      "Entrepôt continental", "Contenu", "Date prévue", "Heure prévue", "Heure d'arrivée",
      "Réference camion", "Transporteur"
    ];

    ecrireResultatsAvecFormuleK(ss, FEUILLE_CIBLE_NOM, entetesConsolidees, blocSheets, blocExcel, blocBookingZ);

    props.setProperty("EXCEL_FILES_PROCESSED", JSON.stringify(nouveauRegistre));
    Logger.log("✅ Mise à jour terminée (" + blocSheets.length + " lignes consolidées, " + lignesAvecRdvApres + " avec données RDV).");
  } finally {
    lock.releaseLock();
  }
}

function ecrireResultatsAvecFormuleK(ss, nomOnglet, entetes, blocSheets, blocExcel, blocBookingZ) {
  let feuilleCible = ss.getSheetByName(nomOnglet);
  if (!feuilleCible) {
    feuilleCible = ss.insertSheet(nomOnglet);
  }

  // S'assure que la colonne Z (colonne 26) existe
  if (feuilleCible.getMaxColumns() < 26) {
    feuilleCible.insertColumnsAfter(feuilleCible.getMaxColumns(), 26 - feuilleCible.getMaxColumns());
  }

  const maxLignes = feuilleCible.getMaxRows();
  const nbLignesDonnees = blocSheets.length;
  const nbColExcel = blocExcel.length > 0 ? blocExcel[0].length : 6; // Colonnes L à Q (6 colonnes)

  // Nettoyage ciblé sous la ligne 1 (sans toucher aux formules en R:Y ni AA:AB)
  if (maxLignes > 1) {
    feuilleCible.getRange(2, 1, maxLignes - 1, 10).clearContent(); // Colonnes A à J
    if (maxLignes > 2) {
      feuilleCible.getRange(3, 11, maxLignes - 2, 1).clearContent(); // Colonne K sous la formule K2
    }
    feuilleCible.getRange(2, 12, maxLignes - 1, nbColExcel).clearContent(); // Colonnes L à Q
    feuilleCible.getRange(2, 26, maxLignes - 1, 1).clearContent(); // Colonne Z (Booking)
  }

  // Écriture des en-têtes A à Q + Z1 (Booking)
  feuilleCible.getRange(1, 1, 1, entetes.length)
    .setValues([entetes])
    .setFontWeight("bold")
    .setBackground("#e8f0fe");

  feuilleCible.getRange(1, 26)
    .setValue("Booking")
    .setFontWeight("bold")
    .setBackground("#e8f0fe");

  // Formule K2 (entrepôt continental)
  const formuleK2 = `=MAP(A2:A; LAMBDA(c; IF(c = ""; ""; IF(LEFT(c; 3) = "489"; "ENTREPÔT 7"; SWITCH(LEFT(c; 2); "41"; "ENTREPÔT 1"; "42"; "ENTREPÔT 2"; "43"; "ENTREPÔT 3"; "44"; "ENTREPÔT 4"; "45"; "ENTREPÔT 5"; "46"; "ENTREPÔT 6"; "")))))`;
  feuilleCible.getRange("K2").setFormula(formuleK2);

  // Écriture des données (A:J, L:Q, et Z pour Booking)
  if (nbLignesDonnees > 0) {
    feuilleCible.getRange(2, 1, nbLignesDonnees, 10).setValues(blocSheets);
    feuilleCible.getRange(2, 12, nbLignesDonnees, nbColExcel).setValues(blocExcel);
    if (blocBookingZ && blocBookingZ.length === nbLignesDonnees) {
      feuilleCible.getRange(2, 26, nbLignesDonnees, 1).setValues(blocBookingZ);
    }
  }
}

function getSemaineDimanche(d) {
  var target = new Date(d.getFullYear(), d.getMonth(), d.getDate());
  var jan1 = new Date(target.getFullYear(), 0, 1);
  var dayOfWeekJan1 = jan1.getDay(); // 0 = Dimanche
  var dayOfYear = Math.floor((target - jan1) / (24 * 60 * 60 * 1000));
  return Math.floor((dayOfYear + dayOfWeekJan1) / 7) + 1;
}

function archiverDataVolumes() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(NOM_ONGLET_LIVE);
  if (!sheet) {
    Logger.log("❌ Erreur : Onglet source 'Réception live' introuvable.");
    return;
  }

  var data = sheet.getDataRange().getValues();
  if (data.length <= 3) {
    Logger.log("⚠️ Aucune donnée à traiter dans Réception live.");
    return;
  }

  var archiveSheet = ss.getSheetByName(NOM_ONGLET_DATA);
  if (!archiveSheet) {
    archiveSheet = ss.insertSheet(NOM_ONGLET_DATA);
    var headers = data[0];
    var archiveHeaders = ["Date archivage"].concat(headers);
    while (archiveHeaders.length < 27) archiveHeaders.push("");
    archiveHeaders[26] = "Semaine";
    archiveSheet.getRange(1, 1, 1, archiveHeaders.length).setValues([archiveHeaders]).setFontWeight("bold").setBackground("#F0F4F9");
    Logger.log("✅ Onglet Data volumes créé.");
  }

  var archiveData = archiveSheet.getDataRange().getValues();
  var existingKeysMap = {};
  
  for (var a = 1; a < archiveData.length; a++) {
    var expeKey = String(archiveData[a][2] || '').trim();
    var refKey = String(archiveData[a][4] || '').trim();
    var uniqueKey = expeKey || refKey;
    if (uniqueKey) {
      if (!existingKeysMap[uniqueKey]) {
        existingKeysMap[uniqueKey] = a + 1;
      }
    }
  }

  Logger.log("✅ Démarrage. Camions repérés en archive : " + Object.keys(existingKeysMap).length);
  
  var now = new Date();
  var dateArchivage = Utilities.formatDate(now, Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm:ss");
  var numSemaine = getWeekNumber(now);
  var newRowsToAppend = [];
  var targetColCount = Math.max(sheet.getLastColumn() + 1, 27);
  var updateCount = 0;
  var newCount = 0;

  for (var i = 3; i < data.length; i++) {
    var row = data[i];
    
    var isColXChecked = (row[23] === true || String(row[23]).trim().toUpperCase() === 'TRUE');
    if (!isColXChecked) continue;

    var numExpe = String(row[1] || '').trim();
    var refCamion = String(row[3] || '').trim();
    var truckKey = numExpe || refCamion;
    if (!truckKey) continue;

    if (existingKeysMap[truckKey]) {
      var archiveRowIndex = existingKeysMap[truckKey];
      var originalDateArchivage = archiveData[archiveRowIndex - 1][0];
      
      var updatedRow = [originalDateArchivage].concat(row);
      while (updatedRow.length < targetColCount) updatedRow.push("");
      updatedRow[26] = numSemaine;

      archiveSheet.getRange(archiveRowIndex, 1, 1, targetColCount).setValues([updatedRow]);
      
      for (var col = 0; col < targetColCount; col++) {
        if (typeof updatedRow[col] === 'boolean') {
          archiveSheet.getRange(archiveRowIndex, col + 1).insertCheckboxes();
        }
      }
      Logger.log("🔄 Ligne écrasée -> Expe: " + truckKey + " (Ligne " + archiveRowIndex + ")");
      updateCount++;
      continue;
    }

    var newRow = [dateArchivage].concat(row);
    while (newRow.length < targetColCount) newRow.push("");
    newRow[26] = numSemaine;
    newRowsToAppend.push(newRow);
    Logger.log("➕ Nouveau camion préparé -> Expe: " + truckKey);
    newCount++;
  }

  if (newRowsToAppend.length > 0) {
    var startRow = archiveSheet.getLastRow() + 1;
    archiveSheet.getRange(startRow, 1, newRowsToAppend.length, targetColCount).setValues(newRowsToAppend);
    for (var c = 0; c < targetColCount; c++) {
      if (typeof newRowsToAppend[0][c] === 'boolean') {
        archiveSheet.getRange(startRow, c + 1, newRowsToAppend.length, 1).insertCheckboxes();
      }
    }
    Logger.log("✅ " + newCount + " nouveaux camions injectés tout en bas.");
  }
  
  Logger.log("🏁 Fin de l'archivage. Mises à jour : " + updateCount + " | Nouveaux : " + newCount);
}

function getFirstEmptyRowInColumn(sheet, columnNumber) {
  var values = sheet.getRange(1, columnNumber, Math.max(sheet.getLastRow(), 1) + 1, 1).getValues();
  for (var i = 2; i < values.length; i++) {
    if (values[i][0] === "" || values[i][0] === null || values[i][0] === undefined) return i + 1;
  }
  return values.length + 1;
}

function getWeekNumber(d) {
  // On extrait l'année, le mois et le jour en UTC (puisque utcNoon est déjà à 12:00 UTC)
  var year = d.getUTCFullYear();
  var month = d.getUTCMonth();
  var day = d.getUTCDate();

  var current = new Date(Date.UTC(year, month, day, 12, 0, 0));
  var jan1 = new Date(Date.UTC(year, 0, 1, 12, 0, 0));
  var daysSinceJan1 = Math.floor((current - jan1) / 86400000);
  
  // Règle stricte Dimanche (0) -> Samedi (6) identique à =NO.SEMAINE(date; 1) dans Google Sheets :
  // En 2026 : 1er janvier = Jeudi (4) -> 14/11/2026 = S46 | 15/11/2026 (Dim) au 21/11/2026 (Sam) = S47
  return Math.floor((daysSinceJan1 + jan1.getUTCDay()) / 7) + 1;
}

function formatNumber(val) {
  if (val === '' || val === null || val === undefined) return '0';
  if (typeof val === 'number') return Math.round(val).toLocaleString('fr-FR');
  return String(val);
}

function formatDate(val) {
  if (!val && val !== 0) return '-';
  if (val instanceof Date) return Utilities.formatDate(val, Session.getScriptTimeZone(), "HH:mm");
  return String(val);
}

function normalizeTime(dateVal) {
  if (!dateVal) return 9999999999999;
  if (typeof dateVal === 'string') {
    var match = dateVal.match(/(\d{1,2}):(\d{2})/);
    if (match) {
      var temp = new Date();
      temp.setHours(parseInt(match[1], 10), parseInt(match[2], 10), 0, 0);
      return temp.getTime();
    }
  }
  if (dateVal instanceof Date) return dateVal.getTime();
  return 9999999999999;
}

function cleanString(val) {
  if (val === undefined || val === null) return '';
  if (typeof val === 'number') return val.toFixed(0);
  return String(val).trim();
}

function getCombinedTimestamp(rowDate, timeVal) {
  var base = rowDate ? rowDate.getTime() : 0;
  var timeMs = normalizeTime(timeVal);
  return base + (timeMs < 9999999999999 ? (timeMs % 86400000) : 0);
}

function formatTimeOrDateTime(rowDate, timeVal, isToday) {
  var timeStr = formatDate(timeVal);
  if (isToday || !rowDate) return timeStr;
  var day = ("0" + rowDate.getDate()).slice(-2);
  var month = ("0" + (rowDate.getMonth() + 1)).slice(-2);
  return day + "/" + month + " " + timeStr;
}

function parseDateValue(val) {
  if (!val && val !== 0) return null;
  if (val instanceof Date) {
    if (isNaN(val.getTime())) return null;
    return new Date(val.getFullYear(), val.getMonth(), val.getDate(), 0, 0, 0);
  }
  if (typeof val === 'number') {
    var d = new Date(Math.round((val - 25569) * 86400 * 1000));
    return new Date(d.getFullYear(), d.getMonth(), d.getDate(), 0, 0, 0);
  }
  return null;
}

function isRowInSector(row, secteurCode, colIdx) {
  var valAtCol = row[colIdx];
  if (valAtCol !== '' && valAtCol !== null && valAtCol !== undefined) {
    if (!isNaN(valAtCol) && Number(valAtCol) > 0) return true;
    if (String(valAtCol).trim() === String(secteurCode)) return true;
  }
  return false;
}

function setRowFaitArchive(rowIndex, isFait, expectedExpe) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetData = ss.getSheetByName(NOM_ONGLET_DATA) || ss.getSheetByName("Data Volumes");
    if (!sheetData) throw new Error("Onglet 'Data volumes' introuvable.");

    var targetRow = Number(rowIndex);
    var lastRow = sheetData.getLastRow();
    if (isNaN(targetRow) || targetRow < 2 || targetRow > lastRow) {
      throw new Error("Ligne introuvable dans Data volumes.");
    }

    // Sécurité : vérifie que le N° d'expédition correspond bien à la ligne ciblée
    if (expectedExpe && expectedExpe !== '-') {
      var checkVals = sheetData.getRange(targetRow, 3, 1, 3).getValues()[0]; // Col C à E
      var colC = cleanString(checkVals[0]);
      var colE = cleanString(checkVals[2]);
      if (colC !== expectedExpe && colE !== expectedExpe) {
        // Recherche de repli si les lignes ont bougé
        var allIds = sheetData.getRange(2, 3, lastRow - 1, 3).getValues();
        for (var r = 0; r < allIds.length; r++) {
          if (cleanString(allIds[r][0]) === expectedExpe || cleanString(allIds[r][2]) === expectedExpe) {
            targetRow = r + 2;
            break;
          }
        }
      }
    }

    // S'assure que la colonne AF (colonne 32) existe bien
    if (sheetData.getMaxColumns() < 32) {
      sheetData.insertColumnsAfter(sheetData.getMaxColumns(), 32 - sheetData.getMaxColumns());
    }

    // Ajoute l'en-tête "Fait" en AF1 s'il est vide
    var headerAF = sheetData.getRange(1, 32).getValue();
    if (!headerAF) {
      sheetData.getRange(1, 32).setValue("Fait").setFontWeight("bold");
    }

    var cellAF = sheetData.getRange(targetRow, 32);
    cellAF.insertCheckboxes();
    cellAF.setValue(Boolean(isFait));

    return { success: true, rowIndex: targetRow, isFait: Boolean(isFait) };
  } catch (e) {
    Logger.log("Erreur setRowFaitArchive : " + e.toString());
    throw new Error(e.message);
  }
}

function getRecepDashboardData(secteur) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetLive = ss.getSheetByName(NOM_ONGLET_LIVE);
    var sheetData = ss.getSheetByName(NOM_ONGLET_DATA) || ss.getSheetByName("Data Volumes");
    if (!sheetData) throw new Error("Onglet 'Data volumes' introuvable.");

    var colIndexDataSector;
    var colNumLiveSector;
    switch(String(secteur)) {
      case '2': colIndexDataSector = 6; colNumLiveSector = 6; break;
      case '3': colIndexDataSector = 7; colNumLiveSector = 7; break;
      case '4': colIndexDataSector = 8; colNumLiveSector = 8; break;
      case '1':
      default:   colIndexDataSector = 5; colNumLiveSector = 5; break;
    }

    // 1. Totaux depuis "Récep site" (Ligne 2 et Ligne 3)
    var totalAReceptionnerLive = 0;
    var enAcheminementLive = 0;
    if (sheetLive && sheetLive.getLastRow() >= 3) {
      var liveVals = sheetLive.getRange(2, colNumLiveSector, 2, 1).getValues();
      totalAReceptionnerLive = Number(liveVals[0][0]) || 0;
      enAcheminementLive = Number(liveVals[1][0]) || 0;
    }

    // 2. Lecture de "Data volumes" (J jusqu'à J-5)
    var data = sheetData.getDataRange().getValues();
    var now = new Date();
    // DÉMO : "aujourd'hui" = dernière date archivée, pour que la démo ne se vide jamais
    var derniereDate = null;
    for (var k = 1; k < data.length; k++) {
      if (data[k][0] instanceof Date && (!derniereDate || data[k][0] > derniereDate)) derniereDate = data[k][0];
    }
    if (derniereDate) now = derniereDate;
    var todayStart = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 0, 0, 0);
    var fiveDaysAgo = new Date(now.getFullYear(), now.getMonth(), now.getDate() - 5, 0, 0, 0);
    var tz = Session.getScriptTimeZone();

    var sommeAC_J_a_J5 = 0;
    var activeRows = [];
    var archivedRows = [];

    for (var i = 1; i < data.length; i++) {
      var row = data[i];

      var rowDate = parseDateValue(row[0]);
      if (!rowDate || rowDate < fiveDaysAgo) continue;
      if (!isRowInSector(row, secteur, colIndexDataSector)) continue;

      var qteAC = Number(row[28]) || 0; // Colonne AC
      if (qteAC <= 0) continue;

      // Le KPI "Restant à réceptionner" continue d'inclure toutes les lignes (actives + archivées)
      sommeAC_J_a_J5 += qteAC;

      var isToday = (rowDate >= todayStart);
      var rowDateStr = Utilities.formatDate(rowDate, tz, "yyyy-MM-dd");

      var traveeW = (row[22] !== undefined && row[22] !== null) ? String(row[22]).trim() : '';
      var traveeX = (row[23] !== undefined && row[23] !== null) ? String(row[23]).trim() : '';
      var traveeFinale = traveeW !== '' ? traveeW : (traveeX !== '' ? traveeX : '-');

      // Lecture colonne AF (index 31) : VRAI = archivé dans le dashboard
      var rawAF = row[31];
      var isFaitAF = (rawAF === true || String(rawAF || '').trim().toUpperCase() === 'TRUE' || String(rawAF || '').trim().toUpperCase() === 'VRAI');

      var hPrevueRaw = row[1];
      var hArriveeRaw = row[12];
      var hDechargementRaw = row[18];
      var hHorsPromesseRaw = row[25];

      var rowObj = {
        rowIndex: i + 1,
        rowDateStr: rowDateStr,
        numExpedition: cleanString(row[2]) || cleanString(row[4]) || '-',
        quantite: qteAC,
        travee: traveeFinale,
        hPrevue: formatTimeOrDateTime(rowDate, hPrevueRaw, isToday),
        hPrevueTime: formatDate(hPrevueRaw),
        hArrivee: formatDate(hArriveeRaw),
        hDechargement: formatDate(hDechargementRaw),
        hHorsPromesse: formatDate(hHorsPromesseRaw),
        sortTimestamp: getCombinedTimestamp(rowDate, hArriveeRaw || hPrevueRaw),
        isFait: isFaitAF
      };

      if (isFaitAF) {
        archivedRows.push(rowObj);
      } else {
        activeRows.push(rowObj);
      }
    }

    activeRows.sort(function(a, b) { return a.sortTimestamp - b.sortTimestamp; });
    archivedRows.sort(function(a, b) { return a.sortTimestamp - b.sortTimestamp; });

    return {
      kpis: {
        totalSecteur: formatNumber(totalAReceptionnerLive),
        receptionnee: formatNumber(sommeAC_J_a_J5),
        restante: formatNumber(enAcheminementLive),
        totalCamions: activeRows.length // Uniquement le tableau principal
      },
      rows: activeRows,
      archivedRows: archivedRows,
      demoNowMs: now.getTime() // DÉMO : heure de référence pour le calcul hors promesse
    };
  } catch (e) {
    Logger.log("Erreur getRecepDashboardData : " + e.toString());
    throw new Error(e.message);
  }
}

/**
 * DÉMO : transforme les lignes des extractions fictives en index (clé d'expédition -> valeurs)
 * Même logique que la lecture des extractions réelles : Booking (A), Contenu (H), Date/Heure prévue (BL/BM),
 * Heure d'arrivée (BO), Réf camion (B), Transporteur réel (N) prioritaire sur prévu (O).
 */
function indexerExtractions(lignes, timeZone) {
  const hashMapExcel = new Map();
  const INDEX_CLES_EXCEL_POSSIBLES = [35, 54]; // Loading 1 et Loading 2
  const nettoyerVal = function(v) {
    const s = formaterValeurCellule(v, timeZone);
    return s === "-" ? "" : s;
  };
  lignes.forEach(function(ligne) {
    // Real carrier (13) prioritaire sur Planned carrier (14), en ignorant "-"
    const realCarrier = nettoyerVal(ligne[13]);
    const plannedCarrier = nettoyerVal(ligne[14]);
    const transporteurFinal = realCarrier !== "" ? realCarrier : plannedCarrier;
    const bookingFinal = nettoyerVal(ligne[0]).replace(/\.0$/, "");
    const valeursExcelCibles = [
      nettoyerVal(ligne[7]),
      nettoyerVal(ligne[63]),
      nettoyerVal(ligne[64]),
      nettoyerVal(ligne[66]),
      nettoyerVal(ligne[1]),
      transporteurFinal
    ];
    INDEX_CLES_EXCEL_POSSIBLES.forEach(function(idxCle) {
      if (ligne[idxCle] === undefined || ligne[idxCle] === null) return;
      const cle = normaliserCleExp_(ligne[idxCle]);
      if (cle === "" || cle === "-") return;
      if (hashMapExcel.has(cle)) {
        const existant = hashMapExcel.get(cle);
        hashMapExcel.set(cle, {
          cols: valeursExcelCibles.map(function(val, pos) { return val !== "" ? val : existant.cols[pos]; }),
          booking: bookingFinal !== "" ? bookingFinal : existant.booking
        });
      } else {
        hashMapExcel.set(cle, { cols: valeursExcelCibles, booking: bookingFinal });
      }
    });
  });
  return hashMapExcel;
}

function lireTousLesFichiersExcelDuDossier(dossierId, ligneEntetes) {
  const dossier = DriveApp.getFolderById(dossierId);
  const listeFichiers = [];
  // Extractions déjà au format Google Sheets : lues directement (pas besoin du service Drive)
  const fichiersSheets = dossier.getFilesByType(MimeType.GOOGLE_SHEETS);
  while (fichiersSheets.hasNext()) {
    const f = fichiersSheets.next();
    listeFichiers.push({ file: f, dateModif: f.getLastUpdated().getTime(), estSheets: true });
  }
  // Extractions .csv : lues directement
  const fichiersCsv = dossier.getFilesByType(MimeType.CSV);
  while (fichiersCsv.hasNext()) {
    const f = fichiersCsv.next();
    listeFichiers.push({ file: f, dateModif: f.getLastUpdated().getTime(), estCsv: true });
  }
  // Extractions .xlsx : converties via le service Drive (ignorées s'il y a déjà des CSV ou des Google Sheets)
  const fichiers = listeFichiers.length ? { hasNext: function () { return false; } } : dossier.getFilesByType(MimeType.MICROSOFT_EXCEL);
  while (fichiers.hasNext()) {
    const f = fichiers.next();
    listeFichiers.push({ file: f, dateModif: f.getLastUpdated().getTime(), estSheets: false });
  }

  // Tri chronologique : le fichier le plus récent écrase les doublons antérieurs
  listeFichiers.sort(function(a, b) {
    return a.dateModif - b.dateModif;
  });

  let donneesCumulees = [];
  let entetes = [];

  for (let i = 0; i < listeFichiers.length; i++) {
    const fichierExcel = listeFichiers[i].file;

    if (listeFichiers[i].estCsv) {
      const valeursC = Utilities.parseCsv(fichierExcel.getBlob().getDataAsString('UTF-8'));
      if (valeursC.length >= ligneEntetes) {
        if (entetes.length === 0) entetes = valeursC[ligneEntetes - 1];
        donneesCumulees = donneesCumulees.concat(valeursC.slice(ligneEntetes));
      }
      continue;
    }

    if (listeFichiers[i].estSheets) {
      const valeursS = SpreadsheetApp.openById(fichierExcel.getId()).getSheets()[0].getDataRange().getValues();
      if (valeursS.length >= ligneEntetes) {
        if (entetes.length === 0) entetes = valeursS[ligneEntetes - 1];
        donneesCumulees = donneesCumulees.concat(valeursS.slice(ligneEntetes));
      }
      continue;
    }

    const blob = fichierExcel.getBlob();

    const ressourceFichier = {
      title: "temp_convert_" + fichierExcel.getName(),
      mimeType: MimeType.GOOGLE_SHEETS
    };

    let tempFile;
    try {
      // Compatible Drive API v3 et v2
      if (Drive.Files.create) {
        // Syntaxe Drive v3
        tempFile = Drive.Files.create(
          { name: "temp_convert_" + fichierExcel.getName(), mimeType: MimeType.GOOGLE_SHEETS },
          blob
        );
      } else {
        // Syntaxe Drive v2
        tempFile = Drive.Files.insert(
          { title: "temp_convert_" + fichierExcel.getName(), mimeType: MimeType.GOOGLE_SHEETS },
          blob,
          { convert: true }
        );
      }

      const tempSs = SpreadsheetApp.openById(tempFile.id);
      const tempFeuille = tempSs.getSheets()[0];
      const valeurs = tempFeuille.getDataRange().getValues();

      if (valeurs.length >= ligneEntetes) {
        if (entetes.length === 0) {
          entetes = valeurs[ligneEntetes - 1]; // Ligne 20 pour les en-têtes Excel
        }
        const lignesDonnees = valeurs.slice(ligneEntetes); // Données à partir de la ligne 21
        donneesCumulees = donneesCumulees.concat(lignesDonnees);
      }
    } catch (e) {
      Logger.log("Erreur de conversion sur " + fichierExcel.getName() + " : " + e.message);
    } finally {
      if (tempFile && tempFile.id) {
        try {
          if (Drive.Files.remove) {
            Drive.Files.remove(tempFile.id); // v3
          } else if (Drive.Files.trash) {
            Drive.Files.trash(tempFile.id); // v2
          }
        } catch (errSup) {}
      }
    }
  }

  return {
    donnees: donneesCumulees,
    entetes: entetes
  };
}

/**
 * Nettoyage et formatage uniforme des cellules (dates, heures, textes)
 */
/**
 * Nettoyage et formatage uniforme des cellules.
 * Si l'année est 1899 (heure pure), extrait uniquement HH:mm.
 */

function chargerDonneesDemo() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const conv = function (x) { return x === 'TRUE' ? true : (x === 'FALSE' ? false : x); };
  const lire = function (id) { return Utilities.parseCsv(DriveApp.getFileById(id).getBlob().getDataAsString('UTF-8')).map(function (r) { return r.map(conv); }); };

  const dv = ss.getSheetByName('Data volumes');
  const lignesDv = lire('1E9eustRyXz3N1qeBTaOM9JLyO8YhCt6x');
  if (dv.getLastRow() > 1) dv.getRange(2, 1, dv.getLastRow() - 1, 30).clearContent();
  dv.getRange(2, 1, lignesDv.length, 30).setValues(lignesDv);

  const live = ss.getSheetByName('Réception live');
  const lignesLive = lire('1ojsLlSXBQG_AxfQgy-vpjYdeOkKKa172');
  if (live.getLastRow() > 3) live.getRange(4, 1, live.getLastRow() - 3, 25).clearContent();
  live.getRange(4, 1, lignesLive.length, 25).setValues(lignesLive);

  Logger.log('Data volumes : ' + lignesDv.length + ' lignes, Réception live : ' + lignesLive.length + ' lignes');
  SpreadsheetApp.flush();
}


/**
 * RESTE À QUAI : copie la dernière extraction complète de 'RAQ Import' vers 'Reste à quai récep'
 * (l'import se vide pendant chaque mise à jour de l'extraction)
 */

function majResteAQuai() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetImport = ss.getSheetByName('RAQ Import');
  var sheetRecep = ss.getSheetByName('Reste à quai récep');
  if (!sheetImport || !sheetRecep) return;

  var NB_COL = 8; // WAREHOUSE … ITEM
  var dataImport = sheetImport.getDataRange().getValues();
  if (dataImport.length < 2) return;

  var dates = [];
  for (var i = 1; i < dataImport.length; i++) {
    if (dataImport[i][1] !== "") dates.push(dataImport[i][1]);
  }
  if (dates.length === 0) return;
  dates.sort(function (x, y) { return x - y; });
  var derniereDate = dates[dates.length - 1];
  var dateActuelle = sheetRecep.getRange("B2").getValue();
  var cle = function (d) { return d instanceof Date ? d.getTime() : String(d); };

  if (cle(derniereDate) !== cle(dateActuelle)) {
    var dataAColler = dataImport
      .filter(function (row) { return cle(row[1]) === cle(derniereDate); })
      .map(function (row) { return row.slice(0, NB_COL); });
    if (dataAColler.length > 0) {
      var lastRowRecep = sheetRecep.getLastRow();
      if (lastRowRecep > 1) sheetRecep.getRange(2, 1, lastRowRecep - 1, NB_COL).clearContent();
      sheetRecep.getRange(2, 7, dataAColler.length, 2).setNumberFormat('@');
      sheetRecep.getRange(2, 1, dataAColler.length, NB_COL).setValues(dataAColler);
    }
  }
}

/**
 * DÉTAIL : case à cocher en AD de 'Data volumes' -> pop-up avec la liste des colis (colonne cachée AE)
 * À brancher sur un déclencheur installable "Lors d'une modification"
 */

function afficherDetail(e) {
  if (!e || !e.range) return;
  var sheet = e.range.getSheet();
  if (sheet.getName() === 'Data volumes' && e.range.getColumn() === 30 && e.range.getValue() === true) {
    e.range.uncheck();
    try {
      var row = e.range.getRow();
      var listeColis = sheet.getRange(row, 31).getValue();
      if (!listeColis) {
        SpreadsheetApp.getUi().alert("Détail", "Aucun colis trouvé pour ce déchargement.", SpreadsheetApp.getUi().ButtonSet.OK);
        return;
      }
      var htmlContent = '<div style="font-family: Arial, sans-serif; font-size: 14px; line-height: 1.6; padding: 10px;">' +
                        listeColis.toString().split(', ').join('<br>') + '</div>';
      var html = HtmlService.createHtmlOutput(htmlContent).setWidth(300).setHeight(400);
      SpreadsheetApp.getUi().showModalDialog(html, 'Détail des colis restants (Ligne ' + row + ')');
    } catch (erreur) {
      SpreadsheetApp.getUi().alert("Erreur du script", erreur.toString(), SpreadsheetApp.getUi().ButtonSet.OK);
    }
  }
}

/**
 * DÉMO : crée 'RAQ Import' + 'Reste à quai récep' et charge l'extraction fictive des colis à quai
 */

function chargerRaqDemo() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var lignes = Utilities.parseCsv(DriveApp.getFileById('1O7cBH-yvdBnlXUrQWHLeZXPkZ8Q0BFNp').getBlob().getDataAsString('UTF-8'));
  ['RAQ Import', 'Reste à quai récep'].forEach(function (nom) {
    var sh = ss.getSheetByName(nom) || ss.insertSheet(nom);
    sh.clearContents();
    sh.getRange(1, 1, 1, 8).setValues([lignes[0]]).setFontWeight('bold').setBackground('#F0F4F9');
  });
  var imp = ss.getSheetByName('RAQ Import');
  imp.getRange(2, 7, lignes.length - 1, 2).setNumberFormat('@');
  imp.getRange(2, 1, lignes.length - 1, 8).setValues(lignes.slice(1));
  SpreadsheetApp.flush();
  majResteAQuai();
  Logger.log('Colis à quai chargés : ' + (lignes.length - 1));
}
