/**
 * Calendrier des séances du dojo.
 * Deux onglets dans le classeur du portail :
 *  - « Types de séance » : Type, Logo, Texte affiché, Jours automatiques
 *  - « Calendrier »      : Date, Jusqu'au, Type, Commentaire (uniquement ce qui sort de l'ordinaire)
 * Les séances des « Jours automatiques » s'affichent toutes seules.
 * Une ligne du Calendrier sur un jour automatique remplace la séance ordinaire ; sur un autre jour, elle ajoute une séance.
 * Le Type peut aussi être tapé librement : un type absent de l'onglet s'affiche avec son nom, sans logo.
 * Le type « Annulée » supprime la séance prévue (croix affichée seulement les jours où il y aurait eu séance).
 */

const ONGLET_TYPES = 'Types de séance';
const ONGLET_CALENDRIER = 'Calendrier';
const TYPE_ANNULEE = 'annulee';     // nom du type qui supprime une séance (sans accent, en minuscules)
const JOURS_RECHERCHE = 120;        // jusqu'où chercher la prochaine séance

const NOMS_JOURS = ['dimanche', 'lundi', 'mardi', 'mercredi', 'jeudi', 'vendredi', 'samedi'];
const NOMS_MOIS = ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre'];

/* ===================== Installation (à lancer une fois depuis l'éditeur) ===================== */
function installerCalendrier() {
  const ss = cal_classeur_();

  let types = ss.getSheetByName(ONGLET_TYPES);
  if (!types) {
    types = ss.insertSheet(ONGLET_TYPES);
    const lignes = [
      ['Type', 'Logo', 'Texte affiché', 'Jours automatiques'],
      ['Ordinaire', 'cible.png', 'Séance ordinaire', 'lundi, jeudi'],
      ['Kimono', 'kimono.png', 'Kimono', 'premier lundi, premier jeudi'],
      ['Taikai', 'taikai.png', 'Taikai', ''],
      ['Liège', 'liege.png', 'Séance à Liège', ''],
      ['Nouvel An', 'feu.png', 'Tir de Nouvel An', ''],
      ['Stage', 'stage.png', 'Stage', ''],
      ['Annulée', 'croix.png', 'Pas de séance', '']
    ];
    types.getRange(1, 1, lignes.length, 4).setValues(lignes);
    types.getRange(1, 1, 1, 4).setFontWeight('bold');
    types.setFrozenRows(1);
    types.autoResizeColumns(1, 4);
  }

  let cal = ss.getSheetByName(ONGLET_CALENDRIER);
  if (!cal) {
    cal = ss.insertSheet(ONGLET_CALENDRIER);
    cal.getRange(1, 1, 1, 4).setValues([['Date', 'Jusqu\'au', 'Type', 'Commentaire']]).setFontWeight('bold');
    cal.setFrozenRows(1);
  }
  const n = cal.getMaxRows() - 1;
  cal.getRange(2, 1, n, 2)
    .setNumberFormat('dd/mm/yyyy')
    .setDataValidation(SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false).build());
  cal.getRange(2, 3, n, 1)
    .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInRange(types.getRange('A2:A'), true).setAllowInvalid(true).build());
  cal.setColumnWidth(1, 110);
  cal.setColumnWidth(2, 110);
  cal.setColumnWidth(3, 140);
  cal.setColumnWidth(4, 340);

  Logger.log('Onglets « ' + ONGLET_TYPES + ' » et « ' + ONGLET_CALENDRIER + ' » prêts.');
}

/* ===================== Appel depuis le portail ===================== */
/* À brancher dans doPost (Code.gs) : case 'calendrier': r = calendrierPortail(q.jeton, q.annee, q.mois); break; */
function calendrierPortail(jeton, annee, mois) {
  const membre = (typeof session_ === 'function') ? session_(jeton) : null;
  if (!membre) return { ok: false, deconnecte: true };
  const types = cal_types_();
  const exceptions = cal_exceptions_(types);
  const auj = cal_date_(new Date());
  annee = Number(annee) || auj.getFullYear();
  mois = Number(mois) || (auj.getMonth() + 1);
  return {
    ok: true,
    prochaine: cal_prochaine_(types, exceptions),
    mois: cal_mois_(annee, mois, types, exceptions)
  };
}

/* ===================== Test (résultat dans le Journal d'exécution) ===================== */
function testerCalendrier() {
  const types = cal_types_();
  const exc = cal_exceptions_(types);
  const p = cal_prochaine_(types, exc);
  const decrire = s => (s.annulee ? '✗ ' : '') + s.texte + (s.commentaire ? ' (' + s.commentaire + ')' : '');
  Logger.log(p
    ? 'Prochaine séance : ' + p.libelle + ' : ' + p.seances.map(decrire).join(', ') +
      (p.sansSeance.length ? '\nPas de séance : ' + p.sansSeance.map(x => x.libelle).join(', ') : '')
    : 'Aucune séance trouvée dans les ' + JOURS_RECHERCHE + ' prochains jours.');
  const auj = cal_date_(new Date());
  const m = cal_mois_(auj.getFullYear(), auj.getMonth() + 1, types, exc);
  Logger.log('Mois de ' + m.nom + ' ' + m.annee + ' :\n' +
    m.jours.map(j => j.libelle + ' : ' + j.seances.map(decrire).join(', ')).join('\n'));
}

/* ===================== Calculs ===================== */
function cal_types_() {
  const sh = cal_classeur_().getSheetByName(ONGLET_TYPES);
  const types = {};
  if (!sh) return types;
  const v = sh.getDataRange().getValues();
  const h = v[0].map(cal_norm_);
  const c = { type: h.indexOf('type'), logo: h.indexOf('logo'), texte: h.indexOf('texte affiche'), jours: h.indexOf('jours automatiques') };
  for (let i = 1; i < v.length; i++) {
    const nom = String(v[i][c.type] || '').trim();
    if (!nom) continue;
    const jours = c.jours < 0 ? [] : String(v[i][c.jours] || '')
      .split(/[,;]/).map(cal_regle_).filter(Boolean);
    types[cal_norm_(nom)] = {
      type: nom,
      texte: String((c.texte >= 0 && v[i][c.texte]) || nom),
      logo: cal_logo_(c.logo >= 0 ? v[i][c.logo] : ''),
      jours: jours,
      annulee: cal_norm_(nom) === TYPE_ANNULEE
    };
  }
  return types;
}

function cal_exceptions_(types) {
  const sh = cal_classeur_().getSheetByName(ONGLET_CALENDRIER);
  const parJour = {};
  if (!sh) return parJour;
  const v = sh.getDataRange().getValues();
  const h = v[0].map(cal_norm_);
  const c = { date: h.indexOf('date'), fin: h.indexOf('jusqu\'au'), type: h.indexOf('type'), com: h.indexOf('commentaire') };
  for (let i = 1; i < v.length; i++) {
    const debut = cal_date_(v[i][c.date]);
    if (!debut) continue;
    let fin = c.fin >= 0 ? cal_date_(v[i][c.fin]) : null;
    if (!fin || fin < debut) fin = debut;
    const nomType = String(v[i][c.type] || '').trim();
    const t = types[cal_norm_(nomType)] || { type: nomType, texte: nomType || 'Séance', logo: '', jours: [], annulee: false };
    const ligne = { t: t, commentaire: String(c.com >= 0 ? (v[i][c.com] || '') : '') };
    const d = new Date(debut);
    for (let k = 0; d <= fin && k < 366; k++, d.setDate(d.getDate() + 1)) {
      const cle = cal_cle_(d);
      (parJour[cle] = parJour[cle] || []).push(ligne);
    }
  }
  return parJour;
}

/* « lundi » = chaque lundi ; « premier lundi », « 2e jeudi », « dernier jeudi »… = ce jour-là dans le mois. */
function cal_regle_(txt) {
  const mots = cal_norm_(txt).split(/\s+/).filter(Boolean);
  if (!mots.length) return null;
  const jour = NOMS_JOURS.indexOf(mots[mots.length - 1]);
  if (jour < 0) return null;
  if (mots.length === 1) return { jour: jour, rang: 0 };
  const r = mots[0];
  const rangs = { premier: 1, '1er': 1, '1e': 1, deuxieme: 2, '2e': 2, second: 2, troisieme: 3, '3e': 3, quatrieme: 4, '4e': 4, dernier: -1 };
  return rangs[r] !== undefined ? { jour: jour, rang: rangs[r] } : null;
}

function cal_regle_ok_(regle, d) {
  if (regle.jour !== d.getDay()) return false;
  if (regle.rang === 0) return true;
  if (regle.rang === -1) { const s = new Date(d); s.setDate(d.getDate() + 7); return s.getMonth() !== d.getMonth(); }
  return Math.ceil(d.getDate() / 7) === regle.rang;
}

/* Séances d'un jour : les séances automatiques, sauf si le Calendrier dit autre chose pour ce jour.
   Une règle précise (« premier lundi ») l'emporte sur une règle générale (« lundi »). */
function cal_jour_(d, types, exceptions) {
  const liste = Object.keys(types).map(n => types[n]).filter(t => !t.annulee);
  const precis = liste.filter(t => t.jours.some(r => r.rang !== 0 && cal_regle_ok_(r, d)));
  const auto = precis.length ? precis : liste.filter(t => t.jours.some(r => r.rang === 0 && cal_regle_ok_(r, d)));
  const lignes = exceptions[cal_cle_(d)];
  if (!lignes) return auto.map(t => cal_seance_(t, '', !precis.length));
  const res = [];
  lignes.forEach(l => {
    if (l.t.annulee && !auto.length) return; // « Annulée » un jour sans séance prévue : rien à afficher
    res.push(cal_seance_(l.t, l.commentaire));
  });
  return res;
}

function cal_mois_(annee, mois, types, exceptions) {
  const jours = [];
  const d = new Date(annee, mois - 1, 1, 12);
  while (d.getMonth() === mois - 1) {
    const seances = cal_jour_(d, types, exceptions);
    if (seances.length) jours.push({ date: cal_cle_(d), libelle: cal_libelle_(d), seances: seances });
    d.setDate(d.getDate() + 1);
  }
  return { annee: annee, mois: mois, nom: NOMS_MOIS[mois - 1], jours: jours };
}

function cal_prochaine_(types, exceptions) {
  const d = cal_date_(new Date());
  const sansSeance = [];
  for (let i = 0; i < JOURS_RECHERCHE; i++, d.setDate(d.getDate() + 1)) {
    const seances = cal_jour_(d, types, exceptions);
    const actives = seances.filter(s => !s.annulee);
    if (actives.length) return { date: cal_cle_(d), libelle: cal_libelle_(d), seances: actives, sansSeance: sansSeance };
    if (seances.length) sansSeance.push({ date: cal_cle_(d), libelle: cal_libelle_(d) });
  }
  return null;
}

/* ===================== Outils ===================== */
function cal_seance_(t, commentaire, auto) {
  return { type: t.type, texte: t.texte, logo: t.logo, commentaire: commentaire, annulee: !!t.annulee, auto: !!auto };
}

function cal_classeur_() {
  if (typeof classeur_ === 'function') return classeur_();
  return SpreadsheetApp.getActiveSpreadsheet();
}

function cal_tz_() {
  return Session.getScriptTimeZone() || 'Europe/Brussels';
}

function cal_cle_(d) {
  return Utilities.formatDate(d, cal_tz_(), 'yyyy-MM-dd');
}

/* Date du classeur (ou texte jj/mm/aaaa) → date à midi, pour éviter les décalages d'heure d'été. */
function cal_date_(v) {
  if (v instanceof Date && !isNaN(v)) {
    const p = cal_cle_(v).split('-').map(Number);
    return new Date(p[0], p[1] - 1, p[2], 12);
  }
  const m = String(v || '').trim().match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{4})$/);
  return m ? new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]), 12) : null;
}

function cal_libelle_(d) {
  return NOMS_JOURS[d.getDay()] + ' ' + d.getDate() + ' ' + NOMS_MOIS[d.getMonth()];
}

/* Logo : nom de fichier (déposé sur GitHub à côté de index.html) ou lien Drive. */
function cal_logo_(v) {
  const s = String(v || '').trim();
  const m = s.match(/drive\.google\.com\/(?:file\/d\/|open\?id=|uc\?(?:[^#]*&)?id=)([\w-]+)/);
  return m ? 'https://drive.google.com/thumbnail?id=' + m[1] + '&sz=w200' : s;
}

function cal_norm_(s) {
  return String(s == null ? '' : s).normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/[’`]/g, '\'').trim().toLowerCase();
}
