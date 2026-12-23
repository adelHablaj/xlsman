/* ═══════════════════════════════════════════════
   app.js — أداة Excel تقسيم وتجميع
   المديرية الإقليمية — وزارة التربية الوطنية — تاوريرت
   ═══════════════════════════════════════════════ */

/* ────────────────────────────────
   BIBLIOTHÈQUES (F16)
   index.html charge les copies locales de vendor/ (sans internet). Si le dossier n'a pas été
   copié avec l'outil, on les charge depuis cdnjs, mêmes versions, vérifiées par empreinte (SRI).
   Elles ne servent qu'au traitement d'un fichier : le chargement a le temps de se terminer.
──────────────────────────────── */
const BIBLIOTHEQUES_CDN = {
  XLSX    : ['https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js',
             'sha512-r22gChDnGvBylk90+2e/ycr3RVrDi8DIOkIGNhJlKfuyQM4tIRAI062MaV8sfjQKYVGjOBaZBOA87z+IhZE9DA=='],
  JSZip   : ['https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js',
             'sha512-XMVd28F1oH/O71fzwBnV7HucLxVwtxf26XV8P4wPk26EDxuGZ91N8bsOttmnomcCD3CS5ZMRL50H0GgOHvegtg=='],
};
Object.entries(BIBLIOTHEQUES_CDN).forEach(([globale, [src, integrity]]) => {
  if (window[globale]) return;
  document.head.appendChild(Object.assign(document.createElement('script'), { src, integrity, crossOrigin: 'anonymous' }));
});

/* ────────────────────────────────
   ÉTAT GLOBAL — Split
──────────────────────────────── */
let workbook       = null;   // Workbook SheetJS actif
let sourceSheet    = null;   // Feuille active
let sheetData      = [];     // Données JSON
let headers        = [];     // Noms des colonnes
let colFormats     = {};     // { colIndex: formatString }
let activeSheetName = '';    // Nom de la feuille sélectionnée
let fileName       = '';     // Nom du fichier sans extension
let headerRowIndex = 0;      // Index 0-based de la 1re ligne d'en-tête
let headerRowCount = 1;      // Nombre de lignes d'en-tête
let splitBuffer    = null;   // Contenu du fichier d'origine : gabarit (template.js)

/* ────────────────────────────────
   ÉTAT GLOBAL — Merge
──────────────────────────────── */
let mergeQueue       = [];
// Chaque élément : { name, size, lastModified, sheets, sheetNames, ws, sheetName, buffer, sheetData, headers, entetes, colFormats }
// entetes : noms écrits dans le fichier ; headers : les mêmes après correspondance des colonnes
let mergeModele      = null; // Fichier de la file servant de modèle, MODELE_CHARGE, ou null (le 1er)
let mergeHeaderStart = 0;    // Index 0-based de la 1re ligne d'en-tête (identique pour tous les fichiers)
let mergeHeaderCount = 1;    // Nombre de lignes d'en-tête
const mergeCorr      = new Map();   // Correspondance confirmée : colonne d'un fichier → colonne du modèle

/* ────────────────────────────────
   ÉTAT GLOBAL — Modèle envoyé à part (commun aux deux modes)
──────────────────────────────── */
const MODELE_CHARGE = 'charge';
let modeleCharge = null;     // { name, buffer, wb }
let splitModele  = null;     // Tableau du modèle utilisé par le découpage (null : fichier d'origine)
let splitBloque  = false;    // Modèle inutilisable, ou colonnes qui seraient perdues
let splitRenoms  = [];       // Noms des colonnes du fichier après correspondance avec le modèle
const splitCorr  = new Map();

/* ════════════════════════════════
   MODE SWITCHER
════════════════════════════════ */
function switchMode(mode) {
  document.querySelectorAll('.mode-btn').forEach(b => b.classList.toggle('active', b.dataset.mode === mode));
  ['split', 'merge', 'tools'].forEach(m => document.getElementById(`${m}Section`).classList.toggle('active', m === mode));
}

/* ════════════════════════════════
   HELPERS PARTAGÉS
════════════════════════════════ */

/**
 * Détecter le type d'un format numérique Excel.
 * @param {string} fmt - Format string SheetJS (cell.z)
 * @returns {'pct'|'num'|'date'|'txt'}
 */
function detectType(fmt) {
  if (!fmt || fmt === 'General' || fmt === '@') return 'txt';
  if (fmt.includes('%'))                         return 'pct';
  if (/[yYdDhH]/.test(fmt) && /[mM]/.test(fmt)) return 'date';
  if (/[#0]/.test(fmt))                          return 'num';
  return 'txt';
}

/**
 * Retourner la classe CSS et le libellé arabe pour un type de format.
 * @param {string} type
 * @returns {[string, string]} [cssClass, arabicLabel]
 */
function fmtBadge(type) {
  return {
    pct  : ['badge-pct',  'نسبة مئوية'],
    num  : ['badge-num',  'رقمي'],
    date : ['badge-date', 'تاريخ'],
    txt  : ['badge-txt',  'نص'],
  }[type] || ['badge-txt', 'نص'];
}

/**
 * Extraire les formats numériques d'une feuille SheetJS.
 * Parcourt les 10 premières lignes de données pour chaque colonne.
 * @param {object} sheet  - Feuille SheetJS
 * @param {string[]} hdrs - Noms des colonnes
 * @param {number} startRow - Index 0-based de la ligne d'en-tête (défaut : 0)
 * @returns {{ [colIndex]: string }} Map colIndex → formatString
 */
function extractFormats(sheet, hdrs, startRow = 0) {
  const fmts = {};
  const range = XLSX.utils.decode_range(sheet['!ref'] || 'A1');
  for (let C = range.s.c; C <= range.e.c; C++) {
    // Les données commencent à startRow+1 (startRow = ligne d'en-tête)
    for (let R = startRow + 1; R <= Math.min(startRow + 10, range.e.r); R++) {
      const cell = sheet[XLSX.utils.encode_cell({ r: R, c: C })];
      if (cell && cell.z && cell.z !== 'General') {
        fmts[C - range.s.c] = cell.z;
        break;
      }
    }
  }
  return fmts;
}

/**
 * Créer un <span> dont le texte n'est jamais interprété comme du HTML
 * (en-têtes, formats et noms de fichiers viennent des fichiers de l'utilisateur).
 * @param {string} cls
 * @param {string} txt
 * @returns {HTMLSpanElement}
 */
function span(cls, txt) {
  return Object.assign(document.createElement('span'), { className: cls, textContent: txt });
}

/**
 * Afficher la liste des formats dans un élément DOM.
 * @param {HTMLElement} listEl
 * @param {string[]} hdrs
 * @param {{ [colIndex]: string }} fmts
 */
function renderFmtList(listEl, hdrs, fmts) {
  listEl.innerHTML = '';
  let found = false;
  hdrs.forEach((h, i) => {
    const fmt = fmts[i], type = detectType(fmt);
    if (type === 'txt') return;
    found = true;
    const [cls, lbl] = fmtBadge(type);
    const row = document.createElement('div');
    row.className = 'fmt-row';
    row.replaceChildren(span(`fmt-badge ${cls}`, lbl), span('fmt-colname', h), span('fmt-code', fmt));
    listEl.appendChild(row);
  });
  if (!found) {
    listEl.innerHTML = '<div class="fmt-row" style="color:#a0aec0;font-size:.78rem">جميع الأعمدة بتنسيق عام</div>';
  }
}

/**
 * Prévenir l'utilisateur qu'un fichier n'a pas pu être lu (corrompu, protégé, non Excel).
 * @param {string} nom - Nom du fichier
 */
function alertFichierInvalide(nom) {
  alert(`❌ ${nom}\nتعذّرت قراءة الملف — تأكد أنه ملف Excel سليم وغير محمي بكلمة مرور`);
}

/** Ajouter une ligne en tête d'un journal. */
function ajouterLog(boite, texte) {
  boite.prepend(Object.assign(document.createElement('div'), { className: 'log-item', textContent: texte }));
}

/** Signaler les colonnes dont la formule n'a pas pu suivre les lignes. */
function logFormules(boite, gabarit) {
  if (gabarit.lost.size) ajouterLog(boite, `⚠️ صيغ تعتمد على أسطر أو أوراق أخرى، احتُفظ بقيمها فقط — الأعمدة: ${[...gabarit.lost].join('، ')}`);
}

/** Lignes de texte dans une boîte (jamais interprétées comme du HTML). */
function afficherLignes(boite, textes) {
  boite.replaceChildren(...textes.map(t => Object.assign(document.createElement('div'), { textContent: t })));
}

/** Remplacer les options d'une liste de colonnes en gardant le choix s'il existe encore. */
function remplirColonnes(id, cols, vide) {
  const sel = document.getElementById(id), avant = sel.value;
  sel.replaceChildren(...(vide === undefined ? [] : [new Option(vide, '')]), ...cols.map(h => new Option(h, h)));
  if (cols.includes(avant)) sel.value = avant;
  return sel;
}

/** Télécharger un contenu produit dans la page. */
function telecharger(contenu, nom, type = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet') {
  const blob = contenu instanceof Blob ? contenu : new Blob([contenu], { type });
  if (window.PontAndroid) { enregistrerAndroid(blob, nom); return; }
  const a = Object.assign(document.createElement('a'), {
    href     : URL.createObjectURL(blob),
    download : nom,
  });
  a.click();
  URL.revokeObjectURL(a.href);
}

/** Application Android (android/) : le téléchargement est confié à l'application, morceau par morceau. */
let envoiAndroid = Promise.resolve();   // un seul fichier à la fois
function enregistrerAndroid(blob, nom) {
  const morceau = 3 * 2 ** 18;
  const base64  = b => new Promise((ok, ko) => {
    const r = new FileReader();
    r.onload  = () => ok(r.result.slice(r.result.indexOf(',') + 1));
    r.onerror = () => ko(r.error);
    r.readAsDataURL(b);
  });
  envoiAndroid = envoiAndroid.then(async () => {
    let ok = PontAndroid.commencer(nom, blob.type || 'application/zip');
    for (let i = 0; ok && i < blob.size; i += morceau) ok = PontAndroid.ecrire(await base64(blob.slice(i, i + morceau)));
    if (!ok || !PontAndroid.terminer()) throw new Error('écriture refusée');
  }).catch(err => {
    console.error(err);
    alert(`❌ ${nom}\nتعذّر حفظ الملف — تأكد من وجود مساحة كافية ومن السماح للتطبيق بالوصول إلى الملفات`);
  });
}

/**
 * Classeur simple, de droite à gauche.
 * @param {{ nom: string, aoa: any[][] }[]} feuilles
 */
function classeurSimple(feuilles) {
  const wb = XLSX.utils.book_new();
  wb.Workbook = { Views: [{ RTL: true }] };
  feuilles.forEach(({ nom, aoa }) => {
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws['!cols'] = aoa[0].map(() => ({ wch: 22 }));
    XLSX.utils.book_append_sheet(wb, ws, nom);
  });
  return XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
}

/* ── Tri ── */
const ordreTexte = new Intl.Collator('ar', { numeric: true, sensitivity: 'base' });

/**
 * Trier des éléments selon une ou deux colonnes : nombres et dates, puis textes ; cases vides toujours à la fin.
 * @param {any[]} liste
 * @param {string} prefixe - Champs de l'écran : '' (découpage) ou 'm' (fusion)
 * @param {(e: any) => object} ligne - Ligne de données d'un élément
 */
function trier(liste, prefixe = '', ligne = e => e) {
  const id   = n => document.getElementById(prefixe ? `m${n}` : n[0].toLowerCase() + n.slice(1)).value;
  const cols = [id('TriCol'), id('TriCol2')].filter(Boolean);
  if (!cols.length) return liste;
  const sens = id('TriSens') === 'desc' ? -1 : 1;
  const cle  = v => {
    if (v instanceof Date) return +v;
    const t = String(v ?? '').trim(), n = Number(t.replace(',', '.'));
    return t === '' ? null : Number.isNaN(n) ? t : n;
  };
  const comparer = (x, y) => {
    if (x === null || y === null) return (x === null) - (y === null);
    const nx = typeof x === 'number', ny = typeof y === 'number';
    return sens * (nx && ny ? x - y : nx !== ny ? ny - nx : ordreTexte.compare(x, y));
  };
  return liste.map(e => [e, cols.map(c => cle(ligne(e)[c]))])
    .sort(([, x], [, y]) => comparer(x[0], y[0]) || (cols.length > 1 ? comparer(x[1], y[1]) : 0))
    .map(([e]) => e);
}

/** Dire si la mise en forme d'origine a pu être reprise. */
function logGabarit(boite, gabarit) {
  ajouterLog(boite, gabarit.converted
    ? '⚠️ الملف ليس بصيغة xlsx — لا يمكن الحفاظ على تنسيقه الأصلي'
    : '📐 القالب: تنسيق الملف الأصلي محفوظ');
  if (gabarit.unfiltered) ajouterLog(boite, '🧹 أُزيلت التصفية من الملف وأُظهرت الصفوف المخفية بها');
}

/**
 * Rendre un nom de fichier unique dans le ZIP (Windows ignore la casse : « A » et « a » s'écraseraient).
 * @param {string} nom - Nom déjà nettoyé, sans extension
 * @param {Set<string>} pris - Noms déjà utilisés (en minuscules), mis à jour
 * @returns {string}
 */
function nomUnique(nom, pris) {
  let res = nom, n = 2;
  while (pris.has(res.toLowerCase())) res = `${nom}_${n++}`;
  pris.add(res.toLowerCase());
  return res;
}

/* ════════════════════════════════
   EN-TÊTE SUR UNE OU PLUSIEURS LIGNES (Split + Merge)
════════════════════════════════ */

/**
 * Construire les noms de colonnes d'un en-tête sur une ou plusieurs lignes.
 * Les cellules fusionnées propagent leur valeur ; les lignes sont jointes par « / ».
 * @param {object} sheet - Feuille SheetJS
 * @param {number} debut - Index 0-based de la 1re ligne d'en-tête
 * @param {number} nb    - Nombre de lignes d'en-tête
 * @returns {string[]} Un nom unique par colonne de la plage de la feuille
 */
function lireEntetes(sheet, debut, nb) {
  const rg      = XLSX.utils.decode_range(sheet['!ref'] || 'A1');
  const fusions = sheet['!merges'] || [];
  const texte   = (r, c) => {
    const f    = fusions.find(m => r >= m.s.r && r <= m.e.r && c >= m.s.c && c <= m.e.c);
    const cell = sheet[XLSX.utils.encode_cell(f ? f.s : { r, c })];
    return cell && cell.v != null ? String(cell.w ?? cell.v).trim() : '';
  };
  const pris = new Set();
  const noms = [];
  for (let c = rg.s.c; c <= rg.e.c; c++) {
    const parts = [];
    for (let r = debut; r < debut + nb; r++) {
      const t = texte(r, c);
      if (t && parts[parts.length - 1] !== t) parts.push(t);   // fusion verticale : ne pas répéter
    }
    noms.push(nomUnique(parts.join(' / ') || `عمود ${XLSX.utils.encode_col(c)}`, pris));
  }
  return noms;
}

/**
 * Lire un tableau sous un en-tête configurable.
 * Chaque ligne porte __rowNum__ (propriété non énumérable de SheetJS) : index réel de la ligne source.
 * @param {string[]} [hdrs] - Noms à donner aux colonnes (par défaut : ceux de l'en-tête)
 * @returns {{ headers: string[], sheetData: object[], colFormats: object }}
 */
function lireTableau(sheet, debut, nb, hdrs = lireEntetes(sheet, debut, nb)) {
  return {
    headers    : hdrs,
    sheetData  : XLSX.utils.sheet_to_json(sheet, { header: hdrs, range: debut + nb, defval: '' }),
    colFormats : extractFormats(sheet, hdrs, debut + nb - 1),
  };
}

/* ════════════════════════════════
   CORRESPONDANCE DES COLONNES
   Propose, l'utilisateur confirme : rien n'est renommé sans son accord.
════════════════════════════════ */

/** Clé de comparaison large : comme cleNormalisee, sans accents ni ponctuation, chiffres arabes unifiés. */
function cleLarge(s) {
  return cleNormalisee(String(s).normalize('NFKD').replace(/\p{M}/gu, '')
    .replace(/[٠-٩]/g, d => d.charCodeAt(0) - 0x660)
    .replace(/[^\p{L}\p{N}]+/gu, ' '));
}

// Noms équivalents rencontrés dans les listes scolaires (français / arabe)
const SYNONYMES = [
  ['nom', 'nom complet', 'nom et prenom', 'nom prenom', 'الاسم', 'الاسم الكامل', 'الاسم والنسب', 'اسم التلميذ'],
  ['prenom', 'الاسم الشخصي'],
  ['nom de famille', 'النسب', 'الاسم العائلي'],
  ['ecole', 'etablissement', 'nom etablissement', 'المؤسسة', 'اسم المؤسسة', 'المدرسة', 'اسم المدرسة'],
  ['massar', 'code massar', 'مسار', 'رمز مسار', 'رقم مسار', 'رقم التلميذ'],
  ['naissance', 'date naissance', 'date de naissance', 'تاريخ الازدياد', 'تاريخ الميلاد'],
  ['tel', 'telephone', 'gsm', 'الهاتف', 'رقم الهاتف'],
  ['note', 'النقطة'], ['moyenne', 'المعدل'], ['classe', 'القسم'], ['niveau', 'المستوى'],
  ['sexe', 'genre', 'النوع', 'الجنس'], ['commune', 'الجماعة'], ['adresse', 'العنوان'],
].map(l => l.map(cleLarge));

/** Même clé pour deux noms de colonnes équivalents. */
function cleColonne(nom) {
  const k = cleLarge(nom), i = SYNONYMES.findIndex(l => l.includes(k));
  return i < 0 ? k : `#${i}`;
}

/** Ressemblance de deux noms de colonnes, de 0 à 1. */
function ressemblance(a, b) {
  const x = cleLarge(a), y = cleLarge(b);
  if (!x || !y) return 0;
  if (x === y) return 1;
  if (cleColonne(a) === cleColonne(b)) return 0.95;
  const paires = s => new Set([...s].slice(1).map((c, i) => [...s][i] + c));
  const px = paires(x), py = paires(y);
  const dice = 2 * [...px].filter(p => py.has(p)).length / (px.size + py.size || 1);
  const [court, long] = x.length < y.length ? [x, y] : [y, x];
  return Math.max(dice, court.length > 2 && ` ${long} `.includes(` ${court} `) ? 0.7 : 0);
}

/** Colonne la plus ressemblante, ou '' si aucune ne l'est assez. */
function suggererColonne(nom, cibles) {
  const [score, cible] = cibles.map(c => [ressemblance(nom, c), c]).sort((a, b) => b[0] - a[0])[0] || [0, ''];
  return score >= 0.7 ? cible : '';
}

/** Appliquer les correspondances confirmées aux colonnes d'un fichier, sans jamais créer deux fois le même nom. */
function renommer(entetes, cibles, corr) {
  const pris = new Set(entetes);
  return entetes.map(h => {
    const c = corr.get(h);
    if (!c || cibles.includes(h) || !cibles.includes(c) || pris.has(c)) return h;
    pris.add(c);
    return c;
  });
}

/**
 * Afficher les colonnes à faire correspondre.
 * @param {Map<string, string[]>} sources - Colonne du fichier → colonnes du modèle encore libres
 * @param {string[]} cibles - Colonnes du modèle
 * @param {Map<string, string>} corr - Correspondances confirmées, mises à jour
 * @param {Function} appliquer - Appelée après confirmation
 */
function renderCorrespondances(box, sources, cibles, corr, appliquer) {
  box.classList.toggle('hidden', !sources.size);
  if (!sources.size) { box.replaceChildren(); return; }
  const choix = [...sources].map(([src, libres]) => {
    const sel = document.createElement('select');
    sel.append(new Option('— بدون مطابقة —', ''), ...cibles.map(c => new Option(c, c)));
    const confirmee = corr.has(src) && (corr.get(src) === '' || cibles.includes(corr.get(src)));
    sel.value = confirmee ? corr.get(src) : suggererColonne(src, libres);
    const lab = document.createElement('label');
    lab.append(span('corr-src', `${confirmee ? '✅' : '❔'} ${src}`), ' ← ', sel);
    return { src, sel, lab };
  });
  const btn = Object.assign(document.createElement('button'), { className: 'hr-apply', textContent: '✓ تأكيد المطابقة' });
  btn.addEventListener('click', () => {
    choix.forEach(({ src, sel }) => corr.set(src, sel.value));
    appliquer();
  });
  box.replaceChildren(span('label', 'مطابقة الأعمدة — عمود الملف ← عمود النموذج (تحقق ثم أكّد)'), ...choix.map(c => c.lab), btn);
}

/* ════════════════════════════════
   MODÈLE — fichier d'origine ou fichier envoyé à part
   Il fournit titres, colonnes et mise en forme ; ses propres données ne sont jamais reprises
   (sauf à la fusion, quand le modèle est aussi un des fichiers à fusionner).
════════════════════════════════ */

/** Lire le modèle envoyé, puis appeler `ensuite`. */
function chargerModele(input, ensuite) {
  const file = input.files[0];
  input.value = '';   // permettre de renvoyer le même fichier après modification
  if (!file) return;
  const reader = new FileReader();
  reader.onerror = () => alertFichierInvalide(file.name);
  reader.onload = e => {
    try {
      const wb = XLSX.read(e.target.result, { type: 'array', cellNF: true, cellStyles: true, xlfn: true });
      modeleCharge = { name: file.name, buffer: e.target.result, wb };
    } catch (err) {
      console.error(err);
      alertFichierInvalide(file.name);
      return;
    }
    ensuite();
    // Le modèle est commun aux deux modes : actualiser les deux écrans
    if (workbook) { majModeleSplit(); updateUniq(); }
    if (mergeQueue.length) renderMergeList();
  };
  reader.readAsArrayBuffer(file);
}

/**
 * Trouver dans le modèle envoyé la feuille et les lignes d'en-tête qui correspondent le mieux aux données.
 * @param {string[]} noms - Colonnes des données
 * @param {number} nb     - Nombre de lignes d'en-tête des données (essayé en premier)
 * @returns {object|null} Tableau du modèle, ou null si aucune colonne ne correspond
 */
function tableauModele(noms, nb) {
  const cherches = new Set(noms.filter(n => !/^عمود [A-Z]+$/.test(n)).map(cleColonne));   // sauf les noms donnés aux colonnes sans titre
  let choix = null, meilleur = 0;
  modeleCharge.wb.SheetNames.forEach(sheetName => {
    const ws = modeleCharge.wb.Sheets[sheetName];
    if (!ws || !ws['!ref']) return;
    const fin = Math.min(XLSX.utils.decode_range(ws['!ref']).e.r, 49);
    for (const n of new Set([nb, 1, 2, 3])) {
      for (let debut = 0; debut + n - 1 <= fin; debut++) {
        const score = lireEntetes(ws, debut, n).filter(h => cherches.has(cleColonne(h))).length;
        if (score > meilleur) { meilleur = score; choix = { sheetName, ws, debut, nb: n }; }
      }
    }
  });
  return choix && { ...choix, name: modeleCharge.name, buffer: modeleCharge.buffer, ...lireTableau(choix.ws, choix.debut, choix.nb) };
}

/** Colonnes non vides des données que le modèle n'a pas. */
function colonnesPerdues(hdrs, rows, modele) {
  return hdrs.filter(h => !modele.headers.includes(h) && rows.some(r => r[h] !== ''));
}

/** Texte décrivant où le tableau a été trouvé dans le modèle. */
function descriptionModele(m) {
  return `📄 ${m.name} — الورقة «${m.sheetName}»، رأس الجدول في السطر ${m.debut + 1}${m.nb > 1 ? `–${m.debut + m.nb}` : ''}`;
}
const MODELE_INTROUVABLE = '❌ لم يُعثر في النموذج على أي عمود من أعمدة الملف';

/** Découpage : relire le choix du modèle et vérifier ses colonnes. */
function majModeleSplit() {
  const sel    = document.getElementById('splitModelSelect');
  const choisi = sel.value;
  sel.replaceChildren(new Option('— الملف الأصلي —', ''), ...(modeleCharge ? [new Option(modeleCharge.name, MODELE_CHARGE)] : []));
  sel.value = modeleCharge ? choisi : '';
  const infos = [];
  splitModele = null;
  splitBloque = false;
  splitRenoms = headers;
  let aRelier = new Map();
  if (sel.value) {
    splitModele = tableauModele(headers, headerRowCount);
    if (!splitModele) {
      infos.push(MODELE_INTROUVABLE);
      splitBloque = true;
    } else {
      infos.push(descriptionModele(splitModele));
      const cibles = splitModele.headers;
      splitRenoms  = renommer(headers, cibles, splitCorr);
      aRelier = new Map(colonnesPerdues(headers, sheetData, splitModele).map(h => [h, cibles.filter(c => !headers.includes(c))]));
      const perdues = colonnesPerduesSplit();
      if (perdues.length) {
        splitBloque = !document.getElementById('optSplitExtra').checked;
        infos.push(splitBloque
          ? `❌ أعمدة غير موجودة في النموذج: ${perdues.join('، ')} — فعّل خيار إضافة الأعمدة أو غيّر النموذج`
          : `⚠️ أعمدة إضافية ستُضاف في آخر الجدول: ${perdues.join('، ')}`);
      }
    }
  }
  document.getElementById('splitExtraLbl').classList.toggle('hidden', !sel.value);
  afficherLignes(document.getElementById('splitModelInfo'), infos);
  renderCorrespondances(document.getElementById('splitCorr'), aRelier, splitModele ? splitModele.headers : [], splitCorr,
    () => { majModeleSplit(); updateUniq(); });
}

/** Colonnes non vides du fichier découpé que le modèle n'a pas, après correspondance. */
function colonnesPerduesSplit() {
  return colonnesPerdues(headers.filter((h, i) => splitRenoms[i] === h), sheetData, splitModele);
}
['splitModelSelect', 'optSplitExtra'].forEach(id => document.getElementById(id).addEventListener('change', () => { majModeleSplit(); updateUniq(); }));
document.getElementById('splitModelInput').addEventListener('change', e => chargerModele(e.target, () => {
  majModeleSplit();
  document.getElementById('splitModelSelect').value = MODELE_CHARGE;
}));

/** Fusion : tableau servant de modèle (null si le modèle envoyé ne correspond pas). */
function modeleFusion() {
  if (mergeModele === MODELE_CHARGE) return tableauModele([...new Set(mergeQueue.flatMap(it => it.entetes))], mergeHeaderCount);
  const item = mergeQueue.includes(mergeModele) ? mergeModele : mergeQueue[0];
  return Object.assign(item, { debut: mergeHeaderStart, nb: mergeHeaderCount });
}
document.getElementById('mergeModelSelect').addEventListener('change', e => {
  mergeModele = e.target.value === MODELE_CHARGE ? MODELE_CHARGE : mergeQueue[+e.target.value];
  renderMergeList();
});
document.getElementById('mergeModelInput').addEventListener('change', e => chargerModele(e.target, () => {
  mergeModele = MODELE_CHARGE;
  renderMergeList();
}));

/**
 * Ouvrir un modèle et préparer l'écriture de lignes à sa mise en forme.
 * @param {object} modele - { buffer, sheetName, ws, headers, sheetData, debut, nb }
 * @param {string[]} colonnes - Colonnes du modèle, puis colonnes ajoutées
 * @returns {Promise<{ gabarit: object, ecrire: Function, colonne: Function }>}
 *   ecrire(i, cellule, origine) : i = rang de la ligne ; cellule(nom) = cellule SheetJS ;
 *   origine = index d'une ligne du modèle à garder telle quelle (seules les colonnes ajoutées sont écrites) ;
 *   colonne(nom) = index de la colonne dans la feuille
 */
async function ouvrirModele(modele, colonnes, logBox) {
  const nRef        = modele.headers.length;
  const c0          = XLSX.utils.decode_range(modele.ws['!ref'] || 'A1').s.c;
  const derniereCol = c0 + nRef - 1;
  const finEntete   = modele.debut + modele.nb - 1;
  const donnees     = modele.sheetData.map(r => r.__rowNum__);
  const gabarit     = await openTemplate(modele.buffer, modele.sheetName, finEntete, donnees.length ? donnees[donnees.length - 1] : finEntete);
  logGabarit(logBox, gabarit);
  addColumns(gabarit, derniereCol, colonnes.slice(nRef));

  // Lignes de style : celles du modèle, sinon ses lignes vides déjà mises en forme.
  // On alterne la 2e et la 3e (bandes de couleur) : la 1re et la dernière ont souvent des bordures particulières.
  const sources = donnees.length ? donnees : [...gabarit.rows.keys()].slice(0, 2);
  const styles  = (sources.length > 3 ? [sources[2], sources[1]] : sources).map(n => blankRow(gabarit, gabarit.rows.get(n)));

  // Formules du modèle à recopier (la 1re utilisable de chaque colonne)
  const formules = new Map();
  modele.headers.forEach((h, k) => {
    const trouvees = sources.slice(0, 20)
      .map(de => ({ de, ...modele.ws[XLSX.utils.encode_cell({ r: de, c: c0 + k })] })).filter(c => c.f);
    const bonne = trouvees.find(({ f, F, de }) => !F && moveFormula(gabarit, f, de, de) !== null);
    if (bonne) formules.set(k, bonne);
    else if (trouvees.length) gabarit.lost.add(XLSX.utils.encode_col(c0 + k));
  });

  const ecrire  = (i, cellule, origine) => {
    const garder = origine !== undefined, vers = finEntete + 1 + i;
    const ligne  = garder ? gabarit.rows.get(origine) : blankRow(gabarit, styles[i % styles.length]);
    colonnes.forEach((h, k) => {
      const ajoutee = k >= nRef;
      if (garder && !ajoutee) return;
      const src = cellule(h);
      putCell(gabarit, ligne, c0 + k, src, ajoutee ? derniereCol : undefined);
      // Une valeur saisie dans les données n'est jamais remplacée par une formule
      if (formules.has(k) && (!celluleRemplie(src) || src.f)) {
        putFormula(gabarit, ligne, c0 + k, formules.get(k).f, formules.get(k).de, vers);
      }
    });
    if (garder) keepFormulas(gabarit, modele.ws, ligne, origine, vers);
    return ligne;
  };
  return { gabarit, ecrire, colonne: h => c0 + colonnes.indexOf(h) };
}

/** La cellule SheetJS contient-elle autre chose que des espaces ? */
const celluleRemplie = c => !!c && String(c.v ?? '').trim() !== '';

/** Accès aux cellules d'un tableau par nom de colonne : (ligne, nom) → cellule SheetJS. */
function lecteurCellules(ws, hdrs) {
  const debut = XLSX.utils.decode_range(ws['!ref'] || 'A1').s.c;
  const cols  = new Map(hdrs.map((h, k) => [h, debut + k]));
  return (row, h) => (cols.has(h) ? ws[XLSX.utils.encode_cell({ r: row.__rowNum__, c: cols.get(h) })] : null);
}

/* ════════════════════════════════
   SPLIT — Chargement du fichier
════════════════════════════════ */
const splitDrop = document.getElementById('splitDrop');
splitDrop.addEventListener('dragover', e => { e.preventDefault(); splitDrop.classList.add('over'); });
splitDrop.addEventListener('dragleave', () => splitDrop.classList.remove('over'));
splitDrop.addEventListener('drop', e => {
  e.preventDefault();
  splitDrop.classList.remove('over');
  handleSplitFile(e.dataTransfer.files[0]);
});
document.getElementById('splitInput').addEventListener('change', e => handleSplitFile(e.target.files[0]));

function handleSplitFile(file) {
  if (!file) return;
  fileName = file.name.replace(/\.[^/.]+$/, '');
  const reader = new FileReader();
  reader.onerror = () => alertFichierInvalide(file.name);
  reader.onload = e => {
    try {
      workbook    = XLSX.read(e.target.result, { type: 'array', cellDates: true, cellNF: true, cellStyles: true, xlfn: true });
      splitBuffer = e.target.result;
      document.getElementById('splitDzTitle').textContent = file.name;
      document.getElementById('splitDzSub').textContent   = (file.size / 1024).toFixed(0) + ' KB — انقر لتغيير';

      if (document.getElementById('optMemo').checked) {
        // F14 : reprendre l'en-tête mémorisé
        ({ debut: headerRowIndex, nb: headerRowCount } = lireChampsEnTete('headerRowInput', 'headerCountInput'));
      } else {
        // Réinitialiser l'en-tête (ligne 1, une seule ligne) pour chaque nouveau fichier
        headerRowIndex = 0;
        headerRowCount = 1;
        document.getElementById('headerRowInput').value   = 1;
        document.getElementById('headerCountInput').value = 1;
      }

      const names     = workbook.SheetNames;
      const sheetCard = document.getElementById('sheetCard');

      if (names.length > 1) {
        const tabs = document.getElementById('sheetTabs');
        tabs.innerHTML = '';
        names.forEach((n, i) => {
          const btn = document.createElement('button');
          btn.className   = 'sheet-tab' + (i === 0 ? ' active' : '');
          btn.textContent = n;
          btn.onclick     = () => selectSheet(n);
          tabs.appendChild(btn);
        });
        sheetCard.classList.remove('hidden');
      } else {
        sheetCard.classList.add('hidden');
      }

      document.getElementById('headerRowCard').classList.remove('hidden');
      selectSheet(names[0]);
    } catch (err) {
      console.error(err);
      alertFichierInvalide(file.name);
    }
  };
  reader.readAsArrayBuffer(file);
}

/**
 * Charger une feuille et mettre à jour l'interface Split.
 * Lecture du tableau sous l'en-tête configuré (headerRowIndex, headerRowCount).
 * @param {string} name - Nom de la feuille
 */
function selectSheet(name) {
  activeSheetName = name;
  document.querySelectorAll('.sheet-tab').forEach(b => b.classList.toggle('active', b.textContent === name));

  sourceSheet = workbook.Sheets[name];
  ({ headers, sheetData, colFormats } = lireTableau(sourceSheet, headerRowIndex, headerRowCount));

  const sel = document.getElementById('colSelect');
  sel.replaceChildren(...headers.map(h => new Option(h, h)));
  sel.onchange  = updateUniq;
  const sel2 = document.getElementById('colSelect2');   // F5 : colonne additionnelle, aucune par défaut
  sel2.replaceChildren(new Option('— لا شيء —', ''), ...headers.map(h => new Option(h, h)));
  sel2.onchange = updateUniq;

  ['triCol', 'triCol2'].forEach(id => remplirColonnes(id, headers, '— بدون —').onchange = updateUniq);

  document.getElementById('stCols').textContent  = headers.length;
  majModeleSplit();
  remplirFiltre();   // appelle updateUniq (compteurs + état du bouton)
  renderFmtList(document.getElementById('splitFmtList'), headers, colFormats);
  renderHeaderPreview();
  renderApercu();
  remplirQualCol();

  document.getElementById('splitConfigCard').classList.remove('hidden');
  document.getElementById('splitProgWrap').style.display = 'none';
  document.getElementById('splitLog').style.display      = 'none';
  document.getElementById('splitLog').innerHTML          = '';
  document.getElementById('splitProgFill').style.width   = '0%';
}

/**
 * Afficher un aperçu du contenu de la ligne d'en-tête sélectionnée.
 * Montre les 4 premières valeurs de la ligne pour aider l'utilisateur à vérifier.
 */
function renderHeaderPreview(el = document.getElementById('hrPreview'), hdrs = headers, debut = headerRowIndex, nb = headerRowCount) {
  if (!hdrs.length) {
    el.replaceChildren(span('pr-empty', 'لا توجد بيانات'));
    return;
  }
  const lignes = nb > 1 ? `الأسطر ${debut + 1}–${debut + nb}` : `السطر ${debut + 1}`;
  // Afficher les 4 premiers noms de colonnes détectés
  const parts = [span('pr-label', `${lignes} ←`), ' '];
  hdrs.slice(0, 4).forEach((h, i) => {
    if (i) parts.push(span('pr-label', ' | '));
    parts.push(span('pr-val', h));
  });
  if (hdrs.length > 4) parts.push(span('pr-label', `... +${hdrs.length - 4} عمود`));
  el.replaceChildren(...parts);
}

/**
 * Texte lisible d'une valeur de cellule (dates au format jj/mm/aaaa, suivies de l'heure s'il y en a une).
 * @param {*} v
 * @returns {string}
 */
function texteCellule(v) {
  if (v instanceof Date) {
    const p = n => String(n).padStart(2, '0');
    const d = new Date(Math.round(v / 60000) * 60000);   // SheetJS peut décaler une date de quelques secondes
    const heure = d.getHours() || d.getMinutes() ? ` ${p(d.getHours())}:${p(d.getMinutes())}` : '';
    return `${p(d.getDate())}/${p(d.getMonth() + 1)}/${d.getFullYear()}${heure}`;
  }
  return String(v ?? '');
}

/**
 * Afficher les 5 premières lignes de données sous l'en-tête choisi (vérification visuelle).
 */
function renderApercu() {
  const ligne = (tag, textes) => {
    const tr = document.createElement('tr');
    textes.forEach(t => tr.appendChild(Object.assign(document.createElement(tag), { textContent: t })));
    return tr;
  };
  const thead = document.createElement('thead');
  const tbody = document.createElement('tbody');
  thead.appendChild(ligne('th', headers));
  sheetData.slice(0, 5).forEach(row => tbody.appendChild(ligne('td', headers.map(h => texteCellule(row[h])))));
  document.getElementById('dataPreview').replaceChildren(thead, tbody);
}

/**
 * Incrémenter / décrémenter le numéro de ligne d'en-tête.
 * @param {number} delta - +1 ou -1
 */
function changeHeaderRow(delta) {
  const input = document.getElementById('headerRowInput');
  const newVal = Math.max(1, parseInt(input.value || 1) + delta);
  input.value = newVal;
}

/**
 * Lire un couple (1re ligne, nombre de lignes) d'en-tête depuis deux champs, en le bornant.
 * @returns {{ debut: number, nb: number }} debut en index 0-based
 */
function lireChampsEnTete(idDebut, idNb) {
  const inDebut = document.getElementById(idDebut), inNb = document.getElementById(idNb);
  const debut   = Math.max(1, parseInt(inDebut.value) || 1);
  const nb      = Math.min(10, Math.max(1, parseInt(inNb.value) || 1));
  inDebut.value = debut;
  inNb.value    = nb;
  return { debut: debut - 1, nb };
}

/**
 * Appliquer l'en-tête choisi (1re ligne + nombre de lignes) et recharger les données.
 */
function applyHeaderRow() {
  ({ debut: headerRowIndex, nb: headerRowCount } = lireChampsEnTete('headerRowInput', 'headerCountInput'));
  sauverReglages();
  selectSheet(activeSheetName);
}

/* ── F11 : mode de découpage ── */
const modeParLignes   = () => document.getElementById('splitMode').value === 'n';
const tailleParLignes = () => Math.max(1, parseInt(document.getElementById('chunkSize').value) || 1);

/**
 * Mettre à jour les compteurs (lignes après filtre, nombre de fichiers produits), l'avertissement F8
 * et l'état du bouton (bloqué s'il ne reste aucune ligne à découper).
 */
function updateUniq() {
  const n = lignesFiltrees().length, t = sheetData.length;
  const groupes = construireGroupes();
  document.getElementById('stRows').textContent = n === t ? t.toLocaleString() : `${n.toLocaleString()} / ${t.toLocaleString()}`;
  document.getElementById('stUniq').textContent = Object.keys(groupes).length;
  document.getElementById('chunkLbl').classList.toggle('hidden', !modeParLignes());
  renderSimilaires();
  const unSeul = document.getElementById('optOneBook').checked;
  const { noms, erreurs } = nomsFichiers(groupes);
  document.getElementById('nameLbl').classList.toggle('hidden', unSeul);
  document.getElementById('namePreview').textContent = unSeul || !noms.length ? ''
    : erreurs.length ? `❌ ${erreurs.join(' · ')}` : `📄 ${noms[0]}.xlsx`;
  const btn = document.getElementById('splitBtn');
  btn.disabled    = !n || splitBloque || (!unSeul && erreurs.length > 0);
  btn.textContent = n ? '✂️ تقسيم وتنزيل ZIP' : '⛔ لا توجد بيانات تحت رأس الجدول';
}

/**
 * Noms des fichiers produits, d'après le modèle de nom saisi (vide : nom du groupe).
 * Entre accolades : المجموعة (groupe), الرقم (numéro), الملف (fichier d'origine) ou le nom d'une colonne,
 * à condition que cette colonne n'ait qu'une valeur dans chaque fichier.
 * @returns {{ noms: string[], erreurs: string[] }} noms sans extension, dans l'ordre des groupes
 */
function nomsFichiers(groupes) {
  const modele  = document.getElementById('nameTpl').value.trim().replace(/\.xlsx$/i, '') || '{المجموعة}';
  const erreurs = new Set(), pris = new Set(), cles = Object.keys(groupes);
  const noms = cles.map((cle, i) => {
    const nom = modele.replace(/\{([^{}]*)\}/g, (m, champ) => {
      const c = cleLarge(champ);
      if (c === cleLarge('المجموعة')) return cle;
      if (c === cleLarge('الرقم'))    return String(i + 1).padStart(String(cles.length).length, '0');
      if (c === cleLarge('الملف'))    return fileName;
      const col = headers.find(h => cleLarge(h) === c);
      if (!col) { erreurs.add(`${m} غير معروف`); return m; }
      const valeurs = new Set(groupes[cle].map(r => cleGroupe(r[col])));
      if (valeurs.size > 1) erreurs.add(`${m} له عدة قيم في الملف الواحد`);
      return [...valeurs][0];
    });
    return nomUnique(nom.replace(/[\\/*?:"<>|]/g, '_').substring(0, 120).replace(/[. ]+$/, '') || '_', pris);
  });
  return { noms, erreurs: [...erreurs] };
}
document.getElementById('nameTpl').addEventListener('input', () => { if (workbook) updateUniq(); });
['optUnifier', 'optOneBook', 'splitMode', 'chunkSize', 'triSens'].forEach(id => document.getElementById(id).addEventListener('change', updateUniq));

/* ════════════════════════════════
   QUALITÉ DES DONNÉES (F9) — lecture seule
════════════════════════════════ */

// shortcut: format observé du code Massar (une lettre + 9 chiffres), source non officielle ; à ajuster sur un export réel.
const RE_MASSAR = /^[A-Za-z]\d{9}$/;

/** Remplir la liste des colonnes du rapport qualité ; présélectionner une colonne « Massar / مسار ». */
function remplirQualCol() {
  const sel = document.getElementById('qualCol');
  sel.replaceChildren(new Option('— بدون —', ''), ...headers.map(h => new Option(h, h)));
  sel.value = headers.find(h => /massar|مسار/i.test(h)) || '';
  document.getElementById('qualReport').replaceChildren();
}

/** Rapport : codes invalides et en double (colonne choisie), cases vides par colonne. */
function verifierQualite() {
  const col    = document.getElementById('qualCol').value;
  const div    = t => Object.assign(document.createElement('div'), { textContent: t });
  const extrait = (liste, n = 5) => liste.length ? ' — ' + liste.slice(0, n).join('، ') + (liste.length > n ? ' …' : '') : '';
  const lignes = [div(`عدد الصفوف: ${sheetData.length}`)];
  if (col) {
    const invalides = [], vus = new Map();
    sheetData.forEach(r => {
      const v = String(r[col] ?? '').trim();
      if (!v) return;   // les vides sont comptés plus bas
      if (!RE_MASSAR.test(v)) invalides.push(`${v} (السطر ${r.__rowNum__ + 1})`);
      vus.set(v.toUpperCase(), (vus.get(v.toUpperCase()) || 0) + 1);
    });
    const doublons = [...vus].filter(([, n]) => n > 1).map(([v, n]) => `${v} ×${n}`);
    lignes.push(div(`❌ رموز غير صالحة (المتوقع: حرف + 9 أرقام): ${invalides.length}${extrait(invalides)}`));
    lignes.push(div(`⚠️ رموز مكررة: ${doublons.length}${extrait(doublons)}`));
  }
  const vides = headers
    .map(h => [h, sheetData.filter(r => String(r[h] ?? '').trim() === '').length])
    .filter(([, n]) => n);
  lignes.push(div(vides.length ? `⚠️ خانات فارغة: ${vides.map(([h, n]) => `${h} (${n})`).join('، ')}` : '✅ لا توجد خانات فارغة'));
  document.getElementById('qualReport').replaceChildren(...lignes);
}

/* ════════════════════════════════
   SPLIT — Groupes
════════════════════════════════ */

/**
 * Clé de groupement d'une valeur (texte sans espaces de bord, date lisible, vide → « فارغ »).
 * @param {*} v
 * @returns {string}
 */
function cleGroupe(v) {
  return texteCellule(v).trim() || 'فارغ';
}

/**
 * Clé de comparaison tolérante (sert à DÉTECTER, jamais à réécrire une valeur) :
 * espaces multiples/insécables, diacritiques, tatweel, formes de alef/hamza, ى→ي, ة→ه, casse.
 * @param {string} s
 * @returns {string}
 */
function cleNormalisee(s) {
  return s
    .replace(/[ً-ٰٟـ]/g, '')
    .replace(/[أإآٱ]/g, 'ا').replace(/ى/g, 'ي').replace(/ة/g, 'ه').replace(/ؤ/g, 'و').replace(/ئ/g, 'ي')
    .replace(/\s+/g, ' ').trim().toLowerCase();
}

/** F5 : libellé des colonnes de découpage (« col » ou « col - col2 »). */
function libelleCle() {
  const c1 = document.getElementById('colSelect').value, c2 = document.getElementById('colSelect2').value;
  return c2 ? `${c1} - ${c2}` : c1;
}

/** Clé de groupe d'une ligne : colonne de découpage, suivie de la colonne additionnelle si choisie (F5). */
function cleLigne(row) {
  const c1 = document.getElementById('colSelect').value, c2 = document.getElementById('colSelect2').value;
  return c2 ? `${cleGroupe(row[c1])} - ${cleGroupe(row[c2])}` : cleGroupe(row[c1]);
}

/**
 * Familles de clés de groupe presque identiques.
 * @returns {Map<string, Map<string, number>>} clé normalisée → (clé → nombre de lignes), ordre d'apparition
 */
function familles(rows) {
  const f = new Map();
  rows.forEach(r => {
    const k = cleLigne(r), n = cleNormalisee(k);
    if (!f.has(n)) f.set(n, new Map());
    f.get(n).set(k, (f.get(n).get(k) || 0) + 1);
  });
  return f;
}

/* ── F3 : filtre avant découpage (colonne → valeurs EXCLUES ; tout est gardé par défaut) ── */
const filtres = new Map();

/** Lignes restantes après les filtres. */
function lignesFiltrees() {
  if (!filtres.size) return sheetData;
  return sheetData.filter(r => [...filtres].every(([c, exclues]) => !exclues.has(cleGroupe(r[c]))));
}

/** Nouveau tableau : aucun filtre, liste des colonnes à jour. */
function remplirFiltre() {
  filtres.clear();
  const sel = document.getElementById('filterCol');
  sel.replaceChildren(new Option('— بدون تصفية —', ''), ...headers.map(h => new Option(h, h)));
  renderValeursFiltre();
}

/** Cases à cocher des valeurs de la colonne de filtre affichée. */
function renderValeursFiltre() {
  const col = document.getElementById('filterCol').value;
  const box = document.getElementById('filterVals');
  const exclues = filtres.get(col) || new Set();
  const valeurs = col ? [...new Set(sheetData.map(r => cleGroupe(r[col])))] : [];
  box.replaceChildren(...valeurs.map(v => {
    const cb = Object.assign(document.createElement('input'), { type: 'checkbox', value: v, checked: !exclues.has(v) });
    cb.addEventListener('change', () => basculerFiltre(col, v, cb.checked));
    const lab = document.createElement('label');
    lab.append(cb, v);
    return lab;
  }));
  majFiltre();
}

function basculerFiltre(col, v, garder) {
  if (!filtres.has(col)) filtres.set(col, new Set());
  const exclues = filtres.get(col);
  if (garder) exclues.delete(v); else exclues.add(v);
  if (!exclues.size) filtres.delete(col);
  majFiltre();
}

function majFiltre() {
  document.getElementById('filterResume').textContent = [...filtres]
    .map(([c, ex]) => `${c}: ${ex.size} قيمة مستبعدة`).join(' · ');
  updateUniq();
}

function reinitialiserFiltres() {
  filtres.clear();
  renderValeursFiltre();
}
document.getElementById('filterCol').addEventListener('change', renderValeursFiltre);

/**
 * Construire les groupes du Split selon les réglages de l'écran.
 * L'ordre des groupes suit la 1re apparition de chaque valeur dans le fichier.
 * F3 : seules les lignes gardées par les filtres sont découpées.
 * F11 (mode « عدد الأسطر ») : paquets de N lignes nommés 1, 2, 3… (complétés par des zéros).
 * F8 (option) : les valeurs presque identiques forment un seul groupe, nommé d'après la forme
 * la plus fréquente (à égalité : la première rencontrée).
 * @returns {{ [nomGroupe: string]: object[] }}
 */
function construireGroupes() {
  // Trier d'abord si le tri décide de l'ordre des fichiers ; sinon chaque groupe est trié à la fin
  const avant  = modeParLignes() || document.getElementById('triCol').value === document.getElementById('colSelect').value;
  const rows   = avant ? trier(lignesFiltrees()) : lignesFiltrees();
  if (modeParLignes()) {
    const n = tailleParLignes(), nb = Math.ceil(rows.length / n), larg = String(nb).length, g = {};
    for (let i = 0; i < nb; i++) g[String(i + 1).padStart(larg, '0')] = rows.slice(i * n, (i + 1) * n);
    return g;
  }
  let   rep    = null;   // clé normalisée → nom retenu
  if (document.getElementById('optUnifier').checked) {
    rep = new Map();
    familles(rows).forEach((m, n) => rep.set(n, [...m].sort((a, b) => b[1] - a[1])[0][0]));
  }
  const groups = {};
  rows.forEach(row => {
    let key = cleLigne(row);
    if (rep) key = rep.get(cleNormalisee(key));
    (groups[key] ||= []).push(row);
  });
  if (!avant) Object.keys(groups).forEach(k => { groups[k] = trier(groups[k]); });
  return groups;
}

/**
 * Afficher les valeurs presque identiques de la colonne de découpage (avertissement seulement).
 */
function renderSimilaires() {
  const box   = document.getElementById('similarBox');
  const lignes = modeParLignes() ? [] : [...familles(lignesFiltrees()).values()]
    .filter(m => m.size > 1)
    .map(m => [...m.keys()].map(v => `«${v}»`).join(' / '));
  box.style.display = lignes.length ? 'block' : 'none';
  box.replaceChildren(
    Object.assign(document.createElement('div'), { textContent: '⚠️ قيم متشابهة قد تمثل نفس الشيء (ستُنشأ لها ملفات منفصلة إلا إذا اخترت الدمج):' }),
    ...lignes.slice(0, 10).map(t => Object.assign(document.createElement('div'), { textContent: t })),
    ...(lignes.length > 10 ? [Object.assign(document.createElement('div'), { textContent: `… و${lignes.length - 10} أخرى` })] : []),
  );
}

/* ════════════════════════════════
   SPLIT — Exécution
════════════════════════════════ */
async function splitFile() {
  const btn = document.getElementById('splitBtn');
  btn.disabled = true;
  btn.textContent = '⏳ جاري التقسيم...';

  const progFill = document.getElementById('splitProgFill');
  const progTxt  = document.getElementById('splitProgTxt');
  const logBox   = document.getElementById('splitLog');
  document.getElementById('splitProgWrap').style.display = 'block';
  logBox.style.display = 'block';
  logBox.innerHTML     = '';

  try {
    const groups = construireGroupes();
    const keys   = Object.keys(groups);
    const zip    = new JSZip();
    const { noms } = nomsFichiers(groups);
    const pris   = new Set();   // noms de feuilles déjà utilisés

    // F12 : un seul classeur, une feuille par groupe
    const unSeul   = document.getElementById('optOneBook').checked;
    const feuilles = [];
    let   resume   = null;
    // F15 : gabarit préparé une seule fois
    let gabarit, remplir;
    if (splitModele) {
      const colonnes = [...splitModele.headers];
      if (document.getElementById('optSplitExtra').checked) colonnes.push(...colonnesPerduesSplit());
      // Relecture sans cellDates : les dates restent des nombres Excel, recopiés tels quels
      const source = XLSX.read(splitBuffer, { type: 'array', cellNF: true, cellStyles: true }).Sheets[activeSheetName];
      const lire   = lecteurCellules(source, splitRenoms);
      const sortie = await ouvrirModele(splitModele, colonnes, logBox);
      gabarit = sortie.gabarit;
      remplir = rows => ({ rows: rows.map((row, i) => sortie.ecrire(i, h => lire(row, h))), kept: rows.map(() => null) });
    } else {
      gabarit = await openTemplate(splitBuffer, activeSheetName, headerRowIndex + headerRowCount - 1,
        sheetData[sheetData.length - 1].__rowNum__);
      logGabarit(logBox, gabarit);
      remplir = rows => {
        const kept = rows.map(row => row.__rowNum__);
        return { rows: kept.map((n, i) => {
          const xml = gabarit.rows.get(n);
          keepFormulas(gabarit, sourceSheet, xml, n, headerRowIndex + headerRowCount + i);
          return xml;
        }), kept };
      };
    }

    for (let i = 0; i < keys.length; i++) {
      const key  = keys[i];
      const rows = groups[key];
      const groupe = remplir(rows);
      let libelle;

      if (unSeul) {
        // Nom de feuille Excel : 31 caractères max, sans \ / ? * [ ] : ni apostrophe au début ou à la fin
        const nom = nomUnique(key.replace(/[\\/?*[\]:]|^'|'$/g, '_').substring(0, 27).replace(/'$/, '_'), pris);
        feuilles.push({ ...groupe, name: nom });
        libelle = `ورقة «${nom}»`;
      } else {
        zip.file(`${noms[i]}.xlsx`, await fillTemplate(gabarit, [groupe]));
        libelle = `${noms[i]}.xlsx`;
      }

      progFill.style.width = Math.round((i + 1) / keys.length * 100) + '%';
      progTxt.textContent  = `${i + 1} / ${keys.length} — ${key}`;

      ajouterLog(logBox, `✓ ${libelle} (${rows.length} صف)`);

      await new Promise(r => setTimeout(r, 0));
    }

    logFormules(logBox, gabarit);

    // F4 : synthèse (nombre de lignes par groupe + total) — fichier du ZIP ou feuille du classeur unique
    if (document.getElementById('optSummary').checked) {
      const aoa = [[modeParLignes() ? 'الجزء' : libelleCle(), 'عدد الصفوف'], ...keys.map(k => [k, groups[k].length]),
                   ['المجموع', keys.reduce((s, k) => s + groups[k].length, 0)]];
      if (unSeul) {
        resume = { name: nomUnique('ملخص', pris), aoa };
      } else {
        const wbS = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wbS, XLSX.utils.aoa_to_sheet(aoa), 'ملخص');
        zip.file(`${nomUnique('_ملخص', new Set(noms.map(n => n.toLowerCase())))}.xlsx`, XLSX.write(wbS, { bookType: 'xlsx', type: 'array' }));
      }
    }

    const base = `${fileName}_${activeSheetName}_${modeParLignes() ? `${tailleParLignes()}_صف` : libelleCle().replace(/\s+/g, '_')}`;
    let blob;
    if (unSeul) {
      progTxt.textContent = 'جاري إنشاء الملف...';
      const buf = await fillTemplate(gabarit, feuilles, resume);
      blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    } else {
      progTxt.textContent = 'جاري ضغط الملفات...';
      blob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE' });
    }
    telecharger(blob, `${base}.${unSeul ? 'xlsx' : 'zip'}`);

    progTxt.textContent = unSeul ? `✅ تم — ${keys.length} ورقة في ملف واحد` : `✅ تم — ${keys.length} ملف`;
  } catch (err) {
    console.error(err);
    progTxt.textContent = '❌ حدث خطأ أثناء التقسيم — لم يتم إنشاء الملف';
  } finally {
    btn.textContent = '✂️ تقسيم وتنزيل ZIP';
    btn.disabled    = false;
  }
}

/* ════════════════════════════════
   MERGE — Chargement des fichiers
════════════════════════════════ */
const mergeDrop = document.getElementById('mergeDrop');
mergeDrop.addEventListener('dragover', e => { e.preventDefault(); mergeDrop.classList.add('over'); });
mergeDrop.addEventListener('dragleave', () => mergeDrop.classList.remove('over'));
mergeDrop.addEventListener('drop', e => {
  e.preventDefault();
  mergeDrop.classList.remove('over');
  addMergeFiles(e.dataTransfer.files);
});
document.getElementById('mergeInput').addEventListener('change', e => addMergeFiles(e.target.files));

function addMergeFiles(fileList) {
  // Ignorer un fichier déjà dans la file (le nom seul ne suffit pas : deux écoles peuvent envoyer « data.xlsx »)
  const present  = f => mergeQueue.some(q => q.name === f.name && q.size === f.size && q.lastModified === f.lastModified);
  const messages = Array.from(fileList).filter(present).map(f => `⚠️ ${f.name} — تم تجاهله لأنه مضاف مسبقاً`);
  const fichiers = Array.from(fileList).filter(f => !present(f));
  // Les lectures se terminent dans un ordre imprévisible (reproduit par T14) : on range chaque
  // résultat à sa place, puis on ajoute à la file dans l'ordre de sélection.
  const lus   = new Array(fichiers.length);
  let pending = fichiers.length;
  // Toujours décompter, même en cas d'erreur, sinon la liste ne s'affiche jamais
  const termine = () => {
    if (--pending > 0) return;
    lus.forEach(it => { if (it && !present(it)) mergeQueue.push(it); });
    renderMergeList(messages);
  };
  if (!pending) renderMergeList(messages);
  fichiers.forEach((file, i) => {
    const reader = new FileReader();
    reader.onerror = () => { alertFichierInvalide(file.name); termine(); };
    reader.onload = e => {
      try {
        // Sans cellDates : les dates restent des nombres Excel, recopiés tels quels
        const wb        = XLSX.read(e.target.result, { type: 'array', cellNF: true, cellStyles: true, xlfn: true });
        const voulue    = document.getElementById('mSheetSelect').value;   // F13 : feuille choisie, sinon la 1re
        const sheetName = voulue && wb.Sheets[voulue] ? voulue : wb.SheetNames[0];
        const ws        = wb.Sheets[sheetName];
        lus[i] = {
          name         : file.name,
          size         : file.size,
          lastModified : file.lastModified,
          sheets     : wb.Sheets,
          sheetNames : wb.SheetNames,
          ws,
          sheetName,
          buffer : e.target.result,   // gabarit si ce fichier sert de modèle
        };
        lireFichierFusion(lus[i]);
      } catch (err) {
        console.error(err);
        alertFichierInvalide(file.name);
      }
      termine();
    };
    reader.readAsArrayBuffer(file);
  });
  // Réinitialiser l'input pour permettre de re-sélectionner les mêmes fichiers
  document.getElementById('mergeInput').value = '';
}

/** Lire le tableau d'un fichier de la file sous l'en-tête commun. */
function lireFichierFusion(item) {
  Object.assign(item, lireTableau(item.ws, mergeHeaderStart, mergeHeaderCount));
  item.entetes = item.headers;
}

/**
 * Appliquer l'en-tête choisi (1re ligne + nombre de lignes) à tous les fichiers de la file.
 */
function appliquerEnTeteMerge() {
  ({ debut: mergeHeaderStart, nb: mergeHeaderCount } = lireChampsEnTete('mHeaderRowInput', 'mHeaderCountInput'));
  sauverReglages();
  mergeQueue.forEach(lireFichierFusion);
  renderMergeList();
}

/**
 * F13 : utiliser la feuille choisie dans chaque fichier (la 1re si le fichier ne l'a pas).
 */
function appliquerFeuilleMerge() {
  const voulue = document.getElementById('mSheetSelect').value;
  mergeQueue.forEach(item => {
    item.sheetName = voulue && item.sheets[voulue] ? voulue : item.sheetNames[0];
    item.ws        = item.sheets[item.sheetName];
    lireFichierFusion(item);
  });
  renderMergeList();
}
document.getElementById('mSheetSelect').addEventListener('change', appliquerFeuilleMerge);
document.getElementById('optExtraCols').addEventListener('change', () => renderMergeList());

/**
 * Supprimer un fichier de la file d'attente de fusion.
 * @param {number} idx - Index dans mergeQueue
 */
function removeMergeFile(idx) {
  mergeQueue.splice(idx, 1);
  renderMergeList();
}

/**
 * Mettre à jour l'interface Merge selon l'état de mergeQueue.
 * Vérifie la compatibilité des colonnes par rapport au modèle.
 * @param {string[]} messages - Avertissements de chargement
 */
function renderMergeList(messages = []) {
  if (!mergeQueue.length) {
    document.getElementById('mergeConfigCard').classList.add('hidden');
    return;
  }
  document.getElementById('mergeConfigCard').classList.remove('hidden');

  const trouve     = modeleFusion();
  const ref        = trouve || mergeQueue[0];
  const cibles     = ref.entetes || ref.headers;
  // Colonnes confirmées par l'utilisateur : relire le fichier sous les noms du modèle
  mergeQueue.forEach(item => {
    const noms = item === ref ? item.entetes : renommer(item.entetes, cibles, mergeCorr);
    if (noms.some((n, i) => n !== item.headers[i])) {
      Object.assign(item, lireTableau(item.ws, mergeHeaderStart, mergeHeaderCount, noms));
    }
  });
  const refHeaders = ref.headers;
  renderCorrespondancesFusion(ref, cibles);
  const list       = document.getElementById('mergeFileList');
  list.innerHTML   = '';
  let totalRows    = 0;
  const warnings   = [...messages];
  let   perte      = !trouve;   // des données seraient perdues, ou modèle inutilisable
  if (!trouve) warnings.push(MODELE_INTROUVABLE);

  const selM = document.getElementById('mergeModelSelect');
  selM.replaceChildren(
    ...mergeQueue.map((it, i) => new Option(`${i + 1}. ${it.name}`, i)),
    ...(modeleCharge ? [new Option(`📄 ${modeleCharge.name} (نموذج مرفوع)`, MODELE_CHARGE)] : []));
  selM.value = mergeModele === MODELE_CHARGE ? MODELE_CHARGE : mergeQueue.indexOf(ref);
  document.getElementById('mergeModelInfo').textContent = mergeModele === MODELE_CHARGE && trouve ? descriptionModele(trouve) : '';
  const extraOk    = document.getElementById('optExtraCols').checked;   // F13
  const voulue     = document.getElementById('mSheetSelect').value;     // F13

  // F13 : liste des feuilles rencontrées (choix conservé)
  const selF   = document.getElementById('mSheetSelect');
  const noms   = [...new Set(mergeQueue.flatMap(it => it.sheetNames))];
  selF.replaceChildren(new Option('— الورقة الأولى من كل ملف —', ''), ...noms.map(n => new Option(n, n)));
  selF.value = noms.includes(voulue) ? voulue : '';

  mergeQueue.forEach((item, idx) => {
    totalRows += item.sheetData.length;

    const same       = JSON.stringify(item.headers) === JSON.stringify(refHeaders);
    const enTrop     = item.headers.filter(h => !refHeaders.includes(h));
    // Colonnes non vides absentes du modèle : perdues si on ne les ajoute pas
    const perdues    = extraOk ? [] : colonnesPerdues(item.headers, item.sheetData, ref);
    const compatible = !perdues.length;
    if (!compatible) perte = true;
    const cls  = same ? 'ok' : compatible ? 'warn' : 'err';
    const icon = same ? '✅' : compatible ? '⚠️' : '❌';

    if (!same && compatible) {
      warnings.push(enTrop.length && extraOk
        ? `⚠️ ${item.name} — أعمدة إضافية ستُضاف في آخر الجدول: ${enTrop.join('، ')}`
        : `⚠️ ${item.name} — الأعمدة بترتيب مختلف أو ناقصة`);
    }
    if (!compatible)         warnings.push(`❌ ${item.name} — أعمدة غير موجودة في النموذج: ${perdues.join('، ')} — فعّل خيار إضافة الأعمدة أو احذف الملف`);
    if (!item.sheetData.length) warnings.push(`⚠️ ${item.name} — لا توجد بيانات تحت رأس الجدول`);
    if (voulue && item.sheetName !== voulue) {
      warnings.push(`⚠️ ${item.name} — الورقة «${voulue}» غير موجودة، استُعملت «${item.sheetName}»`);
    }

    const div = document.createElement('div');
    div.className = `file-item ${cls}`;
    const btnSuppr = Object.assign(document.createElement('button'), { className: 'fi-remove', title: 'حذف', textContent: '✕' });
    btnSuppr.addEventListener('click', () => removeMergeFile(idx));
    div.replaceChildren(
      span('fi-icon', icon),
      span('fi-name', item.name),
      span('fi-rows', `${item.sheetData.length.toLocaleString()} صف`),
      btnSuppr,
    );
    list.appendChild(div);
  });

  document.getElementById('mstFiles').textContent = mergeQueue.length;
  document.getElementById('mstRows').textContent  = totalRows.toLocaleString();

  const warnBox = document.getElementById('mergeWarnBox');
  warnBox.style.display = warnings.length ? 'block' : 'none';
  warnBox.replaceChildren(...warnings.map(t => Object.assign(document.createElement('div'), { textContent: t })));

  renderFmtList(document.getElementById('mergeFmtList'), refHeaders, ref.colFormats);

  renderHeaderPreview(document.getElementById('mHrPreview'), refHeaders, ref.debut ?? mergeHeaderStart, ref.nb ?? mergeHeaderCount);

  // F10 : colonne clé des doublons (choix conservé ; sinon colonne « Massar / مسار », sinon la 1re)
  ['mTriCol', 'mTriCol2'].forEach(id => remplirColonnes(id, refHeaders, '— بدون —'));
  remplirColonnes('suiviCol', refHeaders, '— اسم الملف —');
  renderSuivi();
  const qualite = document.getElementById('mQualCol'), choisie = qualite.value;
  remplirColonnes('mQualCol', refHeaders, '— بدون —');
  if (!choisie) qualite.value = refHeaders.find(h => /massar|مسار/i.test(h)) || '';
  document.getElementById('mQualReport').replaceChildren();

  const selDedup = document.getElementById('mDedupCol');
  const avant    = selDedup.value;
  selDedup.replaceChildren(...refHeaders.map(h => new Option(h, h)));
  selDedup.value = refHeaders.includes(avant) ? avant : (refHeaders.find(h => /massar|مسار/i.test(h)) || refHeaders[0]);

  // Désactiver si un fichier est totalement incompatible, si des colonnes seraient perdues, ou s'il n'y a aucune ligne
  const hasError = mergeQueue.some(item =>
    item.headers.length > 0 && !item.headers.some(h => refHeaders.includes(h))
  );
  document.getElementById('mergeBtn').disabled = hasError || perte || totalRows === 0;

  document.getElementById('mergeProgWrap').style.display = 'none';
  document.getElementById('mergeLog').style.display      = 'none';
  document.getElementById('mergeLog').innerHTML          = '';
  document.getElementById('mergeProgFill').style.width   = '0%';
}

/** Colonnes des fichiers à faire correspondre à celles du modèle. */
function renderCorrespondancesFusion(ref, cibles) {
  const sources = new Map();
  mergeQueue.filter(it => it !== ref).forEach(it => it.entetes.forEach((h, i) => {
    if (cibles.includes(h) || !it.sheetData.some(r => r[it.headers[i]] !== '')) return;
    const libres = cibles.filter(c => !it.entetes.includes(c));
    sources.set(h, sources.has(h) ? sources.get(h).filter(c => libres.includes(c)) : libres);
  }));
  renderCorrespondances(document.getElementById('mergeCorr'), sources, cibles, mergeCorr, () => renderMergeList());
}

/* ── Suivi des établissements attendus ── */

/**
 * Comparer les fichiers reçus à la liste des établissements attendus.
 * Recherche par nom de fichier (le nom attendu le plus long l'emporte : « النور 2 » avant « النور »)
 * ou par valeur d'une colonne.
 * @returns {{ attendus: Map<string, string>, recus: Map<string, Set<string>>, inconnus: string[] }}
 */
function suiviEtablissements() {
  const attendus = new Map();
  document.getElementById('suiviListe').value.split('\n').forEach(l => {
    const k = cleLarge(l);
    if (k && !attendus.has(k)) attendus.set(k, l.trim());
  });
  const recus = new Map([...attendus.keys()].map(k => [k, new Set()]));
  const inconnus = [];
  const col = document.getElementById('suiviCol').value;
  mergeQueue.forEach((it, i) => {
    const fichier = `${i + 1}. ${it.name}`;
    if (!col) {
      const nom = ` ${cleLarge(it.name.replace(/\.[^.]+$/, ''))} `;
      const k   = [...attendus.keys()].filter(a => nom.includes(` ${a} `)).sort((a, b) => b.length - a.length)[0];
      if (k) recus.get(k).add(fichier); else inconnus.push(fichier);
      return;
    }
    const valeurs = new Map(it.sheetData.map(r => String(r[col] ?? '').trim()).filter(Boolean).map(v => [cleLarge(v), v]));
    if (!valeurs.size) inconnus.push(`${fichier} (العمود فارغ)`);
    valeurs.forEach((v, k) => { if (recus.has(k)) recus.get(k).add(fichier); else inconnus.push(`${v} (${fichier})`); });
  });
  return { attendus, recus, inconnus };
}

function renderSuivi() {
  const box = document.getElementById('suiviRapport');
  const { attendus, recus, inconnus } = suiviEtablissements();
  if (!attendus.size) { box.replaceChildren(); return; }
  const manquants = [...recus].filter(([, f]) => !f.size).map(([k]) => attendus.get(k));
  const doubles   = [...recus].filter(([, f]) => f.size > 1).map(([k, f]) => `${attendus.get(k)}: ${[...f].join(' + ')}`);
  afficherLignes(box, [
    `📋 المتوصل بها: ${attendus.size - manquants.length} / ${attendus.size}`,
    ...(manquants.length ? [`❌ لم ترسل بعد (${manquants.length}):`, ...manquants.map(m => `• ${m}`)] : ['✅ توصلنا بجميع المؤسسات']),
    ...(doubles.length ? [`⚠️ أكثر من ملف (${doubles.length}):`, ...doubles.map(m => `• ${m}`)] : []),
    ...(inconnus.length ? [`❔ غير موجودة في اللائحة (${inconnus.length}):`, ...inconnus.map(m => `• ${m}`)] : []),
  ]);
}
document.getElementById('suiviListe').addEventListener('input', renderSuivi);
document.getElementById('suiviCol').addEventListener('change', renderSuivi);

/* ── Qualité des fichiers à fusionner (lecture seule) ── */

/**
 * Anomalies de tous les fichiers de la file.
 * @param {string} col - Colonne du code Massar ('' : ne pas contrôler les codes)
 * @returns {any[][]} [type, fichier, ligne Excel ou '', colonne, valeur]
 */
function anomaliesFusion(col) {
  const res = [], codes = new Map();
  const attendues = (modeleFusion() || mergeQueue[0]).headers.filter(h => !/^عمود [A-Z]+$/.test(h));
  mergeQueue.forEach(it => {
    attendues.forEach(h => {
      if (!it.headers.includes(h)) { res.push(['عمود غير موجود', it.name, '', h, '']); return; }
      const vides = it.sheetData.filter(r => String(r[h] ?? '').trim() === '');
      if (vides.length && vides.length === it.sheetData.length) res.push(['عمود فارغ كلياً', it.name, '', h, '']);
      else vides.forEach(r => res.push(['خانة فارغة', it.name, r.__rowNum__ + 1, h, '']));
    });
    if (!col) return;
    it.sheetData.forEach(r => {
      const v = String(r[col] ?? '').trim(), place = [it.name, r.__rowNum__ + 1, col, v];
      if (!v) return;
      if (!RE_MASSAR.test(v)) res.push(['رمز غير صالح', ...place]);
      codes.set(v.toUpperCase(), [...(codes.get(v.toUpperCase()) || []), place]);
    });
  });
  codes.forEach(places => { if (places.length > 1) places.forEach(p => res.push(['رمز مكرر', ...p])); });
  return res;
}

function verifierQualiteFusion() {
  const box  = document.getElementById('mQualReport');
  const liste = anomaliesFusion(document.getElementById('mQualCol').value);
  if (!liste.length) { afficherLignes(box, ['✅ لم يُعثر على أي خلل']); return; }
  const types = new Map();
  liste.forEach(a => { if (types.has(a[0])) types.get(a[0]).push(a); else types.set(a[0], [a]); });
  afficherLignes(box, [...types].flatMap(([type, l]) => [
    `⚠️ ${type}: ${l.length}`,
    ...l.slice(0, 5).map(([, f, n, c, v]) => `• ${f}${n ? ` — السطر ${n}` : ''} — ${c}${v ? `: ${v}` : ''}`),
    ...(l.length > 5 ? ['…'] : []),
  ]));
  const btn = Object.assign(document.createElement('button'), { className: 'hr-apply', textContent: '📥 تنزيل التقرير الكامل' });
  btn.addEventListener('click', () => telecharger(
    classeurSimple([{ nom: 'جودة البيانات', aoa: [['الخلل', 'الملف', 'السطر', 'العمود', 'القيمة'], ...liste] }]), 'تقرير_الجودة.xlsx'));
  box.append(btn);
}

/* ════════════════════════════════
   MERGE — Exécution
════════════════════════════════ */
async function mergeFiles() {
  if (!mergeQueue.length) return;

  const btn = document.getElementById('mergeBtn');
  btn.disabled    = true;
  btn.textContent = '⏳ جاري التجميع...';

  const progFill = document.getElementById('mergeProgFill');
  const progTxt  = document.getElementById('mergeProgTxt');
  const logBox   = document.getElementById('mergeLog');
  document.getElementById('mergeProgWrap').style.display = 'block';
  logBox.style.display = 'block';
  logBox.innerHTML     = '';

  try {
    const ref        = modeleFusion();
    const refHeaders = ref.headers;
    const colonnes   = [...refHeaders];
    // F13 : colonnes absentes du modèle, ajoutées à la fin dans leur ordre d'apparition
    if (document.getElementById('optExtraCols').checked) {
      mergeQueue.forEach(it => it.headers.forEach(h => { if (!colonnes.includes(h)) colonnes.push(h); }));
    }
    // F7 : colonne « fichier source » (nom rendu unique face aux colonnes existantes)
    const colSource  = document.getElementById('optSource').checked
      ? nomUnique('الملف المصدر', new Set(colonnes.map(h => h.toLowerCase())))
      : null;
    if (colSource) colonnes.push(colSource);
    let lignes = [];   // { item, row, source }
    const sources = new Set();

    for (let i = 0; i < mergeQueue.length; i++) {
      const item   = mergeQueue[i];
      const source = nomUnique(item.name, sources);   // deux fichiers peuvent porter le même nom
      lignes = lignes.concat(item.sheetData.map(row => ({ item, row, source })));

      progFill.style.width = Math.round((i + 1) / mergeQueue.length * 100) + '%';
      progTxt.textContent  = `${i + 1} / ${mergeQueue.length} — ${item.name}`;

      ajouterLog(logBox, `✓ ${item.name} — ${item.sheetData.length.toLocaleString()} صف`);

      await new Promise(r => setTimeout(r, 0));
    }

    // F10 : garder la 1re occurrence de chaque clé (sans tenir compte de la casse ni des espaces de bord)
    let supprimes = 0;
    if (document.getElementById('optDedup').checked) {
      const cle = document.getElementById('mDedupCol').value, vus = new Set();
      lignes = lignes.filter(({ row }) => {
        const k = String(row[cle] ?? '').trim().toUpperCase();
        if (!k) return true;   // clé vide : jamais considérée comme un doublon
        if (vus.has(k)) { supprimes++; return false; }
        vus.add(k);
        return true;
      });
    }

    lignes = trier(lignes, 'm', l => l.row);

    progTxt.textContent = 'جاري إنشاء الملف...';
    const buf  = await remplirFusion(ref, lignes, colonnes, colSource, logBox);
    telecharger(buf, `merged_${mergeQueue.length}_files_${lignes.length}rows.xlsx`);

    progTxt.textContent = `✅ تم — ${lignes.length.toLocaleString()} صف في ملف واحد`
      + (supprimes ? ` — حُذف ${supprimes} صف مكرر` : '');
  } catch (err) {
    console.error(err);
    progTxt.textContent = '❌ حدث خطأ أثناء التجميع — لم يتم إنشاء الملف';
  } finally {
    btn.textContent = '🔗 تجميع وتنزيل XLSX';
    btn.disabled    = false;
  }
}

/**
 * Écrire toutes les lignes dans le modèle, dans l'ordre donné.
 * Si le modèle est un des fichiers fusionnés, ses propres lignes restent telles quelles ;
 * les autres prennent sa mise en forme.
 * @param {object} ref - Tableau du modèle (modeleFusion)
 * @param {{ item: object, row: object, source: string }[]} lignes
 * @param {string[]} colonnes - Colonnes du modèle, puis colonnes ajoutées
 * @param {string|null} colSource - Colonne « fichier source »
 * @returns {Promise<Uint8Array>}
 */
async function remplirFusion(ref, lignes, colonnes, colSource, logBox) {
  const { gabarit, ecrire } = await ouvrirModele(ref, colonnes, logBox);
  const lecteurs = new Map(mergeQueue.map(it => [it, lecteurCellules(it.ws, it.headers)]));
  const rows = lignes.map(({ item, row, source }, i) => ecrire(i,
    h => (h === colSource ? { t: 's', v: source } : lecteurs.get(item)(row, h)),
    item === ref ? row.__rowNum__ : undefined));
  logFormules(logBox, gabarit);
  return fillTemplate(gabarit, [{ rows, kept: lignes.map(l => (l.item === ref ? l.row.__rowNum__ : null)) }]);
}

/* ════════════════════════════════
   RÉGLAGES MÉMORISÉS (F14)
   Seulement si l'utilisateur coche « تذكّر إعداداتي » ; sinon rien n'est stocké.
   Champs concernés : attribut data-memo dans index.html (jamais de données des fichiers).
════════════════════════════════ */
const MEMO_CLE = 'xlsman.reglages';

function sauverReglages() {
  try {
    if (!document.getElementById('optMemo').checked) { localStorage.removeItem(MEMO_CLE); return; }
    const r = {};
    document.querySelectorAll('[data-memo]').forEach(el => { r[el.id] = el.type === 'checkbox' ? el.checked : el.value; });
    localStorage.setItem(MEMO_CLE, JSON.stringify(r));
  } catch (err) {
    console.warn('Réglages non mémorisés (stockage indisponible)', err);
  }
}

function restaurerReglages() {
  let r = null;
  try { r = JSON.parse(localStorage.getItem(MEMO_CLE)); } catch (err) { r = null; }
  if (!r) return;
  document.getElementById('optMemo').checked = true;
  document.querySelectorAll('[data-memo]').forEach(el => {
    if (!(el.id in r)) return;
    if (el.type === 'checkbox') el.checked = !!r[el.id]; else el.value = r[el.id];
  });
  ({ debut: mergeHeaderStart, nb: mergeHeaderCount } = lireChampsEnTete('mHeaderRowInput', 'mHeaderCountInput'));
  document.getElementById('chunkLbl').classList.toggle('hidden', !modeParLignes());
}

document.addEventListener('change', e => { if (e.target.matches('[data-memo], #optMemo')) sauverReglages(); });
restaurerReglages();

/* ════════════════════════════════
   APPLICATION INSTALLABLE (Android, Windows)
   Le service worker (sw.js) garde une copie de l'outil pour l'utiliser sans internet.
   Seulement quand la page est servie en http(s) : inactif en file:// (Xlsman.exe, double-clic).
════════════════════════════════ */
if ('serviceWorker' in navigator && location.protocol.startsWith('http')) {
  navigator.serviceWorker.register('sw.js').catch(err => console.warn('Mode hors ligne indisponible', err));
}
