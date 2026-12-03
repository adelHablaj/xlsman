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
  ExcelJS : ['https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js',
             'sha512-dlPw+ytv/6JyepmelABrgeYgHI0O+frEwgfnPdXDTOIZz+eDgfW07QXG02/O8COfivBdGNINy+Vex+lYmJ5rxw=='],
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
let splitBuffer    = null;   // Contenu du fichier d'origine (.xlsx uniquement) : gabarit ExcelJS

/* ────────────────────────────────
   ÉTAT GLOBAL — Merge
──────────────────────────────── */
let mergeQueue       = [];
// Chaque élément : { name, ws, sheetName, buffer (.xlsx sinon null), sheetData, headers, colFormats }
let mergeHeaderStart = 0;    // Index 0-based de la 1re ligne d'en-tête (identique pour tous les fichiers)
let mergeHeaderCount = 1;    // Nombre de lignes d'en-tête

/* ════════════════════════════════
   MODE SWITCHER
════════════════════════════════ */
function switchMode(mode) {
  document.querySelectorAll('.mode-btn').forEach((b, i) =>
    b.classList.toggle('active', (i === 0 && mode === 'split') || (i === 1 && mode === 'merge'))
  );
  document.getElementById('splitSection').classList.toggle('active', mode === 'split');
  document.getElementById('mergeSection').classList.toggle('active', mode === 'merge');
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
 * Appliquer le style standard à une feuille de sortie.
 * - En-tête bleu (#1F4E79) + texte blanc + gras
 * - Lignes paires : fond bleu clair (#DEEAF1)
 * - Toutes les cellules : Arial 10, centré
 * - Formats numériques / pourcentages restaurés
 * - Filtre automatique + largeur de colonnes
 * @param {object} ws - Feuille SheetJS (modifiée en place)
 * @param {string[]} hdrs
 * @param {{ [colIndex]: string }} fmts
 */
function styleSheet(ws, hdrs, fmts) {
  const range = XLSX.utils.decode_range(ws['!ref']);

  // En-tête (ligne 0)
  for (let C = range.s.c; C <= range.e.c; C++) {
    const addr = XLSX.utils.encode_cell({ r: 0, c: C });
    if (ws[addr]) {
      ws[addr].s = {
        font      : { bold: true, color: { rgb: 'FFFFFF' }, name: 'Arial', sz: 10 },
        fill      : { patternType: 'solid', fgColor: { rgb: '1F4E79' } },
        alignment : { horizontal: 'center', vertical: 'center', wrapText: true },
      };
    }
  }

  // Lignes de données
  for (let R = 1; R <= range.e.r; R++) {
    const isAlt = (R % 2 === 0);
    for (let C = range.s.c; C <= range.e.c; C++) {
      const addr = XLSX.utils.encode_cell({ r: R, c: C });
      const fmt  = fmts[C - range.s.c];
      if (!ws[addr]) {
        if (fmt || isAlt) ws[addr] = { t: 'n', v: 0 };
        else continue;
      }
      ws[addr].s = {};
      if (fmt) {
        ws[addr].z = fmt;
        if ((detectType(fmt) === 'pct' || detectType(fmt) === 'num') && ws[addr].t === 's') {
          const n = parseFloat(ws[addr].v);
          if (!isNaN(n)) { ws[addr].t = 'n'; ws[addr].v = n; }
        }
      }
      if (isAlt) ws[addr].s.fill = { patternType: 'solid', fgColor: { rgb: 'DEEAF1' } };
      ws[addr].s.font      = { name: 'Arial', sz: 10 };
      ws[addr].s.alignment = { horizontal: 'center', vertical: 'center' };
    }
  }

  ws['!cols']       = hdrs.map(() => ({ wch: 22 }));
  ws['!autofilter'] = { ref: ws['!ref'] };
}

/**
 * Prévenir l'utilisateur qu'un fichier n'a pas pu être lu (corrompu, protégé, non Excel).
 * @param {string} nom - Nom du fichier
 */
function alertFichierInvalide(nom) {
  alert(`❌ ${nom}\nتعذّرت قراءة الملف — تأكد أنه ملف Excel سليم وغير محمي بكلمة مرور`);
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
 * @returns {{ headers: string[], sheetData: object[], colFormats: object }}
 */
function lireTableau(sheet, debut, nb) {
  const hdrs = lireEntetes(sheet, debut, nb);
  return {
    headers    : hdrs,
    sheetData  : XLSX.utils.sheet_to_json(sheet, { header: hdrs, range: debut + nb, defval: '' }),
    colFormats : extractFormats(sheet, hdrs, debut + nb - 1),
  };
}

/* ════════════════════════════════
   GABARIT — le fichier d'origine sert de modèle (ExcelJS)
   Limites : .xlsx/.xlsm uniquement (sinon mise en forme par défaut via SheetJS) ;
   graphiques et tableaux croisés non conservés ; formules des lignes de données → valeurs.
════════════════════════════════ */

/** @param {string} nom @returns {boolean} true si le fichier peut servir de gabarit */
function estXlsx(nom) {
  return /\.xls[xm]$/i.test(nom);
}

/**
 * Charger le fichier d'origine et ne garder que la feuille utile :
 * aucune donnée des autres feuilles ne doit se retrouver dans les fichiers produits.
 * @returns {Promise<{ wb: object, ws: object }>}
 */
async function chargerGabarit(buffer, nomFeuille) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer);
  wb.worksheets.filter(w => w.name !== nomFeuille).forEach(w => wb.removeWorksheet(w.id));
  // Noms définis vers les feuilles retirées : Excel signalerait le fichier comme endommagé
  wb.definedNames.model = wb.definedNames.model.filter(d =>
    d.ranges.every(r => r.replace(/'/g, '').startsWith(nomFeuille + '!')));
  return { wb, ws: wb.getWorksheet(nomFeuille) };
}

/** Une formule déplacée pointerait vers d'autres lignes : on garde sa valeur calculée. */
function sansFormule(v) {
  return v && typeof v === 'object' && ('formula' in v || 'sharedFormula' in v) ? (v.result ?? null) : v;
}

/**
 * Convertir une valeur SheetJS pour ExcelJS.
 * SheetJS donne les dates en heure locale, ExcelJS les écrit en UTC : sans correction,
 * une date du Maroc (UTC+1) reculerait d'un jour.
 */
function valeurPourExcelJS(v) {
  if (v === '') return null;
  if (v instanceof Date) {
    return new Date(Date.UTC(v.getFullYear(), v.getMonth(), v.getDate(), v.getHours(), v.getMinutes(), v.getSeconds()));
  }
  return v;
}

/**
 * Supprimer les lignes à partir de `suivante` (1-based) et ajuster le filtre automatique d'origine.
 * @param {object} ws - Feuille ExcelJS
 * @param {number} suivante - 1re ligne après les données conservées
 */
function finaliserGabarit(ws, suivante, derniereCol) {
  // shortcut: ExcelJS 4.4.0 spliceRows ne supprime pas les lignes de fin ; on tronque son tableau interne. À revoir si ExcelJS change de version.
  ws._rows.length = Math.min(ws._rows.length, suivante - 1);
  // Filtre d'origine : arrêté à la dernière ligne, élargi si des colonnes ont été ajoutées (derniereCol, 1-based)
  if (typeof ws.autoFilter === 'string') {
    ws.autoFilter = ws.autoFilter.replace(/([A-Z]+)(\d+)$/, (_, col) =>
      (derniereCol ? XLSX.utils.encode_col(derniereCol - 1) : col) + (suivante - 1));
  }
}

/**
 * Copier une ligne ExcelJS d'une feuille à une autre (valeurs sans formule, styles, hauteur, masquage).
 * @param {number} nbCol - nombre de colonnes, calculé UNE fois par l'appelant :
 *   ws.columnCount parcourt toute la feuille à chaque lecture (≈ 2 s par groupe sur 20 000 lignes).
 */
function copierLigne(wsSrc, src, wsDst, dst, nbCol) {
  const s = wsSrc.getRow(src), d = wsDst.getRow(dst);
  d.height = s.height;
  d.hidden = s.hidden;
  for (let c = 1; c <= nbCol; c++) {
    const cs = s.getCell(c), cd = d.getCell(c);
    cd.value = sansFormule(cs.value);
    cd.style = cs.style;
  }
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
      workbook    = XLSX.read(e.target.result, { type: 'array', cellDates: true, cellNF: true, cellStyles: true });
      splitBuffer = estXlsx(file.name) ? e.target.result : null;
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

  document.getElementById('stCols').textContent  = headers.length;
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
function renderHeaderPreview() {
  const el = document.getElementById('hrPreview');
  if (!sourceSheet || !headers.length) {
    el.replaceChildren(span('pr-empty', 'لا توجد بيانات'));
    return;
  }
  const lignes = headerRowCount > 1
    ? `الأسطر ${headerRowIndex + 1}–${headerRowIndex + headerRowCount}`
    : `السطر ${headerRowIndex + 1}`;
  // Afficher les 4 premiers noms de colonnes détectés
  const parts = [span('pr-label', `${lignes} ←`), ' '];
  headers.slice(0, 4).forEach((h, i) => {
    if (i) parts.push(span('pr-label', ' | '));
    parts.push(span('pr-val', h));
  });
  if (headers.length > 4) parts.push(span('pr-label', `... +${headers.length - 4} عمود`));
  el.replaceChildren(...parts);
}

/**
 * Texte lisible d'une valeur de cellule (dates au format jj/mm/aaaa).
 * @param {*} v
 * @returns {string}
 */
function texteCellule(v) {
  if (v instanceof Date) {
    const p = n => String(n).padStart(2, '0');
    return `${p(v.getDate())}/${p(v.getMonth() + 1)}/${v.getFullYear()}`;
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
  document.getElementById('stRows').textContent = n === t ? t.toLocaleString() : `${n.toLocaleString()} / ${t.toLocaleString()}`;
  document.getElementById('stUniq').textContent = Object.keys(construireGroupes()).length;
  document.getElementById('chunkLbl').classList.toggle('hidden', !modeParLignes());
  renderSimilaires();
  const btn = document.getElementById('splitBtn');
  btn.disabled    = !n;
  btn.textContent = n ? '✂️ تقسيم وتنزيل ZIP' : '⛔ لا توجد بيانات تحت رأس الجدول';
}
['optUnifier', 'splitMode', 'chunkSize'].forEach(id => document.getElementById(id).addEventListener('change', updateUniq));

/* ════════════════════════════════
   SPLIT — Helpers de construction de feuille
════════════════════════════════ */

/**
 * Copie profonde d'un objet cellule SheetJS.
 * @param {object} cell
 * @returns {object}
 */
function deepCopyCell(cell) {
  return JSON.parse(JSON.stringify(cell));
}

/**
 * Split (.xlsx) — produire le fichier d'un groupe en prenant le fichier d'origine comme gabarit.
 * Titres et lignes d'en-tête restent intacts ; les lignes du groupe remontent sous l'en-tête
 * avec leur propre mise en forme ; toutes les autres lignes et feuilles sont supprimées.
 * @param {Array} groupRows - Lignes du groupe (chacune avec __rowNum__)
 * @returns {Promise<ArrayBuffer>}
 */
async function buildGroupFromTemplate(groupRows, prep) {
  const { wb } = await remplirGroupe(groupRows, prep);
  return wb.xlsx.writeBuffer();
}

/**
 * F15 : préparer le gabarit UNE fois pour tout le découpage (au lieu de recharger le fichier
 * complet pour chaque groupe) :
 *  - srcWs     : feuille d'origine, d'où sont copiées les lignes ;
 *  - squelette : même fichier sans aucune ligne de données (titres, en-tête, mise en forme), léger à recharger.
 * @returns {Promise<{ srcWs: object, nbCol: number, squelette: ArrayBuffer }>}
 */
async function preparerGabarit() {
  const source = await chargerGabarit(splitBuffer, activeSheetName);
  const sq     = await chargerGabarit(splitBuffer, activeSheetName);
  finaliserGabarit(sq.ws, headerRowIndex + headerRowCount + 1);
  return { srcWs: source.ws, nbCol: source.ws.columnCount, squelette: await sq.wb.xlsx.writeBuffer() };
}

/** Feuille ExcelJS d'un groupe, prête à écrire ou à copier dans un autre classeur (F12). */
async function remplirGroupe(groupRows, prep) {
  const { wb, ws } = await chargerGabarit(prep.squelette, activeSheetName);
  const debut = headerRowIndex + headerRowCount + 1;   // 1re ligne de données (1-based)
  groupRows.forEach((row, i) => copierLigne(prep.srcWs, row.__rowNum__ + 1, ws, debut + i, prep.nbCol));
  finaliserGabarit(ws, debut + groupRows.length);
  return { wb, ws };
}

/**
 * Split (.xls / .csv, sans gabarit possible) — construire la feuille de sortie avec SheetJS.
 * Structure :
 *   - Lignes de métadonnées (avant l'en-tête) : copiées telles quelles
 *   - Lignes d'en-tête                        : copiées + style bleu
 *   - Lignes de données du groupe             : copiées + fill alterné
 * Limite SheetJS communautaire : les styles (cell.s) ne sont pas écrits.
 *
 * @param {Array}  groupRows - Lignes du groupe (chacune avec __rowNum__)
 * @returns {object} Feuille SheetJS prête à écrire
 */
function buildOutputSheet(groupRows) {
  const ws      = {};
  const srcRng  = XLSX.utils.decode_range(sourceSheet['!ref'] || 'A1');
  const minC    = srcRng.s.c;
  const maxC    = srcRng.e.c;
  const minR    = srcRng.s.r;
  const debut   = headerRowIndex + headerRowCount;   // 1re ligne de données (0-based)

  // ── 1. Lignes de métadonnées (avant l'en-tête) — copie brute ──
  for (let R = minR; R < headerRowIndex; R++) {
    for (let C = minC; C <= maxC; C++) {
      const addr = XLSX.utils.encode_cell({ r: R, c: C });
      if (sourceSheet[addr]) ws[addr] = deepCopyCell(sourceSheet[addr]);
    }
  }

  // ── 2. Lignes d'en-tête — copie + style bleu ──
  for (let R = headerRowIndex; R < debut; R++) {
    for (let C = minC; C <= maxC; C++) {
      const addr  = XLSX.utils.encode_cell({ r: R, c: C });
      ws[addr]    = sourceSheet[addr] ? deepCopyCell(sourceSheet[addr]) : { t: 's', v: '' };
      ws[addr].s  = {
        font      : { bold: true, color: { rgb: 'FFFFFF' }, name: 'Arial', sz: 10 },
        fill      : { patternType: 'solid', fgColor: { rgb: '1F4E79' } },
        alignment : { horizontal: 'center', vertical: 'center', wrapText: true },
      };
    }
  }

  // ── 3. Lignes de données du groupe — copie depuis la feuille source ──
  groupRows.forEach((row, idx) => {
    const origR = row.__rowNum__;
    const dstR  = debut + idx;
    const isAlt = (idx % 2 === 1);   // fill alterné sur lignes impaires (2e, 4e…)

    for (let C = minC; C <= maxC; C++) {
      const srcAddr = XLSX.utils.encode_cell({ r: origR, c: C });
      const dstAddr = XLSX.utils.encode_cell({ r: dstR,  c: C });

      ws[dstAddr]   = sourceSheet[srcAddr]
        ? deepCopyCell(sourceSheet[srcAddr])
        : { t: 's', v: '' };

      ws[dstAddr].s = {};
      if (isAlt) ws[dstAddr].s.fill = { patternType: 'solid', fgColor: { rgb: 'DEEAF1' } };
      ws[dstAddr].s.font      = { name: 'Arial', sz: 10 };
      ws[dstAddr].s.alignment = { horizontal: 'center', vertical: 'center' };

      // Restaurer le format numérique (pourcentage, date…)
      const fmt = colFormats[C - minC];
      if (fmt) ws[dstAddr].z = fmt;
    }
  });

  // ── Propriétés de la feuille ──
  const lastRow = debut - 1 + groupRows.length;

  ws['!ref'] = XLSX.utils.encode_range({
    s: { r: minR, c: minC },
    e: { r: lastRow, c: maxC },
  });

  // Largeurs de colonnes : copier depuis l'original ou défaut 22 car.
  ws['!cols'] = sourceSheet['!cols']
    ? JSON.parse(JSON.stringify(sourceSheet['!cols']))
    : headers.map(() => ({ wch: 22 }));

  // Hauteurs des lignes au-dessus des données : copier depuis l'original
  if (sourceSheet['!rows']) {
    ws['!rows'] = sourceSheet['!rows'].slice(0, debut);
  }

  // Fusions de cellules : uniquement celles entièrement au-dessus des données
  if (sourceSheet['!merges']) {
    ws['!merges'] = sourceSheet['!merges']
      .filter(m => m.e.r < debut)
      .map(m => deepCopyCell(m));
  }

  // Filtre automatique sur la dernière ligne d'en-tête + données
  ws['!autofilter'] = {
    ref: XLSX.utils.encode_range({
      s: { r: debut - 1, c: minC },
      e: { r: lastRow,        c: maxC },
    }),
  };

  return ws;
}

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
 * Clé de groupement d'une valeur (comportement historique : texte sans espaces de bord, vide → « فارغ »).
 * @param {*} v
 * @returns {string}
 */
function cleGroupe(v) {
  return String(v ?? '').trim() || 'فارغ';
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
  const rows   = lignesFiltrees();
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
    const pris   = new Set();   // noms déjà utilisés dans le ZIP

    const info = document.createElement('div');
    info.className   = 'log-item';
    info.textContent = splitBuffer
      ? '📐 القالب: تنسيق الملف الأصلي محفوظ'
      : '📐 ملف xls/csv: تنسيق افتراضي (لا يمكن استعمال الملف الأصلي كقالب)';
    logBox.prepend(info);

    // F12 : un seul classeur, une feuille par groupe (ExcelJS si gabarit, sinon SheetJS)
    const unSeul = document.getElementById('optOneBook').checked;
    const livreX = unSeul && splitBuffer ? new ExcelJS.Workbook() : null;
    const livreS = unSeul && !splitBuffer ? XLSX.utils.book_new() : null;
    const prep   = splitBuffer ? await preparerGabarit() : null;   // F15 : gabarit préparé une seule fois

    for (let i = 0; i < keys.length; i++) {
      const key  = keys[i];
      const rows = groups[key];
      let libelle;

      if (unSeul) {
        // Nom de feuille Excel : 31 caractères max, sans \ / ? * [ ] :
        const nom = nomUnique(key.replace(/[\\/?*[\]:]/g, '_').substring(0, 28), pris);
        if (livreX) {
          const { ws } = await remplirGroupe(rows, prep);
          const dst    = livreX.addWorksheet(nom);
          dst.model    = { ...ws.model, id: dst.id, name: nom, mergeCells: ws.model.merges };
        } else {
          XLSX.utils.book_append_sheet(livreS, buildOutputSheet(rows), nom);
        }
        libelle = `ورقة «${nom}»`;
      } else {
        const safe = nomUnique(key.replace(/[\\/*?:"<>|]/g, '_').substring(0, 80), pris);
        if (splitBuffer) {
          zip.file(`${safe}.xlsx`, await buildGroupFromTemplate(rows, prep));
        } else {
          // Construire la feuille en conservant métadonnées + en-tête du fichier original
          const ws  = buildOutputSheet(rows);
          const wb2 = XLSX.utils.book_new();
          XLSX.utils.book_append_sheet(wb2, ws, activeSheetName.substring(0, 31));
          zip.file(`${safe}.xlsx`, XLSX.write(wb2, { bookType: 'xlsx', type: 'array', cellStyles: true }));
        }
        libelle = `${safe}.xlsx`;
      }

      progFill.style.width = Math.round((i + 1) / keys.length * 100) + '%';
      progTxt.textContent  = `${i + 1} / ${keys.length} — ${key}`;

      const li = document.createElement('div');
      li.className   = 'log-item';
      li.textContent = `✓ ${libelle} (${rows.length} صف)`;
      logBox.prepend(li);

      await new Promise(r => setTimeout(r, 0));
    }

    // F4 : synthèse (nombre de lignes par groupe + total) — fichier du ZIP ou feuille du classeur unique
    if (document.getElementById('optSummary').checked) {
      const aoa = [[modeParLignes() ? 'الجزء' : libelleCle(), 'عدد الصفوف'], ...keys.map(k => [k, groups[k].length]),
                   ['المجموع', keys.reduce((s, k) => s + groups[k].length, 0)]];
      if (livreX) {
        livreX.addWorksheet(nomUnique('ملخص', pris)).addRows(aoa);
      } else if (livreS) {
        XLSX.utils.book_append_sheet(livreS, XLSX.utils.aoa_to_sheet(aoa), nomUnique('ملخص', pris));
      } else {
        const wbS = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wbS, XLSX.utils.aoa_to_sheet(aoa), 'ملخص');
        zip.file(`${nomUnique('_ملخص', pris)}.xlsx`, XLSX.write(wbS, { bookType: 'xlsx', type: 'array' }));
      }
    }

    const base = `${fileName}_${activeSheetName}_${modeParLignes() ? `${tailleParLignes()}_صف` : libelleCle().replace(/\s+/g, '_')}`;
    let blob;
    if (unSeul) {
      progTxt.textContent = 'جاري إنشاء الملف...';
      const buf = livreX ? await livreX.xlsx.writeBuffer() : XLSX.write(livreS, { bookType: 'xlsx', type: 'array', cellStyles: true });
      blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    } else {
      progTxt.textContent = 'جاري ضغط الملفات...';
      blob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE' });
    }
    const a = Object.assign(document.createElement('a'), {
      href     : URL.createObjectURL(blob),
      download : `${base}.${unSeul ? 'xlsx' : 'zip'}`,
    });
    a.click();
    URL.revokeObjectURL(a.href);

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
  // Ignorer les fichiers déjà dans la file
  const fichiers = Array.from(fileList).filter(f => !mergeQueue.some(q => q.name === f.name));
  // Les lectures se terminent dans un ordre imprévisible (reproduit par T14) : on range chaque
  // résultat à sa place, puis on ajoute à la file dans l'ordre de sélection.
  const lus   = new Array(fichiers.length);
  let pending = fichiers.length;
  // Toujours décompter, même en cas d'erreur, sinon la liste ne s'affiche jamais
  const termine = () => {
    if (--pending > 0) return;
    lus.forEach(it => { if (it && !mergeQueue.some(q => q.name === it.name)) mergeQueue.push(it); });
    renderMergeList();
  };
  if (!pending) renderMergeList();
  fichiers.forEach((file, i) => {
    const reader = new FileReader();
    reader.onerror = () => { alertFichierInvalide(file.name); termine(); };
    reader.onload = e => {
      try {
        const wb        = XLSX.read(e.target.result, { type: 'array', cellDates: true, cellNF: true, cellStyles: true });
        const voulue    = document.getElementById('mSheetSelect').value;   // F13 : feuille choisie, sinon la 1re
        const sheetName = voulue && wb.Sheets[voulue] ? voulue : wb.SheetNames[0];
        const ws        = wb.Sheets[sheetName];
        lus[i] = {
          name       : file.name,
          sheets     : wb.Sheets,
          sheetNames : wb.SheetNames,
          ws,
          sheetName,
          buffer : estXlsx(file.name) ? e.target.result : null,   // gabarit possible si c'est le 1er fichier
          ...lireTableau(ws, mergeHeaderStart, mergeHeaderCount),
        };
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

/**
 * Appliquer l'en-tête choisi (1re ligne + nombre de lignes) à tous les fichiers de la file.
 */
function appliquerEnTeteMerge() {
  ({ debut: mergeHeaderStart, nb: mergeHeaderCount } = lireChampsEnTete('mHeaderRowInput', 'mHeaderCountInput'));
  sauverReglages();
  mergeQueue.forEach(item => Object.assign(item, lireTableau(item.ws, mergeHeaderStart, mergeHeaderCount)));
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
    Object.assign(item, lireTableau(item.ws, mergeHeaderStart, mergeHeaderCount));
  });
  renderMergeList();
}
document.getElementById('mSheetSelect').addEventListener('change', appliquerFeuilleMerge);
document.getElementById('optExtraCols').addEventListener('change', () => renderMergeList());

/**
 * Merge (.xlsx) — écrire toutes les lignes dans le 1er fichier, qui sert de gabarit.
 * Titres et en-tête du 1er fichier restent intacts ; chaque ligne reprend la mise en forme
 * des deux premières lignes de données du gabarit (bandes alternées éventuelles).
 * Les colonnes ajoutées (au-delà de celles du 1er fichier) reçoivent un titre dans la dernière
 * ligne d'en-tête et la mise en forme de la dernière colonne d'origine.
 * @param {object[]} allRows  - Lignes normalisées selon colonnes
 * @param {string[]} colonnes - Colonnes du 1er fichier, puis colonnes ajoutées
 * @returns {Promise<ArrayBuffer>}
 */
async function mergeIntoTemplate(allRows, colonnes) {
  const ref        = mergeQueue[0];
  const { wb, ws } = await chargerGabarit(ref.buffer, ref.sheetName);
  const debut      = mergeHeaderStart + mergeHeaderCount + 1;                    // 1re ligne de données (1-based)
  const c0         = XLSX.utils.decode_range(ref.ws['!ref'] || 'A1').s.c + 1;   // 1re colonne (1-based)
  const nRef       = ref.headers.length;
  const styleDe    = k => c0 + Math.min(k, nRef - 1);   // colonne dont on copie la mise en forme

  // Relever les modèles AVANT d'écrire : les lignes du gabarit vont être écrasées
  const modeles = ref.sheetData.slice(0, 2).map(r => {
    const row = ws.getRow(r.__rowNum__ + 1);
    return { height: row.height, styles: colonnes.map((_, k) => row.getCell(styleDe(k)).style) };
  });

  // Titres des colonnes ajoutées
  const ligneTitre = ws.getRow(debut - 1);
  colonnes.slice(nRef).forEach((h, j) => {
    const c = c0 + nRef + j;
    ligneTitre.getCell(c).value = h;
    ligneTitre.getCell(c).style = ligneTitre.getCell(styleDe(nRef)).style;
    ws.getColumn(c).width       = ws.getColumn(styleDe(nRef)).width;
  });

  allRows.forEach((r, i) => {
    const m   = modeles[i % modeles.length];   // undefined si le gabarit n'a aucune ligne de données
    const row = ws.getRow(debut + i);
    if (m) row.height = m.height;
    colonnes.forEach((h, k) => {
      const cell = row.getCell(c0 + k);
      cell.value = valeurPourExcelJS(r[h]);
      if (m) cell.style = m.styles[k];
    });
  });

  finaliserGabarit(ws, debut + allRows.length, colonnes.length > nRef ? c0 + colonnes.length - 1 : undefined);
  return wb.xlsx.writeBuffer();
}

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
 * Vérifie la compatibilité des colonnes par rapport au premier fichier.
 */
function renderMergeList() {
  if (!mergeQueue.length) {
    document.getElementById('mergeConfigCard').classList.add('hidden');
    return;
  }
  document.getElementById('mergeConfigCard').classList.remove('hidden');

  const refHeaders = mergeQueue[0].headers;
  const list       = document.getElementById('mergeFileList');
  list.innerHTML   = '';
  let totalRows    = 0;
  const warnings   = [];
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
    const compatible = same || !enTrop.length || extraOk;
    const cls  = same ? 'ok' : compatible ? 'warn' : 'err';
    const icon = same ? '✅' : compatible ? '⚠️' : '❌';

    if (!same && compatible) {
      warnings.push(enTrop.length
        ? `⚠️ ${item.name} — أعمدة إضافية ستُضاف في آخر الجدول: ${enTrop.join('، ')}`
        : `⚠️ ${item.name} — الأعمدة بترتيب مختلف أو ناقصة`);
    }
    if (!compatible)         warnings.push(`❌ ${item.name} — هيكل الأعمدة غير متوافق`);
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

  renderFmtList(document.getElementById('mergeFmtList'), refHeaders, mergeQueue[0].colFormats);

  // F10 : colonne clé des doublons (choix conservé ; sinon colonne « Massar / مسار », sinon la 1re)
  const selDedup = document.getElementById('mDedupCol');
  const avant    = selDedup.value;
  selDedup.replaceChildren(...refHeaders.map(h => new Option(h, h)));
  selDedup.value = refHeaders.includes(avant) ? avant : (refHeaders.find(h => /massar|مسار/i.test(h)) || refHeaders[0]);

  // Désactiver si un fichier est totalement incompatible, ou s'il n'y a aucune ligne à fusionner
  const hasError = mergeQueue.some(item =>
    item.headers.length > 0 && !item.headers.some(h => refHeaders.includes(h))
  );
  document.getElementById('mergeBtn').disabled = hasError || totalRows === 0;

  document.getElementById('mergeProgWrap').style.display = 'none';
  document.getElementById('mergeLog').style.display      = 'none';
  document.getElementById('mergeLog').innerHTML          = '';
  document.getElementById('mergeProgFill').style.width   = '0%';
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
    const refHeaders = mergeQueue[0].headers;
    const refFormats = mergeQueue[0].colFormats;
    const colonnes   = [...refHeaders];
    // F13 : colonnes absentes du 1er fichier, ajoutées à la fin dans leur ordre d'apparition
    if (document.getElementById('optExtraCols').checked) {
      mergeQueue.slice(1).forEach(it => it.headers.forEach(h => { if (!colonnes.includes(h)) colonnes.push(h); }));
    }
    // F7 : colonne « fichier source » (nom rendu unique face aux colonnes existantes)
    const colSource  = document.getElementById('optSource').checked
      ? nomUnique('الملف المصدر', new Set(colonnes.map(h => h.toLowerCase())))
      : null;
    if (colSource) colonnes.push(colSource);
    let allRows = [];

    for (let i = 0; i < mergeQueue.length; i++) {
      const item = mergeQueue[i];
      // Normaliser les lignes selon l'ordre des colonnes du 1er fichier
      const normalized = item.sheetData.map(row => {
        const out = {};
        colonnes.forEach(h => { out[h] = (row[h] !== undefined ? row[h] : ''); });
        if (colSource) out[colSource] = item.name;
        return out;
      });
      allRows = allRows.concat(normalized);

      progFill.style.width = Math.round((i + 1) / mergeQueue.length * 100) + '%';
      progTxt.textContent  = `${i + 1} / ${mergeQueue.length} — ${item.name}`;

      const li = document.createElement('div');
      li.className   = 'log-item';
      li.textContent = `✓ ${item.name} — ${item.sheetData.length.toLocaleString()} صف`;
      logBox.prepend(li);

      await new Promise(r => setTimeout(r, 0));
    }

    // F10 : garder la 1re occurrence de chaque clé (sans tenir compte de la casse ni des espaces de bord)
    let supprimes = 0;
    if (document.getElementById('optDedup').checked) {
      const cle = document.getElementById('mDedupCol').value, vus = new Set();
      allRows = allRows.filter(r => {
        const k = String(r[cle] ?? '').trim().toUpperCase();
        if (!k) return true;   // clé vide : jamais considérée comme un doublon
        if (vus.has(k)) { supprimes++; return false; }
        vus.add(k);
        return true;
      });
    }

    progTxt.textContent = 'جاري إنشاء الملف...';
    let buf;
    if (mergeQueue[0].buffer) {
      // Le 1er fichier (.xlsx) sert de gabarit : titres, en-tête et mise en forme conservés
      buf = await mergeIntoTemplate(allRows, colonnes);
    } else {
      // 1er fichier .xls : en-tête sur une ligne + mise en forme par défaut (styles non écrits par SheetJS)
      const ws = XLSX.utils.json_to_sheet(allRows, { header: colonnes });
      styleSheet(ws, colonnes, refFormats);
      const wb2 = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb2, ws, mergeQueue[0].sheetName.substring(0, 31));
      buf = XLSX.write(wb2, { bookType: 'xlsx', type: 'array', cellStyles: true });
    }
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const a    = Object.assign(document.createElement('a'), {
      href     : URL.createObjectURL(blob),
      download : `merged_${mergeQueue.length}_files_${allRows.length}rows.xlsx`,
    });
    a.click();
    URL.revokeObjectURL(a.href);

    progTxt.textContent = `✅ تم — ${allRows.length.toLocaleString()} صف في ملف واحد`
      + (supprimes ? ` — حُذف ${supprimes} صف مكرر` : '');
  } catch (err) {
    console.error(err);
    progTxt.textContent = '❌ حدث خطأ أثناء التجميع — لم يتم إنشاء الملف';
  } finally {
    btn.textContent = '🔗 تجميع وتنزيل XLSX';
    btn.disabled    = false;
  }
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
