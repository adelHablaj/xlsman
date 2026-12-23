/* ═══════════════════════════════════════════════
   outils.js — Compléter un fichier par un autre, comparer deux versions d'une liste
   Les lignes des deux fichiers sont reliées par une colonne clé (code Massar par défaut).
   ═══════════════════════════════════════════════ */

// { name, buffer, wb, ws, sheetName, debut, nb, headers, sheetData }
const cotes = { A: null, B: null };
const oEl   = (id, c = '') => document.getElementById(id + c);

/* ── Chargement ── */
['A', 'B'].forEach(c => {
  const drop = oEl('oDrop', c);
  drop.addEventListener('dragover', e => { e.preventDefault(); drop.classList.add('over'); });
  drop.addEventListener('dragleave', () => drop.classList.remove('over'));
  drop.addEventListener('drop', e => { e.preventDefault(); drop.classList.remove('over'); chargerCote(c, e.dataTransfer.files[0]); });
  oEl('oInput', c).addEventListener('change', e => { chargerCote(c, e.target.files[0]); e.target.value = ''; });
  ['oSheet', 'oRow', 'oNb'].forEach(id => oEl(id, c).addEventListener('change', () => lireCote(c)));
  oEl('oKey', c).addEventListener('change', renderOutils);
});
['oOp', 'oRemplacer'].forEach(id => oEl(id).addEventListener('change', renderOutils));

function chargerCote(c, file) {
  if (!file) return;
  const reader = new FileReader();
  reader.onerror = () => alertFichierInvalide(file.name);
  reader.onload = e => {
    try {
      // Sans cellDates : les dates restent des nombres Excel, recopiés tels quels
      const wb = XLSX.read(e.target.result, { type: 'array', cellNF: true, cellStyles: true, xlfn: true });
      cotes[c] = { name: file.name, buffer: e.target.result, wb };
      oEl('oSheet', c).replaceChildren(...wb.SheetNames.map(n => new Option(n, n)));
      oEl('oRow', c).value = oEl('oNb', c).value = 1;
      oEl('oTitle', c).textContent = file.name;
      oEl('oConf', c).classList.remove('hidden');
      lireCote(c);
    } catch (err) {
      console.error(err);
      alertFichierInvalide(file.name);
    }
  };
  reader.readAsArrayBuffer(file);
}

/** Relire un des deux tableaux selon la feuille et l'en-tête choisis. */
function lireCote(c) {
  const f = cotes[c];
  if (!f) return;
  f.sheetName = oEl('oSheet', c).value;
  f.ws        = f.wb.Sheets[f.sheetName];
  Object.assign(f, lireChampsEnTete(`oRow${c}`, `oNb${c}`));
  Object.assign(f, lireTableau(f.ws, f.debut, f.nb));
  renderHeaderPreview(oEl('oPreview', c), f.headers, f.debut, f.nb);
  const cle = oEl('oKey', c);
  cle.replaceChildren(...f.headers.map(h => new Option(h, h)));
  cle.value = f.headers.find(h => /massar|مسار/i.test(h)) || f.headers[0];
  renderOutils();
}

/* ── Écran ── */
const colonnesChoisies = () => [...document.querySelectorAll('#oCols input:checked')].map(i => i.value);

function renderOutils() {
  const { A, B } = cotes, pret = A && B, completer = oEl('oOp').value === 'completer';
  oEl('oConfig').classList.toggle('hidden', !pret);
  oEl('oResult').replaceChildren();
  if (!pret) return;
  oEl('oCompleter').classList.toggle('hidden', !completer);
  const avant = new Set(colonnesChoisies());
  oEl('oCols').replaceChildren(...B.headers.filter(h => h !== oEl('oKeyB').value).map(h => {
    const cb  = Object.assign(document.createElement('input'), { type: 'checkbox', value: h, checked: avant.has(h) });
    cb.addEventListener('change', majBoutonOutils);
    const lab = document.createElement('label');
    lab.append(cb, h);
    return lab;
  }));
  majBoutonOutils();
}

function majBoutonOutils() {
  const completer = oEl('oOp').value === 'completer';
  oEl('oBtn').disabled    = !cotes.A.sheetData.length || !cotes.B.sheetData.length || (completer && !colonnesChoisies().length);
  oEl('oBtn').textContent = completer ? '➕ إكمال وتنزيل XLSX' : '🔍 مقارنة وتنزيل التقرير';
}

async function lancerOutil() {
  const btn = oEl('oBtn'), box = oEl('oResult');
  btn.disabled = true;
  box.replaceChildren();
  try {
    afficherLignes(box, await (oEl('oOp').value === 'completer' ? completerFichier(box) : comparerFichiers()));
  } catch (err) {
    console.error(err);
    afficherLignes(box, ['❌ حدث خطأ — لم يتم إنشاء الملف']);
  } finally {
    majBoutonOutils();
  }
}

/* ── Aides communes ── */
const cleDe = (row, col) => String(row[col] ?? '').trim().toUpperCase();

/** Lignes d'un tableau rangées par clé ; les lignes sans clé sont comptées à part. */
function indexer(f, col) {
  const index = new Map();
  let vides = 0;
  f.sheetData.forEach(r => {
    const k = cleDe(r, col);
    if (!k) { vides++; return; }
    if (index.has(k)) index.get(k).push(r); else index.set(k, [r]);
  });
  return { index, vides };
}

/** Texte servant à comparer deux cellules : 5 et « 5 » sont égaux, une date vaut son affichage jj/mm/aaaa. */
function texteCompare(cell) {
  if (!celluleRemplie(cell)) return '';
  if (cell.t === 'n') return detectType(cell.z) === 'date' ? XLSX.SSF.format(cell.v % 1 ? 'dd/mm/yyyy hh:mm' : 'dd/mm/yyyy', cell.v) : String(+cell.v.toPrecision(12));
  return String(cell.v).replace(/\s+/g, ' ').trim();
}

const extrait = (titre, liste) => (liste.length
  ? [`${titre} (${liste.length}): ${liste.slice(0, 10).join('، ')}${liste.length > 10 ? ' …' : ''}`] : []);
const sansExtension = nom => nom.replace(/\.[^.]+$/, '');

/* ── Compléter A avec des colonnes de B ── */
async function completerFichier(box) {
  const { A, B } = cotes, cleA = oEl('oKeyA').value, cleB = oEl('oKeyB').value;
  const remplacer = oEl('oRemplacer').checked;
  const lireA = lecteurCellules(A.ws, A.headers), lireB = lecteurCellules(B.ws, B.headers);

  // Colonne de même nom dans A : complétée ; sinon ajoutée à la fin
  const colonnes = [...A.headers], pris = new Set(A.headers.map(h => h.toLowerCase()));
  const cible = new Map();   // colonne de B → colonne du résultat
  colonnesChoisies().forEach(h => {
    let c = A.headers.find(x => x !== cleA && cleLarge(x) === cleLarge(h) && ![...cible.values()].includes(x));
    if (!c) { c = nomUnique(h, pris); colonnes.push(c); }
    cible.set(h, c);
  });
  const source = new Map([...cible].map(([b, a]) => [a, b]));

  // Clé répétée dans B avec des valeurs différentes : impossible de choisir, on ne remplit pas
  const { index } = indexer(B, cleB);
  const ambigus = new Set([...index].filter(([, rows]) => [...cible.keys()].some(h =>
    new Set(rows.map(r => texteCompare(lireB(r, h)))).size > 1)).map(([k]) => k));

  const { gabarit, ecrire, colonne } = await ouvrirModele(A, colonnes, box);
  const absents = [], vus = new Set(), ambigusVus = new Set();
  let trouves = 0, gardees = 0;
  const rows = A.sheetData.map((r, i) => {
    const k = cleDe(r, cleA), rowB = !ambigus.has(k) && index.has(k) ? index.get(k)[0] : null;
    if (k) vus.add(k);
    if (rowB) trouves++;
    else if (ambigus.has(k)) ambigusVus.add(k);
    else absents.push(k || `السطر ${r.__rowNum__ + 1}`);
    const ligne = ecrire(i, h => (rowB && source.has(h) ? lireB(rowB, source.get(h)) : null), r.__rowNum__);
    if (rowB) source.forEach((b, a) => {
      if (!A.headers.includes(a)) return;
      const neuve = lireB(rowB, b), ancienne = lireA(r, a);
      if (!celluleRemplie(neuve) || texteCompare(neuve) === texteCompare(ancienne)) return;
      if (celluleRemplie(ancienne) && !remplacer) { gardees++; return; }
      putCell(gabarit, ligne, colonne(a), neuve);
    });
    return ligne;
  });
  logFormules(box, gabarit);
  const messages = [...box.children].map(d => d.textContent);
  telecharger(await fillTemplate(gabarit, [{ rows, kept: A.sheetData.map(r => r.__rowNum__) }]), `${sansExtension(A.name)}_مكمل.xlsx`);
  return [
    `✅ تم — ${trouves} / ${A.sheetData.length} صف وُجد في الملف الثاني`,
    ...extrait('❔ غير موجود في الملف الثاني', absents),
    ...extrait('⚠️ مكرر في الملف الثاني بقيم مختلفة، لم يُملأ', [...ambigusVus]),
    ...(gardees ? [`⚠️ قيم مختلفة تُركت كما هي في الملف الأول: ${gardees}`] : []),
    ...extrait('ℹ️ في الملف الثاني فقط', [...index.keys()].filter(k => !vus.has(k))),
    ...messages,
  ];
}

/* ── Comparer A (ancienne version) et B (nouvelle version) ── */
function comparerFichiers() {
  const { A, B } = cotes, cleA = oEl('oKeyA').value, cleB = oEl('oKeyB').value;
  const lireA = lecteurCellules(A.ws, A.headers), lireB = lecteurCellules(B.ws, B.headers);
  const a = indexer(A, cleA), b = indexer(B, cleB);

  const communes = [], prises = new Set([cleB]);
  A.headers.filter(h => h !== cleA).forEach(h => {
    const x = B.headers.find(y => !prises.has(y) && cleLarge(y) === cleLarge(h));
    if (x) { prises.add(x); communes.push([h, x]); }
  });

  // Une clé répétée ne désigne pas une ligne précise : signalée, pas comparée
  const doubles = new Set([...a.index, ...b.index].filter(([, r]) => r.length > 1).map(([k]) => k));
  const simples = index => [...index].filter(([k]) => !doubles.has(k));
  const ajoutes   = simples(b.index).filter(([k]) => !a.index.has(k)).map(([, [r]]) => r);
  const supprimes = simples(a.index).filter(([k]) => !b.index.has(k)).map(([, [r]]) => r);
  const modifies  = [], clesModifiees = new Set();
  simples(a.index).forEach(([k, [ra]]) => {
    if (!b.index.has(k)) return;
    const rb = b.index.get(k)[0];
    communes.forEach(([ha, hb]) => {
      const x = lireA(ra, ha), y = lireB(rb, hb);
      if (texteCompare(x) === texteCompare(y)) return;
      clesModifiees.add(k);
      modifies.push([String(ra[cleA]).trim(), ha, copie(x), copie(y)]);
    });
  });

  const resume = [
    ['مضافة', ajoutes.length], ['محذوفة', supprimes.length], ['معدلة', clesModifiees.size],
    ['رموز مكررة (لم تُقارن)', doubles.size], ['صفوف بدون رمز (لم تُقارن)', a.vides + b.vides],
  ];
  const nonComparees = [...A.headers.filter(h => h !== cleA && !communes.some(([x]) => x === h)), ...B.headers.filter(h => !prises.has(h))];
  const lignes = (f, lire, rows) => [f.headers, ...rows.map(r => f.headers.map(h => copie(lire(r, h))))];
  telecharger(classeurSimple([
    { nom: 'ملخص', aoa: [['النتيجة', 'العدد'], ...resume, ['الملف القديم', A.name], ['الملف الجديد', B.name], ['أعمدة لم تُقارن', nonComparees.join('، ')]] },
    { nom: 'مضافة',  aoa: lignes(B, lireB, ajoutes) },
    { nom: 'محذوفة', aoa: lignes(A, lireA, supprimes) },
    { nom: 'معدلة',  aoa: [[cleA, 'العمود', 'القيمة القديمة', 'القيمة الجديدة'], ...modifies] },
    { nom: 'مكررة',  aoa: [['الرمز', 'عدد المرات في القديم', 'عدد المرات في الجديد'],
      ...[...doubles].map(k => [k, (a.index.get(k) || []).length, (b.index.get(k) || []).length])] },
  ]), `مقارنة_${sansExtension(A.name)}_${sansExtension(B.name)}.xlsx`);

  const cles = (rows, col) => rows.map(r => String(r[col]).trim());
  return [
    '✅ تمت المقارنة',
    ...extrait('➕ مضافة', cles(ajoutes, cleB)),
    ...extrait('➖ محذوفة', cles(supprimes, cleA)),
    ...extrait('✏️ معدلة', [...clesModifiees]),
    ...(ajoutes.length + supprimes.length + clesModifiees.size ? [] : ['لا فرق في الصفوف المقارنة']),
    ...extrait('⚠️ رموز مكررة لم تُقارن', [...doubles]),
    ...(a.vides + b.vides ? [`⚠️ صفوف بدون رمز لم تُقارن: ${a.vides + b.vides}`] : []),
    ...extrait('ℹ️ أعمدة لم تُقارن', nonComparees),
  ];
}

/** Valeur et format d'une cellule, sans sa formule (pour le rapport). */
function copie(cell) {
  return celluleRemplie(cell) ? { t: cell.t, v: cell.v, z: cell.z, w: cell.w } : '';
}
