/* ═══════════════════════════════════════════════
   template.js — Fichier d'origine utilisé comme gabarit
   Copie le .xlsx, le vide de ses données, puis le remplit.
   Travaille directement sur le XML : SheetJS n'écrit pas les styles.
   Tous les index de lignes sont 0-based.
   ═══════════════════════════════════════════════ */

// Seules ces parties sont copiées. Le reste (autres feuilles, commentaires, graphiques,
// tableaux croisés, caches…) pourrait contenir les données d'un autre groupe.
const KEPT_PARTS = new Set(['officeDocument', 'core-properties', 'worksheet', 'styles', 'theme', 'sharedStrings',
  'drawing', 'vmlDrawing', 'image', 'printerSettings', 'table', 'hyperlink']);

const xmlAll    = (node, name) => [...node.getElementsByTagNameNS('*', name)];
const xmlText   = node => new XMLSerializer().serializeToString(node);
const relsPath  = part => part.replace(/([^/]*)$/, '_rels/$1.rels');
const relTarget = (part, rel) => decodeURIComponent(new URL(rel.getAttribute('Target'), 'http://x/' + part).pathname.slice(1));
const relType   = rel => rel.getAttribute('Type').split('/').pop();
const isRemote  = rel => rel.getAttribute('TargetMode') === 'External';

async function readXml(zip, path) {
  const doc = new DOMParser().parseFromString((await zip.file(path).async('string')).replace(/^\uFEFF/, ''), 'application/xml');
  if (xmlAll(doc, 'parsererror').length) throw new Error(`XML illisible : ${path}`);
  return doc;
}

/** Retirer les relations que la partie ne cite plus (ex. liens d'un autre groupe). */
function pruneRels(rels, partText) {
  xmlAll(rels, 'Relationship').forEach(r => {
    if (!KEPT_PARTS.has(relType(r)) || !partText.includes(`"${r.getAttribute('Id')}"`)) r.remove();
  });
}

/**
 * Ouvrir un fichier comme gabarit vide.
 * @param {ArrayBuffer} bytes     - Contenu du fichier d'origine
 * @param {string}      sheetName - Feuille à conserver
 * @param {number}      hdr       - Dernière ligne d'en-tête ; tout ce qui la précède est conservé
 * @param {number}      lastRow   - Dernière ligne de données (hdr s'il n'y en a pas)
 */
async function openTemplate(bytes, sheetName, hdr, lastRow) {
  let zip = await JSZip.loadAsync(bytes).catch(() => null);
  const converted = !zip || !zip.file('xl/workbook.xml');
  if (converted) {
    // .xls / .csv : convertis en .xlsx, SheetJS n'en restitue pas la mise en forme
    const wb = XLSX.read(bytes, { type: 'array', cellNF: true, cellStyles: true });
    // SheetJS écrit un attribut « level » invalide sur les colonnes groupées
    Object.values(wb.Sheets).forEach(ws => (ws['!cols'] || []).forEach(c => { if (c) delete c.level; }));
    zip = await JSZip.loadAsync(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }));
  }

  // ── Classeur : ne garder que la feuille choisie ──
  const wbPath = 'xl/workbook.xml';
  const wbDoc  = await readXml(zip, wbPath);
  const wbRels = await readXml(zip, relsPath(wbPath));
  const sheets = xmlAll(wbDoc, 'sheet');
  const index  = sheets.findIndex(s => s.getAttribute('name') === sheetName);
  if (index < 0) throw new Error(`Feuille introuvable : ${sheetName}`);
  sheets.forEach((s, i) => { if (i !== index) s.remove(); });
  sheets[index].removeAttribute('state');
  const sheetId = [...sheets[index].attributes].find(a => a.localName === 'id').value;
  xmlAll(wbRels, 'Relationship').forEach(r => {
    if (!KEPT_PARTS.has(relType(r)) || (relType(r) === 'worksheet' && r.getAttribute('Id') !== sheetId)) r.remove();
  });
  const sheetPath = relTarget(wbPath, xmlAll(wbRels, 'Relationship').find(r => r.getAttribute('Id') === sheetId));

  // Une référence à une autre feuille serait cassée dans le résultat
  const quoted  = t => t.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const ownRef  = new RegExp(`'${quoted(sheetName.replace(/'/g, "''"))}'!|(?<![\\p{L}\\p{N}_.'\\]])${quoted(sheetName)}!`, 'gu');
  const foreign = text => text.replace(ownRef, '').includes('!');

  xmlAll(wbDoc, 'definedName').forEach(n => {
    const local = n.getAttribute('localSheetId');
    if ((local !== null && +local !== index) || foreign(n.textContent) || n.getAttribute('name') === '_xlnm._FilterDatabase') n.remove();
    else if (local !== null) n.setAttribute('localSheetId', 0);
  });
  xmlAll(wbDoc, 'definedNames').forEach(n => { if (!n.children.length) n.remove(); });
  ['pivotCaches', 'externalReferences', 'customWorkbookViews', 'extLst'].forEach(t => xmlAll(wbDoc, t).forEach(n => n.remove()));
  xmlAll(wbDoc, 'workbookView').forEach(v => { v.removeAttribute('activeTab'); v.removeAttribute('firstSheet'); });
  // Recalculer à l'ouverture les formules conservées
  let calc = xmlAll(wbDoc, 'calcPr')[0];
  if (!calc) {
    calc = wbDoc.createElementNS(wbDoc.documentElement.namespaceURI, 'calcPr');
    (xmlAll(wbDoc, 'definedNames')[0] || xmlAll(wbDoc, 'sheets')[0]).after(calc);
  }
  calc.setAttribute('fullCalcOnLoad', 1);

  // ── Feuille : retirer ce qui dépend de parties non copiées ──
  const doc = await readXml(zip, sheetPath);
  ['dimension', 'selection', 'sortState', 'customSheetViews', 'rowBreaks', 'legacyDrawing', 'controls', 'oleObjects', 'AlternateContent']
    .forEach(t => xmlAll(doc, t).forEach(n => n.remove()));
  xmlAll(doc, 'ext').forEach(n => {
    if (n.closest('extLst').parentNode === doc.documentElement
        && (!xmlAll(n, 'conditionalFormatting').length || n.textContent.includes('!'))) n.remove();
  });
  xmlAll(doc, 'extLst').forEach(n => { if (!n.children.length) n.remove(); });
  ['cfRule', 'dataValidation'].forEach(t => xmlAll(doc, t).forEach(n => { if (foreign(n.textContent)) n.remove(); }));
  xmlAll(doc, 'conditionalFormatting').forEach(n => { if (!xmlAll(n, 'cfRule').length) n.remove(); });
  xmlAll(doc, 'sheetView').forEach(v => v.removeAttribute('topLeftCell'));
  xmlAll(doc, 'pane').forEach(p => {
    if ((p.getAttribute('state') || '').startsWith('frozen')) {
      p.setAttribute('topLeftCell', XLSX.utils.encode_cell({ r: +p.getAttribute('ySplit') || 0, c: +p.getAttribute('xSplit') || 0 }));
    } else p.removeAttribute('topLeftCell');
  });

  // ── Lignes : l'en-tête reste, les données sont sorties du gabarit ──
  const rows = new Map();
  const lostShared = new Set();
  let r = -1;
  xmlAll(xmlAll(doc, 'sheetData')[0], 'row').forEach(row => {
    r = row.hasAttribute('r') ? +row.getAttribute('r') - 1 : r + 1;   // attribut r facultatif
    row.removeAttribute('spans');
    let c = -1;
    [...row.children].forEach(cell => {
      c = cell.hasAttribute('r') ? XLSX.utils.decode_cell(cell.getAttribute('r')).c : c + 1;
      cell.setAttribute('r', XLSX.utils.encode_cell({ r, c }));
      cell.removeAttribute('cm');
      cell.removeAttribute('vm');
      xmlAll(cell, 'f').forEach(f => {
        // Données : la ligne change de position ; keepFormulas remet les formules qui peuvent la suivre
        const shared = f.getAttribute('t') === 'shared' ? f.getAttribute('si') : null;
        if (r <= hdr && !foreign(f.textContent) && !lostShared.has(shared)) {
          // Un total mémorisé serait celui du fichier complet : le laisser recalculer
          if (r < hdr && (cell.getAttribute('t') || 'n') === 'n') xmlAll(cell, 'v').forEach(v => v.remove());
          return;
        }
        if (r <= hdr && shared !== null) lostShared.add(shared);
        f.remove();
      });
    });
    row.setAttribute('r', r + 1);
    if (r > hdr) { rows.set(r, row); row.remove(); }
  });

  // ── Images : garder celles de la zone d'en-tête (logo) ──
  // shortcut: images et graphiques situés dans ou sous le tableau non repris, à traiter si des photos par ligne sont nécessaires
  const sheetRels = zip.file(relsPath(sheetPath)) ? await readXml(zip, relsPath(sheetPath)) : null;
  const docs = new Map([[wbPath, wbDoc], [sheetPath, doc]]);
  const tables = [];
  if (sheetRels) {
    for (const rel of xmlAll(sheetRels, 'Relationship')) {
      if (isRemote(rel)) continue;
      const path = relTarget(sheetPath, rel);
      if (relType(rel) === 'drawing') {
        const d = await readXml(zip, path);
        [...d.documentElement.children].forEach(a => {
          const from = xmlAll(a, 'from')[0];
          if (xmlAll(a, 'graphicFrame').length || (from && +xmlAll(from, 'row')[0].textContent > hdr)) a.remove();
        });
        docs.set(path, d);
      } else if (relType(rel) === 'table') {
        const t = await readXml(zip, path);
        if (XLSX.utils.decode_range(t.documentElement.getAttribute('ref')).s.r > hdr) {
          xmlAll(doc, 'tablePart').forEach(p => { if ([...p.attributes].some(a => a.value === rel.getAttribute('Id'))) p.remove(); });
          continue;
        }
        ['tableType', 'connectionId'].forEach(a => t.documentElement.removeAttribute(a));
        xmlAll(t, 'tableColumn').forEach(n => n.removeAttribute('queryTableFieldId'));
        xmlAll(t, 'sortState').forEach(n => n.remove());
        docs.set(path, t);
        tables.push({ path, doc: t });
      }
    }
    xmlAll(doc, 'tableParts').forEach(n => { if (!n.children.length) n.remove(); });
  }

  // ── Filtres : supprimés, et les lignes qu'ils masquaient réaffichées ──
  const parts   = [doc, ...tables.map(x => x.doc)];
  const sheetPr = xmlAll(doc, 'sheetPr')[0];
  const filters = parts.flatMap(d => xmlAll(d, 'autoFilter'));
  if (filters.some(f => f.children.length) || (sheetPr && /^(1|true)$/.test(sheetPr.getAttribute('filterMode')))) {
    rows.forEach(row => row.removeAttribute('hidden'));
  }
  filters.forEach(f => f.remove());
  if (sheetPr) sheetPr.removeAttribute('filterMode');

  // ── Archive : supprimer toute partie devenue inaccessible ──
  const keep = new Set(['[Content_Types].xml']);
  const visit = async part => {
    if (part) {
      if (keep.has(part) || !zip.file(part)) return;
      keep.add(part);
      if (docs.has(part)) zip.file(part, xmlText(docs.get(part)));
    }
    const path = relsPath(part);
    if (!zip.file(path)) return;
    const rels = part === wbPath ? wbRels : part === sheetPath ? sheetRels : await readXml(zip, path);
    if (!part) xmlAll(rels, 'Relationship').forEach(x => { if (!KEPT_PARTS.has(relType(x))) x.remove(); });
    else if (part !== wbPath) pruneRels(rels, await zip.file(part).async('string'));
    keep.add(path);
    zip.file(path, xmlText(rels));
    for (const x of xmlAll(rels, 'Relationship')) if (!isRemote(x)) await visit(relTarget(part, x));
  };
  await visit('');
  Object.values(zip.files).forEach(f => { if (!f.dir && !keep.has(f.name)) zip.remove(f.name); });

  const types = await readXml(zip, '[Content_Types].xml');
  xmlAll(types, 'Override').forEach(o => {
    const part = decodeURIComponent(o.getAttribute('PartName').slice(1));
    if (!keep.has(part)) o.remove();
    else if (part === wbPath) o.setAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml');
  });
  zip.file('[Content_Types].xml', xmlText(types));

  const sstRel  = xmlAll(wbRels, 'Relationship').find(x => relType(x) === 'sharedStrings');
  const sstPath = sstRel && relTarget(wbPath, sstRel);
  const sst     = sstPath && zip.file(sstPath) ? await readXml(zip, sstPath) : null;

  const stylesRel  = xmlAll(wbRels, 'Relationship').find(x => relType(x) === 'styles');
  const stylesPath = stylesRel && relTarget(wbPath, stylesRel);
  const styles     = stylesPath && zip.file(stylesPath) ? await readXml(zip, stylesPath) : null;

  return { zip, converted, unfiltered: filters.length > 0, hdr, lastRow, rows, doc, wbDoc, wbRels, wbPath, types, ownRef, sheetPath, sheetRels, tables,
    sst, sstPath, styles, stylesPath, widen: null, lost: new Set() };
}

/**
 * Remplir une copie du gabarit.
 * @param {object} T - Résultat de openTemplate
 * @param {{ rows: Element[], kept: (number|null)[], name?: string }[]} groups - Une feuille par groupe.
 *   rows : lignes XML à placer sous l'en-tête (déplacées, donc utilisables une seule fois) ;
 *   kept : pour chaque ligne de `rows`, son index d'origine dans le gabarit (null si elle n'en vient pas) ;
 *   name : nouveau nom de la feuille (obligatoire s'il y a plusieurs groupes).
 * @param {{ name: string, aoa: any[][] }} [annex] - Feuille simple ajoutée à la fin
 * @returns {Promise<Uint8Array>} Fichier .xlsx
 */
async function fillTemplate(T, groups, annex) {
  const { zip } = T;
  const wbDoc  = T.wbDoc.cloneNode(true);
  const wbRels = T.wbRels.cloneNode(true);
  const types  = T.types.cloneNode(true);
  const sheet0 = xmlAll(wbDoc, 'sheet')[0];
  const rel0   = xmlAll(wbRels, 'Relationship').find(x => relType(x) === 'worksheet');
  const names  = xmlAll(T.wbDoc, 'definedName');
  const nameBox = xmlAll(wbDoc, 'definedNames')[0];
  if (nameBox) nameBox.replaceChildren();

  // Partie i du classeur : la 1re garde les chemins d'origine, les suivantes reçoivent une copie
  const variant = (path, i) => (i ? path.replace(/(\.[^./]+)?$/, `_${i + 1}$1`) : path);
  const addType = (from, to) => {
    const o = xmlAll(types, 'Override').find(x => decodeURIComponent(x.getAttribute('PartName')) === '/' + from);
    if (!o) return;   // type défini par l'extension
    const n = o.cloneNode();
    n.setAttribute('PartName', encodeURI('/' + to));
    o.after(n);
  };
  const addSheet = (i, name, path) => {
    const s = sheet0.cloneNode(), rel = rel0.cloneNode();
    s.setAttribute('name', name);
    s.setAttribute('sheetId', +sheet0.getAttribute('sheetId') + i);
    [...s.attributes].find(a => a.localName === 'id').value = `gabarit${i}`;
    rel.setAttribute('Id', `gabarit${i}`);
    rel.setAttribute('Target', encodeURI('/' + path));
    sheet0.parentNode.append(s);
    rel0.parentNode.append(rel);
    addType(T.sheetPath, path);
  };

  // ── Textes : ne copier que ceux qui sont utilisés, jamais ceux des autres groupes ──
  const texts   = T.sst && T.sst.documentElement.children;
  const sst     = T.sst && T.sst.cloneNode(false);
  const sstRoot = sst && sst.appendChild(sst.importNode(T.sst.documentElement, false));
  const textIds = new Map();
  if (sst) ['count', 'uniqueCount'].forEach(a => sstRoot.removeAttribute(a));

  for (const [i, { rows, kept, name }] of groups.entries()) {
    const path = variant(T.sheetPath, i);
    const { doc, mapZone } = fillSheet(T, rows, kept);

    // ── Tableaux Excel : nom et identifiant uniques dans le classeur ──
    const newTables = T.tables.map((t, k) => {
      const d = t.doc.cloneNode(true), root = d.documentElement, old = root.getAttribute('displayName');
      const g = XLSX.utils.decode_range(root.getAttribute('ref'));
      if (g.e.r > T.hdr) {
        // Un tableau exige au moins une ligne de données, et sa ligne de total n'est plus garantie
        const ref = XLSX.utils.encode_range(g.s, { r: Math.max(T.hdr + rows.length, T.hdr + 1), c: g.e.c });
        root.setAttribute('ref', ref);
        root.removeAttribute('totalsRowCount');
      }
      if (i) {
        root.setAttribute('id', 100000 + i * T.tables.length + k);
        ['name', 'displayName'].forEach(a => root.setAttribute(a, `${old}_${i + 1}`));
      }
      return { path: t.path, doc: d, old };
    });

    // ── Formules : suivre le nouveau nom de la feuille et des tableaux ──
    const rename = text => {
      let out = name ? text.replace(T.ownRef, () => `'${name.replace(/'/g, "''")}'!`) : text;
      if (i) newTables.forEach(t => { out = out.split(`${t.old}[`).join(`${t.old}_${i + 1}[`); });
      return out;
    };
    if (name) {
      [doc, ...newTables.map(t => t.doc)].forEach(d =>
        ['f', 'formula', 'formula1', 'formula2', 'calculatedColumnFormula', 'totalsRowFormula'].forEach(t =>
          xmlAll(d, t).forEach(n => { n.textContent = rename(n.textContent); })));
    }
    names.forEach(n => {
      const local = n.hasAttribute('localSheetId');
      if (i && !local) return;
      const c = wbDoc.importNode(n, true);
      if (local) c.setAttribute('localSheetId', i);
      c.textContent = rename(c.textContent.replace(/\$([A-Z]+)\$(\d+):\$([A-Z]+)\$(\d+)/g, (m, c1, r1, c2, r2) =>
        (mapZone(`${c1}${r1}:${c2}${r2}`) || '').split(' ')[0].replace(/([A-Z]+)(\d+)/g, '$$$1$$$2') || m));
      nameBox.append(c);
    });

    if (sst) {
      xmlAll(doc, 'c').filter(c => c.getAttribute('t') === 's').forEach(c => {
        const v = xmlAll(c, 'v')[0];
        if (!v) return;
        if (!textIds.has(v.textContent)) {
          sstRoot.appendChild(sst.importNode(texts[+v.textContent], true));
          textIds.set(v.textContent, textIds.size);
        }
        v.textContent = textIds.get(v.textContent);
      });
    }

    if (i) {
      // Deux feuilles sélectionnées ensemble seraient modifiées ensemble
      xmlAll(doc, 'sheetView').forEach(v => v.removeAttribute('tabSelected'));
      [doc, ...newTables.map(t => t.doc)].forEach(d =>
        [...d.documentElement.attributes].filter(a => a.localName === 'uid').forEach(a => d.documentElement.removeAttributeNode(a)));
      addSheet(i, name, path);
    } else if (name) sheet0.setAttribute('name', name);

    const text = xmlText(doc);
    zip.file(path, text);
    if (T.sheetRels) {
      const rels = T.sheetRels.cloneNode(true);
      pruneRels(rels, text);
      for (const rel of xmlAll(rels, 'Relationship')) {
        if (isRemote(rel)) continue;
        const src = relTarget(T.sheetPath, rel), dst = variant(src, i);
        const table = newTables.find(t => t.path === src);
        if (table) zip.file(dst, xmlText(table.doc));
        if (!i) continue;
        if (!table) zip.file(dst, await zip.file(src).async('uint8array'));
        if (zip.file(relsPath(src))) zip.file(relsPath(dst), await zip.file(relsPath(src)).async('uint8array'));
        addType(src, dst);
        rel.setAttribute('Target', encodeURI('/' + dst));
      }
      zip.file(relsPath(path), xmlText(rels));
    }
  }

  if (annex) {
    const ns = T.doc.documentElement.namespaceURI;
    const d  = document.implementation.createDocument(ns, 'worksheet');
    const body = d.documentElement.appendChild(d.createElementNS(ns, 'sheetData'));
    annex.aoa.forEach((values, r) => {
      const row = body.appendChild(d.createElementNS(ns, 'row'));
      row.setAttribute('r', r + 1);
      values.forEach((v, c) => putCell(T, row, c, { t: typeof v === 'number' ? 'n' : 's', v }));
    });
    const path = variant(T.sheetPath, groups.length);
    addSheet(groups.length, annex.name, path);
    zip.file(path, xmlText(d));
  }

  if (nameBox && !nameBox.children.length) nameBox.remove();
  if (sst) zip.file(T.sstPath, xmlText(sst));
  if (T.newStyles) zip.file(T.stylesPath, xmlText(T.styles));
  zip.file(T.wbPath, xmlText(wbDoc));
  zip.file(relsPath(T.wbPath), xmlText(wbRels));
  zip.file('[Content_Types].xml', xmlText(types));
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/** Placer des lignes dans une copie de la feuille et ajuster les zones qui en dépendent. */
function fillSheet(T, rows, origins) {
  const { hdr, widen } = T;
  const doc  = T.doc.cloneNode(true);
  const body = xmlAll(doc, 'sheetData')[0];
  rows.forEach((row, i) => {
    const n = hdr + 2 + i;
    row.setAttribute('r', n);
    [...row.children].forEach(c => c.setAttribute('r', c.getAttribute('r').replace(/\d+$/, n)));
    body.appendChild(doc.adoptNode(row));
  });

  // ── Correspondance anciennes lignes → nouvelles lignes ──
  const moved = new Map();
  origins.forEach((r, i) => { if (r !== null) moved.set(r, hdr + 1 + i); });
  const kept    = [...moved.keys()].sort((a, b) => a - b);
  const ordered = kept.every((r, i) => !i || moved.get(r) > moved.get(kept[i - 1]));
  const last  = hdr + rows.length;
  const at    = r => (r <= hdr ? r : moved.get(r));
  // Zone rigide (fusion, lien) : conservée seulement si toutes ses lignes le sont
  const mapBlock = ref => {
    const g = XLSX.utils.decode_range(ref), s = at(g.s.r), e = at(g.e.r);
    if (s === undefined || e === undefined) return null;
    for (let r = g.s.r; r <= g.e.r; r++) if (at(r) !== s + r - g.s.r) return null;
    return XLSX.utils.encode_range({ r: s, c: g.s.c }, { r: e, c: g.e.c });
  };
  // Zone extensible (filtre, mise en forme conditionnelle…) : suit la nouvelle taille du tableau
  const mapZone = ref => {
    const g = XLSX.utils.decode_range(ref);
    const inside = g.e.r > hdr ? kept.filter(r => r >= g.s.r && r <= g.e.r) : [];
    // Une zone qui commence à la 1re ligne de données commence aussi à la 1re ligne du résultat
    const fromTop = g.s.r > hdr && (kept.length ? inside[0] === kept[0] : g.s.r === hdr + 1);
    if (g.s.r > hdr && !inside.length && !fromTop) return null;
    const toEnd = g.e.r >= T.lastRow && (g.s.r < g.e.r || !kept.length);
    const spots = inside.map(at).sort((a, b) => a - b);
    const end   = spots[spots.length - 1];
    if (g.s.r > hdr && inside.length < kept.length && (!ordered || end - spots[0] >= spots.length)) {
      // Lignes triées ou mélangées à d'autres : la zone est découpée en plusieurs plages
      const all = new Set(spots);
      return spots.filter(r => !all.has(r - 1)).map(r => {
        let e = r;
        while (all.has(e + 1)) e++;
        return XLSX.utils.encode_range({ r, c: g.s.c }, { r: e, c: g.e.c });
      }).join(' ');
    }
    const s = g.s.r <= hdr ? g.s.r : fromTop ? hdr + 1 : spots[0];
    const e = g.e.r <= hdr ? g.e.r
      : toEnd ? Math.max(last, s)
      : inside.length ? end : Math.max(hdr, s);
    const c = widen && g.e.c === widen.from && g.e.r > hdr ? widen.to : g.e.c;
    return XLSX.utils.encode_range({ r: s, c: g.s.c }, { r: e, c });
  };
  const apply = (node, attr, map) => {
    const ref = node.getAttribute(attr).trim().split(/\s+/).map(map).filter(Boolean).join(' ');
    if (ref) node.setAttribute(attr, ref); else node.remove();
  };
  xmlAll(doc, 'mergeCell').forEach(n => apply(n, 'ref', mapBlock));
  xmlAll(doc, 'hyperlink').forEach(n => apply(n, 'ref', mapBlock));
  xmlAll(doc, '*').filter(n => n.hasAttribute('sqref')).forEach(n => apply(n, 'sqref', mapZone));
  ['mergeCells', 'hyperlinks', 'dataValidations', 'protectedRanges', 'ignoredErrors'].forEach(t => xmlAll(doc, t).forEach(n => {
    n.removeAttribute('count');
    if (!n.children.length) n.remove();
  }));
  return { doc, mapZone };
}

/* ── Écriture de cellules ── */

/** Format numérique d'un style du gabarit (attribut s d'une cellule). */
function formatOf(T, s) {
  T.formats ||= new Map();
  if (!T.formats.has(s)) T.formats.set(s, readFormat(T, s));
  return T.formats.get(s);
}

function readFormat(T, s) {
  const xf = T.styles && xmlAll(xmlAll(T.styles, 'cellXfs')[0], 'xf')[+s || 0];
  const id = xf ? +xf.getAttribute('numFmtId') : 0;
  const custom = T.styles && xmlAll(T.styles, 'numFmt').find(n => +n.getAttribute('numFmtId') === id);
  return custom ? custom.getAttribute('formatCode') : (id < 164 && XLSX.SSF.get_table()[id]) || 'General';
}

/** Même style avec un autre format numérique (créé une seule fois). */
function styleWithFormat(T, s, format) {
  if (!T.styles) return s;
  T.newStyles ||= new Map();
  const key = `${s || 0}|${format}`;
  if (!T.newStyles.has(key)) {
    const box  = xmlAll(T.styles, 'cellXfs')[0];
    const root = T.styles.documentElement;
    let ids = xmlAll(root, 'numFmts')[0];
    let fmt = ids && [...ids.children].find(n => n.getAttribute('formatCode') === format);
    if (!fmt && format !== 'General') {
      if (!ids) { ids = T.styles.createElementNS(root.namespaceURI, 'numFmts'); root.prepend(ids); }
      fmt = T.styles.createElementNS(root.namespaceURI, 'numFmt');
      fmt.setAttribute('numFmtId', Math.max(163, ...[...ids.children].map(n => +n.getAttribute('numFmtId'))) + 1);
      fmt.setAttribute('formatCode', format);
      ids.append(fmt);
      ids.setAttribute('count', ids.children.length);
    }
    const xf = box.children[+s || 0].cloneNode(true);
    xf.setAttribute('numFmtId', fmt ? fmt.getAttribute('numFmtId') : 0);
    xf.setAttribute('applyNumberFormat', 1);
    box.append(xf);
    box.setAttribute('count', box.children.length);
    T.newStyles.set(key, box.children.length - 1);
  }
  return T.newStyles.get(key);
}

/**
 * Écrire une valeur dans une ligne XML ; la mise en forme de la cellule est conservée.
 * @param {object|null} src - Cellule SheetJS (lue sans cellDates) ; absente = cellule vide
 * @param {number} [styleCol] - Colonne ajoutée : reprendre la mise en forme de cette colonne
 */
function putCell(T, row, col, src, styleCol) {
  const el    = name => row.ownerDocument.createElementNS(row.namespaceURI, name);
  const colOf = c => XLSX.utils.decode_cell(c.getAttribute('r')).c;
  let cell = [...row.children].find(c => colOf(c) === col);
  if (!cell) {
    cell = el('c');
    cell.setAttribute('r', XLSX.utils.encode_cell({ r: (+row.getAttribute('r') || 1) - 1, c: col }));
    row.insertBefore(cell, [...row.children].find(c => colOf(c) > col) || null);
  }
  if (styleCol !== undefined) {
    const model = [...row.children].find(c => colOf(c) === styleCol);
    if (model && model.hasAttribute('s')) cell.setAttribute('s', model.getAttribute('s'));
  }
  cell.replaceChildren();
  cell.removeAttribute('t');
  if (!src || src.v === undefined || src.v === null || src.v === '') return;

  const add = (parent, name, text) => { const n = el(name); n.textContent = text; parent.append(n); return n; };
  if (src.t === 'n') {
    add(cell, 'v', src.v);
    // Une date sans format date s'afficherait comme un nombre (et inversement)
    const from = src.z || 'General', to = formatOf(T, cell.getAttribute('s'));
    const isDate = f => detectType(f) === 'date';
    if (from !== to && (styleCol !== undefined || isDate(from) !== isDate(to))) {
      cell.setAttribute('s', styleWithFormat(T, cell.getAttribute('s'), from));
    }
  } else if (src.t === 'b') { cell.setAttribute('t', 'b'); add(cell, 'v', src.v ? 1 : 0); }
  else if (src.t === 'e') { cell.setAttribute('t', 'e'); add(cell, 'v', src.w || '#N/A'); }
  else {
    cell.setAttribute('t', 'inlineStr');
    // Caractères de contrôle interdits en XML
    add(add(cell, 'is', ''), 't', String(src.v).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '')).setAttribute('xml:space', 'preserve');
  }
}

/**
 * Formule d'une ligne de données déplacée vers une autre ligne.
 * @returns {string|null} null si elle dépend d'autres lignes, feuilles ou noms : son résultat changerait
 */
function moveFormula(T, formula, from, to) {
  let ok = !/\b(INDIRECT|OFFSET)\s*\(/i.test(formula);
  const out = formula.replace(T.ownRef, '')
    // Textes, puis colonnes d'un tableau Excel sur la même ligne : laissés tels quels
    .split(/("(?:[^"]|"")*"|[\p{L}\p{N}_.]*\[(?:\[[^\]]*\]|[^[\]])*\])/u)
    .map((text, i) => {
      if (i % 2) {
        if (text[0] !== '"' && !text.includes('#This Row')) ok = false;
        return text;
      }
      const moved = text.replace(/(?<![\p{L}\p{N}_.$])(\$?[A-Z]{1,3})(\$?)(\d+)(?![\p{L}\p{N}_.(])/gu, (m, col, abs, row) => {
        if (abs && row - 1 <= T.hdr) return m;
        if (abs || row - 1 !== from) ok = false;
        return col + (to + 1);
      });
      // Il ne doit rester que des fonctions, des nombres et des opérateurs
      const rest = text.replace(/(?<![\p{L}\p{N}_.$])\$?[A-Z]{1,3}\$?\d+(?![\p{L}\p{N}_.(])/gu, ' ');
      if (/[!#$[\]{}]/.test(rest) || /\d\s*:|:\s*\d/.test(rest)) ok = false;
      for (const [, word, call] of rest.matchAll(/(?<![\p{L}\p{N}_.])([\p{L}_\\][\p{L}\p{N}_.\\]*)\s*(\(?)/gu)) {
        if (!call && !/^(TRUE|FALSE)$/i.test(word)) ok = false;
      }
      return moved;
    }).join('');
  return ok ? out : null;
}

/** Mettre une formule dans une cellule déjà écrite ; sa valeur reste comme dernier résultat connu. */
function putFormula(T, row, col, formula, from, to) {
  const text = moveFormula(T, formula, from, to);
  const cell = [...row.children].find(c => XLSX.utils.decode_cell(c.getAttribute('r')).c === col);
  if (text === null || !cell) { T.lost.add(XLSX.utils.encode_col(col)); return; }
  const el = (name, value) => Object.assign(row.ownerDocument.createElementNS(row.namespaceURI, name), { textContent: value });
  if (cell.getAttribute('t') === 'inlineStr') {
    const value = cell.textContent;   // un résultat de formule ne peut pas être un « inlineStr »
    cell.setAttribute('t', 'str');
    cell.replaceChildren(el('v', value));
  }
  cell.prepend(el('f', text));
}

/** Remettre les formules d'une ligne du gabarit qui passe de la ligne `from` à la ligne `to`. */
function keepFormulas(T, ws, row, from, to) {
  const g = XLSX.utils.decode_range(ws['!ref'] || 'A1');
  for (let c = g.s.c; c <= g.e.c; c++) {
    const cell = ws[XLSX.utils.encode_cell({ r: from, c })];
    if (!cell || !cell.f) continue;
    if (cell.F) T.lost.add(XLSX.utils.encode_col(c));   // formule matricielle
    else putFormula(T, row, c, cell.f, from, to);
  }
}

/** Ligne vide ayant la mise en forme d'une ligne du gabarit (ou aucune si `model` est absent). */
function blankRow(T, model) {
  if (!model) return T.doc.createElementNS(T.doc.documentElement.namespaceURI, 'row');
  const row = model.cloneNode(false);
  row.removeAttribute('hidden');
  [...model.children].forEach(c => {
    const n = c.cloneNode(false);
    n.removeAttribute('t');
    row.append(n);
  });
  return row;
}

/**
 * Ajouter des colonnes à droite du tableau : titres, mise en forme et largeur de la dernière colonne.
 * @param {number} lastCol - Dernière colonne du tableau d'origine
 * @param {string[]} titles
 */
function addColumns(T, lastCol, titles) {
  if (!titles.length) return;
  const body = xmlAll(T.doc, 'sheetData')[0];
  let head = [...body.children].find(r => +r.getAttribute('r') === T.hdr + 1);
  if (!head) {
    head = T.doc.createElementNS(body.namespaceURI, 'row');
    head.setAttribute('r', T.hdr + 1);
    body.append(head);
  }
  titles.forEach((v, i) => putCell(T, head, lastCol + 1 + i, { t: 's', v }, lastCol));
  T.widen = { from: lastCol, to: lastCol + titles.length };

  // Largeurs : <col> couvre une plage de colonnes (min–max, 1-based) et deux plages ne doivent pas se chevaucher
  const cols  = xmlAll(T.doc, 'cols')[0];
  const get   = (n, a) => +n.getAttribute(a);
  const model = cols && [...cols.children].find(n => get(n, 'min') <= lastCol + 1 && get(n, 'max') >= lastCol + 1);
  if (!model || get(model, 'max') >= lastCol + 1 + titles.length) return;
  const min = lastCol + 2, max = lastCol + 1 + titles.length;
  const piece = (n, a, b) => { const c = n.cloneNode(); c.setAttribute('min', a); c.setAttribute('max', b); return c; };
  const parts = [...cols.children].flatMap(n => {
    if (get(n, 'max') < min || get(n, 'min') > max) return [n];
    return [
      ...(get(n, 'min') < min ? [piece(n, get(n, 'min'), min - 1)] : []),
      ...(get(n, 'max') > max ? [piece(n, max + 1, get(n, 'max'))] : []),
    ];
  });
  cols.replaceChildren(...[...parts, piece(model, min, max)].sort((a, b) => get(a, 'min') - get(b, 'min')));
}
