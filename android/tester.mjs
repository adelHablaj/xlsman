// Teste l'APK dans un émulateur déjà démarré : suite de tests de l'outil, puis parcours réel
// (choisir un fichier, diviser, retrouver le ZIP dans Téléchargements).
import { execFileSync } from 'node:child_process';
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';

const sortie = process.argv[2];
mkdirSync(sortie, { recursive: true });
const adb    = (...a) => execFileSync('adb', a, { encoding: 'utf8', maxBuffer: 1e8 });
const sh     = c => adb('shell', c);
const pause  = ms => new Promise(r => setTimeout(r, ms));
const photo  = n => writeFileSync(`${sortie}/${n}.png`, execFileSync('adb', ['exec-out', 'screencap', '-p'], { maxBuffer: 1e8 }));
const jusqua = async (quoi, f, essais = 40) => {
  for (let i = 0; i < essais; i++) { const v = await f(); if (v) return v; await pause(500); }
  photo('echec');
  throw new Error(`délai dépassé : ${quoi}`);
};
const verifier = (quoi, ok) => { if (!ok) throw new Error(quoi); console.log(`OK    ${quoi}`); };

// ── Se connecter à la page affichée par l'application ──
sh('am start -W -n ma.xlsman/.MainActivity');
const pid = await jusqua('application lancée', () => { try { return sh('pidof ma.xlsman').trim(); } catch { return ''; } });
adb('forward', 'tcp:9222', `localabstract:webview_devtools_remote_${pid}`);
const page = await jusqua('page ouverte', async () => {
  const l = await fetch('http://127.0.0.1:9222/json').then(r => r.json()).catch(() => []);
  return l.find(p => p.url.endsWith('index.html'));
});
const ws = new WebSocket(page.webSocketDebuggerUrl);
await new Promise((r, x) => { ws.onopen = r; ws.onerror = x; });
let n = 0;
const attente = new Map();
ws.onmessage = m => { const d = JSON.parse(m.data); attente.get(d.id)?.(d); };
const cdp = (method, params = {}) => new Promise(r => { attente.set(++n, r); ws.send(JSON.stringify({ id: n, method, params })); });
const js  = async code => {
  const { result: r } = await cdp('Runtime.evaluate', { expression: code, awaitPromise: true, returnByValue: true });
  if (r.exceptionDetails) throw new Error(r.exceptionDetails.exception?.description || r.exceptionDetails.text);
  return r.result.value;
};
await jusqua('outil chargé', () => js('document.readyState === "complete" && typeof lancerOutil === "function"'));
console.log('WebView', (await js('navigator.userAgent')).match(/Chrome\/\S+/)[0]);
photo('1-accueil');

// ── Fichier d'essai, créé avant que les tests ne remplacent des fonctions de la page ──
const b64 = await js(`(() => { const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['المؤسسة', 'N'], ['مدرسة النور', 1], ['مدرسة الأمل', 2]]), 'S');
  return XLSX.write(wb, { type: 'base64', bookType: 'xlsx' }); })()`);
writeFileSync(`${sortie}/essai.xlsx`, Buffer.from(b64, 'base64'));

// ── Suite de tests de l'outil ──
const html  = readFileSync(new URL('../tests.html', import.meta.url), 'utf8');
const suite = html.slice(html.indexOf('async function suite()'), html.indexOf("document.getElementById('app').onload"));
const res   = await js(`window.PontAndroid = undefined; (${suite.trim()})()`);
console.log(res.join('\n'));
verifier(`${res.length} tests de l'outil`, res.length > 30 && res.every(l => l.startsWith('OK')));

// ── Parcours réel ──
await js('location.reload()').catch(() => {});
await pause(1500);
await jusqua('outil rechargé', () => js('typeof lancerOutil === "function" && !!window.PontAndroid'));
verifier('aucun accès à Internet', await js(`fetch('https://example.com').then(() => false, () => true)`));
adb('push', `${sortie}/essai.xlsx`, '/sdcard/Download/essai.xlsx');
sh('content call --uri content://media --method scan_volume --arg external_primary');

const noeud = texte => {
  sh('uiautomator dump /sdcard/ecran.xml');
  const m = sh('cat /sdcard/ecran.xml').match(new RegExp(`<node[^>]*(?:text|content-desc)="${texte}"[^>]*bounds="\\[(\\d+),(\\d+)\\]\\[(\\d+),(\\d+)\\]"`));
  return m && [(+m[1] + +m[3]) / 2, (+m[2] + +m[4]) / 2];
};
const toucher = p => sh(`input tap ${Math.round(p[0])} ${Math.round(p[1])}`);
const point = await js(`(() => { const r = document.getElementById('splitDrop').getBoundingClientRect(); return [r.x + r.width / 2, r.y + r.height / 2]; })()`);
for (const type of ['mousePressed', 'mouseReleased']) {
  await cdp('Input.dispatchMouseEvent', { type, x: point[0], y: point[1], button: 'left', clickCount: 1 });
}
await jusqua('sélecteur de fichiers', () => sh('dumpsys activity activities').match(/ResumedActivity.*documentsui/i));
await pause(2000);
photo('2-selecteur');
let fichier = noeud('essai\\.xlsx');
if (!fichier) {
  toucher(await jusqua('menu du sélecteur', () => noeud('Show roots')));
  await pause(1000);
  toucher(await jusqua('dossier Downloads', () => noeud('Downloads')));
  fichier = await jusqua('fichier visible', () => noeud('essai\\.xlsx'));
}
toucher(fichier);
await jusqua('fichier lu', () => js('!!workbook && sheetData.length === 2'));
verifier('fichier choisi et lu', await js(`fileName === 'essai'`));
await js(`document.getElementById('splitBtn').scrollIntoView(); document.getElementById('splitBtn').click()`);
const zip = await jusqua('ZIP dans Téléchargements', () => sh('ls /sdcard/Download').split('\n').map(l => l.trim()).find(l => l.startsWith('essai_') && l.endsWith('.zip')));
await jusqua('message affiché', () => noeud('مشاركة'));
photo('3-resultat');
adb('pull', `/sdcard/Download/${zip}`, `${sortie}/resultat.zip`);
const contenu = execFileSync('python3', ['-c', 'import sys,zipfile; z=zipfile.ZipFile(sys.argv[1]); assert z.testzip() is None; print("|".join(sorted(z.namelist())))', `${sortie}/resultat.zip`], { encoding: 'utf8' }).trim();
verifier(`résultat enregistré : ${contenu}`, contenu === 'مدرسة الأمل.xlsx|مدرسة النور.xlsx');

// Un gros fichier passe en plusieurs morceaux, sans être abîmé
const taille = 7000001;
await js(`(() => { const o = new Uint8Array(${taille}).map((_, i) => i * 7 % 251); return telecharger(o, 'gros.xlsx'); })()`);
await jusqua('gros fichier', () => sh('ls -l /sdcard/Download').includes(String(taille)));
adb('pull', '/sdcard/Download/gros.xlsx', `${sortie}/gros.bin`);
verifier('gros fichier intact', readFileSync(`${sortie}/gros.bin`).every((o, i) => o === i * 7 % 251));
console.log('TERMINÉ');
process.exit(0);
