/* Bilancio del giorno: diario alimentare per smartphone.
   Licenza MIT. I dati restano nel telefono (localStorage): nessun server li riceve. */
'use strict';

const VERSIONE_APP = '2.0.0';
const CHIAVE = 'bilancio.v1';
const PASTI = ['Colazione', 'Pranzo', 'Merenda', 'Cena'];
const VALORI = [
  { k: 'kcal', nome: 'Calorie', u: 'kcal', dec: 0, breve: 'kcal', excel: 'Calorie (kcal)' },
  { k: 'prot', nome: 'Proteine', u: 'g', dec: 0, breve: 'Prot.', excel: 'Proteine (g)' },
  { k: 'carb', nome: 'Carboidrati', u: 'g', dec: 0, breve: 'Carb.', excel: 'Carboidrati (g)' },
  { k: 'zucc', nome: 'Zuccheri', u: 'g', dec: 0, breve: 'Zucch.', excel: 'Zuccheri (g)' },
  { k: 'grassi', nome: 'Grassi', u: 'g', dec: 0, breve: 'Grassi', excel: 'Grassi (g)' },
  { k: 'saturi', nome: 'Grassi saturi', u: 'g', dec: 1, breve: 'Saturi', excel: 'Grassi saturi (g)' },
  { k: 'fibra', nome: 'Fibra', u: 'g', dec: 0, breve: 'Fibra', excel: 'Fibra (g)' },
  { k: 'col', nome: 'Colesterolo', u: 'mg', dec: 0, breve: 'Col.', excel: 'Colesterolo (mg)' },
  { k: 'alcol', nome: 'Alcol', u: 'g', dec: 0, breve: 'Alcol', excel: null },
];
const CHIAVI = VALORI.map(x => x.k);
const VAL = Object.fromEntries(VALORI.map(x => [x.k, x]));
// Le stesse regole delle colonne J e Y del foglio Excel.
const REGOLE = {
  kcal: { tipo: 'fascia', tol: 0.10 },
  prot: { tipo: 'min' },
  carb: { tipo: 'fascia', tol: 0.15 },
  zucc: { tipo: 'max' },
  grassi: { tipo: 'fascia', tol: 0.15 },
  saturi: { tipo: 'max' },
  fibra: { tipo: 'min' },
  col: { tipo: 'max' },
  alcol: { tipo: 'alcol', verde: 10, rosso: 20 },
};
// Gruppi per il controllo degli abbinamenti (colonna Q del foglio Consigli).
const GRUPPI = ['ossalati', 'calcio', 'ferro vegetale', 'vitamina C', 'caffè', 'olio', 'amido'];
// Valori generici: quelli personali arrivano dall'importazione del file Excel.
const OBIETTIVI_PREDEFINITI = { kcalBase: 2000, prot: 80, carb: 250, zucc: 70, grassi: 70, saturi: 20, fibra: 30, col: 300, peso: 70 };
const MESI = ['gen', 'feb', 'mar', 'apr', 'mag', 'giu', 'lug', 'ago', 'set', 'ott', 'nov', 'dic'];

// ---------- utilità ----------
const $ = (sel, el = document) => el.querySelector(sel);
function esc(s) { return String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
function num(x) {
  if (x === null || x === undefined || x === '') return null;
  if (typeof x === 'number') return isFinite(x) ? x : null;
  const n = parseFloat(String(x).replace(/\s/g, '').replace(',', '.'));
  return isFinite(n) ? n : null;
}
function fmt(x, dec = 0) { return Number(x || 0).toLocaleString('it-IT', { minimumFractionDigits: 0, maximumFractionDigits: dec }); }
// Come un numero concatenato in Excel: senza separatore delle migliaia.
function fmtN(x, dec = 0) { return Number(x || 0).toLocaleString('it-IT', { minimumFractionDigits: 0, maximumFractionDigits: dec, useGrouping: false }); }
function arr(x, dec = 1) { const p = Math.pow(10, dec); return Math.round((x || 0) * p) / p; }
function norm(s) { return String(s ?? '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ').trim(); }
function nuovoId() { return Date.now().toString(36) + Math.random().toString(36).slice(2, 8); }
function valoriVuoti() { const o = {}; for (const k of CHIAVI) o[k] = 0; return o; }

// ---------- date e ore ----------
function isoDa(d) { return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); }
function oggiISO() { return isoDa(new Date()); }
function dataDa(iso) { const [y, m, g] = iso.split('-').map(Number); return new Date(y, m - 1, g); }
function spostaGiorno(iso, n) { const d = dataDa(iso); d.setDate(d.getDate() + n); return isoDa(d); }
function nomeFoglio(iso) { const d = dataDa(iso); return d.getDate() + MESI[d.getMonth()] + String(d.getFullYear()).slice(2); }
function isoDaFoglio(nome) {
  const m = /^(\d{1,2})\s*(gen|feb|mar|apr|mag|giu|lug|ago|set|ott|nov|dic)\s*(\d{2}|\d{4})$/i.exec(String(nome).trim());
  if (!m) return null;
  const y = m[3].length === 2 ? 2000 + Number(m[3]) : Number(m[3]);
  const d = new Date(y, MESI.indexOf(m[2].toLowerCase()), Number(m[1]));
  return isNaN(d) ? null : isoDa(d);
}
function dataLunga(iso) { return dataDa(iso).toLocaleDateString('it-IT', { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' }); }
function dataBreve(iso) { return dataDa(iso).toLocaleDateString('it-IT', { weekday: 'short', day: 'numeric', month: 'short', year: 'numeric' }); }
function dataCorta(iso) { const d = dataDa(iso); return d.getDate() + '/' + (d.getMonth() + 1); }
function giorniFra(isoA, isoB) { return Math.round((dataDa(isoB) - dataDa(isoA)) / 86400000); }
function oraTesto(h) { if (h === null || h === undefined) return ''; const hh = Math.floor(h), mm = Math.round((h - hh) * 60); return String(hh).padStart(2, '0') + ':' + String(mm).padStart(2, '0'); }
function oraDaTesto(t) { const m = /^(\d{1,2}):(\d{2})/.exec(t || ''); return m ? Number(m[1]) + Number(m[2]) / 60 : null; }
// Stessa conversione della cella AD12 dell'Excel: frazione di giorno oppure 18,30 per le 18:30.
function oraDaExcel(u) { const x = num(u); if (x === null) return null; return x < 1 ? x * 24 : Math.floor(x) + (x % 1) * 100 / 60; }

// ---------- stato ----------
function statoVuoto() {
  return { versione: 2, alimenti: [], obiettivi: { ...OBIETTIVI_PREDEFINITI }, giorni: {}, consigli: {}, ultimoBackup: null, soloInCasa: true, nascondiInstalla: false };
}
function carica() {
  try {
    const t = localStorage.getItem(CHIAVE);
    if (t) { const s = JSON.parse(t); const v = statoVuoto(); return { ...v, ...s, obiettivi: { ...v.obiettivi, ...(s.obiettivi || {}) } }; }
  } catch (e) { /* stato illeggibile: si riparte vuoti */ }
  return statoVuoto();
}
let S = carica();
function salva() {
  try { localStorage.setItem(CHIAVE, JSON.stringify(S)); }
  catch (e) { avviso('Memoria piena: salva una copia dal pannello Dati.', 5000); }
}

const UI = { scheda: 'giorno', data: oggiISO(), oggiAvvio: oggiISO(), pastoAgg: 0, cerca: '', cercaAl: '', filtroAl: 'tutti', movAperto: false, esito: '', periodo: 14 };

// ---------- calcoli ----------
// Stessa formula della riga 12 del foglio Excel (colonne AA, AB, AC e V).
function datiMovimento(passi, kmh, peso) {
  passi = num(passi) || 0;
  if (!passi) return null;
  const v = num(kmh) || 7;
  const km = passi * (0.45 + 0.05 * v) / 1000;
  const min = km / v * 60;
  const kcal = (0.11 * v * v - 0.15 * v + 0.85) * 3.5 * (num(peso) || 70) / 200 * min;
  return { passi, v, km, min, bonus: Math.round(kcal - 185) };
}
function bonusMovimento(passi, kmh, peso) { const m = datiMovimento(passi, kmh, peso); return m ? m.bonus : 0; }

function obiettiviDel(iso) {
  const g = S.giorni[iso] || {};
  const o = S.obiettivi;
  return { kcal: o.kcalBase + bonusMovimento(g.passi, g.kmh, o.peso), prot: o.prot, carb: o.carb, zucc: o.zucc, grassi: o.grassi, saturi: o.saturi, fibra: o.fibra, col: o.col, alcol: REGOLE.alcol.verde };
}

function totali(iso) {
  const g = S.giorni[iso];
  const tot = valoriVuoti();
  const pasti = PASTI.map(valoriVuoti);
  if (g) for (const v of g.voci) for (const k of CHIAVI) {
    const q = (v.v[k] || 0) * v.g / 100;
    tot[k] += q; pasti[v.pasto][k] += q;
  }
  return { tot, pasti };
}

// c = colore, s = situazione con il nome usato nel foglio Consigli, t = indicazione.
function stato(k, m, o) {
  const r = REGOLE[k], x = VAL[k], d = m - o, u = x.u;
  const f = n => fmtN(arr(Math.abs(n), x.dec), x.dec);
  switch (r.tipo) {
    case 'fascia':
      if (m < o * (1 - r.tol)) return { c: 'giallo', s: 'manca', t: `Mancano ${f(d)} ${u}` };
      if (m <= o * (1 + r.tol)) return { c: 'verde', s: 'in linea', t: d <= 0 ? `In linea: restano ${f(d)} ${u}` : `In linea: sopra di ${f(d)} ${u}` };
      return { c: 'rosso', s: 'superato', t: `Superato di ${f(d)} ${u}` };
    case 'min':
      return m >= o ? { c: 'verde', s: 'raggiunto', t: `Raggiunto (+${f(d)} ${u})` } : { c: 'giallo', s: 'manca', t: `Mancano ${f(d)} ${u}` };
    case 'max':
      if (m > o) return { c: 'rosso', s: 'superato', t: `Superato di ${f(d)} ${u}` };
      if (m >= o * 0.8) return { c: 'giallo', s: 'vicino', t: `Attenzione: restano solo ${f(d)} ${u}` };
      return { c: 'verde', s: 'margine', t: `Margine di ${f(d)} ${u}` };
    case 'alcol':
      if (m <= r.verde) return { c: 'verde', s: '', t: `Entro i ${r.verde} g` };
      if (m <= r.rosso) return { c: 'giallo', s: '', t: `Oltre i ${r.verde} g` };
      return { c: 'rosso', s: '', t: `Oltre i ${r.rosso} g` };
  }
}

// Grammi dell'alimento prima di superare il primo fra calorie, saturi, zuccheri e colesterolo (colonna O dell'Excel).
function ancora(a, iso) {
  const t = totali(iso).tot, o = obiettiviDel(iso);
  let m = 999;
  for (const k of ['kcal', 'saturi', 'zucc', 'col']) { const v = a.v[k]; if (v > 0) m = Math.min(m, (o[k] - t[k]) / v * 100); }
  return Math.max(0, Math.round(m));
}

// Trigliceridi: cinque voci da 0, 1 o 2 punti (colonne R-W del foglio Excel).
const NOMI_TRIG = ['l\'alcol', 'gli zuccheri', 'le calorie', 'i carboidrati della cena', 'la fibra'];
function trigliceridi(iso, ctx) {
  const { tot, pasti } = ctx || totali(iso);
  const ob = obiettiviDel(iso);
  const h = S.giorni[iso] ? num(S.giorni[iso].oraCena) : null;
  const cena = h === null ? [60, 90] : h <= 19 ? [80, 120] : h <= 20.5 ? [60, 90] : [50, 75];
  const sospesa = tot.kcal < ob.kcal * 0.8;
  const voci = [
    { nome: 'Alcol (g)', breve: 'alcol', val: tot.alcol, t: 10, u: 20 },
    { nome: 'Zuccheri (g)', breve: 'zuccheri', val: tot.zucc, t: 60, u: 80 },
    { nome: "Calorie oltre l'obiettivo", breve: 'calorie', val: Math.max(0, tot.kcal - ob.kcal), t: Math.round(ob.kcal * 0.1), u: Math.round(ob.kcal * 0.2) },
    { nome: 'Carboidrati a cena (g)', breve: 'carboidrati a cena', val: pasti[3].carb, t: cena[0], u: cena[1] },
    { nome: 'Fibra (g, almeno)', breve: 'fibra', val: tot.fibra, t: 30, u: 20, minimo: true },
  ];
  for (const v of voci) {
    if (v.minimo) v.punti = sospesa ? 0 : v.val >= v.t ? 0 : v.val >= v.u ? 1 : 2;
    else v.punti = v.val <= v.t ? 0 : v.val <= v.u ? 1 : 2;
    if (v.minimo && sospesa) v.testo = "Si conta a fine giornata, da quando hai mangiato l'80% delle calorie.";
    else {
      const c = S.consigli['Trigliceridi: ' + v.nome + '|' + v.punti];
      v.testo = c ? c.testo.split('[n]').join(fmtN(Math.round(v.val))).split('[r]').join(fmtN(Math.round(Math.abs(v.val - v.t)))).split('[t]').join(fmtN(v.t)) : '';
    }
  }
  const punti = voci.reduce((s, v) => s + v.punti, 0);
  const livello = punti <= 2 ? 'basso' : punti <= 4 ? 'medio' : 'alto';
  const dettaglio = voci.filter(v => v.punti > 0).map(v => v.breve + ' ' + v.punti).join(', ');
  const indicazione = `Carico ${livello}: ${punti} ${punti === 1 ? 'punto' : 'punti'}${punti > 0 ? ` (${dettaglio})` : ''}`;
  let consiglio;
  if (punti === 0) consiglio = (S.consigli['Trigliceridi|basso'] || {}).testo || '';
  else { const i = voci.findIndex(v => v.punti === Math.max(...voci.map(x => x.punti))); consiglio = `Da correggere per prima: ${NOMI_TRIG[i]}. ${voci[i].testo}`; }
  return { voci, punti, livello, colore: livello === 'basso' ? 'verde' : livello === 'medio' ? 'giallo' : 'rosso', indicazione, consiglio, cena };
}

// Controllo degli abbinamenti per pasto (cella R1 del foglio Excel).
function gruppiVoce(v) { return (alimentoPerVoce(v).gruppi || []).map(norm); }
function abbinamenti(iso) {
  const g = S.giorni[iso];
  const per = PASTI.map(() => new Set());
  if (g) for (const v of g.voci) if (v.g > 0) gruppiVoce(v).forEach(x => per[v.pasto].add(x));
  const dove = f => PASTI.map((p, i) => f(per[i]) ? p.toLowerCase() : null).filter(Boolean);
  const pr = [];
  const oss = dove(s => s.has('ossalati') && !s.has('calcio'));
  const fer = dove(s => s.has('ferro vegetale') && !s.has('vitamina c'));
  const caf = dove(s => s.has('ferro vegetale') && s.has('caffe'));
  if (oss.length) pr.push({ pasti: oss, testo: `Ossalati (spinaci, bietole, arachidi, mandorle, cioccolato) senza calcio a ${oss.join(', ')}: nello stesso pasto 10-15 g di parmigiano o uno yogurt.` });
  if (fer.length) pr.push({ pasti: fer, testo: `Legumi o verdure a foglia senza vitamina C a ${fer.join(', ')}: un kiwi, un'arancia o del limone.` });
  if (caf.length) pr.push({ pasti: caf, testo: `Caffè o tè insieme a legumi o verdure a foglia a ${caf.join(', ')}: meglio un'ora prima o dopo.` });
  return pr;
}

// Il pasto a cui si riferisce il consiglio (cella Y3 dell'Excel): con la cena già segnata e la merenda vuota, il consiglio va alla merenda.
function prossimoPasto(pasti) {
  const k = pasti.map(p => p.kcal);
  if (k[3] > 0) return k[2] === 0 && k[1] > 0 ? 'A merenda' : 'Domani';
  if (k[2] > 0) return 'A cena';
  if (k[1] > 0) return 'A merenda o a cena';
  if (k[0] > 0) return 'A pranzo';
  return 'Oggi';
}

// Consiglio per un valore (colonna M del foglio Excel), con i tre alimenti adatti segnati in casa.
function consiglioValore(k, iso, ctx) {
  const x = VAL[k];
  if (!x.excel) return '';
  const { tot, pasti } = ctx;
  const ob = obiettiviDel(iso);
  const st = stato(k, tot[k], ob[k]);
  const reg = S.consigli[x.excel + '|' + st.s];
  if (!reg) return '';
  const diff = tot[k] - ob[k], dec = k === 'saturi' ? 1 : 0;
  let t = (st.s === 'manca' ? prossimoPasto(pasti) + ': ' : '') +
    reg.testo.split('[n]').join(fmtN(arr(Math.abs(diff), dec), dec)).split('[r]').join(fmtN(Math.max(0, arr(ob[k] - diff, dec)), dec));
  const nessunoInCasa = !S.alimenti.some(a => a.inCasa);
  const scelti = reg.alimenti.filter(n => nessunoInCasa || S.alimenti.some(a => a.inCasa && norm(a.nome) === norm(n))).slice(0, 3);
  const pezzi = scelti.map(n => {
    const a = S.alimenti.find(z => norm(z.nome) === norm(n));
    if (!a || !(a.v[k] > 0)) return '';
    const g0 = Math.abs(diff) / a.v[k] * 100;
    const g = g0 < 20 ? Math.round(g0) : g0 < 100 ? Math.round(g0 / 5) * 5 : Math.round(g0 / 10) * 10;
    if (g < 1) return '';
    return `${n} ${g} g` + (k === 'kcal' ? '' : ` (${Math.round(g * a.v.kcal / 100)} kcal)`) + (a.abbinamento ? ', ' + a.abbinamento : '');
  });
  let lista = '';
  pezzi.forEach(p => { if (p) lista += (lista ? '; oppure ' : ' ') + p; });
  t += lista + (lista ? '.' : '');
  if (!scelti.length && reg.alimenti.length) t += ' Nessuno degli alimenti adatti è segnato in casa.';
  return t;
}

function mediaColesterolo(iso) {
  const val = [];
  for (let i = 0; i < 7; i++) { const d = spostaGiorno(iso, -i); if (S.giorni[d] && S.giorni[d].voci.length) val.push(totali(d).tot.col); }
  return val.length ? { media: val.reduce((s, x) => s + x, 0) / val.length, giorni: val.length } : null;
}

function giornoCrea(iso) { if (!S.giorni[iso]) S.giorni[iso] = { voci: [], passi: null, kmh: null, oraCena: null }; return S.giorni[iso]; }
function alimentoDa(id) { return S.alimenti.find(a => a.id === id); }
function voceDa(id) { const g = S.giorni[UI.data]; return g ? g.voci.find(v => v.id === id) : null; }
function alimentoPerVoce(v) {
  return S.alimenti.find(a => a.id === v.alimentoId) || S.alimenti.find(a => norm(a.nome) === norm(v.nome)) || { id: null, nome: v.nome, v: v.v, porzione: '', inCasa: false, gruppi: [] };
}
function ordineCategorie() { const m = new Map(); S.alimenti.forEach(a => { if (!m.has(a.categoria)) m.set(a.categoria, m.size); }); return m; }
function alimentiOrdinati(lista) { const m = ordineCategorie(); return lista.map((a, i) => [a, i]).sort((x, y) => (m.get(x[0].categoria) - m.get(y[0].categoria)) || (x[1] - y[1])).map(x => x[0]); }
function filtraAlimenti(q, filtro) {
  const parole = norm(q).split(' ').filter(Boolean);
  return alimentiOrdinati(S.alimenti.filter(a => (filtro === 'casa' ? a.inCasa : filtro === 'fuori' ? !a.inCasa : true) && parole.every(p => norm(a.nome).includes(p))));
}
function recenti(iso) {
  const visti = new Map();
  for (let i = 0; i <= 14; i++) {
    const g = S.giorni[spostaGiorno(iso, -i)];
    if (!g) continue;
    for (const v of g.voci) { const a = alimentoPerVoce(v); if (a.id && !visti.has(a.id)) visti.set(a.id, a); }
    if (visti.size >= 10) break;
  }
  return [...visti.values()].slice(0, 10);
}
function pastoDellOra() { const h = new Date().getHours(); return h < 11 ? 0 : h < 15 ? 1 : h < 18 ? 2 : 3; }
function giorniConDati() { return Object.keys(S.giorni).filter(d => S.giorni[d].voci.length).sort(); }
function haConsigli() { return S.consigli && Object.keys(S.consigli).length > 0; }
function suIOS() { return /iphone|ipad|ipod/i.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1); }
function installata() { return navigator.standalone === true || matchMedia('(display-mode: standalone)').matches; }

// ---------- viste ----------
function mostra() {
  const viste = { giorno: vistaGiorno, alimenti: vistaAlimenti, storico: vistaStorico, dati: vistaDati };
  $('#vista').innerHTML = viste[UI.scheda]();
  document.querySelectorAll('#nav button').forEach(b => b.classList.toggle('attivo', b.dataset.scheda === UI.scheda));
  if (UI.scheda === 'alimenti') listaAlimenti();
}

function vistaGiorno() {
  if (!S.alimenti.length) return benvenuto();
  const iso = UI.data;
  const ctx = totali(iso);
  const ob = obiettiviDel(iso);
  const tg = trigliceridi(iso, ctx);
  const abb = abbinamenti(iso);
  return barraData(iso) + avvisiGiorno() + riepilogo(iso, ctx.tot, ob, tg) + cartaConsigli(iso, ctx, tg, abb) + movimento(iso, tg) +
    PASTI.map((p, i) => cartaPasto(iso, i, ctx.pasti[i], abb)).join('') +
    `<button class="fab" data-azione="aggiungi" data-pasto="${pastoDellOra()}" aria-label="Aggiungi un alimento">+</button>`;
}

function benvenuto() {
  return `<section class="carta benvenuto"><h1>Bilancio del giorno</h1>
    <p>Per iniziare carica il file Excel del Bilancio: l'app ne prende gli alimenti con i valori per 100 g, la colonna In casa, gli obiettivi, i consigli e i giorni già compilati.</p>
    <button class="primario largo" data-azione="importa-excel">Carica il file Excel</button>
    <p class="nota">In alternativa puoi ripristinare una copia di sicurezza salvata da questa app.</p>
    <button class="secondario largo" data-azione="ripristina">Ripristina una copia</button>
    ${istruzioniInstalla(true)}</section>`;
}

function istruzioniInstalla(sempre) {
  if (installata() || (!sempre && S.nascondiInstalla)) return '';
  const testo = suIOS()
    ? 'Per installarla: in Safari tocca il tasto Condividi, poi «Aggiungi alla schermata Home». Da installata conserva i dati senza scadenza e si apre anche senza connessione.'
    : 'Per installarla: nel menu del browser scegli «Installa app» o «Aggiungi a schermata Home». Da installata si apre anche senza connessione.';
  return `<div class="avviso-carta"><p>${testo}</p>${sempre ? '' : '<button class="testo" data-azione="nascondi-installa">Non mostrare più</button>'}</div>`;
}

function avvisiGiorno() {
  let h = istruzioniInstalla(false);
  const n = giorniConDati().length;
  if (n) {
    const g = S.ultimoBackup ? giorniFra(S.ultimoBackup.slice(0, 10), oggiISO()) : null;
    if (g === null || g >= 7) h += `<div class="avviso-carta"><p>Ultima copia di sicurezza: ${g === null ? 'mai' : g + ' giorni fa'}. I dati sono solo in questo telefono.</p><button class="primario piccolo" data-azione="backup">Salva una copia</button></div>`;
  }
  if (!haConsigli()) h += '<div class="avviso-carta"><p>Per avere consigli e controllo degli abbinamenti carica di nuovo il file Excel dal pannello Dati, con la voce «Consigli e abbinamenti».</p><button class="primario piccolo" data-azione="importa-excel">Carica il file Excel</button></div>';
  return h;
}

function barraData(iso) {
  return `<div class="barra-data">
    <button class="icona" data-azione="giorno-prec" aria-label="Giorno precedente">‹</button>
    <label class="data-centrale"><span>${esc(dataLunga(iso))}</span><input type="date" value="${iso}" data-cambia="data" aria-label="Scegli il giorno"></label>
    <button class="icona" data-azione="giorno-succ" aria-label="Giorno successivo">›</button>
  </div>${iso !== oggiISO() ? '<button class="link-oggi" data-azione="vai-oggi">Torna a oggi</button>' : ''}`;
}

function rigaValore(nome, numTxt, perc, colore, indicazione, extra) {
  return `<div class="riga-val ${colore}">
    <div class="rv-testa"><span class="rv-nome">${nome}</span><span class="rv-num">${numTxt}</span></div>
    <div class="barra"><i style="width:${Math.max(0, Math.min(100, perc)).toFixed(1)}%"></i></div>
    <div class="rv-ind">${esc(indicazione)}</div>${extra || ''}</div>`;
}

function riepilogo(iso, tot, ob, tg) {
  const righe = VALORI.filter(x => x.k !== 'alcol' || tot.alcol > 0).map(x => {
    const m = tot[x.k], o = ob[x.k], s = stato(x.k, m, o);
    const scala = x.k === 'alcol' ? REGOLE.alcol.rosso : o;
    const obTxt = x.k === 'alcol' ? `fino a ${REGOLE.alcol.verde}` : fmt(o, x.dec);
    let extra = '';
    if (x.k === 'col') {
      const mc = mediaColesterolo(iso);
      if (mc && mc.giorni > 1) { const sm = stato('col', mc.media, o); extra = `<div class="rv-extra ${sm.c}">Media degli ultimi ${mc.giorni} giorni: ${fmt(mc.media)} mg, ${sm.c === 'verde' ? 'entro il limite' : sm.c === 'giallo' ? 'vicina al limite' : 'oltre il limite'}</div>`; }
    }
    return rigaValore(x.nome, `<b>${fmt(m, x.dec)}</b> / ${obTxt} ${x.u}`, scala ? m / scala * 100 : 0, s.c, s.t, extra);
  }).join('');
  const trig = rigaValore('Trigliceridi', `<b>${tg.punti}</b> / 10 punti`, tg.punti * 10, tg.colore, tg.indicazione);
  return `<section class="carta riepilogo">${righe}${trig}</section>`;
}

function cartaConsigli(iso, ctx, tg, abb) {
  if (!haConsigli()) return '';
  const ob = obiettiviDel(iso);
  const voci = [];
  for (const p of abb) voci.push(`<li class="giallo"><b>Abbinamenti</b>: ${esc(p.testo)}</li>`);
  if (tg.punti > 0) voci.push(`<li class="${tg.colore}"><b>Trigliceridi</b>: ${esc(tg.consiglio)}</li>`);
  const verdi = [];
  for (const x of VALORI) {
    if (!x.excel) continue;
    const s = stato(x.k, ctx.tot[x.k], ob[x.k]);
    const t = consiglioValore(x.k, iso, ctx);
    if (!t) continue;
    const li = `<li class="${s.c}"><b>${x.nome}</b>: ${esc(t)}</li>`;
    if (s.c === 'verde') verdi.push(li); else voci.push(li);
  }
  if (!abb.length) verdi.unshift('<li class="verde"><b>Abbinamenti</b>: nessuno da correggere.</li>');
  if (tg.punti === 0 && tg.consiglio) verdi.push(`<li class="verde"><b>Trigliceridi</b>: ${esc(tg.consiglio)}</li>`);
  return `<section class="carta consigli"><h2>Consigli</h2>
    ${voci.length ? `<ul>${voci.join('')}</ul>` : '<p class="vuoto">Tutto in regola.</p>'}
    ${verdi.length ? `<details ${UI.verdiAperti ? 'open' : ''} data-dettagli="verdi"><summary>Valori in regola (${verdi.length})</summary><ul>${verdi.join('')}</ul></details>` : ''}</section>`;
}

function movimento(iso, tg) {
  const g = S.giorni[iso] || {};
  const o = S.obiettivi;
  const m = datiMovimento(g.passi, g.kmh, o.peso);
  const testo = m
    ? `${fmt(m.passi)} passi a ${fmt(m.v, 1)} km/h = ${fmt(m.km, 1)} km in ${fmt(m.min)} min: ${m.bonus >= 0 ? '+' : ''}${fmt(m.bonus)} kcal all'obiettivo`
    : `Tapis roulant non segnato: obiettivo base di ${fmt(o.kcalBase)} kcal`;
  const h = num(g.oraCena);
  const testoCena = h !== null
    ? `Cena alle ${oraTesto(h)}: carboidrati a cena verdi fino a ${tg.cena[0]} g, rossi oltre ${tg.cena[1]} g`
    : `Ora di cena non segnata: carboidrati a cena verdi fino a ${tg.cena[0]} g`;
  const ieri = S.giorni[spostaGiorno(iso, -1)];
  const comeIeri = !m && ieri && num(ieri.passi)
    ? `<button class="secondario piccolo" data-azione="mov-ieri">Come ieri: ${fmt(ieri.passi)} passi a ${fmt(num(ieri.kmh) || 7, 1)} km/h</button>` : '';
  return `<details class="carta movimento" ${UI.movAperto ? 'open' : ''} data-dettagli="mov">
    <summary><span class="mv-tit">Tapis roulant e ora di cena</span><span class="mv-txt">${esc(testo)}</span><span class="mv-txt">${esc(testoCena)}</span></summary>
    <div class="campi3">
      <label>Passi<input inputmode="numeric" data-cambia="passi" value="${g.passi ?? ''}" placeholder="10000"></label>
      <label>km/h<input inputmode="decimal" data-cambia="kmh" value="${g.kmh ?? ''}" placeholder="7"></label>
      <label>Ora di cena<input type="time" data-cambia="oraCena" value="${h !== null ? oraTesto(h) : ''}"></label>
    </div>${comeIeri}
    ${m ? '<button class="testo" data-azione="mov-togli">Svuota: tapis roulant saltato</button>' : ''}
    ${h !== null ? '<button class="testo" data-azione="cena-togli">Togli l\'ora di cena</button>' : ''}</details>`;
}

function cartaPasto(iso, i, t, abb) {
  const g = S.giorni[iso];
  const voci = g ? g.voci.filter(v => v.pasto === i) : [];
  const righe = voci.map(v => `<button class="voce" data-azione="modifica-voce" data-id="${v.id}">
      <span class="voce-nome">${esc(v.nome)}</span><span class="voce-g">${fmt(v.g, 1)} g</span><span class="voce-k">${fmt(v.v.kcal * v.g / 100)} kcal</span></button>`).join('');
  const sintesi = voci.length ? `${fmt(t.kcal)} kcal · ${fmt(t.prot)} g prot. · ${fmt(t.carb)} g carb.` : '';
  const nomeP = PASTI[i].toLowerCase();
  const avvisi = abb.filter(p => p.pasti.includes(nomeP)).map(p => `<p class="avviso-pasto">${esc(p.testo.split(' a ' + p.pasti.join(', ') + ':').join(':'))}</p>`).join('');
  return `<section class="carta pasto">
    <div class="pasto-testa"><h2>${PASTI[i]}</h2><span class="pasto-sintesi">${sintesi}</span></div>
    ${avvisi}${righe || '<p class="vuoto">Nessun alimento</p>'}
    <button class="aggiungi-pasto" data-azione="aggiungi" data-pasto="${i}">+ Aggiungi a ${nomeP}</button></section>`;
}

function vistaAlimenti() {
  const n = S.alimenti.length, c = S.alimenti.filter(a => a.inCasa).length;
  const filtri = [['tutti', 'Tutti'], ['casa', 'In casa'], ['fuori', 'Da comprare']];
  return `<div class="testa-vista"><h1>Alimenti</h1><button class="primario piccolo" data-azione="nuovo-alimento">+ Nuovo</button></div>
    <input type="search" class="cerca-grande" placeholder="Cerca un alimento" data-digita="cerca-al" value="${esc(UI.cercaAl)}" autocomplete="off">
    <div class="segmenti">${filtri.map(([k, t]) => `<button data-azione="filtro-al" data-f="${k}" class="${UI.filtroAl === k ? 'attivo' : ''}">${t}</button>`).join('')}</div>
    <p class="nota" id="nota-casa">${c} alimenti in casa su ${n}. Il cerchio a sinistra segna quelli presenti; tocca il nome per modificare i valori.</p>
    <div id="lista-al" class="lista"></div>`;
}

function listaAlimenti() {
  const el = $('#lista-al');
  if (!el) return;
  const lista = filtraAlimenti(UI.cercaAl, UI.filtroAl);
  let h = '', cat = null;
  for (const a of lista) {
    if (a.categoria !== cat) { cat = a.categoria; h += `<h3>${esc(cat)}</h3>`; }
    h += `<div class="riga-al">
      <button class="casa ${a.inCasa ? 'si' : ''}" data-azione="casa" data-id="${a.id}" aria-pressed="${a.inCasa}" aria-label="In casa"></button>
      <button class="al-testo" data-azione="modifica-alimento" data-id="${a.id}"><span class="al-nome">${esc(a.nome)}</span>
      <span class="al-info">${fmt(a.v.kcal)} kcal · ${fmt(a.v.prot, 1)} prot. · ${fmt(a.v.carb, 1)} carb. · ${fmt(a.v.grassi, 1)} grassi (${fmt(a.v.saturi, 1)} saturi) · ${fmt(a.v.fibra, 1)} fibra</span></button></div>`;
  }
  el.innerHTML = h || '<p class="vuoto">Nessun alimento corrisponde alla ricerca.</p>';
}

// ---------- storico e grafici ----------
function grafico(id, titolo, u, dec, punti) {
  const W = 340, H = 150, ml = 2, mr = 2, mt = 16, mb = 18, pw = W - ml - mr, ph = H - mt - mb;
  const valori = punti.filter(Boolean);
  const max = Math.max(1, ...valori.map(p => Math.max(p.v, p.rif ?? 0))) * 1.1;
  const n = punti.length, band = pw / n, bw = Math.max(2, Math.min(24, band - 2));
  const y = v => mt + ph - v / max * ph;
  const base = mt + ph;
  let barre = '', segni = '', aree = '';
  const rifUguali = valori.length && valori.every(p => p.rif === valori[0].rif);
  punti.forEach((p, i) => {
    const x0 = ml + i * band;
    if (!p) return;
    const x = x0 + (band - bw) / 2, top = y(p.v), h = base - top, r = Math.min(4, bw / 2, h);
    barre += h > 0.5 ? `<path class="b-${p.c}" d="M${x.toFixed(1)},${base} V${(top + r).toFixed(1)} Q${x.toFixed(1)},${top.toFixed(1)} ${(x + r).toFixed(1)},${top.toFixed(1)} H${(x + bw - r).toFixed(1)} Q${(x + bw).toFixed(1)},${top.toFixed(1)} ${(x + bw).toFixed(1)},${(top + r).toFixed(1)} V${base} Z"/>` : '';
    if (!rifUguali && p.rif != null) segni += `<line class="rif" x1="${x0.toFixed(1)}" x2="${(x0 + band).toFixed(1)}" y1="${y(p.rif).toFixed(1)}" y2="${y(p.rif).toFixed(1)}"/>`;
    aree += `<rect class="hit" x="${x0.toFixed(1)}" y="${mt}" width="${band.toFixed(1)}" height="${ph}" data-azione="punto" data-graf="${id}" data-tip="${esc(p.tip)}"><title>${esc(p.tip)}</title></rect>`;
  });
  let rifTxt = '';
  if (rifUguali && valori[0].rif != null) {
    const yr = y(valori[0].rif).toFixed(1);
    segni = `<line class="rif" x1="${ml}" x2="${W - mr}" y1="${yr}" y2="${yr}"/>`;
    rifTxt = `<text class="ax" x="${W - mr}" y="10" text-anchor="end">trattini: ${esc(valori[0].rifNome)} ${fmt(valori[0].rif, dec)}</text>`;
  } else if (valori.length && valori[valori.length - 1].rifNome) {
    rifTxt = `<text class="ax" x="${W - mr}" y="10" text-anchor="end">trattini: ${esc(valori[valori.length - 1].rifNome)} del giorno</text>`;
  }
  const etichette = [0, Math.floor((n - 1) / 2), n - 1].map((i, j) => `<text class="ax" x="${(ml + i * band + band / 2).toFixed(1)}" y="${H - 4}" text-anchor="${j === 0 ? 'start' : j === 2 ? 'end' : 'middle'}">${punti.giorni ? dataCorta(punti.giorni[i]) : ''}</text>`).join('');
  return `<section class="carta grafico"><h2>${titolo}</h2>
    <svg viewBox="0 0 ${W} ${H}" role="img" aria-label="${esc(titolo)}: una barra per giorno">
      <line class="asse" x1="${ml}" x2="${W - mr}" y1="${base}" y2="${base}"/>${barre}${segni}${rifTxt}${etichette}${aree}</svg>
    <p class="tip" id="tip-${id}">${valori.length ? 'Tocca una barra per il dettaglio.' : 'Nessun giorno registrato nel periodo.'}</p></section>`;
}

function vistaStorico() {
  const date = giorniConDati().reverse();
  if (!date.length) return '<h1>Storico</h1><p class="vuoto">Ancora nessun giorno registrato.</p>';
  const n = UI.periodo;
  const giorni = [];
  for (let i = n - 1; i >= 0; i--) giorni.push(spostaGiorno(oggiISO(), -i));
  const dati = giorni.map(d => {
    const g = S.giorni[d];
    if (!g || !g.voci.length) return null;
    const ctx = totali(d);
    return { d, tot: ctx.tot, ob: obiettiviDel(d), tg: trigliceridi(d, ctx), mc: mediaColesterolo(d) };
  });
  const serie = (k, rifNome) => {
    const p = dati.map(x => {
      if (!x) return null;
      const s = stato(k, x.tot[k], x.ob[k]);
      let tip = `${dataBreve(x.d)}: ${fmt(x.tot[k], VAL[k].dec)} ${VAL[k].u} su ${fmt(x.ob[k], VAL[k].dec)}. ${s.t}`;
      if (k === 'col' && x.mc) tip += `. Media di ${x.mc.giorni} giorni: ${fmt(x.mc.media)} mg`;
      return { v: x.tot[k], c: s.c, rif: x.ob[k], rifNome, tip };
    });
    p.giorni = giorni;
    return p;
  };
  const trig = dati.map(x => x && { v: x.tg.punti, c: x.tg.colore, rif: 2, rifNome: 'carico basso fino a', tip: `${dataBreve(x.d)}: ${x.tg.indicazione}` });
  trig.giorni = giorni;
  const periodi = [[14, '14 giorni'], [30, '30 giorni'], [90, '90 giorni']];
  const grafici = grafico('kcal', 'Calorie', 'kcal', 0, serie('kcal', 'obiettivo')) +
    grafico('saturi', 'Grassi saturi', 'g', 1, serie('saturi', 'limite')) +
    grafico('fibra', 'Fibra', 'g', 0, serie('fibra', 'obiettivo')) +
    grafico('col', 'Colesterolo', 'mg', 0, serie('col', 'limite')) +
    grafico('trig', 'Trigliceridi, punti di carico', 'punti', 0, trig);
  const righe = date.map(d => {
    const { tot } = totali(d), ob = obiettiviDel(d);
    const badge = ['kcal', 'prot', 'saturi', 'fibra', 'col'].map(k => `<span class="badge ${stato(k, tot[k], ob[k]).c}">${VAL[k].breve} ${fmt(tot[k], VAL[k].dec)}</span>`).join('');
    const tg = trigliceridi(d);
    return `<button class="giorno-st" data-azione="apri-giorno" data-data="${d}"><span class="st-data">${esc(dataBreve(d))}</span><span class="badges">${badge}<span class="badge ${tg.colore}">Trig. ${tg.punti}</span></span></button>`;
  }).join('');
  return `<h1>Storico</h1>
    <div class="segmenti">${periodi.map(([k, t]) => `<button data-azione="periodo" data-p="${k}" class="${UI.periodo === k ? 'attivo' : ''}">${t}</button>`).join('')}</div>
    <p class="nota">Una barra per giorno, colorata con le regole del riepilogo: verde in regola, giallo da completare o vicino al limite, rosso superato. I trattini sono l'obiettivo o il limite.</p>
    ${grafici}
    <h2 class="titolo-sez">Tutti i giorni</h2><p class="nota">${date.length} giorni registrati; tocca un giorno per aprirlo.</p><div class="lista">${righe}</div>`;
}

function vistaDati() {
  const o = S.obiettivi;
  const campi = [
    ['kcalBase', 'Calorie di base (kcal, senza movimento)'], ['prot', 'Proteine (g, almeno)'], ['carb', 'Carboidrati (g, ±15%)'],
    ['zucc', 'Zuccheri (g, al massimo)'], ['grassi', 'Grassi (g, ±15%)'], ['saturi', 'Grassi saturi (g, al massimo)'],
    ['fibra', 'Fibra (g, almeno)'], ['col', 'Colesterolo (mg, al massimo)'], ['peso', 'Peso (kg, per il calcolo del tapis roulant)'],
  ];
  const ult = S.ultimoBackup ? new Date(S.ultimoBackup).toLocaleString('it-IT', { dateStyle: 'medium', timeStyle: 'short' }) : 'mai';
  return `<h1>Dati</h1>
    <section class="carta"><h2>Esporta</h2>
      <p class="nota">Il file Excel contiene il riepilogo di ogni giorno con trigliceridi e media del colesterolo, lo storico con una riga per alimento mangiato, l'elenco degli alimenti e un foglio per ciascun giorno con i consigli.</p>
      <button class="primario largo" data-azione="esporta-excel">Esporta lo storico in Excel</button>
      <p class="nota">La copia di sicurezza contiene tutto e si ripristina su questo o su un altro telefono. Ultima: ${esc(ult)}.</p>
      <button class="secondario largo" data-azione="backup">Salva una copia di sicurezza</button></section>
    <section class="carta"><h2>Importa</h2>
      <p class="nota">Dal Bilancio Excel puoi scegliere che cosa prendere: alimenti con In casa, obiettivi, giorni che mancano nell'app, consigli e abbinamenti.</p>
      <button class="secondario largo" data-azione="importa-excel">Carica il file Excel del Bilancio</button>
      <button class="secondario largo" data-azione="ripristina">Ripristina una copia di sicurezza</button>
      ${UI.esito ? `<div class="esito">${UI.esito}</div>` : ''}</section>
    <section class="carta"><h2>Obiettivi</h2>
      <div class="campi-ob">${campi.map(([k, t]) => `<label>${t}<input inputmode="decimal" data-ob="${k}" value="${String(o[k]).replace('.', ',')}"></label>`).join('')}</div>
      <button class="primario largo" data-azione="salva-obiettivi">Salva gli obiettivi</button></section>
    <section class="carta"><h2>Informazioni</h2>
      <p class="nota">Versione ${VERSIONE_APP}. ${S.alimenti.length} alimenti, ${giorniConDati().length} giorni registrati, ${Object.keys(S.consigli || {}).length} consigli. I dati sono salvati solo in questo telefono, nella memoria del browser. Codice open source con licenza MIT; file Excel letti e scritti con SheetJS (licenza Apache 2.0).</p>
      ${istruzioniInstalla(true)}
      <button class="pericolo largo" data-azione="cancella-tutto">Cancella tutti i dati</button></section>`;
}

// ---------- pannello Aggiungi ----------
function apriAggiungi(pasto) {
  UI.pastoAgg = pasto; UI.cerca = ''; UI.aggiunti = 0;
  const p = $('#pannello');
  p.innerHTML = `<div class="pan-testa"><h2>Aggiungi</h2><span id="contatore" class="contatore"></span><button class="primario piccolo" data-azione="chiudi-pannello">Fatto</button></div>
    <div class="segmenti" id="seg-agg">${PASTI.map((n, i) => `<button data-azione="pasto-agg" data-pasto="${i}" class="${i === pasto ? 'attivo' : ''}">${n}</button>`).join('')}</div>
    <div class="cerca-riga"><input type="search" placeholder="Cerca un alimento" data-digita="cerca" autocomplete="off">
      <button id="filtro-casa" class="filtro ${S.soloInCasa ? 'attivo' : ''}" data-azione="filtro-casa">Solo in casa</button></div>
    <div id="lista-agg" class="lista"></div>`;
  p.hidden = false; p.scrollTop = 0;
  document.body.classList.add('bloccato');
  listaAggiungi();
}
function chiudiPannello() { const p = $('#pannello'); p.hidden = true; p.innerHTML = ''; document.body.classList.remove('bloccato'); mostra(); }
function segnaSegmenti(sel, i) { document.querySelectorAll(sel + ' button').forEach(b => b.classList.toggle('attivo', Number(b.dataset.pasto) === i)); }

function rigaAlimento(a, iso) {
  const anc = ancora(a, iso);
  return `<button class="alimento" data-azione="scegli" data-id="${a.id}">
    <span class="al-nome">${esc(a.nome)}${a.inCasa ? '' : ' <em class="fuori">non in casa</em>'}</span>
    <span class="al-info">${fmt(a.v.kcal)} kcal per 100 g${a.porzione ? ' · ' + esc(a.porzione.split(';')[0]) : ''}${anc < 999 ? ` · <b class="${anc === 0 ? 'rosso-t' : ''}">ancora fino a ${fmt(anc)} g</b>` : ''}</span></button>`;
}
function listaAggiungi() {
  const el = $('#lista-agg');
  if (!el) return;
  const iso = UI.data, filtro = S.soloInCasa ? 'casa' : 'tutti';
  const lista = filtraAlimenti(UI.cerca, filtro);
  let h = '';
  if (!UI.cerca) {
    const rec = recenti(iso).filter(a => !S.soloInCasa || a.inCasa);
    if (rec.length) h += '<h3>Usati di recente</h3>' + rec.map(a => rigaAlimento(a, iso)).join('');
  }
  let cat = null;
  for (const a of lista) {
    if (a.categoria !== cat) { cat = a.categoria; h += `<h3>${esc(cat)}</h3>`; }
    h += rigaAlimento(a, iso);
  }
  if (!lista.length) {
    h += `<p class="vuoto">${S.soloInCasa ? 'Nessun alimento in casa corrisponde alla ricerca.' : 'Nessun alimento corrisponde alla ricerca.'}</p>`;
    if (S.soloInCasa) h += '<button class="secondario largo" data-azione="filtro-casa">Cerca fra tutti gli alimenti</button>';
  }
  if (UI.cerca) h += `<button class="secondario largo" data-azione="nuovo-alimento" data-nome="${esc(UI.cerca)}">Crea un alimento nuovo: «${esc(UI.cerca)}»</button>`;
  el.innerHTML = h;
  const c = $('#contatore');
  if (c) c.textContent = UI.aggiunti ? `${UI.aggiunti} ${UI.aggiunti === 1 ? 'aggiunto' : 'aggiunti'}` : '';
}

// ---------- scheda della quantità ----------
function apriQuantita(alimento, voce) {
  UI.qAl = alimento; UI.qVoce = voce || null;
  UI.qPasto = voce ? voce.pasto : UI.pastoAgg;
  UI.qValori = voce ? voce.v : alimento.v;
  const f = $('#foglio');
  f.innerHTML = `<div class="foglio-dentro" role="dialog" aria-modal="true">
    <h2>${esc(alimento.nome)}</h2>${alimento.porzione ? `<p class="porzione">${esc(alimento.porzione)}</p>` : ''}
    ${alimento.abbinamento ? `<p class="porzione abb">Abbinamento: ${esc(alimento.abbinamento)}</p>` : ''}
    <div class="segmenti" id="seg-q">${PASTI.map((n, i) => `<button data-azione="q-pasto" data-pasto="${i}" class="${i === UI.qPasto ? 'attivo' : ''}">${n}</button>`).join('')}</div>
    <label class="grammi"><input id="q-g" inputmode="decimal" enterkeyhint="done" data-digita="q-g" value="${voce ? String(voce.g).replace('.', ',') : ''}" placeholder="0" autocomplete="off"><span>grammi</span></label>
    <div id="q-anteprima" class="anteprima"></div>
    <div class="bottoni">${voce ? '<button class="pericolo" data-azione="q-togli">Togli</button>' : ''}
      <button class="secondario" data-azione="q-annulla">Annulla</button>
      <button class="primario" data-azione="q-conferma">${voce ? 'Salva' : 'Aggiungi'}</button></div></div>`;
  f.hidden = false;
  anteprima();
  const inp = $('#q-g');
  inp.focus();
  if (voce) inp.select();
}
function chiudiFoglio() { const f = $('#foglio'); f.hidden = true; f.innerHTML = ''; }
function anteprima() {
  const el = $('#q-anteprima');
  if (!el) return;
  const g = num($('#q-g').value) || 0;
  const v = UI.qValori, iso = UI.data;
  const { tot } = totali(iso), ob = obiettiviDel(iso);
  const gia = UI.qVoce ? UI.qVoce.g : 0;
  const celle = VALORI.filter(x => x.k !== 'alcol' || v.alcol > 0).map(x => {
    const q = (v[x.k] || 0) * g / 100;
    const dopo = tot[x.k] + (v[x.k] || 0) * (g - gia) / 100;
    const s = stato(x.k, dopo, ob[x.k]);
    return `<div class="cella ${g ? s.c : ''}"><span>${x.nome}</span><b>${fmt(q, x.k === 'saturi' ? 1 : x.dec)} ${x.u}</b><small>giorno: ${fmt(dopo, x.dec)}</small></div>`;
  }).join('');
  el.innerHTML = celle;
}
function confermaQuantita() {
  const g = num($('#q-g').value);
  if (!g || g <= 0) { avviso('Scrivi i grammi'); return; }
  const giorno = giornoCrea(UI.data);
  const nomePasto = PASTI[UI.qPasto].toLowerCase();
  if (UI.qVoce) {
    UI.qVoce.g = arr(g, 1); UI.qVoce.pasto = UI.qPasto;
    avviso(`${UI.qVoce.nome}: ${fmt(g, 1)} g a ${nomePasto}`);
  } else {
    const a = UI.qAl;
    const es = giorno.voci.find(v => v.pasto === UI.qPasto && ((a.id && v.alimentoId === a.id) || norm(v.nome) === norm(a.nome)));
    if (es) { es.g = arr(es.g + g, 1); avviso(`${a.nome} a ${nomePasto}: ora ${fmt(es.g, 1)} g`); }
    else { giorno.voci.push({ id: nuovoId(), alimentoId: a.id, nome: a.nome, pasto: UI.qPasto, g: arr(g, 1), v: { ...a.v } }); avviso(`Aggiunto a ${nomePasto}: ${a.nome}, ${fmt(g, 1)} g`); }
    UI.pastoAgg = UI.qPasto; UI.aggiunti = (UI.aggiunti || 0) + 1;
  }
  salva(); chiudiFoglio(); mostra();
  if (!$('#pannello').hidden) { segnaSegmenti('#seg-agg', UI.pastoAgg); listaAggiungi(); }
}
function togliVoce() {
  const g = S.giorni[UI.data];
  if (!g || !UI.qVoce) return;
  g.voci = g.voci.filter(v => v !== UI.qVoce);
  avviso(`Tolto: ${UI.qVoce.nome}`);
  salva(); chiudiFoglio(); mostra();
}

// ---------- scheda dell'alimento ----------
function apriFormAlimento(a, nomeIniziale) {
  UI.formAl = a || null;
  UI.formDaAggiungi = !$('#pannello').hidden && !a;
  const v = a ? a.v : valoriVuoti();
  const cat = a ? a.categoria : 'Alimenti aggiunti';
  const categorie = [...ordineCategorie().keys()];
  const gruppi = a ? (a.gruppi || []).map(norm) : [];
  const campo = (k, t) => `<label>${t}<input inputmode="decimal" data-al="${k}" value="${a ? String(v[k] ?? 0).replace('.', ',') : ''}" placeholder="0"></label>`;
  const p = $('#pannello');
  p.innerHTML = `<div class="pan-testa"><button class="testo" data-azione="annulla-alimento">Annulla</button><h2>${a ? 'Modifica' : 'Nuovo alimento'}</h2><button class="primario piccolo" data-azione="salva-alimento">Salva</button></div>
    <div class="form-al">
      <label>Nome<input data-al="nome" value="${esc(a ? a.nome : nomeIniziale || '')}" autocomplete="off"></label>
      <label>Categoria<input data-al="categoria" list="elenco-categorie" value="${esc(cat)}" autocomplete="off"></label>
      <datalist id="elenco-categorie">${categorie.map(c => `<option value="${esc(c)}">`).join('')}</datalist>
      <p class="nota">Valori per 100 g, dall'etichetta o dalle tabelle.</p>
      <div class="campi2">${campo('kcal', 'Kcal')}${campo('prot', 'Proteine (g)')}${campo('carb', 'Carboidrati (g)')}${campo('zucc', 'di cui zuccheri (g)')}${campo('grassi', 'Grassi (g)')}${campo('saturi', 'di cui saturi (g)')}${campo('fibra', 'Fibra (g)')}${campo('col', 'Colesterolo (mg)')}${campo('alcol', 'Alcol (g; gradi x 0,79)')}</div>
      <label>Porzione tipica e note<textarea data-al="porzione" rows="3">${esc(a ? a.porzione : '')}</textarea></label>
      <label class="spunta"><input type="checkbox" data-al="inCasa" ${!a || a.inCasa ? 'checked' : ''}> In casa</label>
      <p class="nota">Gruppi per il controllo degli abbinamenti: ossalati con calcio, legumi e verdure a foglia (ferro vegetale) con vitamina C, caffè lontano.</p>
      <div class="gruppi">${GRUPPI.map(gr => `<label class="spunta"><input type="checkbox" data-gruppo="${esc(gr)}" ${gruppi.includes(norm(gr)) ? 'checked' : ''}> ${esc(gr)}</label>`).join('')}</div>
      <label>Abbinamento (si aggiunge ai consigli che propongono l'alimento)<input data-al="abbinamento" value="${esc(a ? a.abbinamento || '' : '')}" autocomplete="off"></label>
      ${a ? '<button class="pericolo largo" data-azione="elimina-alimento">Elimina l\'alimento</button><p class="nota">Le voci già segnate nei giorni passati restano con i loro valori.</p>' : ''}
    </div>`;
  p.hidden = false; p.scrollTop = 0;
  document.body.classList.add('bloccato');
}
function salvaAlimento() {
  const leggi = k => $(`[data-al="${k}"]`);
  const nome = leggi('nome').value.trim();
  if (!nome) { avviso('Scrivi il nome'); return; }
  const doppio = S.alimenti.find(x => norm(x.nome) === norm(nome) && x !== UI.formAl);
  if (doppio) { avviso('Esiste già un alimento con questo nome'); return; }
  const v = {};
  for (const k of CHIAVI) v[k] = num(leggi(k).value) || 0;
  const gruppi = [...document.querySelectorAll('[data-gruppo]')].filter(x => x.checked).map(x => x.dataset.gruppo);
  const dati = { nome, categoria: leggi('categoria').value.trim() || 'Alimenti aggiunti', v, porzione: leggi('porzione').value.trim(), inCasa: leggi('inCasa').checked, gruppi, abbinamento: leggi('abbinamento').value.trim() };
  let a = UI.formAl;
  if (a) {
    Object.assign(a, dati);
    // Le voci di oggi e del giorno aperto prendono i valori nuovi; i giorni passati restano com'erano.
    for (const iso of new Set([UI.data, oggiISO()])) {
      const g = S.giorni[iso];
      if (g) g.voci.filter(x => x.alimentoId === a.id).forEach(x => { x.v = { ...v }; x.nome = nome; });
    }
  } else {
    a = { id: nuovoId(), ...dati, origine: 'app' };
    S.alimenti.push(a);
  }
  salva();
  avviso(`Salvato: ${nome}`);
  if (UI.formDaAggiungi) { apriAggiungi(UI.pastoAgg); apriQuantita(a); }
  else chiudiPannello();
}
function eliminaAlimento() {
  const a = UI.formAl;
  if (!a || !confirm(`Eliminare «${a.nome}»? Le voci dei giorni passati restano.`)) return;
  S.alimenti = S.alimenti.filter(x => x !== a);
  salva(); chiudiPannello(); avviso(`Eliminato: ${a.nome}`);
}

// ---------- Excel ----------
let promessaXLSX = null;
function xlsx() {
  if (window.XLSX) return Promise.resolve(window.XLSX);
  if (!promessaXLSX) promessaXLSX = new Promise((ok, ko) => {
    const s = document.createElement('script');
    s.src = 'lib/xlsx.full.min.js';
    s.onload = () => ok(window.XLSX);
    s.onerror = () => { promessaXLSX = null; ko(new Error('Libreria per i file Excel non caricata')); };
    document.head.appendChild(s);
  });
  return promessaXLSX;
}

const COLONNE_EXCEL = {
  colazione: 'colazione', pranzo: 'pranzo', merenda: 'merenda', cena: 'cena',
  kcal: 'kcal / 100', prot: 'proteine / 100', carb: 'carboidrati / 100', zucc: 'zuccheri / 100', grassi: 'grassi / 100',
  saturi: 'saturi / 100', fibra: 'fibra / 100', col: 'colesterolo mg / 100', alcol: 'alcol g / 100',
  porzione: 'porzione tipica', inCasa: 'in casa',
};
const RIGHE_OBIETTIVI = { 'calorie (kcal)': 'kcal', 'proteine (g)': 'prot', 'carboidrati (g)': 'carb', 'zuccheri (g)': 'zucc', 'grassi (g)': 'grassi', 'grassi saturi (g)': 'saturi', 'fibra (g)': 'fibra', 'colesterolo (mg)': 'col' };

function pulisciCategoria(n) {
  if (norm(n).startsWith('alimenti aggiunti')) return 'Alimenti aggiunti';
  const s = String(n).trim().toLowerCase();
  return s.charAt(0).toUpperCase() + s.slice(1);
}

// Legge un foglio con la struttura del Bilancio: riga "Alimento" come intestazione, valori per 100 g, grammi per pasto.
function analizzaFoglio(X, ws) {
  const righe = X.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: true });
  const h = righe.findIndex(r => r && norm(r[0]) === 'alimento');
  if (h < 0) return null;
  const testa = righe[h].map(x => norm(x));
  const col = {};
  for (const [k, et] of Object.entries(COLONNE_EXCEL)) col[k] = testa.findIndex(x => x.startsWith(et));
  if (col.kcal < 0) return null;
  const alimenti = [];
  let cat = 'Senza categoria';
  for (let i = h + 1; i < righe.length; i++) {
    const r = righe[i] || [];
    if (r[0] === null || r[0] === undefined || String(r[0]).trim() === '') continue;
    const nome = String(r[0]).trim();
    if (norm(nome).startsWith('come si usa')) break;
    const kcal = num(r[col.kcal]);
    if (kcal === null) { if (/^[A-ZÀ-Ü']{3,}/.test(nome)) cat = pulisciCategoria(nome); continue; }
    const v = {};
    for (const k of CHIAVI) v[k] = col[k] >= 0 ? (num(r[col[k]]) || 0) : 0;
    const grammi = ['colazione', 'pranzo', 'merenda', 'cena'].map(p => col[p] >= 0 ? (num(r[col[p]]) || 0) : 0);
    const porz = col.porzione >= 0 && r[col.porzione] != null ? String(r[col.porzione]) : '';
    alimenti.push({ nome, categoria: cat, v, porzione: porz, inCasa: col.inCasa >= 0 && num(r[col.inCasa]) === 1, grammi });
  }
  const ob = {};
  const ir = righe.findIndex(r => r && norm(r[0]) === 'riepilogo del giorno');
  if (ir >= 0) {
    const co = righe[ir].findIndex(x => norm(x) === 'obiettivo');
    if (co >= 0) for (let i = ir + 1; i < h; i++) {
      const r = righe[i] || [];
      const k = RIGHE_OBIETTIVI[norm(r[0])];
      if (k) { const x = num(r[co]); if (x !== null) ob[k] = x; }
    }
  }
  let passi = null, kmh = null, peso = null, oraCena = null;
  for (let i = 0; i < h; i++) {
    const r = righe[i] || [];
    const j = r.findIndex(x => typeof x === 'string' && norm(x).startsWith('tapis roulant'));
    if (j >= 0) {
      passi = num(r[j + 1]); kmh = num(r[j + 2]); oraCena = oraDaExcel(r[j + 3]);
      const p = num(r[j + 7]); if (p && p > 30 && p < 250) peso = p;
      break;
    }
  }
  return { alimenti, ob, passi, kmh, peso, oraCena };
}

// Foglio Consigli: testi e alimenti per nutriente e situazione (colonne B-N), gruppi e testi degli abbinamenti (P-R).
function analizzaConsigli(X, ws) {
  const righe = X.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: true });
  const h = righe.findIndex(r => r && r.some(x => norm(x) === 'nutriente'));
  if (h < 0) return null;
  const t = righe[h].map(x => norm(x));
  const cN = t.indexOf('nutriente'), cS = t.indexOf('situazione'), cT = t.indexOf('consiglio');
  const cA = t.map((x, i) => x.startsWith('alimento ') ? i : -1).filter(i => i >= 0);
  const cP = t.findIndex(x => x.startsWith('abbinamenti')), cQ = t.indexOf('gruppo'), cR = t.findIndex(x => x.startsWith('testo aggiunto'));
  const consigli = {}, abb = [];
  for (let i = h + 1; i < righe.length; i++) {
    const r = righe[i] || [];
    const nut = r[cN], sit = r[cS], testo = r[cT];
    if (nut !== null && nut !== undefined && String(nut).trim() && sit !== null && sit !== undefined && testo) {
      const k = String(nut).trim() + '|' + String(sit).trim();
      if (!consigli[k]) consigli[k] = { testo: String(testo), alimenti: cA.map(c => r[c]).filter(x => x !== null && String(x).trim()).map(x => String(x).trim()) };
    }
    if (cP >= 0 && r[cP]) abb.push({ nome: String(r[cP]).trim(), gruppo: cQ >= 0 && r[cQ] ? String(r[cQ]).trim() : '', testo: cR >= 0 && r[cR] ? String(r[cR]).trim() : '' });
  }
  return { consigli, abb };
}

async function leggiExcel(file) {
  const X = await xlsx();
  const wb = X.read(await file.arrayBuffer(), { type: 'array' });
  const datati = wb.SheetNames.filter(n => isoDaFoglio(n)).sort((a, b) => isoDaFoglio(b).localeCompare(isoDaFoglio(a)));
  const nomeBase = wb.SheetNames.includes('Oggi') ? 'Oggi' : datati[0];
  const base = nomeBase ? analizzaFoglio(X, wb.Sheets[nomeBase]) : null;
  if (!base || !base.alimenti.length) throw new Error('Il file non ha la struttura del Bilancio del giorno: manca la riga di intestazione «Alimento».');
  const consigli = wb.Sheets.Consigli ? analizzaConsigli(X, wb.Sheets.Consigli) : null;
  const mancanti = datati.filter(n => { const g = S.giorni[isoDaFoglio(n)]; return !(g && g.voci.length); });
  return { X, wb, datati, base, consigli, mancanti };
}

function applicaImport(L, opz) {
  const { X, wb, base, consigli } = L;
  const esito = [];
  if (opz.alimenti) {
    const perNome = new Map(S.alimenti.map(a => [norm(a.nome), a]));
    const nuovi = [];
    let aggiunti = 0, aggiornati = 0;
    for (const e of base.alimenti) {
      const k = norm(e.nome), a = perNome.get(k);
      const dati = { nome: e.nome, categoria: e.categoria, v: e.v, porzione: e.porzione, inCasa: e.inCasa, origine: 'excel' };
      if (a) { Object.assign(a, dati); perNome.delete(k); nuovi.push(a); aggiornati++; }
      else { nuovi.push({ id: nuovoId(), ...dati, gruppi: [], abbinamento: '' }); aggiunti++; }
    }
    const soloApp = S.alimenti.filter(a => perNome.has(norm(a.nome)));
    S.alimenti = nuovi.concat(soloApp);
    esito.push(`${aggiornati} alimenti aggiornati, ${aggiunti} nuovi${soloApp.length ? `, ${soloApp.length} creati nell'app e conservati` : ''}; ${S.alimenti.filter(a => a.inCasa).length} segnati in casa`);
  }
  if (opz.obiettivi) {
    const o = S.obiettivi;
    if (base.peso) o.peso = base.peso;
    for (const k of ['prot', 'carb', 'zucc', 'grassi', 'saturi', 'fibra', 'col']) if (base.ob[k] != null) o[k] = base.ob[k];
    if (base.ob.kcal != null) o.kcalBase = Math.round(base.ob.kcal - bonusMovimento(base.passi, base.kmh, o.peso));
    esito.push('obiettivi aggiornati');
  }
  if (opz.consigli && consigli) {
    S.consigli = consigli.consigli;
    const perNome = new Map(S.alimenti.map(a => [norm(a.nome), a]));
    for (const a of S.alimenti) { a.gruppi = []; a.abbinamento = ''; }
    const visti = new Set();
    for (const r of consigli.abb) {
      const a = perNome.get(norm(r.nome));
      if (!a) continue;
      if (r.gruppo && !a.gruppi.map(norm).includes(norm(r.gruppo))) a.gruppi.push(r.gruppo);
      // Come il CERCA.VERT dell'Excel: vale il testo della prima riga dell'alimento.
      if (!visti.has(a.id)) { a.abbinamento = r.testo; visti.add(a.id); }
    }
    esito.push(`${Object.keys(S.consigli).length} consigli e ${visti.size} alimenti con abbinamenti`);
  }
  if (opz.giorni) {
    const idPerNome = new Map(S.alimenti.map(a => [norm(a.nome), a.id]));
    let nuovi = 0;
    for (const n of L.mancanti) {
      const iso = isoDaFoglio(n);
      const f = analizzaFoglio(X, wb.Sheets[n]);
      if (!f) continue;
      const voci = [];
      for (const e of f.alimenti) e.grammi.forEach((g, p) => {
        if (g > 0) voci.push({ id: nuovoId(), alimentoId: idPerNome.get(norm(e.nome)) || null, nome: e.nome, pasto: p, g, v: { ...e.v } });
      });
      if (!voci.length && !num(f.passi)) continue;
      S.giorni[iso] = { voci, passi: f.passi, kmh: f.kmh, oraCena: f.oraCena };
      nuovi++;
    }
    esito.push(`${nuovi} giorni importati`);
  }
  // Ore di cena dei giorni già presenti nell'app ma ancora senza: vengono dal file.
  for (const n of L.datati) {
    const g = S.giorni[isoDaFoglio(n)];
    if (g && g.oraCena === undefined) { const f = analizzaFoglio(X, wb.Sheets[n]); g.oraCena = f ? f.oraCena : null; }
  }
  salva();
  if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => {});
  return 'Importazione completata: ' + (esito.join('; ') || 'nessuna voce scelta') + '.';
}

function apriOpzioniImport(L) {
  UI.import = L;
  const primo = !S.alimenti.length;
  const voci = [
    ['alimenti', primo, 'Alimenti, valori e In casa', "Sostituisce valori e spunte In casa con quelli del file; gli alimenti creati nell'app restano.", true],
    ['obiettivi', primo, 'Obiettivi del giorno e peso', '', true],
    ['giorni', primo, `Giorni del file che mancano nell'app (${L.mancanti.length})`, "I giorni già presenti nell'app restano com'erano.", L.mancanti.length > 0],
    ['consigli', true, 'Consigli e abbinamenti', 'Testi e alimenti del foglio Consigli, gruppi per il controllo degli abbinamenti.', !!L.consigli],
  ];
  const f = $('#foglio');
  f.innerHTML = `<div class="foglio-dentro" role="dialog" aria-modal="true"><h2>Che cosa importare</h2>
    ${voci.map(([k, si, t, d, ok]) => `<label class="spunta opzione ${ok ? '' : 'spenta'}"><input type="checkbox" data-imp="${k}" ${si && ok ? 'checked' : ''} ${ok ? '' : 'disabled'}><span><b>${esc(t)}</b>${d ? `<small>${esc(d)}</small>` : ''}</span></label>`).join('')}
    <div class="bottoni"><button class="secondario" data-azione="q-annulla">Annulla</button><button class="primario" data-azione="importa-conferma">Importa</button></div></div>`;
  f.hidden = false;
}

function seriale(iso) { const [y, m, d] = iso.split('-').map(Number); return (Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000; }
function foglioDa(X, righe, larghezze, colData) {
  const ws = X.utils.aoa_to_sheet(righe);
  ws['!cols'] = larghezze.map(w => ({ wch: w }));
  if (colData !== undefined) for (let r = 1; r < righe.length; r++) {
    const c = ws[X.utils.encode_cell({ r, c: colData })];
    if (c && c.t === 'n') c.z = 'dd/mm/yyyy';
  }
  return ws;
}
const INTESTA_VALORI = ['Calorie (kcal)', 'Proteine (g)', 'Carboidrati (g)', 'Zuccheri (g)', 'Grassi (g)', 'Grassi saturi (g)', 'Fibra (g)', 'Colesterolo (mg)', 'Alcol (g)'];

function costruisciWorkbook(X) {
  const wb = X.utils.book_new();
  const date = giorniConDati();
  const giornoSett = iso => dataDa(iso).toLocaleDateString('it-IT', { weekday: 'long' });

  const r1 = [['Data', 'Giorno', 'Passi', 'km/h', 'Ora di cena', 'Obiettivo kcal', ...INTESTA_VALORI, 'Trigliceridi (punti)', 'Colesterolo, media 7 giorni (mg)', 'Kcal colazione', 'Kcal pranzo', 'Kcal merenda', 'Kcal cena']];
  for (const d of date) {
    const ctx = totali(d), g = S.giorni[d], mc = mediaColesterolo(d);
    r1.push([seriale(d), giornoSett(d), num(g.passi), num(g.kmh), num(g.oraCena) !== null ? oraTesto(g.oraCena) : null, obiettiviDel(d).kcal,
      ...CHIAVI.map(k => arr(ctx.tot[k], 1)), trigliceridi(d, ctx).punti, mc ? arr(mc.media, 0) : null, ...ctx.pasti.map(p => arr(p.kcal, 0))]);
  }
  X.utils.book_append_sheet(wb, foglioDa(X, r1, [11, 11, 8, 6, 8, 10, 9, 9, 9, 9, 9, 9, 9, 10, 8, 10, 12, 9, 9, 9, 9], 0), 'Riepilogo giorni');

  const r2 = [['Data', 'Pasto', 'Alimento', 'Grammi', ...INTESTA_VALORI]];
  for (const d of date) {
    const voci = [...S.giorni[d].voci].sort((a, b) => a.pasto - b.pasto);
    for (const v of voci) r2.push([seriale(d), PASTI[v.pasto], v.nome, v.g, ...CHIAVI.map(k => arr((v.v[k] || 0) * v.g / 100, 1))]);
  }
  X.utils.book_append_sheet(wb, foglioDa(X, r2, [11, 10, 44, 8, 9, 9, 9, 9, 9, 9, 9, 10, 8], 0), 'Storico');

  const r3 = [['Categoria', 'Alimento', 'In casa (1 = sì)', 'Kcal / 100 g', 'Proteine / 100 g', 'Carboidrati / 100 g', 'Zuccheri / 100 g', 'Grassi / 100 g', 'Saturi / 100 g', 'Fibra / 100 g', 'Colesterolo mg / 100 g', 'Alcol g / 100 g', 'Porzione tipica', 'Gruppi abbinamenti', 'Testo abbinamento']];
  for (const a of alimentiOrdinati(S.alimenti)) r3.push([a.categoria, a.nome, a.inCasa ? 1 : null, ...CHIAVI.map(k => a.v[k] || 0), a.porzione, (a.gruppi || []).join(', '), a.abbinamento || '']);
  X.utils.book_append_sheet(wb, foglioDa(X, r3, [20, 44, 8, 8, 8, 8, 8, 8, 8, 8, 8, 8, 50, 20, 50]), 'Alimenti');

  for (const d of [...date].reverse()) {
    const ctx = totali(d), { tot, pasti } = ctx, ob = obiettiviDel(d), g = S.giorni[d];
    const m = datiMovimento(g.passi, g.kmh, S.obiettivi.peso);
    const tg = trigliceridi(d, ctx), abb = abbinamenti(d);
    const righe = [
      ['Bilancio del giorno', dataLunga(d)],
      ['Tapis roulant', m ? `${fmt(m.passi)} passi a ${fmt(m.v, 1)} km/h: ${m.bonus >= 0 ? '+' : ''}${m.bonus} kcal all'obiettivo` : 'non segnato'],
      ['Ora di cena', num(g.oraCena) !== null ? oraTesto(g.oraCena) : 'non segnata'],
      ['Abbinamenti', abb.length ? abb.map(p => p.testo).join(' ') : 'nessuno da correggere'],
      [],
      ['Valore', 'Colazione', 'Pranzo', 'Merenda', 'Cena', 'Mangiato', 'Obiettivo', 'Indicazione', 'Consiglio'],
    ];
    for (const x of VALORI) righe.push([`${x.nome} (${x.u})`, ...pasti.map(p => arr(p[x.k], 1)), arr(tot[x.k], 1), x.k === 'alcol' ? REGOLE.alcol.verde : ob[x.k], stato(x.k, tot[x.k], ob[x.k]).t, consiglioValore(x.k, d, ctx)]);
    righe.push(['Trigliceridi (punti su 10)', null, null, null, null, tg.punti, 2, tg.indicazione, tg.consiglio]);
    righe.push([], ['Alimento', 'Colazione (g)', 'Pranzo (g)', 'Merenda (g)', 'Cena (g)', 'Totale (g)', ...INTESTA_VALORI]);
    const perAl = new Map();
    for (const v of g.voci) {
      const k = norm(v.nome);
      if (!perAl.has(k)) perAl.set(k, { nome: v.nome, g: [0, 0, 0, 0], val: valoriVuoti() });
      const e = perAl.get(k);
      e.g[v.pasto] += v.g;
      for (const c of CHIAVI) e.val[c] += (v.v[c] || 0) * v.g / 100;
    }
    for (const e of perAl.values()) righe.push([e.nome, ...e.g.map(x => x || null), arr(e.g.reduce((s, x) => s + x, 0), 1), ...CHIAVI.map(c => arr(e.val[c], 1))]);
    X.utils.book_append_sheet(wb, foglioDa(X, righe, [44, 11, 11, 11, 11, 11, 11, 30, 60, 11, 11, 11, 11, 12, 9]), nomeFoglio(d));
  }
  return wb;
}

async function condividiFile(blob, nome) {
  const file = new File([blob], nome, { type: blob.type });
  const tattile = matchMedia('(pointer: coarse)').matches;
  if (tattile && navigator.canShare && navigator.canShare({ files: [file] })) {
    try { await navigator.share({ files: [file], title: nome }); return true; }
    catch (e) { if (e.name === 'AbortError') return false; }
  }
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url; a.download = nome;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 20000);
  return true;
}

async function esportaExcel() {
  if (!giorniConDati().length && !S.alimenti.length) { avviso('Non ci sono ancora dati da esportare'); return; }
  const X = await xlsx();
  const dati = X.write(costruisciWorkbook(X), { bookType: 'xlsx', type: 'array', compression: true });
  const blob = new Blob([dati], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  await condividiFile(blob, `Bilancio-storico-${oggiISO()}.xlsx`);
}

async function esportaBackup() {
  const testo = JSON.stringify({ app: 'bilancio-del-giorno', formato: 2, esportato: new Date().toISOString(), dati: S });
  const ok = await condividiFile(new Blob([testo], { type: 'application/json' }), `Bilancio-copia-${oggiISO()}.json`);
  if (ok) { S.ultimoBackup = new Date().toISOString(); salva(); mostra(); avviso('Copia di sicurezza creata'); }
}

async function ripristina(file) {
  const j = JSON.parse(await file.text());
  const d = j && j.dati ? j.dati : j;
  if (!d || !Array.isArray(d.alimenti) || typeof d.giorni !== 'object') throw new Error('Il file non è una copia di sicurezza di questa app.');
  const n = Object.keys(d.giorni).length;
  if (!confirm(`Sostituire i dati di questo telefono con la copia (${d.alimenti.length} alimenti, ${n} giorni)?`)) return null;
  const v = statoVuoto();
  S = { ...v, ...d, obiettivi: { ...v.obiettivi, ...(d.obiettivi || {}) } };
  salva();
  return { alimenti: d.alimenti.length, giorni: n };
}

// ---------- eventi ----------
let timerAvviso = null;
function avviso(testo, ms = 2500) {
  const el = $('#avviso');
  el.textContent = testo; el.hidden = false;
  clearTimeout(timerAvviso);
  timerAvviso = setTimeout(() => { el.hidden = true; }, ms);
}

const azioni = {
  'scheda': t => { UI.scheda = t.dataset.scheda; mostra(); window.scrollTo(0, 0); },
  'giorno-prec': () => { UI.data = spostaGiorno(UI.data, -1); mostra(); },
  'giorno-succ': () => { UI.data = spostaGiorno(UI.data, 1); mostra(); },
  'vai-oggi': () => { UI.data = oggiISO(); mostra(); },
  'aggiungi': t => apriAggiungi(Number(t.dataset.pasto)),
  'chiudi-pannello': chiudiPannello,
  'pasto-agg': t => { UI.pastoAgg = Number(t.dataset.pasto); segnaSegmenti('#seg-agg', UI.pastoAgg); },
  'filtro-casa': () => { S.soloInCasa = !S.soloInCasa; salva(); const b = $('#filtro-casa'); if (b) b.classList.toggle('attivo', S.soloInCasa); listaAggiungi(); },
  'scegli': t => { const a = alimentoDa(t.dataset.id); if (a) apriQuantita(a); },
  'modifica-voce': t => { const v = voceDa(t.dataset.id); if (v) apriQuantita(alimentoPerVoce(v), v); },
  'q-pasto': t => { UI.qPasto = Number(t.dataset.pasto); segnaSegmenti('#seg-q', UI.qPasto); },
  'q-annulla': chiudiFoglio,
  'q-conferma': confermaQuantita,
  'q-togli': togliVoce,
  'casa': t => {
    const a = alimentoDa(t.dataset.id); if (!a) return;
    a.inCasa = !a.inCasa; salva();
    t.classList.toggle('si', a.inCasa); t.setAttribute('aria-pressed', a.inCasa);
    const nota = $('#nota-casa'); if (nota) nota.textContent = `${S.alimenti.filter(x => x.inCasa).length} alimenti in casa su ${S.alimenti.length}. Il cerchio a sinistra segna quelli presenti; tocca il nome per modificare i valori.`;
  },
  'filtro-al': t => { UI.filtroAl = t.dataset.f; mostra(); },
  'modifica-alimento': t => { const a = alimentoDa(t.dataset.id); if (a) apriFormAlimento(a); },
  'nuovo-alimento': t => apriFormAlimento(null, t.dataset.nome || ''),
  'salva-alimento': salvaAlimento,
  'annulla-alimento': () => { if (UI.formDaAggiungi) apriAggiungi(UI.pastoAgg); else chiudiPannello(); },
  'elimina-alimento': eliminaAlimento,
  'apri-giorno': t => { UI.data = t.dataset.data; UI.scheda = 'giorno'; mostra(); window.scrollTo(0, 0); },
  'periodo': t => { UI.periodo = Number(t.dataset.p); mostra(); },
  'punto': t => {
    const tip = $('#tip-' + t.dataset.graf); if (tip) tip.textContent = t.dataset.tip;
    t.closest('svg').querySelectorAll('.hit.sel').forEach(x => x.classList.remove('sel'));
    t.classList.add('sel');
  },
  'importa-excel': () => $('#file-xlsx').click(),
  'importa-conferma': () => {
    const opz = {};
    document.querySelectorAll('[data-imp]').forEach(x => { opz[x.dataset.imp] = x.checked; });
    try { UI.esito = esc(applicaImport(UI.import, opz)); avviso('File importato'); }
    catch (err) { UI.esito = 'Operazione non riuscita: ' + esc(err.message); avviso('Operazione non riuscita', 4000); }
    UI.import = null; chiudiFoglio(); mostra();
  },
  'ripristina': () => $('#file-json').click(),
  'esporta-excel': () => esportaExcel().catch(e => avviso('Esportazione non riuscita: ' + e.message, 5000)),
  'backup': () => esportaBackup().catch(e => avviso('Copia non riuscita: ' + e.message, 5000)),
  'salva-obiettivi': () => {
    for (const el of document.querySelectorAll('[data-ob]')) { const x = num(el.value); if (x !== null && x >= 0) S.obiettivi[el.dataset.ob] = x; }
    salva(); avviso('Obiettivi salvati');
  },
  'cancella-tutto': () => {
    if (!confirm('Cancellare alimenti, giorni e obiettivi da questo telefono?')) return;
    if (!confirm('Confermi? Senza una copia di sicurezza i dati non si recuperano.')) return;
    S = statoVuoto(); salva(); UI.esito = ''; UI.scheda = 'giorno'; mostra();
  },
  'mov-ieri': () => { const i = S.giorni[spostaGiorno(UI.data, -1)]; const g = giornoCrea(UI.data); g.passi = i.passi; g.kmh = i.kmh; salva(); mostra(); },
  'mov-togli': () => { const g = giornoCrea(UI.data); g.passi = null; g.kmh = null; salva(); mostra(); },
  'cena-togli': () => { const g = giornoCrea(UI.data); g.oraCena = null; salva(); mostra(); },
  'nascondi-installa': () => { S.nascondiInstalla = true; salva(); mostra(); },
};

function alClick(e) {
  if (e.target.id === 'foglio') { chiudiFoglio(); return; }
  const t = e.target.closest('[data-azione]');
  if (!t) return;
  const f = azioni[t.dataset.azione];
  if (f) { e.preventDefault(); f(t, e); }
}
function alDigita(e) {
  const k = e.target.dataset && e.target.dataset.digita;
  if (k === 'cerca') { UI.cerca = e.target.value; listaAggiungi(); }
  else if (k === 'cerca-al') { UI.cercaAl = e.target.value; listaAlimenti(); }
  else if (k === 'q-g') anteprima();
}
function alCambio(e) {
  const k = e.target.dataset && e.target.dataset.cambia;
  if (k === 'data') { if (e.target.value) { UI.data = e.target.value; mostra(); } }
  else if (k === 'passi' || k === 'kmh') {
    const g = giornoCrea(UI.data);
    g[k] = num(e.target.value);
    UI.movAperto = true; salva(); mostra();
  } else if (k === 'oraCena') {
    const g = giornoCrea(UI.data);
    g.oraCena = oraDaTesto(e.target.value);
    UI.movAperto = true; salva(); mostra();
  }
}
function alTasto(e) {
  if (e.key === 'Enter' && e.target.id === 'q-g') { e.preventDefault(); confermaQuantita(); }
  if (e.key === 'Escape') { if (!$('#foglio').hidden) chiudiFoglio(); else if (!$('#pannello').hidden) chiudiPannello(); }
}
async function alFile(e) {
  const file = e.target.files && e.target.files[0];
  e.target.value = '';
  if (!file) return;
  try {
    if (e.target.id === 'file-xlsx') {
      avviso('Lettura del file in corso', 10000);
      const L = await leggiExcel(file);
      $('#avviso').hidden = true;
      apriOpzioniImport(L);
      return;
    }
    const r = await ripristina(file);
    if (!r) return;
    UI.esito = `Copia ripristinata: ${r.alimenti} alimenti, ${r.giorni} giorni.`;
    avviso('Copia ripristinata');
    mostra();
  } catch (err) {
    UI.esito = 'Operazione non riuscita: ' + esc(err.message);
    avviso('Operazione non riuscita', 4000);
    mostra();
  }
}

function avvia() {
  document.addEventListener('click', alClick);
  document.addEventListener('input', alDigita);
  document.addEventListener('change', alCambio);
  document.addEventListener('keydown', alTasto);
  document.addEventListener('toggle', e => {
    const d = e.target.dataset && e.target.dataset.dettagli;
    if (d === 'mov') UI.movAperto = e.target.open;
    if (d === 'verdi') UI.verdiAperti = e.target.open;
  }, true);
  $('#file-xlsx').addEventListener('change', alFile);
  $('#file-json').addEventListener('change', alFile);
  // Se l'app resta aperta oltre la mezzanotte, il giorno mostrato passa al nuovo giorno.
  document.addEventListener('visibilitychange', () => {
    if (document.hidden) return;
    const o = oggiISO();
    if (o !== UI.oggiAvvio) { if (UI.data === UI.oggiAvvio) UI.data = o; UI.oggiAvvio = o; mostra(); }
  });
  if (!S.consigli) S.consigli = {};
  mostra();
  if ('serviceWorker' in navigator && location.protocol === 'https:') {
    navigator.serviceWorker.register('sw.js').catch(() => {});
  }
}
if (document.getElementById('app')) document.addEventListener('DOMContentLoaded', avvia);
