// Sběr výsledků z webu Učení hrou do této tabulky.
// Změň jen dva řádky: kód pro rodiče (aspoň 8 znaků, nikomu cizímu neříkej)
// a adresy, kam má chodit mail po cvičení (víc adres odděl čárkou).
// Pak spusť funkci „nastavit“. Ta si obojí uloží, takže při příští výměně skriptu už je vyplňovat nemusíš.
const KOD_VYPLN = 'ZMEN-ME';
const MAILY_VYPLN = '';

const ULOZ = PropertiesService.getScriptProperties();
const KOD_RODICE = KOD_VYPLN !== 'ZMEN-ME' ? KOD_VYPLN : ULOZ.getProperty('kod') || '';
const MAILY = MAILY_VYPLN || ULOZ.getProperty('maily') || '';

const LIST = 'Cvičení';
const HLAVA = ['Den', 'Kdo', 'Hra', 'Od', 'Do', 'Sekund', 'Otázek', 'Chyb', 'Nejčastější chyby', 'Zařízení', 'Zapsáno', 'Klíč'];
const KDO = { liza: 'Líza', amelka: 'Amélka' };

function list_() {
  const ss = SpreadsheetApp.getActive();
  let l = ss.getSheetByName(LIST);
  if (!l) {
    l = ss.insertSheet(LIST, 0);
    l.appendRow(HLAVA);
    l.setFrozenRows(1);
    l.getRange('A:C').setNumberFormat('@');
    l.getRange('I:J').setNumberFormat('@');
    l.getRange('L:L').setNumberFormat('@');
  }
  return l;
}
const odpoved_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const cislo_ = (x, max) => Math.max(0, Math.min(max, Math.round(Number(x) || 0)));

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (x) { return odpoved_({ ok: false }); }
  if (d && typeof d.kod === 'string') return rodic_(d);
  // telefon rodiče si po signálu vyzvedne text notifikace, prokáže se adresou, kterou zná jen on
  if (d && typeof d.zpravaPro === 'string') return odpoved_(odbery_('rodice').some(o => o.a === d.zpravaPro) ? { ok: true, text: ULOZ.getProperty('zprava') || '' } : { ok: false });
  if (!d || !/^[a-z0-9]{8,16}$/.test(d.zarizeni) || !Array.isArray(d.radky)) return odpoved_({ ok: false });
  const zamek = LockService.getScriptLock();
  if (!zamek.tryLock(20000)) return odpoved_({ ok: false });
  try {
    const l = list_(), n = l.getLastRow();
    const klice = n > 1 ? l.getRange(2, 12, n - 1, 1).getValues().map(r => String(r[0])) : [];
    if (Array.isArray(d.hvezdy)) hvezdy_(d.hvezdy, d.zarizeni);
    if (d.push && KDO[d.push.kdo]) push_(d.push, d.zarizeni);
    for (const r of d.radky.slice(0, 40)) {
      if (!KDO[r.kdo] || !/^[a-z]{2,20}$/.test(r.hra) || !/^\d{4}-\d\d-\d\d$/.test(r.den)) continue;
      const chyby = {};
      Object.keys(r.err || {}).slice(0, 12).forEach(k => { chyby[k.slice(0, 60)] = cislo_(r.err[k], 9999); });
      const klic = [d.zarizeni, r.kdo, r.hra, r.den].join('|');
      const radek = [r.den, KDO[r.kdo], r.hra, r.od ? new Date(cislo_(r.od, 4e12)) : '', r.do ? new Date(cislo_(r.do, 4e12)) : '',
        cislo_(r.s, 86400), cislo_(r.q, 99999), cislo_(r.e, 99999), JSON.stringify(chyby), d.zarizeni, new Date(), klic];
      const i = klice.indexOf(klic);
      if (i >= 0) l.getRange(i + 2, 1, 1, radek.length).setValues([radek]);
      else if (klice.length < 10000) { l.getRange(klice.length + 2, 1, 1, radek.length).setValues([radek]); klice.push(klic); }
    }
    return odpoved_({ ok: true, stav: KDO[d.stav] ? stavDitete_(d.stav, d.zarizeni) : undefined });
  } finally { zamek.releaseLock(); }
}

// === Část pro rodiče, vždy s kódem ===
function rodic_(d) {
  if (KOD_RODICE.length < 8 || d.kod !== KOD_RODICE) { Utilities.sleep(1500); return odpoved_({ ok: false, duvod: 'kod' }); }
  let zprava = '';
  if (d.akce) {
    const zamek = LockService.getScriptLock();
    if (!zamek.tryLock(20000)) return odpoved_({ ok: false, duvod: 'zamek' });
    try { zprava = akce_(d); } finally { zamek.releaseLock(); }
  }
  const l = list_(), n = l.getLastRow();
  const v = n > 1 ? l.getRange(2, 1, n - 1, 11).getValues() : [];
  const cas = x => x instanceof Date ? x.getTime() : 0;
  const deti = {};
  Object.keys(KDO).forEach(k => { deti[k] = stavRodic_(k); });
  return odpoved_({ ok: true, zprava, deti, rodice: { klic: klic_().verejny, telefonu: odbery_('rodice').length, tady: odbery_('rodice').some(o => o.z === d.zarizeni), maily: !!MAILY && !ULOZ.getProperty('mailvyp'), adresy: !!MAILY }, radky: v.slice(-1500).map(r => ({ den: String(r[0]), kdo: r[1], hra: r[2], od: cas(r[3]), do: cas(r[4]), s: r[5], q: r[6], e: r[7], err: String(r[8]), zapsano: cas(r[10]) })) });
}

function akce_(d) {
  const kdo = d.kdo;
  if (d.akce === 'odber') {
    if (!/^[a-z0-9]{8,16}$/.test(d.zarizeni)) return 'Nepovedlo se.';
    push_({ kdo: 'rodice', adresa: d.adresa }, d.zarizeni);
    return d.adresa ? 'Notifikace na tomhle telefonu jsou zapnuté.' : 'Notifikace na tomhle telefonu jsou vypnuté.';
  }
  if (d.akce === 'maily') { ULOZ.setProperty('mailvyp', d.zap ? '' : '1'); return d.zap ? 'Maily zapnuté.' : 'Maily vypnuté.'; }
  if (d.akce === 'zkouskaRodic') {
    ULOZ.setProperty('zprava', 'Zkouška: notifikace z Učení hrou fungují.');
    return vysledek_(posli_('rodice', d.zarizeni), 'Na tomhle telefonu ještě nejsou notifikace povolené.');
  }
  if (!KDO[kdo]) return 'Nepovedlo se.';
  if (d.akce === 'pridat') {
    const nazev = String(d.nazev || '').trim().replace(/^[=+@-]+/, '').slice(0, 60), cena = cislo_(d.cena, 9999);
    if (!nazev || cena < 1) return 'Vyplň název i počet hvězdiček.';
    (d.obe ? Object.keys(KDO) : [kdo]).forEach(k => tab_('Odměny').appendRow([id_(), KDO[k], nazev, cena]));
    return 'Odměna přidána.';
  }
  if (d.akce === 'smazat') return smaz_('Odměny', d.id, kdo) ? 'Odměna smazána.' : 'Odměna už tu není.';
  if (d.akce === 'predat') {
    const o = data_('Odměny').find(r => String(r[0]) === d.id && r[1] === KDO[kdo]);
    if (!o) return 'Odměna už tu není.';
    if (zustatek_(kdo) < Number(o[3])) return 'Na tuhle odměnu ještě nemá dost hvězdiček.';
    tab_('Předané').appendRow([id_(), new Date(), KDO[kdo], o[2], o[3]]);
    return 'Předáno, hvězdičky odečtené.';
  }
  if (d.akce === 'vratit') return smaz_('Předané', d.id, kdo) ? 'Hvězdičky vrácené.' : 'Záznam už tu není.';
  if (d.akce === 'pripominky') { ULOZ.setProperty('pripvyp|' + kdo, d.zap ? '' : '1'); return d.zap ? 'Připomínky zapnuté.' : 'Připomínky vypnuté.'; }
  if (d.akce === 'zkouska') return vysledek_(posli_(kdo), 'Na iPadu ještě nejsou připomínky povolené.');
  return 'Nepovedlo se.';
}

const vysledek_ = (v, prazdne) => !v.length ? prazdne : v.every(x => x < 300) ? 'Zkušební notifikace odeslaná.' : 'Odeslání se nepovedlo (' + v.join(', ') + ').';

// === Hvězdičky a odměny ===
const MAX_DEN = 25;
const LISTY = {
  'Hvězdičky': ['Den', 'Kdo', 'Počet', 'Zařízení', 'Klíč'],
  'Odměny': ['ID', 'Kdo', 'Odměna', 'Hvězdiček'],
  'Předané': ['ID', 'Kdy', 'Kdo', 'Odměna', 'Hvězdiček'],
};
const TEXT = { 'Hvězdičky': ['A:B', 'D:E'], 'Odměny': ['A:C'], 'Předané': ['A:A', 'C:D'] };
const id_ = () => 'o' + Utilities.getUuid().replace(/-/g, '').slice(0, 10);

function tab_(jmeno) {
  const ss = SpreadsheetApp.getActive();
  let l = ss.getSheetByName(jmeno);
  if (!l) {
    l = ss.insertSheet(jmeno, ss.getNumSheets());
    l.appendRow(LISTY[jmeno]);
    l.setFrozenRows(1);
    TEXT[jmeno].forEach(a => l.getRange(a).setNumberFormat('@'));
  }
  return l;
}
function data_(jmeno) { const l = tab_(jmeno), n = l.getLastRow(); return n > 1 ? l.getRange(2, 1, n - 1, LISTY[jmeno].length).getValues() : []; }
function smaz_(jmeno, id, kdo) {
  const sl = jmeno === 'Předané' ? 2 : 1, i = data_(jmeno).findIndex(r => String(r[0]) === id && r[sl] === KDO[kdo]);
  if (i < 0) return false;
  tab_(jmeno).deleteRow(i + 2); return true;
}
function hvezdy_(seznam, zarizeni) {
  if (!seznam.length) return;
  const l = tab_('Hvězdičky'), klice = data_('Hvězdičky').map(r => String(r[4]));
  for (const h of seznam.slice(0, 60)) {
    if (!h || !KDO[h.kdo] || !/^\d{4}-\d\d-\d\d$/.test(h.den)) continue;
    const klic = [zarizeni, h.kdo, h.den].join('|'), radek = [h.den, KDO[h.kdo], cislo_(h.n, MAX_DEN), zarizeni, klic], i = klice.indexOf(klic);
    if (i >= 0) l.getRange(i + 2, 1, 1, 5).setValues([radek]);
    else if (klice.length < 5000) { l.getRange(klice.length + 2, 1, 1, 5).setValues([radek]); klice.push(klic); }
  }
}
const soucet_ = (v, i) => v.reduce((a, r) => a + (Number(r[i]) || 0), 0);
const nasbirano_ = kdo => soucet_(data_('Hvězdičky').filter(r => r[1] === KDO[kdo]), 2);
const utraceno_ = kdo => soucet_(data_('Předané').filter(r => r[2] === KDO[kdo]), 4);
const zustatek_ = kdo => nasbirano_(kdo) - utraceno_(kdo);
const odmeny_ = kdo => data_('Odměny').filter(r => r[1] === KDO[kdo]).map(r => ({ id: String(r[0]), n: String(r[2]), c: Number(r[3]) || 0 })).sort((a, b) => a.c - b.c);

// co vidí dítě: hvězdičky z jiných zařízení (svoje si iPad pamatuje sám), utracené a odměny
function stavDitete_(kdo, zarizeni) {
  return {
    jine: soucet_(data_('Hvězdičky').filter(r => r[1] === KDO[kdo] && String(r[3]) !== zarizeni), 2),
    utraceno: utraceno_(kdo), odmeny: odmeny_(kdo).map(o => ({ n: o.n, c: o.c })),
    klic: klic_().verejny, push: odbery_(kdo).some(o => o.z === zarizeni),
  };
}
function stavRodic_(kdo) {
  return {
    hvezdy: nasbirano_(kdo), utraceno: utraceno_(kdo), odmeny: odmeny_(kdo),
    predano: data_('Předané').filter(r => r[2] === KDO[kdo]).slice(-10).reverse().map(r => ({ id: String(r[0]), kdy: new Date(r[1]).getTime(), n: String(r[3]), c: Number(r[4]) || 0 })),
    ipady: odbery_(kdo).length, prip: !ULOZ.getProperty('pripvyp|' + kdo),
  };
}

function doGet() { return odpoved_({ ok: true, sluzba: 'Učení hrou' }); }

// === Mail po cvičení ===
// Jednou spusť funkci „nastavit“. Skript pak každých 10 minut zkontroluje, jestli některá docvičila.
const HRY = { pohori: 'Pohoří Česka', kraje: 'Kraje a krajská města', nasobilka: 'Malá násobilka', vyjm: 'Vyjmenovaná slova', hodiny: 'Hodiny', pocitani: 'Počítání do 100', anglictina: 'Angličtina', uu: 'Čárka, nebo kroužek', tvary: 'Geometrické tvary' };
const PASMO = 'Europe/Prague';

function nastavit() {
  if (KOD_RODICE.length < 8) throw new Error('Nejdřív nahoře vyplň kód pro rodiče, aspoň 8 znaků.');
  ULOZ.setProperty('kod', KOD_RODICE); ULOZ.setProperty('maily', MAILY);
  list_(); Object.keys(LISTY).forEach(tab_); klic_();
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'oznamit').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('oznamit').timeBased().everyMinutes(10).create();
}

// spouští se každých 10 minut
function oznamit() {
  try { pripomenout_(new Date()); } catch (x) { console.error(x); }
  const maily = MAILY && !ULOZ.getProperty('mailvyp'), pro = [];
  if (!maily && !odbery_('rodice').length) return;
  const l = list_(), n = l.getLastRow(), ted = Date.now(), p = PropertiesService.getScriptProperties();
  if (n < 2) return;
  const skup = {};
  l.getRange(2, 1, n - 1, 11).getValues().forEach(r => { const k = r[0] + '|' + r[1]; (skup[k] = skup[k] || []).push(r); });
  const min = s => s < 60 ? Math.round(s) + ' s' : Math.round(s / 60) + ' min';
  const cas = d => d instanceof Date ? Utilities.formatDate(d, PASMO, 'H:mm') : '';
  const dnes = Utilities.formatDate(new Date(), PASMO, 'yyyy-MM-dd');
  Object.keys(skup).forEach(k => {
    const R = skup[k], posl = Math.max.apply(null, R.map(r => new Date(r[10]).getTime()));
    // ještě cvičí, nebo je to starý záznam
    if (ted - posl < 8 * 60000 || ted - posl > 24 * 3600000) return;
    const otazek = R.reduce((a, r) => a + Number(r[6]), 0);
    if (otazek <= Number(p.getProperty('mail|' + k) || 0)) return;
    const poc = Number(p.getProperty('pocet|' + dnes) || 0);
    if (poc >= 12) return; // pojistka proti zahlcení schránky
    const den = k.split('|')[0], kdo = k.split('|')[1], d = den.split('-'), kdy = den === dnes ? 'dnes' : Number(d[2]) + '. ' + Number(d[1]) + '.';
    const radky = R.map(r => {
      let ch = {}; try { ch = JSON.parse(r[8]); } catch (x) {}
      const nej = Object.keys(ch).sort((a, b) => ch[b] - ch[a]).slice(0, 5).map(x => x + ' (' + ch[x] + '×)').join(', ');
      return (HRY[r[2]] || r[2]) + ', ' + cas(r[3]) + ' až ' + cas(r[4]) + '\nČas ' + min(r[5]) + ', otázek ' + r[6] + ', chyb ' + r[7] + (nej ? '\nNejčastější chyby: ' + nej : '');
    });
    const celkem = min(R.reduce((a, r) => a + Number(r[5]), 0));
    pro.push(kdo + ' ' + kdy + ' cvičila ' + celkem + ': ' + R.map(r => HRY[r[2]] || r[2]).join(', ') + '. Otázek ' + otazek + ', chyb ' + R.reduce((a, r) => a + Number(r[7]), 0) + '.');
    if (maily) MailApp.sendEmail({ to: MAILY, name: 'Učení hrou', subject: kdo + ' ' + kdy + ' cvičila (' + celkem + ')', body: radky.join('\n\n') + '\n\nCelý přehled: https://uceni.kawkoun.cz/rodice' });
    p.setProperty('mail|' + k, String(otazek)); p.setProperty('pocet|' + dnes, String(poc + 1));
  });
  if (pro.length) { ULOZ.setProperty('zprava', pro.join('\n')); posli_('rodice'); }
  // úklid starých značek
  const hranice = Utilities.formatDate(new Date(ted - 7 * 86400000), PASMO, 'yyyy-MM-dd');
  p.getKeys().forEach(x => { const den = x.split('|')[1]; if (/^(mail|pocet|prip)\|/.test(x) && den < hranice) p.deleteProperty(x); });
}

// === Připomínky na iPad ===
// Když některá dva dny necvičila, přijde jí v 18 hodin upozornění, dál vždy po dvou dnech. Po čtyřech dnech se to dozví rodiče.
// Text pro holky je v souborech /liza/sw.js a /amelka/sw.js, odtud jde jen signál bez obsahu.
const HODINA = 18, PO_DNECH = 2, MAIL_PO = 4;

const odbery_ = kdo => { try { return JSON.parse(ULOZ.getProperty('push|' + kdo)) || []; } catch (x) { return []; } };
const PUSH_OK = /^https:\/\/([a-z0-9-]+\.push\.apple\.com|fcm\.googleapis\.com|updates\.push\.services\.mozilla\.com)\/[\w\-.~:\/%=+]{10,600}$/;
function push_(p, zarizeni) {
  const stare = odbery_(p.kdo), muj = stare.find(o => o.z === zarizeni), o = stare.filter(x => x.z !== zarizeni);
  if (typeof p.adresa === 'string' && PUSH_OK.test(p.adresa)) o.push({ z: zarizeni, a: p.adresa, od: muj ? muj.od : Utilities.formatDate(new Date(), PASMO, 'yyyy-MM-dd') });
  ULOZ.setProperty('push|' + p.kdo, JSON.stringify(o.slice(-8)));
}

function pripomenout_(ted) {
  if (Number(Utilities.formatDate(ted, PASMO, 'H')) !== HODINA) return;
  const dnes = Utilities.formatDate(ted, PASMO, 'yyyy-MM-dd'), l = list_(), n = l.getLastRow();
  const v = n > 1 ? l.getRange(2, 1, n - 1, 2).getValues() : [];
  const ticho = [];
  Object.keys(KDO).forEach(kdo => {
    const znacka = 'prip|' + dnes + '|' + kdo;
    if (ULOZ.getProperty(znacka) || ULOZ.getProperty('pripvyp|' + kdo)) return;
    // kdo ještě necvičil vůbec, tomu se počítá ode dne povolení připomínek
    const dny = v.filter(r => r[1] === KDO[kdo]).map(r => String(r[0])).sort(), od = dny.length ? dny[dny.length - 1] : odbery_(kdo).map(o => o.od).sort()[0];
    if (!od) return;
    const bez = Math.round((Date.parse(dnes) - Date.parse(od)) / 86400000);
    if (bez < PO_DNECH) return;
    ULOZ.setProperty(znacka, '1');
    if (bez % PO_DNECH === 0) posli_(kdo);
    if (bez !== MAIL_PO) return;
    ticho.push(KDO[kdo] + ' už ' + bez + ' dny necvičila.');
    if (MAILY && !ULOZ.getProperty('mailvyp')) MailApp.sendEmail({ to: MAILY, name: 'Učení hrou', subject: KDO[kdo] + ' už ' + bez + ' dny necvičila', body: KDO[kdo] + ' naposledy cvičila ' + od.split('-').reverse().map(Number).join('. ') + '.\n\nPřehled a vypnutí připomínek: https://uceni.kawkoun.cz/rodice' });
  });
  if (ticho.length) { ULOZ.setProperty('zprava', ticho.join('\n')); posli_('rodice'); }
}

// pošle signál na všechna zařízení dítěte nebo rodičů (nebo jen na jedno), vrátí stavové kódy a zapomene zrušené odběry
function posli_(kdo, jen) {
  const o = odbery_(kdo), mrtve = [], kody = o.filter(x => !jen || x.z === jen).map(x => {
    const r = UrlFetchApp.fetch(x.a, { method: 'post', muteHttpExceptions: true, headers: { TTL: '14400', Urgency: 'high', Authorization: vapid_(x.a) } }), k = r.getResponseCode();
    if (k === 404 || k === 410) mrtve.push(x.z);
    if (k > 299) console.warn(kdo, k, r.getContentText().slice(0, 300));
    return k;
  });
  if (mrtve.length) ULOZ.setProperty('push|' + kdo, JSON.stringify(o.filter(x => mrtve.indexOf(x.z) < 0)));
  return kody;
}

// --- podpis pro službu notifikací (VAPID, ES256). Soukromý klíč vznikne tady a skript neopustí.
const H = x => BigInt('0x' + x), B0 = BigInt(0), B1 = BigInt(1), B2 = BigInt(2), B3 = BigInt(3);
const EP = H('ffffffff00000001000000000000000000000000ffffffffffffffffffffffff'), EN = H('ffffffff00000000ffffffffffffffffbce6faada7179e84f3b9cac2fc632551');
const EG = [H('6b17d1f2e12c4247f8bce6e563a440f277037d812deb33a0f4a13945d898c296'), H('4fe342e2fe1a7f9b8ee7eb4a7c0f9e162bce33576b315ececbb6406837bf51f5')];
const zb_ = (a, m) => { const r = a % m; return r < B0 ? r + m : r; };
function inv_(a, m) { let r = zb_(a, m), s = m, x = B1, y = B0; while (r > B1) { const q = s / r; [s, r] = [r, s % r]; [y, x] = [x, y - q * x]; } return zb_(x, m); }
function soucetBodu_(a, b) {
  if (!a) return b; if (!b) return a;
  if (a[0] === b[0] && zb_(a[1] + b[1], EP) === B0) return null;
  const l = a[0] === b[0] ? zb_(B3 * (a[0] * a[0] - B1) * inv_(B2 * a[1], EP), EP) : zb_((b[1] - a[1]) * inv_(b[0] - a[0], EP), EP);
  const x = zb_(l * l - a[0] - b[0], EP); return [x, zb_(l * (a[0] - x) - a[1], EP)];
}
function nasob_(k) { let v = null, g = EG; while (k > B0) { if (k & B1) v = soucetBodu_(v, g); g = soucetBodu_(g, g); k >>= B1; } return v; }
const hex_ = b => b.map(x => ('0' + (x & 255).toString(16)).slice(-2)).join('');
const bajty_ = c => c.toString(16).padStart(64, '0').match(/../g).map(x => { const n = parseInt(x, 16); return n > 127 ? n - 256 : n; });
const b64_ = b => Utilities.base64EncodeWebSafe(b).replace(/=+$/, '');
const sha_ = t => Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, t, Utilities.Charset.UTF_8);

function klic_() {
  let d = ULOZ.getProperty('vapid'), q = ULOZ.getProperty('vapidq');
  if (!d || !q) {
    const c = zb_(H(hex_(sha_([1, 2, 3, 4].map(() => Utilities.getUuid()).join('')))), EN - B1) + B1, b = nasob_(c);
    d = c.toString(16).padStart(64, '0'); q = b64_([4].concat(bajty_(b[0]), bajty_(b[1])));
    ULOZ.setProperties({ vapid: d, vapidq: q });
  }
  return { d: H(d), verejny: q };
}
function vapid_(adresa) {
  const k = klic_(), s6 = 21600, exp = (Math.floor(Date.now() / 1000 / s6) + 3) * s6;
  const t = [{ typ: 'JWT', alg: 'ES256' }, { aud: adresa.match(/^https:\/\/[^\/]+/)[0], exp, sub: 'https://uceni.kawkoun.cz' }].map(x => b64_(Utilities.newBlob(JSON.stringify(x)).getBytes())).join('.');
  const h = sha_(t), e = H(hex_(h)), n = zb_(H(hex_(Utilities.computeHmacSha256Signature(h, bajty_(k.d)))), EN - B1) + B1;
  const r = zb_(nasob_(n)[0], EN), s = zb_(inv_(n, EN) * (e + r * k.d), EN);
  return 'vapid t=' + t + '.' + b64_(bajty_(r).concat(bajty_(s))) + ', k=' + k.verejny;
}
