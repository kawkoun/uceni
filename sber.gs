// Sběr výsledků z webu Učení hrou do této tabulky.
// Změň jen dva řádky: kód pro rodiče (aspoň 8 znaků, nikomu cizímu neříkej)
// a adresy, kam má chodit mail po cvičení (víc adres odděl čárkou).
const KOD_RODICE = 'ZMEN-ME';
const MAILY = '';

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
  if (d && typeof d.kod === 'string') return cti_(d.kod);
  if (!d || !/^[a-z0-9]{8,16}$/.test(d.zarizeni) || !Array.isArray(d.radky)) return odpoved_({ ok: false });
  const zamek = LockService.getScriptLock();
  if (!zamek.tryLock(20000)) return odpoved_({ ok: false });
  try {
    const l = list_(), n = l.getLastRow();
    const klice = n > 1 ? l.getRange(2, 12, n - 1, 1).getValues().map(r => String(r[0])) : [];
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
    return odpoved_({ ok: true });
  } finally { zamek.releaseLock(); }
}

function cti_(kod) {
  if (KOD_RODICE === 'ZMEN-ME' || KOD_RODICE.length < 8 || kod !== KOD_RODICE) { Utilities.sleep(1500); return odpoved_({ ok: false, duvod: 'kod' }); }
  const l = list_(), n = l.getLastRow();
  const v = n > 1 ? l.getRange(2, 1, n - 1, 11).getValues() : [];
  const cas = x => x instanceof Date ? x.getTime() : 0;
  return odpoved_({ ok: true, radky: v.slice(-1500).map(r => ({ den: String(r[0]), kdo: r[1], hra: r[2], od: cas(r[3]), do: cas(r[4]), s: r[5], q: r[6], e: r[7], err: String(r[8]), zapsano: cas(r[10]) })) });
}

function doGet() { return odpoved_({ ok: true, sluzba: 'Učení hrou' }); }

// === Mail po cvičení ===
// Jednou spusť funkci „nastavit“. Skript pak každých 10 minut zkontroluje, jestli některá docvičila.
const HRY = { pohori: 'Pohoří Česka', kraje: 'Kraje a krajská města', nasobilka: 'Malá násobilka', vyjm: 'Vyjmenovaná slova', hodiny: 'Hodiny', pocitani: 'Počítání do 100', anglictina: 'Angličtina', uu: 'Čárka, nebo kroužek', tvary: 'Geometrické tvary' };
const PASMO = 'Europe/Prague';

function nastavit() {
  list_();
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'oznamit').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('oznamit').timeBased().everyMinutes(10).create();
}

function oznamit() {
  if (!MAILY) return;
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
    MailApp.sendEmail({ to: MAILY, name: 'Učení hrou', subject: kdo + ' ' + kdy + ' cvičila (' + min(R.reduce((a, r) => a + Number(r[5]), 0)) + ')', body: radky.join('\n\n') + '\n\nCelý přehled: https://uceni.kawkoun.cz/rodice' });
    p.setProperty('mail|' + k, String(otazek)); p.setProperty('pocet|' + dnes, String(poc + 1));
  });
  // úklid starých značek
  const hranice = Utilities.formatDate(new Date(ted - 7 * 86400000), PASMO, 'yyyy-MM-dd');
  p.getKeys().forEach(x => { const den = x.split('|')[1]; if (/^(mail|pocet)\|/.test(x) && den < hranice) p.deleteProperty(x); });
}
