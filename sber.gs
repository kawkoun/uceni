// Sběr výsledků z webu Učení hrou do této tabulky.
// Jediné, co změníš: kód pro rodiče v uvozovkách (aspoň 8 znaků, nikomu cizímu neříkej).
const KOD_RODICE = 'ZMEN-ME';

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
