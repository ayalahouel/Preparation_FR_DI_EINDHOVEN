(function (root) {
  'use strict';
  const ExcelJS = root.ExcelJS;
  const TOL = 0.005;
  const trim = (s) => (s == null ? '' : String(s).replace(/ /g, ' ').trim());
  const r2 = (x) => Math.round((x + Number.EPSILON) * 100) / 100;
  const eq = (a, b) => Math.abs((a || 0) - (b || 0)) < TOL;
  const fmt = (n) => (n == null || isNaN(n) ? '' : r2(n).toLocaleString('fr-FR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }).replace(/[  ]/g, ' '));
  const norm = (s) => trim(s).replace(/\s+/g, ' ').toLowerCase();
  const chassisKey = (v) => trim(v).toUpperCase().replace(/\s+/g, '');
  const isStrongChassis = (v) => /^\d?[A-Z]{1,2}\d{6}$/.test(chassisKey(v));
  const isChassis = (v) => { const t = chassisKey(v); return t.length >= 6 && t.length <= 20 && /\d{4}/.test(t) && /^[A-Z0-9_-]+$/.test(t); };
  const DEMANDE_RE = /\bO[BDSTU]\s?\d{2}[-_ ]?\d{2}\b/i;
  const demandeOf = (s) => { const t = trim(s).toUpperCase(); const m = t.match(/\bO([BDSTU])\s?(\d{2})[-_ ]?(\d{2})\b/); if (m) return `O${m[1]}${m[2]}-${m[3]}`; const p = t.match(/\bP(\d{6})\b/); return p ? `P${p[1]}` : null; };
  const toDate = (v) => { if (v instanceof Date) return v; if (typeof v === 'number' && v > 20000 && v < 80000) return new Date(Math.round((v - 25569) * 864e5)); if (typeof v === 'string' && /^\d{4}-\d{2}-\d{2}/.test(v)) return new Date(v.slice(0, 10)); return null; };
  const fmtD = (d) => (d instanceof Date ? d.toISOString().slice(0, 10).split('-').reverse().join('/') : '');
  const dfr = (d) => (d ? d.toISOString().slice(0, 10).split('-').reverse().join('/') : '?');

  function cv(cell) {
    if (!cell) return null; const v = cell.value;
    if (v == null) return null;
    if (typeof v === 'object') {
      if (v instanceof Date) return v;
      if (v.richText) return v.richText.map((t) => t.text).join('');
      if ('result' in v) return v.result === undefined ? null : v.result;
      if ('formula' in v || 'sharedFormula' in v) return null;
      if ('text' in v) return v.text;
      if (v.error) return null;
    }
    return v;
  }
  function num(v) {
    if (v == null || v === '') return null;
    if (typeof v === 'number') return v;
    let s = trim(v).replace(/\s/g, '').replace(/€/g, '');
    if (!s) return null;
    let neg = false;
    if (/-$/.test(s)) { neg = true; s = s.slice(0, -1); }
    if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1); }
    if (s.includes(',')) s = s.replace(/\./g, '').replace(',', '.');
    const n = Number(s); if (isNaN(n)) return null;
    return neg ? -n : n;
  }
  async function load(file) {
    const wb = new ExcelJS.Workbook();
    try { await wb.xlsx.load(file.data); return wb; }
    catch (e) {

      if (root.FRDI && root.FRDI._loadLite) return root.FRDI._loadLite(file.data);
      throw e;
    }
  }
  const rowVals = (ws, r, w) => { const out = []; const row = ws.getRow(r); for (let c = 1; c <= w; c++) out.push(cv(row.getCell(c))); return out; };
  const width = (ws) => Math.max(ws.actualColumnCount || 0, ws.columnCount || 0, 1);

  function findHeader(ws, keys, maxRow) {
    let best = null; const w = Math.min(width(ws), 80);
    for (let r = 1; r <= Math.min(ws.rowCount, maxRow || 25); r++) {
      const vals = rowVals(ws, r, w).map(norm);
      const map = {}; const used = new Set();
      for (const [k, pats] of Object.entries(keys)) for (const p of pats) {
        const i = vals.findIndex((v, j) => v && !used.has(j) && p.test(v));
        if (i >= 0) { map[k] = i + 1; used.add(i); break; }
      }
      const n = Object.keys(map).length;
      if (!best || n > best.n) best = { r, map, n };
    }
    return best && best.n ? best : null;
  }

  const CN_KEYS = {
    chassis: [/^chass/, /chassis/, /^vin/],
    amount: [/bns\s*oth/, /^push$/, /^somme de/, /montant/, /^amount/, /total/],
    dealer: [/^dealer/, /concession/, /raison sociale/, /^client/],
    comment: [/comment/, /justif/, /remarque/],
    frm: [/^frm/],
    demande: [/demande/, /request/, /^n°/],
    vob: [/^vob/, /production/],
    bpnr: [/bpnr/],
    sda: [/^sda/],
    type: [/^type/],
    forcer: [/forcer/],
    client: [/^customer/, /endcustomer/, /^raison soc/, /^client/],
    invdate: [/^inv/, /factur/, /invoice/],
  };
  async function readCreditNote(file) {
    const wb = await load(file);
    const out = { file: file.name, lines: [], errors: [], demande: demandeOf(file.name) };
    let picked = null;
    const cands = [];
    for (const ws of wb.worksheets) {
      const h = findHeader(ws, CN_KEYS, 60);
      if (h && h.map.amount && (h.map.chassis || h.map.dealer)) cands.push({ ws, h, score: h.n + (/credit\s*note/i.test(ws.name) ? 100 : 0) - (/bd\s*bns|base/i.test(ws.name) ? 100 : 0) });
    }
    if (cands.length) picked = cands.sort((a, b) => b.score - a.score)[0];
    if (wb.worksheets.some((w) => /bd\s*bns/i.test(w.name))) out.bdWb = wb;
    if (wb.worksheets.some((w) => /^base\s*push/i.test(w.name))) out.pushWb = wb;
    if (!picked) {

      for (const ws of wb.worksheets) {
        const w = Math.min(width(ws), 30);
        for (let r = 1; r <= ws.rowCount; r++) {
          const v = rowVals(ws, r, w);
          if (v.some((x) => isChassis(x))) { picked = { ws, pivot: true }; break; }
        }
        if (picked) break;
      }
      if (!picked) { out.errors.push('Credit note : aucune colonne « châssis » / « montant » reconnue.'); return out; }
    }
    const ws = picked.ws; out.sheet = ws.name;
    if (!out.demande || out.bdWb) { for (let r = 1; r <= Math.min(ws.rowCount, 10) && !out.demande; r++) for (const v of rowVals(ws, r, Math.min(width(ws), 30))) { const d = demandeOf(v); if (d) { out.demande = d; r = 99; break; } } }
    for (let r = 1; r <= Math.min(ws.rowCount, 4); r++) {
      const v = rowVals(ws, r, Math.min(width(ws), 30));
      for (const x of v) { const m = trim(x).match(/credit\s*note[^/]*\/\s*([\d\s.\u202f\u00a0]+(?:,\d+)?)\s*€/i); if (m) out.headerTotal = num(m[1].replace(/[\s.\u202f\u00a0]/g, '').replace(',', '.')); }
      if (/budget\s*sta/i.test(trim(v[0])) && /FIN\d/i.test(trim(v[1]))) out.budget = trim(v[1]).toUpperCase();
    }
    if (picked.pivot) {
      out.layout = 'tableau croisé';
      for (let r = 1; r <= Math.min(ws.rowCount, 15); r++) { if (rowVals(ws, r, Math.min(width(ws), 30)).some((x) => /comment/i.test(trim(x)))) { out.cols = { comment: 1 }; break; } }
      let dealer = '';
      const w = Math.min(width(ws), 30);
      for (let r = 1; r <= ws.rowCount; r++) {
        const v = rowVals(ws, r, w);
        let ci = v.findIndex((x) => isStrongChassis(x));
        if (ci < 0) ci = v.findIndex((x) => isChassis(x));
        const label = trim(v[0]);
        if (ci < 0) { if (label && !/total|étiquette|somme|row labels/i.test(label) && v.slice(1).some((x) => typeof x === 'number')) dealer = label; else if (label && !/total|étiquette|somme/i.test(label) && !v.slice(1).some((x) => x != null && x !== '')) dealer = label; continue; }
        const nums = v.map((x, i) => (i !== ci && typeof x === 'number' ? x : null)).filter((x) => x != null);

        const before = v.slice(0, ci).map(trim).filter((x) => x && x.length > 3 && !/total/i.test(x) && !isChassis(x) && !/^\d{3}[A-Z]\d$/i.test(x) && isNaN(Number(x)));
        if (before.length && trim(v[0])) dealer = before[0];
        const vob = v.slice(0, ci).reverse().find((x) => x != null && /^\d{5,7}$/.test(trim(x)));
        const after = v.slice(ci + 1).filter((x) => typeof x === 'string' && trim(x) && isNaN(num(x) ?? NaN)).map(trim);
        const frm = after.find((x) => /^frm/i.test(x)) || '';
        const comment = after.filter((x) => x !== frm).join(' · ');
        out.lines.push({ row: r, chassis: chassisKey(v[ci]), amount: nums.length ? nums[nums.length - 1] : null, dealer, comment, frm, vob: vob ? trim(vob) : '' });
      }
    } else {
      const M = picked.h.map; out.headerRow = picked.h.r; out.cols = M; out.layout = 'tableau';
      for (let r = picked.h.r + 1; r <= ws.rowCount; r++) {
        const row = ws.getRow(r); const g = (k) => (M[k] ? cv(row.getCell(M[k])) : null);
        const ch = g("chassis"), amt = num(g("amount")); let dealer = trim(g("dealer"));
        const first = trim(cv(row.getCell(1)));
        if (/total/i.test(first) || /total/i.test(dealer) || /total/i.test(trim(ch))) continue;
        if (rowVals(ws, r, Math.min(width(ws), 30)).some((x) => /^total\b/i.test(trim(x)))) continue;
        if ((ch == null || ch === '') && amt == null) continue;
        if (amt == null && !dealer) continue;

        if (!dealer && out.lines.length && (ch != null && ch !== '')) dealer = out.lines[out.lines.length - 1].dealer;
        out.lines.push({ row: r, chassis: isChassis(ch) ? chassisKey(ch) : trim(ch) ? chassisKey(ch) : '', amount: amt, dealer, comment: trim(g('comment')), frm: trim(g('frm')), demande: demandeOf(g('demande')) || null, forcer: trim(g('forcer')), client: trim(g('client')), invdate: toDate(g('invdate')), vob: trim(g('vob')), bpnr: trim(g('bpnr')), sda: trim(g('sda')), type: trim(g('type')) });
      }
    }
    if (!out.lines.length) out.errors.push('Credit note : aucune ligne lue.');
    out.total = r2(out.lines.reduce((t, l) => t + (l.amount || 0), 0));
    return out;
  }

  async function readBEMoD(file) {
    const wb = await load(file);
    const out = { file: file.name, lines: [], errors: [] };
    const keys = { amount: [/^montant/, /^amount/, /montant/, /amount/, /^d[ée]bit/, /^cr[ée]dit/, /d[ée]bit/, /cr[ée]dit/, /valeur/, /value/, /\beur\b|€/], dealer: [/^dealer/, /concession/, /tiers/, /fournisseur/, /supplier/, /vendor/, /client/, /customer/, /libell/, /text/, /désignation/], account: [/compte/, /account/, /^g\/?l/], center: [/centre/, /center/, /cost/] };
    let picked = null;
    for (const ws of wb.worksheets) { const h = findHeader(ws, keys, 40); if (h && h.map.amount && (!picked || h.n > picked.h.n)) picked = { ws, h }; }
    if (!picked) {

      for (const ws of wb.worksheets) {
        const w = Math.min(width(ws), 60); const score = new Array(w + 1).fill(0);
        for (let r = 1; r <= ws.rowCount; r++) rowVals(ws, r, w).forEach((x, i) => { const n = typeof x === 'number' ? x : null; if (n != null && !(Number.isInteger(n) && n >= 10000 && n <= 99999)) score[i + 1]++; });
        const best = score.reduce((b, v, i) => (v > score[b] ? i : b), 1);
        if (score[best] >= 2) { const h = findHeader(ws, keys, 40) || { r: 0, map: {}, n: 0 }; h.map.amount = best; picked = { ws, h }; out.guessed = true; break; }
      }
    }
    if (!picked) { out.errors.push('Export BEMoD : colonne de montant non reconnue.'); return out; }
    const { ws, h } = picked; const M = h.map;

    const hdr = rowVals(ws, h.r, Math.min(width(ws), 80)).map(norm);
    const deb = hdr.findIndex((v) => /^d[ée]bit/.test(v)) + 1, cre = hdr.findIndex((v) => /^cr[ée]dit/.test(v)) + 1;
    for (let r = h.r + 1; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      let amt = deb && cre ? (num(cv(row.getCell(deb))) || 0) - (num(cv(row.getCell(cre))) || 0) : num(cv(row.getCell(M.amount)));
      if (amt == null || (deb && cre && amt === 0 && cv(row.getCell(deb)) == null && cv(row.getCell(cre)) == null)) continue;
      const dealer = M.dealer ? trim(cv(row.getCell(M.dealer))) : '';
      if (/total/i.test(dealer) || /total/i.test(trim(cv(row.getCell(1))))) continue;
      out.lines.push({ row: r, amount: amt, dealer, account: M.account ? trim(cv(row.getCell(M.account))) : '', center: M.center ? trim(cv(row.getCell(M.center))) : '' });
    }
    out.total = r2(out.lines.reduce((t, l) => t + l.amount, 0));
    return out;
  }

  async function readBnsOther(file) { return readBnsOtherWb(await load(file), file.name); }
  function readBnsOtherWb(wb, name) {
    const out = { file: name, byChassis: new Map(), rows: 0, errors: [], derog: new Set(), enCours: new Set(), dossier: new Map() };
    const keys = { chassis: [/^chass/], demande: [/demande/, /request/, /^n°/], amount: [/bns\s*oth/, /^amount/, /^montant(?!\s*total)/], frm: [/^frm/], dealer: [/^dealer/, /raison sociale/], statut: [/statut/, /status/], prod: [/^production/, /^vob/], client: [/endcustomer/, /^customer/, /^client/], model: [/^model/], type: [/^type$/], inv: [/^invoicedate/, /^invoice/, /^date fact/] };

    const side = (re, fn) => { const w = wb.worksheets.find((x) => re.test(x.name)); if (!w) return; for (let r = 2; r <= w.rowCount; r++) { const a = trim(cv(w.getRow(r).getCell(1))), b = trim(cv(w.getRow(r).getCell(2))); if (a) fn(a, b); } };
    side(/^derogation/i, (p, v) => { if (!v || /^y/i.test(v)) out.derog.add(p); });
    side(/en\s*cours\s*de\s*paiement/i, (p, v) => { if (!v || /^y/i.test(v)) out.enCours.add(p); });
    side(/num\s*dossier/i, (p, v) => { if (v) out.dossier.set(p, v); });
    const ws = wb.worksheets.find((w) => /bd\s*bns/i.test(w.name)) || wb.worksheets.find((w) => { const h = findHeader(w, keys, 20); return h && h.map.chassis && h.map.demande; });
    if (!ws) { out.errors.push('BNS OTHER : onglet « BD BNS OTH » introuvable.'); return out; }
    const h = findHeader(ws, keys, 20);
    if (!h || !h.map.chassis) { out.errors.push('BNS OTHER : colonne châssis introuvable.'); return out; }
    const M = h.map; out.sheet = ws.name;
    for (let r = h.r + 1; r <= ws.rowCount; r++) {
      const row = ws.getRow(r); let ch = chassisKey(cv(row.getCell(M.chassis)));
      if (!isChassis(ch)) { const pr = M.prod ? trim(cv(row.getCell(M.prod))) : ''; const am = M.amount ? num(cv(row.getCell(M.amount))) : null; if (!pr || !am) continue; (out.noChassis = out.noChassis || []).push({ prod: pr, demande: M.demande ? demandeOf(cv(row.getCell(M.demande))) || trim(cv(row.getCell(M.demande))) : '', amount: am, dealer: M.dealer ? trim(cv(row.getCell(M.dealer))) : '', statut: M.statut ? trim(cv(row.getCell(M.statut))) : '', frm: M.frm ? trim(cv(row.getCell(M.frm))) : '', client: M.client ? trim(cv(row.getCell(M.client))) : '', model: M.model ? trim(cv(row.getCell(M.model))) : '' }); continue; }
      const rec = { demande: M.demande ? demandeOf(cv(row.getCell(M.demande))) || trim(cv(row.getCell(M.demande))) : '', amount: M.amount ? num(cv(row.getCell(M.amount))) : null, frm: M.frm ? trim(cv(row.getCell(M.frm))) : '', dealer: M.dealer ? trim(cv(row.getCell(M.dealer))) : '', statut: M.statut ? trim(cv(row.getCell(M.statut))) : '', prod: M.prod ? trim(cv(row.getCell(M.prod))) : '', client: M.client ? trim(cv(row.getCell(M.client))) : '', model: M.model ? trim(cv(row.getCell(M.model))) : '', type: M.type ? trim(cv(row.getCell(M.type))) : '', inv: M.inv ? toDate(cv(row.getCell(M.inv))) : undefined, row: r };
      if (!out.byChassis.has(ch)) out.byChassis.set(ch, []);
      out.byChassis.get(ch).push(rec); out.rows++;
    }
    out.statutCol = !!M.statut;
    return out;
  }

  function readPushWb(wb, name) {
    const out = { file: name, byChassis: new Map(), rows: 0, errors: [], follow: new Map(), enCours: new Map() };
    const ws = wb.worksheets.find((w) => /^base\s*push/i.test(w.name));
    const keys = { chassis: [/^chassis/], dossier: [/num[ée]ro de dossier/], demande: [/num[ée]ro de demande/], prod: [/^vob/], dealer: [/^dealer/], event: [/^event/], oi: [/^order date/], pd: [/^prod date/], im: [/^immat date/], ope: [/^ope push/], budget: [/^budget sta/], prime: [/^prime/], oiF: [/condition oi from/], oiU: [/condition oi until/], pdF: [/condition prod from/], pdU: [/condition prod until/], imF: [/condition immat from/], imU: [/condition imm\w* until/], forcer: [/^forcer/], rem: [/^remarque/], ok: [/^budget ok/], frm: [/^frm$/], statut: [/^statut/], client: [/^customer$/], model: [/^model$/, /^order model/], inv: [/^invoice date/] };
    const h = findHeader(ws, keys, 5);
    if (!h || !h.map.chassis || !h.map.budget) { out.errors.push('PUSH : colonnes CHASSIS / BUDGET STA introuvables dans BASE PUSH.'); return out; }
    const M = h.map; out.sheet = ws.name;
    for (let r = h.r + 1; r <= ws.rowCount; r++) {
      const row = ws.getRow(r); const g = (k) => (M[k] ? cv(row.getCell(M[k])) : null);
      let ch = chassisKey(g('chassis'));
      let vobKey = null; if (!isChassis(ch)) { const pr = trim(g('prod')); if (!pr || !num(g('prime'))) continue; vobKey = 'VOB ' + pr; }
      const rec = { row: r, dossier: trim(g('dossier')), demande: demandeOf(g('demande')) || trim(g('demande')), prod: trim(g('prod')), dealer: trim(g('dealer')), event: trim(g('event')), ope: trim(g('ope')), budget: trim(g('budget')).toUpperCase(), prime: num(g('prime')), forcer: trim(g('forcer')), rem: trim(g('rem')), ok: trim(g('ok')), frm: trim(g('frm')), statut: trim(g('statut')), client: trim(g('client')), model: trim(g('model')), inv: M.inv ? toDate(g('inv')) : undefined };
      for (const k of ['oi', 'pd', 'im', 'oiF', 'oiU', 'pdF', 'pdU', 'imF', 'imU']) rec[k] = toDate(g(k));
      if (vobKey) { (out.noChassis = out.noChassis || {})[vobKey] = (out.noChassis[vobKey] || []).concat(rec); continue; }
      if (!out.byChassis.has(ch)) out.byChassis.set(ch, []);
      out.byChassis.get(ch).push(rec); out.rows++;
    }
    const fu = wb.worksheets.find((w) => /follow\s*up/i.test(w.name));
    if (fu) {
      const fh = findHeader(fu, { ope: [/^ope push/], budget: [/^budget sta/], prime: [/^prime/], max: [/^nb max sta/], statut: [/^statut/] }, 5);
      if (fh && fh.map.budget) for (let r = fh.r + 1; r <= fu.rowCount; r++) {
        const row = fu.getRow(r); const g = (k) => (fh.map[k] ? cv(row.getCell(fh.map[k])) : null);
        const b = trim(g('budget')).toUpperCase(); if (b) out.follow.set(b, { ope: trim(g('ope')), prime: num(g('prime')), max: num(g('max')), statut: trim(g('statut')) });
      }
    }
    const ec = wb.worksheets.find((w) => /en\s*cours\s*de\s*paiement/i.test(w.name));
    if (ec) for (let r = 2; r <= ec.rowCount; r++) { const row = ec.getRow(r); const p = trim(cv(row.getCell(1))), y = trim(cv(row.getCell(2))), d = demandeOf(cv(row.getCell(3))); if (p && (!y || /^y/i.test(y))) { if (!out.enCours.has(p)) out.enCours.set(p, []); out.enCours.get(p).push(d || ''); } }
    return out;
  }

  async function readBnsCust(file) {
    const wb = await load(file);
    const out = { file: file.name, byChassis: new Map(), adh: new Set(), errors: [] };
    const keys = { chassis: [/^chass/], groupement: [/groupement/, /^group/], adherent: [/adh[ée]rent/, /raison sociale/, /^client/], dossier: [/dossier/], statut: [/statut/, /status/], prime: [/prime/, /^bns/, /montant/] };
    let picked = null;
    for (const ws of wb.worksheets) { if (/^adh/i.test(ws.name)) continue; const h = findHeader(ws, keys, 25); if (h && h.map.chassis && (!picked || h.n > picked.h.n)) picked = { ws, h }; }
    if (picked) {
      const { ws, h } = picked; const M = h.map; out.sheet = ws.name;
      for (let r = h.r + 1; r <= ws.rowCount; r++) {
        const row = ws.getRow(r); const ch = chassisKey(cv(row.getCell(M.chassis))); if (!isChassis(ch)) continue;
        const g = (k) => (M[k] ? cv(row.getCell(M[k])) : null);
        out.byChassis.set(ch, { groupement: trim(g('groupement')), adherent: trim(g('adherent')), dossier: trim(g('dossier')), statut: trim(g('statut')), prime: num(g('prime')) });
      }
    } else out.errors.push('BNS CUST : onglet avec une colonne châssis introuvable.');
    const adh = wb.worksheets.find((w) => /^adh/i.test(w.name));
    out.adhList = [];
    if (adh) {
      const h = findHeader(adh, { name: [/raison sociale/, /adh[ée]rent/, /^nom/, /client/], siret: [/siret/, /siren/], group: [/groupement/, /^group/], from: [/entr[ée]e/, /d[ée]but/, /adh[ée]sion/, /^from/, /^date d/], to: [/sortie/, /^fin/, /r[ée]sili/, /until/, /^date f/], actif: [/actif/, /statut/, /active/] }, 15);
      if (h) for (let r = h.r + 1; r <= adh.rowCount; r++) {
        const row = adh.getRow(r); const g = (k) => (h.map[k] ? cv(row.getCell(h.map[k])) : null);
        const name = trim(g('name')); if (!name) continue;
        out.adh.add(norm(name));
        out.adhList.push({ name, key: nameKey(name), siret: trim(g('siret')), group: trim(g('group')), from: toDate(g('from')), to: toDate(g('to')), actif: trim(g('actif')) });
      }
      out.adhCols = h ? Object.keys(h.map) : [];
    }
    return out;
  }

  const nameKey = (s) => norm(s).replace(/[^a-z0-9 ]/g, ' ').replace(/\b(sas|sasu|sarl|sa|snc|eurl|sci|ste|societe|ets|etablissements|groupe|group|transports?|the|et|de|du|des|la|le|les)\b/g, ' ').replace(/\s+/g, ' ').trim();
  const sameName = (a, b) => { const x = nameKey(a), y = nameKey(b); if (!x || !y) return false; if (x === y || x.startsWith(y + ' ') || y.startsWith(x + ' ')) return true; const tx = new Set(x.split(' ').filter((t) => t.length > 2)), ty = y.split(' ').filter((t) => t.length > 2); const common = ty.filter((t) => tx.has(t)).length; return common >= Math.max(1, Math.min(tx.size, ty.length) - 0) && common >= 1 && common / Math.max(tx.size, ty.length) >= 0.5; };

  function findAdherent(cust, client, date) {
    if (!cust || !cust.adhList || !cust.adhList.length || !client) return null;
    const hits = cust.adhList.filter((a) => sameName(a.name, client));
    if (!hits.length) return { found: false };
    const active = (a) => { if (/inactif|sorti|r[ée]sili|non/i.test(a.actif || '')) return false; if (date && a.from && date < a.from) return false; if (date && a.to && date > a.to) return false; return true; };
    const ok = hits.find(active);
    return { found: true, adh: ok || hits[0], active: !!ok };
  }

  const codeOf = (s) => { const t = trim(s).toUpperCase(); let m = t.match(/\b[O0]([BDSTU])\s*20(\d{2})\s+(\d{2})\b/); if (m) return `O${m[1]}${m[2]}-${m[3]}`; m = t.match(/\b[O0]([BDSTU])\s*(\d{2})\s*[-_ ]\s*(\d{2})\b/); if (m) return `O${m[1]}${m[2]}-${m[3]}`; m = t.match(/\bP(\d{6})\b/); return m ? `P${m[1]}` : null; };
  async function readGLHistory(gl, N) {
    const out = { file: gl && gl.file, byChassis: new Map(), sheets: [], errors: [] };
    if (!gl || !gl.data) { out.errors.push('GL du compte absent du dossier GL : historique comptable non disponible.'); return out; }
    let wb; try { wb = await load({ name: gl.file, data: gl.data }); } catch (e) { out.errors.push('GL illisible : ' + e.message); return out; }
    const tabs = [String(N), String(N - 1)];
    for (const y of tabs) {
      const ws = wb.worksheets.find((w) => trim(w.name) === y) || wb.worksheets.find((w) => new RegExp('(^|\\D)' + y + '(\\D|$)').test(w.name));
      if (!ws) continue;
      let hr = null, cc = null; const wdt = Math.min(width(ws), 60);
      for (let r = 1; r <= Math.min(ws.rowCount, 25) && !hr; r++) { const v = rowVals(ws, r, wdt).map(norm); const i = v.findIndex((x) => /^chass/.test(x)); if (i >= 0) { hr = r; cc = i + 1; } }
      if (!hr) continue;
      const hv = rowVals(ws, hr, wdt).map((x) => trim(x));
      const months = []; hv.forEach((x, i) => { if (/^20\d{2}(0[1-9]|1[0-2])$/.test(x.replace(/\.0$/, ''))) months.push({ c: i + 1, ym: x.replace(/\.0$/, '') }); });
      if (!months.length) continue;
      let cumulCol = null; if (months.length > 1 && months[months.length - 1].ym === months[months.length - 2].ym) cumulCol = months.pop().c;
      const opening = months.length && +months[0].ym < +y * 100 + 1 ? months.shift() : null;
      const after = (cumulCol || months[months.length - 1].c) + 1;
      let comCol = hv.findIndex((x, i) => i + 1 >= after && /remarque|comment|note|explanation/i.test(x)); comCol = comCol >= 0 ? comCol + 1 : after;
      out.sheets.push(ws.name);
      for (let r = hr + 1; r <= ws.rowCount; r++) {
        const row = ws.getRow(r); const ch = chassisKey(cv(row.getCell(cc))); if (!isChassis(ch)) continue;
        const rec = out.byChassis.get(ch) || { prov: 0, paid: 0, moves: [], comments: [], balance: null, years: [] };
        const com = trim(cv(row.getCell(comCol))); if (com && !rec.comments.includes(com)) rec.comments.push(com);
        for (const m of months) { const a = num(cv(row.getCell(m.c))); if (!a) continue; rec.moves.push({ ym: m.ym, amt: a, code: a > 0 ? codeOf(com) : null }); }
        const op = opening ? num(cv(row.getCell(opening.c))) || 0 : 0; rec['open' + y] = op;
        if (y === String(N)) { const cu = cumulCol ? num(cv(row.getCell(cumulCol))) : null; rec.balance = cu != null ? cu : r2(op + months.reduce((t, m) => t + (num(cv(row.getCell(m.c))) || 0), 0)); }
        rec.years.push(y); out.byChassis.set(ch, rec);
      }
    }

    for (const rec of out.byChassis.values()) {
      rec.moves.sort((a, b) => a.ym.localeCompare(b.ym));
      const firstOpen = rec['open' + (N - 1)] != null ? rec['open' + (N - 1)] : rec['open' + N] || 0;
      rec.prov = r2(rec.moves.filter((m) => m.amt < 0).reduce((t, m) => t - m.amt, 0) + Math.max(0, -firstOpen));
      rec.paid = r2(rec.moves.filter((m) => m.amt > 0).reduce((t, m) => t + m.amt, 0) + Math.max(0, firstOpen));
      if (rec.balance == null) rec.balance = r2(-rec.prov + rec.paid);
    }
    if (!out.sheets.length) out.errors.push(`GL ${gl.file} : onglets ${tabs.join(' / ')} ou colonnes mois introuvables.`);
    return out;
  }

  const suffix = (c) => { const m = chassisKey(c).match(/(\d{6})$/); return m ? m[1] : null; };
  function indexer(keys) { const bySuf = new Map(); for (const k of keys) { const sx = suffix(k); if (sx) { if (!bySuf.has(sx)) bySuf.set(sx, []); bySuf.get(sx).push(k); } } return bySuf; }
  function lookup(map, bySuf, ch) {
    if (!map || !ch) return { key: null };
    if (map.has(ch)) return { key: ch };
    const sx = suffix(ch); const c = sx && bySuf ? bySuf.get(sx) || [] : [];
    if (c.length === 1) return { key: c[0], bySuffix: true };
    if (c.length > 1) return { key: null, ambiguous: c };
    return { key: null };
  }
  function provisionsFromPart1(S, acc) {

    if (!S || !S.vierge) return null;
    const m = new Map();
    for (const x of S.vierge.master) if (x.acc === acc) m.set(x.chassis, r2((m.get(x.chassis) || 0) + x.amt));
    return m;
  }

  const isPaid = (st) => /pay[ée]|paid|en\s*paiement/i.test(st || '') && !/attente/i.test(st || '');
  function checkPushLine(l, L, add, amt, cn, push, idx) {
    const h = lookup(push.byChassis, idx, l.chassis);
    if (!h.key) { add('BLOQUÉ', 'châssis absent de BASE PUSH : aucun push enregistré'); return; }
    const recs = push.byChassis.get(h.key); const budget = (l.budget || cn.budget || '').toUpperCase(); const dem = l.demande || cn.demande;
    const onB = budget ? recs.filter((r) => r.budget === budget) : recs;
    L.push = recs;
    if (!onB.length) { add('BLOQUÉ', `pas de push sur le budget ${budget} pour ce châssis (budget(s) : ${[...new Set(recs.map((r) => r.budget || '?'))].join(', ')})`); return; }
    const here = onB.filter((r) => r.demande === dem), prev = onB.filter((r) => r.demande && r.demande !== dem);
    const prevPaid = prev.filter((r) => isPaid(r.statut));
    L.alreadyBase = r2(prevPaid.reduce((t, r) => t + Math.abs(r.prime || 0), 0));
    if (prevPaid.length) add('BLOQUÉ', `push ${budget} déjà ${prevPaid.map((r) => `${/attente/i.test(r.statut) ? '' : r.statut.toLowerCase()} dans ${r.demande} (${r.dossier || '?'}, ${fmt(r.prime)} €${r.frm ? ', ' + r.frm : ''})`).join(' ; ')} : double paiement`);
    else if (prev.length && !here.length) add('À VÉRIFIER', `ce push est rattaché à la demande ${[...new Set(prev.map((r) => r.demande))].join(', ')} dans BASE PUSH, pas à ${dem || 'cette demande'}`);
    const rec = here[0] || onB[0]; L.baseAmt = rec.prime != null ? Math.abs(rec.prime) : null; L.baseRec = rec;
    if (here.some((r) => isPaid(r.statut)) && !prevPaid.length && cn.replay) L.reasons.push(`mode test : déjà « ${here.find((r) => isPaid(r.statut)).statut} » pour ${dem}, statut ignoré`);
    else if (here.some((r) => isPaid(r.statut)) && !prevPaid.length) add('À VÉRIFIER', `déjà marqué « ${here.find((r) => isPaid(r.statut)).statut} » dans BASE PUSH pour ${dem} : demande déjà traitée ?`);
    if (rec.prime != null && amt != null && !eq(Math.abs(rec.prime), amt)) add('À VÉRIFIER', `montant ${fmt(amt)} € ≠ prime du budget ${fmt(rec.prime)} €`);
    const forced = /^yes/i.test(rec.forcer || l.forcer || '');
    const out = [];
    const chk = (d, f, u, lab) => { if (!d) return; if ((f && d < f) || (u && d > u)) out.push(`${lab} ${dfr(d)} hors période (${dfr(f)} → ${dfr(u)})`); };
    chk(rec.oi, rec.oiF, rec.oiU, 'commande'); chk(rec.pd, rec.pdF, rec.pdU, 'production'); chk(rec.im, rec.imF, rec.imU, 'immatriculation');
    if (out.length && !forced) add('BLOQUÉ', `${out.join(', ')} et pas de forçage (FORCER STA)`);
    else if (forced) { if (!rec.rem && !l.comment) add('À VÉRIFIER', `forcé (FORCER STA = YES) sans remarque justificative${out.length ? ' : ' + out.join(', ') : ''}`); else L.reasons.push(`forcé : ${rec.rem || l.comment}${out.length ? ' (' + out.join(', ') + ')' : ''}`); }
    if (rec.ok && !/^ok$/i.test(rec.ok) && !forced) add('BLOQUÉ', `budget refusé (BUDGET OK = ${rec.ok})`);
    const ec = rec.prod && push.enCours.get(String(rec.prod));
    if (ec && ec.some((d) => d && d !== dem) && !prevPaid.length) add('BLOQUÉ', `production ${rec.prod} déjà en cours de paiement dans ${[...new Set(ec.filter((d) => d && d !== dem))].join(', ')}`);
    const others = recs.filter((r) => r.budget && r.budget !== budget);
    if (others.length) L.reasons.push(`cumul avec ${others.map((r) => `${r.ope || r.budget} (${fmt(r.prime)} €, ${r.statut || '?'})`).join(', ')}`);
  }
  function pushGlobalChecks(res, cn, push) {
    const byB = new Map();
    res.lines.forEach((l) => { const b = (l.budget || cn.budget || '').toUpperCase(); if (b) byB.set(b, (byB.get(b) || new Set()).add(l.chassis)); });
    for (const [b, chs] of byB) {
      const f = push.follow.get(b); if (!f) { res.checks.push({ name: `Budget ${b}`, ok: false, expl: 'budget absent de FOLLOW UP STA' }); continue; }
      let paid = 0; for (const [ch, recs] of push.byChassis) if (!chs.has(ch) && recs.some((r) => r.budget === b && isPaid(r.statut))) paid++;
      const tot = paid + chs.size;
      res.checks.push({ name: `Plafond ${f.ope || b} (${b})`, ok: f.max == null || tot <= f.max, expl: `${paid} châssis déjà payés ou en paiement + ${chs.size} demandés = ${tot} pour un maximum de ${f.max ?? '?'} (prime ${fmt(f.prime)} €)` });
      if (/clos/i.test(f.statut)) res.checks.push({ name: `Statut du budget ${b}`, ok: false, expl: `budget « ${f.statut} » dans FOLLOW UP STA : plus de paiement prévu` });
    }
  }

  function checkCreditNote(cn, ctx) {
    const { S, acc, bemod, push } = ctx;

    const other = push ? null : ctx.other, cust = push ? null : ctx.cust;
    const custInfo = ctx.cust || null;
    const glh = ctx.glh && ctx.glh.byChassis && ctx.glh.byChassis.size ? ctx.glh : null;
    const glIdx = glh ? indexer(glh.byChassis.keys()) : null;
    const expSet = S && S.exp && S.exp.rows ? new Set(S.exp.rows.map((r) => chassisKey(r.chassis))) : null;
    const period = S && S.period;
    let prov = provisionsFromPart1(S, acc);
    const noProv = prov && !prov.size; if (noProv) prov = null;
    const pushIdx = push ? indexer(push.byChassis.keys()) : null;
    const provIdx = prov ? indexer(prov.keys()) : null;
    const otherIdx = other ? indexer(other.byChassis.keys()) : null;
    const custIdx = cust ? indexer(cust.byChassis.keys()) : null;
    const res = { demande: cn.demande, acc, lines: [], checks: [], file: cn.file, replay: !!cn.replay };

    if (cn.demande && acc !== '28306' && /^O[BDSTU]/.test(cn.demande)) res.checks.push({ name: 'Compte choisi', ok: false, expl: `La demande ${cn.demande} est un BNS OTHER (payé via le 28506) : contrôlez-la sur le 28306, pas sur le ${acc}.` });

    const seen = new Map();
    cn.lines.forEach((l, i) => { if (l.chassis) { if (!seen.has(l.chassis)) seen.set(l.chassis, []); seen.get(l.chassis).push(i); } });
    for (const [i, l] of cn.lines.entries()) {
      const L = Object.assign({}, l, { status: 'OK', reasons: [], infos: [], provision: null, already: [] });
      const add = (st, why) => { L.reasons.push(why); if (st === 'BLOQUÉ' || (st === 'À VÉRIFIER' && L.status === 'OK')) L.status = st; };
      const amt = l.amount == null ? null : Math.abs(l.amount);
      if (amt == null) add('À VÉRIFIER', 'montant illisible');
      if (!l.chassis) add('À VÉRIFIER', 'pas de n° de châssis : double paiement impossible à vérifier');
      else {

        const dup = seen.get(l.chassis);
        if (dup.length > 1) {
          const others = dup.filter((j) => j !== i).map((j) => cn.lines[j]);
          const sameFrm = others.some((o) => o.frm && o.frm === l.frm);
          if (sameFrm || others.every((o) => !o.frm && !l.frm)) add('BLOQUÉ', `châssis présent ${dup.length} fois dans la demande${l.frm ? ' avec le même FRM' : ''} : doublon`);
          else add('À VÉRIFIER', `châssis présent ${dup.length} fois dans la demande (FRM différents : ${[l.frm, ...others.map((o) => o.frm)].filter(Boolean).join(', ')}) : deux supports ou un doublon ?`);
        }
        if (push) checkPushLine(l, L, add, amt, cn, push, pushIdx);

        const oh = lookup(other && other.byChassis, otherIdx, l.chassis);
        if (other && other.rows && !oh.key) add('À VÉRIFIER', 'châssis absent de la base BNS OTHER (BD BNS OTH) : provision BNS OTHER non retrouvée');
        if (oh.key) {
          const recs = other.byChassis.get(oh.key);
          const paid = (p) => /pay[ée]|paid/i.test(p.statut) && !/attente/i.test(p.statut);
          const enPaie = (p) => /en\s*paiement/i.test(p.statut);
          const prevs = recs.filter((p) => p.demande && p.demande !== cn.demande);
          const here = recs.filter((p) => !p.demande || p.demande === cn.demande);
          L.already = prevs; L.bd = recs;
          const prevPaid = prevs.filter((p) => paid(p) || enPaie(p));
          if (prevPaid.length) add('BLOQUÉ', `déjà ${prevPaid.some(enPaie) ? 'en paiement' : 'payé'} dans ${[...new Set(prevPaid.map((p) => p.demande))].join(', ')} (${prevPaid.map((p) => `${fmt(p.amount)} €, ${p.statut || 'statut ?'}${p.frm ? ', ' + p.frm : ''}`).join(' ; ')}) : double paiement`);
          else if (prevs.length && !here.length) add('À VÉRIFIER', `rattaché à la demande ${[...new Set(prevs.map((p) => p.demande))].join(', ')} dans la base BNS OTHER, pas à ${cn.demande || 'cette demande'}`);
          else if (prevs.length && !other.statutCol) {
            const same = prevs.filter((p) => p.amount != null && eq(Math.abs(p.amount), amt));
            if (same.length) add('BLOQUÉ', `déjà demandé dans ${[...new Set(same.map((p) => p.demande))].join(', ')} pour le même montant`);
            else add('À VÉRIFIER', `déjà présent dans ${[...new Set(prevs.map((p) => p.demande))].join(', ')} (montant ${prevs.map((p) => fmt(p.amount)).join(', ')} €)`);
          }
          const herePaid = here.filter((p) => paid(p) || enPaie(p));
          if (herePaid.length && !prevPaid.length && cn.replay) L.reasons.push(`mode test : déjà « ${herePaid[0].statut} » pour ${cn.demande}, statut ignoré`);
          else if (herePaid.length && !prevPaid.length) add('À VÉRIFIER', `déjà marqué « ${herePaid[0].statut} » dans la base pour ${cn.demande || 'cette demande'} : demande déjà traitée ?`);
          if (here.length > 1) { const frms = [...new Set(here.map((p) => p.frm).filter(Boolean))]; add('À VÉRIFIER', `châssis ${here.length} fois dans la base pour ${cn.demande || 'cette demande'}${frms.length > 1 ? ` (FRM ${frms.join(', ')})` : ''} : vérifier qu'il n'est payé qu'une fois`); }
          const ref = here.find((p) => p.amount != null); if (ref) { L.baseAmt = Math.abs(ref.amount); L.baseRec = ref; } else L.baseRec = recs[0];
          L.alreadyBase = r2(prevPaid.reduce((t, p) => t + Math.abs(p.amount || 0), 0));
          if (ref && amt != null && !eq(Math.abs(ref.amount), amt)) add('À VÉRIFIER', `montant demandé ${fmt(amt)} € ≠ BNS OTHER de la base ${fmt(Math.abs(ref.amount))} €`);
          const prod = l.vob || (ref && ref.prod) || (recs[0] && recs[0].prod);
          if (prod && other.derog && other.derog.has(String(prod))) {
            if (/^OD/i.test(cn.demande || '')) add('À VÉRIFIER', `production ${prod} toujours dans l'onglet DEROGATION : autorisation de paiement obtenue ? (si oui, la retirer de l'onglet)`);
            else add('BLOQUÉ', `production ${prod} en dérogation (onglet DEROGATION) : ne doit pas être payée sans autorisation`);
          }
          if (prod && other.enCours && other.enCours.has(String(prod)) && !herePaid.length) add('BLOQUÉ', `production ${prod} déjà « en cours de paiement » (onglet EN COURS DE PAIEMENT)`);
          if (prod && other.dossier && other.dossier.has(String(prod)) && cn.demande && other.dossier.get(String(prod)) !== cn.demande) add('À VÉRIFIER', `production ${prod} reportée au dossier ${other.dossier.get(String(prod))} (onglet NUM DOSSIER)`);
        }

        const gh = glh ? lookup(glh.byChassis, glIdx, l.chassis) : {};
        const G = gh.key ? glh.byChassis.get(gh.key) : null; L.gl = G;
        if (G) {
          const pays = G.moves.filter((m) => m.amt > 0 && !(cn.replay && m.code && m.code === cn.demande));
          L.glPaid = r2(pays.reduce((t, m) => t + m.amt, 0)); L.glPays = pays;
          L.glBalance = cn.replay ? r2(G.balance - G.moves.filter((m) => m.amt > 0 && m.code && m.code === cn.demande).reduce((t, m) => t + m.amt, 0)) : G.balance;
        }
        const payTxt = (ps) => ps.map((m) => `${fmt(m.amt)} € en ${m.ym.slice(0, 4)}-${m.ym.slice(4)}${m.code ? ' (' + m.code + ')' : ''}`).join(', ');

        const br = L.baseRec;
        const notInvoiced = (br && (/orderboard/i.test(br.event || '') || (br.inv === null && !l.invdate)));

        if (prov) {
          const ph = lookup(prov, provIdx, l.chassis);
          const p = ph.key ? prov.get(ph.key) : null; L.provision = p; if (ph.key && ph.key !== l.chassis) L.matched = ph.key;
          if (ph.ambiguous) add('À VÉRIFIER', `n° court ${l.chassis} : plusieurs châssis possibles dans le Master (${ph.ambiguous.join(', ')})`);
          else if (p == null || eq(p, 0)) {
            if (G && L.glPaid > 0 && Math.abs(L.glBalance) <= TOL) add('BLOQUÉ', `déjà payé en comptabilité : provision ${fmt(G.prov)} € soldée dans le GL ${acc} (${payTxt(L.glPays)}) : double paiement`);
            else if (G && L.glBalance < -TOL) add('À VÉRIFIER', `absent du Master ${period || ''} mais solde GL ${fmt(L.glBalance)} € : Master et GL à rapprocher`);
            else if (notInvoiced) add('BLOQUÉ', `camion pas encore facturé (non livré)${/orderboard/i.test(br.event || '') ? ' : commande ORDERBOARD' : ''} : aucune provision, paiement impossible`);
            else if (expSet && expSet.has(chassisKey(L.matched || l.chassis))) add('À VÉRIFIER', `facturé ce mois (EXP100) mais pas encore provisionné dans le Master ${period || ''}`);
            else add('BLOQUÉ', `pas de provision sur le ${acc} à fin ${period || 'mois'} : camion pas encore facturé (livré) ou provision déjà soldée`);
          }
          else if (p > TOL) add('BLOQUÉ', `provision en position débitrice (${fmt(p)} €)`);
          else if (amt != null && amt - Math.abs(p) > TOL) add('BLOQUÉ', `montant demandé ${fmt(amt)} € > provision ${fmt(Math.abs(p))} €`);
          else if (amt != null && Math.abs(p) - amt > TOL) add('À VÉRIFIER', `paiement partiel : provision ${fmt(Math.abs(p))} €, reste ${fmt(Math.abs(p) - amt)} €`);
          if (p != null && !eq(p, 0) && G && L.glPaid > 0) L.infos.push(`déjà payé ${fmt(L.glPaid)} € en comptabilité (${payTxt(L.glPays)}), provision restante ${fmt(Math.abs(p))} €`);
        } else if (noProv) L.reasons.push(`provision non contrôlée : aucun châssis du ${acc} dans le Master`);
        else add('À VÉRIFIER', 'provision non contrôlée (partie 1 non lancée)');
        if (!prov && G && L.glPaid > 0 && Math.abs(L.glBalance) <= TOL) add('BLOQUÉ', `déjà payé en comptabilité : provision soldée dans le GL ${acc} (${payTxt(L.glPays)})`);
        if (!prov && notInvoiced) add('BLOQUÉ', 'camion pas encore facturé (non livré) : aucune provision, paiement impossible');

        const srcs = [['credit note', amt], ['Master', L.provision != null && !eq(L.provision, 0) ? Math.abs(L.provision) : null], [push ? 'BASE PUSH' : 'base BNS OTHER', L.baseAmt], ['GL', L.glBalance != null && L.glBalance < -TOL ? Math.abs(L.glBalance) : null]].filter((x) => x[1] != null && x[1] > 0);
        L.amounts = Object.fromEntries(srcs);
        if (srcs.length >= 2 && (L.amounts.Master != null || L.amounts.GL != null)) {
          L.concordant = srcs.every((x) => eq(x[1], srcs[0][1]));
          if (L.concordant) L.infos.push(`même montant partout : ${srcs.map((x) => x[0]).join(' = ')} = ${fmt(srcs[0][1])} €`);
          else if (L.amounts.GL != null && L.amounts.Master != null && !eq(L.amounts.GL, L.amounts.Master)) add('À VÉRIFIER', `montants différents : ${srcs.map((x) => `${x[0]} ${fmt(x[1])} €`).join(' · ')}`);
        }

        if (custInfo) {
          const ci = indexer(custInfo.byChassis.keys()); const chh = lookup(custInfo.byChassis, ci, l.chassis);
          const c = chh.key ? custInfo.byChassis.get(chh.key) : null; L.cust = c;
          const client = l.client || (L.baseRec && L.baseRec.client) || (c && c.adherent) || '';
          const date = l.invdate || (L.baseRec && L.baseRec.inv) || null;
          const a = findAdherent(custInfo, client, date) || (c && c.adherent ? findAdherent(custInfo, c.adherent, date) : null);
          L.adh = a; L.client = client;
          const strict = acc === '28305';
          const flag = (txt) => (strict ? add('À VÉRIFIER', txt) : L.infos.push(txt));
          if (strict && !c) add('BLOQUÉ', 'châssis absent du BNS CUST : pas de prime client enregistrée');
          if (c && c.adherent && client && !sameName(c.adherent, client)) flag(`client « ${client} » ≠ adhérent du BNS CUST « ${c.adherent} »`);
          if (a && a.found) {
            if (!a.active) flag(`adhérent « ${a.adh.name} » inactif à la date du camion${a.adh.to ? ' (sortie ' + fmtD(a.adh.to) + ')' : ''}`);
            else L.infos.push(`client adhérent${a.adh.group || (c && c.groupement) ? ' du groupement ' + (a.adh.group || c.groupement) : ''} : ${a.adh.name}${a.adh.siret ? ', SIRET ' + a.adh.siret : ''}`);
            if (c && c.groupement && a.adh.group && !sameName(c.groupement, a.adh.group)) flag(`groupement différent : BNS CUST « ${c.groupement} », onglet ADH « ${a.adh.group} »`);
          } else if (a && !a.found && (strict || c)) flag(`client « ${client} » introuvable dans l'onglet ADH (adhérents)`);
          if (c && c.prime && !strict) L.infos.push(`cumul avec une prime BNS CUST ${fmt(Math.abs(c.prime))} €${c.groupement ? ' (' + c.groupement + ')' : ''}`);
        }
      }
      if (!push && !l.comment && cn.cols && cn.cols.comment) add('À VÉRIFIER', 'pas de justificatif (commentaire vide : n° SDA ou mail de validation)');
      const onlyInfo = !L.reasons.length || L.reasons.every((x) => /^(cumul|forcé|provision non contrôlée : aucun|mode test)/.test(x));
      if (onlyInfo && L.infos.length) { L.reasons.push(...L.infos); L.infos = []; }
      if (L.infos.length) L.reasons.push(...L.infos);
      if (onlyInfo && !L.reasons.some((x) => /même montant/.test(x))) L.reasons.push(prov ? 'montant = provision' : push ? 'push conforme (budget, prime, périodes, pas de paiement antérieur)' : 'aucune anomalie détectée');
      if (L.matched) L.reasons.push(`rapproché du châssis ${L.matched}`);
      res.lines.push(L);
    }

    const sum = (f) => r2(res.lines.filter(f).reduce((t, l) => t + Math.abs(l.amount || 0), 0));
    res.total = sum(() => true);
    res.payable = sum((l) => l.status === 'OK');
    res.toCheck = sum((l) => l.status === 'À VÉRIFIER');
    res.blocked = sum((l) => l.status === 'BLOQUÉ');
    res.count = { OK: res.lines.filter((l) => l.status === 'OK').length, 'À VÉRIFIER': res.lines.filter((l) => l.status === 'À VÉRIFIER').length, 'BLOQUÉ': res.lines.filter((l) => l.status === 'BLOQUÉ').length };
    if (cn.headerTotal != null) res.checks.push({ name: 'Total du tableau = total annoncé dans l\'en-tête', ok: eq(cn.headerTotal, res.total), expl: `en-tête ${fmt(cn.headerTotal)} € · lignes ${fmt(res.total)} €` });
    if (push) pushGlobalChecks(res, cn, push);

    if (bemod && !bemod.errors.length) {
      const ok = eq(Math.abs(bemod.total), res.total);
      res.checks.push({ name: 'Total export BEMoD = total credit note', ok, expl: `BEMoD ${fmt(Math.abs(bemod.total))} € · credit note ${fmt(res.total)} €${ok ? '' : ` · écart ${fmt(Math.abs(bemod.total) - res.total)} €`}` });

      const label = new Map();
      const byD = (arr) => { const m = new Map(); for (const x of arr) { const k = norm(x.dealer); if (k) { if (!label.has(k)) label.set(k, trim(x.dealer)); m.set(k, r2((m.get(k) || 0) + Math.abs(x.amount || 0))); } } return m; };
      const a = byD(cn.lines), b = byD(bemod.lines);
      if (a.size && b.size) {
        const diffs = [...new Set([...a.keys(), ...b.keys()])].filter((k) => !eq(a.get(k) || 0, b.get(k) || 0));
        res.checks.push({ name: 'Montant par dealer : BEMoD = credit note', ok: !diffs.length, expl: diffs.length ? diffs.slice(0, 8).map((k) => `${label.get(k) || k} : CN ${fmt(a.get(k) || 0)} / BEMoD ${fmt(b.get(k) || 0)}`).join(' ; ') + (diffs.length > 8 ? '…' : '') : `${a.size} dealers identiques` });
      }
      const accs = [...new Set(bemod.lines.map((l) => l.account).filter(Boolean))];
      if (accs.length) res.checks.push({ name: 'Compte de l\'écriture BEMoD', ok: accs.every((x) => /285\d\d|284\d\d/.test(x)), expl: `compte(s) : ${accs.join(', ')}` });
    } else res.checks.push({ name: 'Total export BEMoD = total credit note', ok: null, expl: bemod ? bemod.errors.join(' ') : 'export BEMoD non fourni' });

    if (prov) {
      const chs = [...new Set(res.lines.map((l) => l.matched || l.chassis).filter(Boolean))];
      const provTot = r2(chs.reduce((t, c) => t + Math.abs(prov.get(c) || 0), 0));
      res.checks.push({ name: `Capacité à payer sur le ${acc}`, ok: res.total - provTot <= TOL, expl: `provision des ${chs.length} châssis demandés ${fmt(provTot)} € · demandé ${fmt(res.total)} €` });
    }

    if (S && S.vierge) {
      const ao = S.vierge.ao && S.vierge.ao.rows ? S.vierge.ao.rows[acc] : null;
      const aoBal = ao && ao.bal && ao.bal[S.period] != null ? ao.bal[S.period] : null;
      const mTot = r2(S.vierge.master.filter((x) => x.acc === acc).reduce((t, x) => t + x.amt, 0));
      const provAcc = aoBal != null ? aoBal : mTot;
      const base = push ? push.byChassis : other ? other.byChassis : null;
      let enCours = 0, enCoursN = 0; const enCoursD = new Set();
      if (base && prov) for (const [ch, recs] of base) for (const r of recs) {
        if (!/en\s*paiement/i.test(r.statut || '') || !r.demande || r.demande === cn.demande) continue;
        const ph = lookup(prov, provIdx, ch); if (!ph.key || eq(prov.get(ph.key) || 0, 0)) continue;
        enCours += Math.abs(r.amount != null ? r.amount : r.prime || 0); enCoursN++; enCoursD.add(r.demande);
      }
      const linked = S.pairs && S.pairs[acc] ? S.pairs[acc].linked : null;
      const reste = r2(Math.abs(provAcc) - enCours - res.total);
      res.capacity = { acc, period: S.period, provAcc: r2(provAcc), aoBal, masterTotal: mTot, enCours: r2(enCours), enCoursN, enCoursD: [...enCoursD].sort(), demande: res.total, payable: res.payable, reste, linked, paidThisMonth: linked && S.rvx && S.rvx.movByAcc ? r2(S.rvx.movByAcc[linked] || 0) : null, provChassis: res.checks.find((c) => /^Capacité à payer/.test(c.name)) };
      res.checks.push({ name: `Capacité du compte ${acc} (provisions fin ${S.period})`, ok: reste >= -TOL, expl: `provisions du compte ${fmt(Math.abs(provAcc))} €${aoBal != null ? ' (Account Overview)' : ' (Master)'} − déjà en cours de paiement ${fmt(enCours)} € (${enCoursN} ligne(s)${enCoursD.size ? ' : ' + [...enCoursD].slice(0, 6).join(', ') : ''}) − demandé ${fmt(res.total)} € = reste ${fmt(reste)} €` });
    }

    {
      const base = push ? push.byChassis : other ? other.byChassis : null; const hist = new Map();
      const H = (d) => { if (!hist.has(d)) hist.set(d, { demande: d, n: 0, amt: 0, st: {}, gl: 0, glN: 0, vd: 0 }); return hist.get(d); };
      if (base) for (const recs of base.values()) for (const r of recs) { if (!r.demande || !/^(O[BDSTU]\d{2}-\d{2}|P\d{6})$/.test(r.demande)) continue; const h = H(r.demande); h.n++; const a = Math.abs(r.amount != null ? r.amount : r.prime || 0); h.amt += a; if (isPaid(r.statut)) h.paidAmt = (h.paidAmt || 0) + a; const st = r.statut || '?'; h.st[st] = (h.st[st] || 0) + 1; }

      const sk = (d) => { const m = d.match(/^O([BDSTU])(\d{2})-(\d{2})$/); if (m) return m[2] + m[3] + '0' + m[1]; const q = d.match(/^P(\d{4})(\d{2})$/); return q ? q[1] + '1' + q[2] : d; };
      if (base) for (const [ch, recs] of base) {
        const byD = new Map(); for (const r of recs) if (r.demande) { if (!byD.has(r.demande)) byD.set(r.demande, []); byD.get(r.demande).push(r); }
        for (const [d, rs] of byD) if (rs.length > 1 && hist.has(d)) { const h = hist.get(d); const a = Math.abs(rs[0].amount != null ? rs[0].amount : rs[0].prime || 0); if (rs.every((r) => eq(Math.abs(r.amount != null ? r.amount : r.prime || 0), a))) { h.dupAmt = (h.dupAmt || 0) + a * (rs.length - 1); h.dupN = (h.dupN || 0) + rs.length - 1; } }
        const gx = glh && glh.byChassis.get(ch); if (!gx) continue;
        const pays = gx.moves.filter((m) => m.amt > 0).map((m) => ({ ...m, used: false }));
        for (const p of pays) if (p.code && byD.has(p.code)) { const h = H(p.code); h.gl += p.amt; h.glN++; p.used = true; }
        const need = [...byD.keys()].filter((d) => !pays.some((p) => p.used && p.code === d) && byD.get(d).some((r) => isPaid(r.statut))).sort((x, y) => sk(x).localeCompare(sk(y)));
        for (const d of need) { const r0 = byD.get(d)[0]; const a = Math.abs(r0.amount != null ? r0.amount : r0.prime || 0); const p = pays.find((q) => !q.used && !q.code && eq(q.amt, a)) || pays.find((q) => !q.used && !q.code); if (p) { const h = H(d); h.gl += p.amt; h.glN++; p.used = true; } }
        for (const p of pays) if (!p.used && p.code && !byD.has(p.code)) { const h = H(p.code); h.gl += p.amt; h.glN++; }
      } else if (glh) for (const rec of glh.byChassis.values()) for (const m of rec.moves) if (m.code && m.amt > 0) { const h = H(m.code); h.gl += m.amt; h.glN++; }
      const linked = S && S.pairs && S.pairs[acc] ? S.pairs[acc].linked : null;
      if (S && S.vd5a && S.vd5a.rows) for (const v of S.vd5a.rows) if ((v.acc === acc || v.acc === linked) && v.code) { const c = codeOf(v.code); if (c) H(c).vd += v.amt; }
      const sortKey = (d) => { const m = d.match(/^O([BDSTU])(\d{2})-(\d{2})$/); if (m) return m[2] + m[3] + '0' + m[1]; const q = d.match(/^P(\d{4})(\d{2})$/); return q ? q[1] + '1' + q[2] : d; };
      res.history = [...hist.values()].map((h) => {
        h.amt = r2(h.amt); h.gl = r2(h.gl); h.vd = r2(h.vd); h.dupAmt = r2(h.dupAmt || 0);
        const paid = h.st['Payé'] || h.st['Paye'] || 0, inPay = Object.entries(h.st).filter(([k]) => /en\s*paiement/i.test(k)).reduce((t, [, v]) => t + v, 0), wait = Object.entries(h.st).filter(([k]) => /attente/i.test(k)).reduce((t, [, v]) => t + v, 0);
        h.current = h.demande === cn.demande;
        if (!h.n) h.rappro = glh ? 'en comptabilité seulement (absente de la base)' : '';
        else if (paid && paid === h.n) h.rappro = !glh ? 'payée (comptabilité non disponible)' : eq(h.gl, h.amt) ? 'OK : payé = comptabilisé' : h.dupAmt && eq(h.gl, h.amt - h.dupAmt) ? `OK : payé une seule fois (${h.dupN} ligne(s) en double dans la base, ${fmt(h.dupAmt)} €, non payées deux fois)` : h.gl ? `écart ${fmt(h.gl - h.amt)} € (comptabilisé ${fmt(h.gl)} €)${h.dupAmt ? ` · dont ${fmt(h.dupAmt)} € de lignes en double dans la base` : ''}` : 'payée mais non retrouvée dans le GL';
        else if (inPay) h.rappro = h.gl ? `en paiement · déjà comptabilisé ${fmt(h.gl)} €` : 'en paiement (pas encore comptabilisée)';
        else if (wait === h.n) h.rappro = h.gl ? `à payer mais déjà ${fmt(h.gl)} € comptabilisés : à vérifier` : 'à payer';
        else if (paid && glh) { const pa = r2(h.paidAmt || 0); h.rappro = eq(h.gl, pa) ? `OK pour les ${paid} ligne(s) payées (${fmt(pa)} €) · ${h.n - paid} ligne(s) encore à payer (${fmt(r2(h.amt - pa))} €)` : `lignes payées ${fmt(pa)} € · comptabilisé ${fmt(h.gl)} € : écart ${fmt(r2(h.gl - pa))} €`; }
        else h.rappro = 'statuts mélangés';
        h.ok = /^OK|^à payer$|^en paiement|^payée \(/.test(h.rappro) || h.rappro === '';
        return h;
      }).sort((a, b) => sortKey(b.demande).localeCompare(sortKey(a.demande)));
      const bad = res.history.filter((h) => !h.ok && h.n);
      if (glh && res.history.length) res.checks.push({ name: 'Rapprochement des demandes : base ↔ comptabilité (GL)', info: true, ok: !bad.length, expl: bad.length ? `${bad.length} demande(s) en écart : ${bad.slice(0, 5).map((h) => `${h.demande} (${h.rappro})`).join(' ; ')}` : `${res.history.filter((h) => h.n).length} demandes rapprochées` });
      const alreadyN = res.lines.filter((l) => l.glPaid > 0 || l.alreadyBase > 0).length;
      res.checks.push({ name: 'Déjà payé sur les châssis demandés', ok: !res.lines.some((l) => /double paiement|déjà payé en comptabilité|déjà payé dans|déjà en paiement/.test(l.reasons.join(' '))), expl: `${alreadyN} châssis avec un paiement antérieur (base ou GL) · ${fmt(r2(res.lines.reduce((t, l) => t + (l.glPaid || 0), 0)))} € déjà comptabilisés sur ces châssis` });
      const conc = res.lines.filter((l) => l.concordant === true).length, disc = res.lines.filter((l) => l.concordant === false).length;
      res.checks.push({ name: 'Même montant à payer partout (credit note, Master, base, GL)', ok: disc === 0 ? (conc ? true : null) : false, expl: `${conc} châssis concordants · ${disc} en écart · ${res.lines.length - conc - disc} non comparables` });
      if (custInfo) { const adhOk = res.lines.filter((l) => l.adh && l.adh.found && l.adh.active).length, adhKo = res.lines.filter((l) => l.adh && (!l.adh.found || !l.adh.active)).length; res.checks.push({ name: 'Association client ↔ adhérent (BNS CUST, onglet ADH)', ok: acc === '28305' ? adhKo === 0 : null, expl: `${adhOk} client(s) reconnu(s) comme adhérent actif · ${adhKo} non trouvé(s) ou inactif(s)${custInfo.adhList && custInfo.adhList.length ? ` · ${custInfo.adhList.length} adhérents dans l'onglet ADH` : ' · onglet ADH non lu'}` }); }
    }
    res.verdict = res.count['BLOQUÉ'] === res.lines.length ? 'On ne peut pas payer'
      : res.count['BLOQUÉ'] || res.count['À VÉRIFIER'] ? `On peut payer ${fmt(res.payable)} € sauf ${res.count['BLOQUÉ'] + res.count['À VÉRIFIER']} ligne(s) (${fmt(res.blocked)} € bloqués, ${fmt(res.toCheck)} € à vérifier)`
      : 'On peut payer';
    res.verdictLevel = res.count['BLOQUÉ'] === res.lines.length ? 'ko' : res.count['BLOQUÉ'] || res.count['À VÉRIFIER'] ? 'warn' : 'ok';
    if (res.checks.some((c) => c.ok === false && !c.info) && res.verdictLevel === 'ok') { res.verdictLevel = 'warn'; res.verdict += ' — mais un contrôle global est en écart (voir ci-dessous)'; }
    return res;
  }

  async function exportPayments(res, who) {
    const wb = new ExcelJS.Workbook();
    const navy = 'FF14305C', white = 'FFFFFFFF';
    const fill = (a) => ({ type: 'pattern', pattern: 'solid', fgColor: { argb: a } });
    const head = (ws, r, vals) => { const row = ws.getRow(r); vals.forEach((v, i) => { const c = row.getCell(i + 1); c.value = v; c.font = { bold: true, color: { argb: white } }; c.fill = fill(navy); c.alignment = { wrapText: true, vertical: 'middle' }; }); };
    const w1 = wb.addWorksheet('Synthèse');
    w1.getCell('A1').value = `Contrôle de la credit note ${res.demande || ''} – compte ${res.acc}`; w1.getCell('A1').font = { bold: true, size: 13, color: { argb: navy } };
    w1.getCell('A2').value = `Préparé le ${new Date().toLocaleString('fr-FR')}${who ? ' – contrôleuse : ' + who : ''} · fichier : ${res.file}`;
    w1.getCell('A4').value = res.verdict; w1.getCell('A4').font = { bold: true, size: 12, color: { argb: res.verdictLevel === 'ok' ? 'FF2E7D32' : res.verdictLevel === 'warn' ? 'FFB45309' : 'FFE2353B' } };
    head(w1, 6, ['', 'Lignes', 'Montant (€)']);
    [['Total de la credit note', res.lines.length, res.total], ['Payable (OK)', res.count.OK, res.payable], ['À vérifier', res.count['À VÉRIFIER'], res.toCheck], ['Bloqué', res.count['BLOQUÉ'], res.blocked]].forEach((x, i) => { const row = w1.getRow(7 + i); row.values = x; row.getCell(3).numFmt = '#,##0.00'; });
    head(w1, 12, ['Contrôle global', 'Résultat', 'Détail']);
    res.checks.forEach((c, i) => { const row = w1.getRow(13 + i); row.values = [c.name, c.ok == null ? 'non fait' : c.ok ? 'OK' : 'KO', c.expl]; row.getCell(2).fill = fill(c.ok == null ? 'FFD9D9D9' : c.ok ? 'FF5FAF5F' : 'FFE2353B'); });
    w1.getCell(`A${14 + res.checks.length}`).value = 'L\'outil prépare et contrôle : il ne paye rien. Décision et validation : la contrôleuse.'; w1.getCell(`A${14 + res.checks.length}`).font = { italic: true };
    [44, 14, 90].forEach((w, i) => (w1.getColumn(i + 1).width = w));
    const w2 = wb.addWorksheet('Détail par châssis');
    head(w2, 1, ['Ligne CN', 'Châssis', 'Client', 'Adhérent / groupement', 'Dealer', 'Montant demandé', 'Provision Master (partie 1)', 'Montant base (BNS OTHER / PUSH)', 'Solde GL', 'Déjà payé (GL)', 'Déjà payé (base, autres demandes)', 'Même montant partout ?', 'Statut', 'Raison', 'FRM', 'Commentaire / justificatif', 'Déjà demandé dans']);
    res.lines.forEach((l, i) => {
      const row = w2.getRow(2 + i);
      const adh = l.adh && l.adh.found ? `${l.adh.adh.name}${l.adh.adh.group ? ' / ' + l.adh.adh.group : ''}${l.adh.active ? '' : ' (inactif)'}` : l.cust ? `${l.cust.adherent || ''}${l.cust.groupement ? ' / ' + l.cust.groupement : ''}` : '';
      row.values = [l.row, (l.chassis || '(vide)') + (l.matched ? ' → ' + l.matched : ''), l.client || '', adh, l.dealer, l.amount, l.provision, l.baseAmt, l.glBalance, l.glPaid || null, l.alreadyBase || null, l.concordant == null ? '' : l.concordant ? 'oui' : 'non', l.status, l.reasons.join(' ; '), l.frm, l.comment, [...new Set((l.already || []).map((p) => p.demande))].join(', ')];
      [6, 7, 8, 9, 10, 11].forEach((c) => (row.getCell(c).numFmt = '#,##0.00'));
      row.getCell(13).fill = fill(l.status === 'OK' ? 'FF5FAF5F' : l.status === 'BLOQUÉ' ? 'FFE2353B' : 'FFF4A340'); row.getCell(13).font = { bold: true, color: { argb: white } };
      if (l.concordant === false) row.getCell(12).font = { bold: true, color: { argb: 'FFE2353B' } };
      row.alignment = { vertical: 'top', wrapText: true };
    });
    [9, 14, 24, 26, 22, 13, 14, 14, 13, 13, 14, 11, 12, 60, 12, 40, 18].forEach((w, i) => (w2.getColumn(i + 1).width = w));
    w2.autoFilter = { from: 'A1', to: 'Q1' }; w2.views = [{ state: 'frozen', ySplit: 1, xSplit: 2 }];
    if (res.capacity) {
      const c = res.capacity, w3 = wb.addWorksheet('Capacité');
      w3.getCell('A1').value = `Capacité à payer sur le ${c.acc} – provisions fin ${c.period}`; w3.getCell('A1').font = { bold: true, size: 13, color: { argb: navy } };
      w3.getCell('A2').value = 'Les camions sont facturés à la livraison : seule une provision enregistrée (camion facturé) peut être payée.'; w3.getCell('A2').font = { italic: true, size: 9 };
      head(w3, 4, ['', 'Montant (€)', 'Source']);
      [['Provisions du compte (solde du mois)', Math.abs(c.provAcc), c.aoBal != null ? 'Account Overview (partie 1)' : 'Master (partie 1)'],
       ['− Déjà en cours de paiement (autres demandes, pas encore comptabilisées)', c.enCours, `${c.enCoursN} ligne(s)${c.enCoursD.length ? ' : ' + c.enCoursD.join(', ') : ''}`],
       ['− Demandé dans cette credit note', c.demande, res.demande || ''],
       ['= Reste après paiement', c.reste, c.reste < 0 ? 'INSUFFISANT' : 'OK'],
       ['dont payable (lignes OK)', c.payable, ''],
       [`Paiements déjà passés ce mois sur le ${c.linked || 'compte lié'} (RVX5A)`, c.paidThisMonth, 'information']].forEach((v, k) => { const row = w3.getRow(5 + k); row.values = v; row.getCell(2).numFmt = '#,##0.00'; if (k === 3) row.font = { bold: true, color: { argb: c.reste < 0 ? 'FFE2353B' : 'FF2E7D32' } }; });
      [64, 18, 50].forEach((w, k) => (w3.getColumn(k + 1).width = w));
    }
    if (res.history && res.history.length) {
      const w4 = wb.addWorksheet('Rapprochement des demandes');
      head(w4, 1, ['Demande', 'Lignes (base)', 'Montant base (€)', 'Statuts dans la base', 'Comptabilisé GL (€)', 'Mouvement VD5A du mois (€)', 'Rapprochement']);
      res.history.forEach((h, k) => { const row = w4.getRow(2 + k); row.values = [h.demande + (h.current ? ' (cette demande)' : ''), h.n, h.amt, Object.entries(h.st).map(([a, b]) => `${a} ${b}`).join(', '), h.gl || null, h.vd || null, h.rappro]; [3, 5, 6].forEach((c) => (row.getCell(c).numFmt = '#,##0.00')); if (!h.ok) row.getCell(7).font = { color: { argb: 'FFE2353B' } }; if (h.current) row.font = { bold: true }; });
      [22, 12, 16, 34, 18, 18, 60].forEach((w, k) => (w4.getColumn(k + 1).width = w));
      w4.autoFilter = { from: 'A1', to: 'G1' }; w4.views = [{ state: 'frozen', ySplit: 1 }];
    }
    const buf = await wb.xlsx.writeBuffer();
    return { buf, fname: `Contrôle credit note ${res.demande || ''}.xlsx`.replace('  ', ' ') };
  }

  function buildSupports({ other, push, cust }) {
    const by = new Map();
    const get = (ch) => { if (!by.has(ch)) by.set(ch, { chassis: ch, prod: '', dealer: '', client: '', model: '', other: 0, otherN: 0, push: 0, pushN: 0, cust: 0, paid: 0, pending: 0, refused: 0, details: [], flags: [], orderboard: false }); return by.get(ch); };
    const st = (s) => (/pay[ée]|paid/i.test(s || '') && !/attente/i.test(s || '') ? 'payé' : /en\s*paiement/i.test(s || '') ? 'en paiement' : 'à payer');
    const otherRecs = other ? [...other.byChassis.entries(), ...Object.entries((other.noChassis || []).reduce((m, r) => ((m['VOB ' + r.prod] = m['VOB ' + r.prod] || []).push(r), m), {}))] : [];
    if (other) for (const [ch, recs] of otherRecs) {
      const x = get(ch);
      const seen = new Map();
      for (const r of recs) {
        const a = Math.abs(r.amount || 0); if (!a) continue;
        x.other += a; x.otherN++; const s = st(r.statut); if (s === 'à payer') x.pending += a; else x.paid += a;
        x.details.push(`BNS OTHER ${r.demande || '?'} ${fmt(a)} € (${s}${r.frm ? ', ' + r.frm : ''})`);
        const k = (r.demande || '') + '|' + a; seen.set(k, (seen.get(k) || 0) + 1);
        x.prod = x.prod || r.prod; x.dealer = x.dealer || r.dealer; x.client = x.client || r.client; x.model = x.model || r.model;
      }
      for (const [k, n] of seen) if (n > 1) x.flags.push(`BNS OTHER compté ${n} fois dans ${k.split('|')[0]} (même montant, FRM différents ?)`);
    }
    if (push) for (const [ch, recs] of [...push.byChassis.entries(), ...Object.entries(push.noChassis || {})]) {
      const x = get(ch);
      for (const r of recs) {
        const a = Math.abs(r.prime || 0); if (!a) continue;
        const forced = /^yes/i.test(r.forcer || '');
        if (r.ok && !/^ok$/i.test(r.ok) && !forced) { x.refused += a; x.flags.push(`push ${r.ope || r.budget} refusé (BUDGET OK = ${r.ok}), non compté`); continue; }
        x.push += a; x.pushN++; const s = st(r.statut); if (s === 'à payer') x.pending += a; else x.paid += a;
        x.details.push(`PUSH ${r.ope || r.budget} ${fmt(a)} € (${s}${r.demande ? ', ' + r.demande : ''})`);
        if (/orderboard/i.test(r.event)) x.orderboard = true;
        x.prod = x.prod || r.prod; x.dealer = x.dealer || r.dealer; x.client = x.client || r.client; x.model = x.model || r.model;
      }
    }
    if (cust) for (const [ch, c] of cust.byChassis) {
      const x = get(ch); const a = Math.abs(c.prime || 0); if (!a) continue;
      x.cust += a; const s = st(c.statut); if (s === 'à payer') x.pending += a; else x.paid += a;
      x.details.push(`BNS CUST ${c.groupement || ''} ${fmt(a)} € (${s}${c.dossier ? ', ' + c.dossier : ''})`);
      x.client = x.client || c.adherent;
    }

    const byProd = new Map(); for (const x of by.values()) if (!x.chassis.startsWith('VOB ') && x.prod) byProd.set(String(x.prod), x);
    for (const [k, x] of [...by.entries()]) if (k.startsWith('VOB ')) { const t = byProd.get(k.slice(4)); if (t) { for (const f of ['other', 'otherN', 'push', 'pushN', 'cust', 'paid', 'pending', 'refused']) t[f] += x[f]; t.details.push(...x.details); t.flags.push(...x.flags); t.orderboard = t.orderboard || x.orderboard; by.delete(k); } else x.flags.unshift('pas encore de n° de châssis (clé = production)'); }
    const rows = [...by.values()].filter((x) => x.other || x.push || x.cust).map((x) => ({ ...x, total: r2(x.other + x.push + x.cust) }));
    rows.sort((a, b) => b.total - a.total);
    const sum = (k) => r2(rows.reduce((t, x) => t + x[k], 0));
    return { rows, total: sum('total'), other: sum('other'), push: sum('push'), cust: sum('cust'), paid: sum('paid'), pending: sum('pending'),
      both: rows.filter((x) => [x.other, x.push, x.cust].filter(Boolean).length >= 2).length, flagged: rows.filter((x) => x.flags.length).length,
      sources: [other && `BNS OTHER (${other.rows} lignes)`, push && `PUSH (${push.rows} lignes)`, cust && `BNS CUST (${cust.byChassis.size} châssis)`].filter(Boolean) };
  }
  async function exportSupports(sup, who) {
    const wb = new ExcelJS.Workbook(); const navy = 'FF14305C', white = 'FFFFFFFF';
    const fill = (a) => ({ type: 'pattern', pattern: 'solid', fgColor: { argb: a } });
    const w = wb.addWorksheet('Supports par châssis');
    w.getCell('A1').value = 'Coût des supports par châssis – base de la rentabilité'; w.getCell('A1').font = { bold: true, size: 13, color: { argb: navy } };
    w.getCell('A2').value = `Préparé le ${new Date().toLocaleString('fr-FR')}${who ? ' – ' + who : ''} · sources : ${sup.sources.join(', ')} · Rentabilité = prix de vente (colonne M, à compléter) − total des supports`;
    w.getCell('A2').font = { italic: true, size: 9 };
    const H = ['Châssis', 'Production (VOB)', 'Dealer', 'Client', 'Modèle', 'BNS OTHER (€)', 'PUSH / STA (€)', 'BNS CUST (€)', 'Total supports (€)', 'dont payé / en paiement (€)', 'dont à payer (€)', 'Camion', 'Prix de vente (€) – à compléter', 'Rentabilité (€)', 'Rentabilité (%)', 'Alertes', 'Détail des supports'];
    const hr = w.getRow(4); H.forEach((v, i) => { const c = hr.getCell(i + 1); c.value = v; c.font = { bold: true, color: { argb: white } }; c.fill = fill(navy); c.alignment = { wrapText: true, vertical: 'middle' }; }); hr.height = 32;
    sup.rows.forEach((x, i) => {
      const r = 5 + i, row = w.getRow(r);
      row.values = [x.chassis, x.prod, x.dealer, x.client, x.model, x.other || null, x.push || null, x.cust || null, { formula: `SUM(F${r}:H${r})`, result: x.total }, x.paid || null, x.pending || null, x.orderboard ? 'en commande (ORDERBOARD)' : 'facturé', null,
        { formula: `IF(M${r}="","",M${r}-I${r})` }, { formula: `IF(OR(M${r}="",M${r}=0),"",N${r}/M${r})` }, x.flags.join(' ; '), x.details.join(' ; ')];
      [6, 7, 8, 9, 10, 11, 13, 14].forEach((c) => (row.getCell(c).numFmt = '#,##0'));
      row.getCell(15).numFmt = '0.0%'; row.getCell(13).fill = fill('FFFFF7D6');
      if (x.flags.length) row.getCell(16).font = { color: { argb: 'FFE2353B' } };
    });
    const tr = w.getRow(5 + sup.rows.length); const last = 4 + sup.rows.length;
    tr.getCell(1).value = 'TOTAL'; [6, 7, 8, 9, 10, 11].forEach((c) => { const L = String.fromCharCode(64 + c); tr.getCell(c).value = { formula: `SUM(${L}5:${L}${last})` }; tr.getCell(c).numFmt = '#,##0'; });
    tr.font = { bold: true };
    [12, 16, 26, 26, 12, 13, 13, 12, 14, 14, 13, 18, 16, 14, 11, 40, 70].forEach((v, i) => (w.getColumn(i + 1).width = v));
    w.autoFilter = { from: 'A4', to: 'Q4' }; w.views = [{ state: 'frozen', ySplit: 4, xSplit: 1 }];
    const s = wb.addWorksheet('Synthèse');
    [['Châssis avec au moins un support', sup.rows.length], ['Total supports (€)', sup.total], ['dont BNS OTHER', sup.other], ['dont PUSH / STA', sup.push], ['dont BNS CUST', sup.cust], ['dont payé / en paiement', sup.paid], ['dont à payer', sup.pending], ['Châssis avec plusieurs types de support', sup.both], ['Châssis avec une alerte', sup.flagged]].forEach((v, i) => { s.getRow(2 + i).values = v; s.getRow(2 + i).getCell(2).numFmt = '#,##0'; });
    s.getCell('A1').value = 'Synthèse des supports'; s.getCell('A1').font = { bold: true, color: { argb: navy } };
    s.getCell('A12').value = 'À confirmer avec la contrôleuse : source du prix de vente (EXP100 ?) et supports à inclure (DTP 28304 ?).'; s.getCell('A12').font = { italic: true };
    s.getColumn(1).width = 44; s.getColumn(2).width = 16;
    return { buf: await wb.xlsx.writeBuffer(), name: `Supports par châssis ${new Date().toISOString().slice(0, 10)}.xlsx` };
  }

  root.FRDI_PAY = { _load: load, readGLHistory, findAdherent, codeOf, buildSupports, exportSupports, readCreditNote, readBEMoD, readBnsOther, readBnsOtherWb, readPushWb, readBnsCust, checkCreditNote, exportPayments, demandeOf };
})(typeof window !== 'undefined' ? window : globalThis);
