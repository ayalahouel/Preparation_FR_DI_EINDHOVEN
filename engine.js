(function (root) {
  'use strict';
  const CFG = root.FRDI_CONFIG || {};
  const ExcelJS = root.ExcelJS;
  const JSZip = root.JSZip;

  const TOL = 0.005;
  const MOIS = ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre'];
  const DEFAULT_CODES = ['FRIN', 'FRCN', 'OBaa-mm', 'OSaa-mm', 'ODaa-mm', 'XFER CHAS2DUM', 'XFER CHAS2CHA', 'TRANSFER', 'RVG CORR.', 'R&M PROVISION', 'ACP PURCHASE', 'REFACT*'];
  const DEFAULT_GL_RULES = CFG.DEFAULT_GL_RULES || {};
  const NOT_FOUND = 'À choisir';
  const EMPTY_GROUP = '(groupe vide dans le GL)';
  const NO_YEAR = '(sans année)';

  const r2 = (x) => Math.round((x + Number.EPSILON) * 100) / 100;
  const eq = (a, b) => Math.abs((a || 0) - (b || 0)) < TOL;
  const trim = (s) => (s == null ? '' : String(s).replace(/\u00a0/g, ' ').trim());
  const fmt = (n) => (n == null || isNaN(n) ? '' : r2(n).toLocaleString('fr-FR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }).replace(/[\u202f\u00a0]/g, ' '));
  const fmt0 = (n) => r2(n).toLocaleString('fr-FR', { maximumFractionDigits: 0 }).replace(/[\u202f\u00a0]/g, ' ');

  function arithF(f) {
    if (typeof f !== 'string') return null; const e = f.replace(/^=/, '').replace(/\s+/g, '');
    if (!e || !/^[-+*/().\d]+$/.test(e) || !/\d/.test(e)) return null;
    try { const x = Function('"use strict";return (' + e + ')')(); return typeof x === 'number' && isFinite(x) ? x : null; } catch (err) { return null; }
  }

  let evalDepth = 0;
  function evalWS(ws, f) {
    if (typeof f !== 'string' || evalDepth > 25) return null;
    const colNum = (L) => [...L].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
    let e = f.trim().replace(/^=/, '');
    if (!/^[-+*/().,:$!'A-Za-z0-9_ ]+$/.test(e) || /[A-Za-z]{2,}\(/.test(e.replace(/SUM\(/gi, ''))) return null;
    const REF = /(?:(?:'([^']+)'|([A-Za-z0-9_]+))!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?/g;
    const sheetOf = (q, sh) => (q || sh ? (ws.workbook ? ws.workbook.worksheets.find((w) => trim(w.name).toLowerCase() === trim(q || sh).toLowerCase()) : null) : ws);
    const valAt = (w, r, c) => { evalDepth++; try { const x = cv(w.getRow(r).getCell(c)); return typeof x === 'number' ? x : x == null || x === '' ? 0 : NaN; } finally { evalDepth--; } };
    let bad = false;
    e = e.replace(/SUM\(([^()]*)\)/gi, (m0, inner) => '(' + inner.split(',').map((part) => part.trim().replace(REF, (m, q, sh, c1, r1, c2, r2) => {
      const w = sheetOf(q, sh); if (!w) { bad = true; return '0'; }
      const a1 = colNum(c1), a2 = c2 ? colNum(c2) : a1, b1 = +r1, b2 = r2 ? +r2 : b1; let t = 0;
      for (let r = Math.min(b1, b2); r <= Math.max(b1, b2); r++) for (let c = Math.min(a1, a2); c <= Math.max(a1, a2); c++) { const x = valAt(w, r, c); if (!isNaN(x)) t += x; }
      return '(' + t + ')';
    })).join('+') + ')');
    e = e.replace(REF, (m, q, sh, c1, r1) => { const w = sheetOf(q, sh); if (!w) { bad = true; return '0'; } const x = valAt(w, +r1, colNum(c1)); if (isNaN(x)) bad = true; return '(' + (isNaN(x) ? 0 : x) + ')'; });
    return bad ? null : arithF(e);
  }
  const isYM = (n) => Number.isInteger(n) && n >= 200001 && n <= 209912 && n % 100 >= 1 && n % 100 <= 12;
  const nextYM = (n) => (n % 100 === 12 ? n + 89 : n + 1);

  function monthHeaderMap(ws, r, width) {
    const mp = new Map(); let prev = null, prevC = null;
    for (let c = 1; c <= width; c++) {
      const cell = ws.getRow(r).getCell(c), v = cv(cell);
      let n = typeof v === 'number' ? v : Number(trim(v).replace(/\s+/g, ''));
      if (!isYM(n)) {
        n = null;
        const raw = cell.value && typeof cell.value === 'object' ? cell.value : null;
        let f = (raw && raw.formula) || cell.formula || null;
        if (!f && raw && raw.sharedFormula) { const mst = ws.getCell(raw.sharedFormula); f = mst && mst.value && mst.value.formula ? mst.value.formula : '+1'; }
        if (f && prev != null && prevC === c - 1 && /^=?\$?[A-Z]{0,3}\$?\d*\s*\+\s*1$/i.test(String(f).trim())) n = nextYM(prev);
      }
      if (n != null) { if (!mp.has(n)) mp.set(n, c); prev = n; prevC = c; }
    }
    return mp;
  }
  function cv(cell) {
    if (!cell) return null;
    let v = cell.value;
    if (v == null) return null;
    if (typeof v === 'object') {
      if (v instanceof Date) return v;
      if (v.richText) return v.richText.map((t) => t.text).join('');
      if ('result' in v && v.result !== undefined && !(v.result === 0 && v.formula && (arithF(v.formula) != null || (cell.worksheet && evalWS(cell.worksheet, v.formula) != null)))) return v.result && v.result.error ? null : v.result;
      if ('formula' in v || 'sharedFormula' in v) { const a0 = arithF(v.formula || cell.formula); if (a0 != null) return a0; return cell.worksheet ? evalWS(cell.worksheet, v.formula || cell.formula) : null; }
      if ('text' in v) return v.text;
      if (v.error) return null;
    }
    return v;
  }

  function num(v) {
    if (v == null || v === '') return 0;
    if (typeof v === 'number') return v;
    if (v instanceof Date) return NaN;
    let s = trim(v).replace(/\s/g, '').replace(/€/g, '');
    if (s === '' || s === '-') return 0;
    let neg = false;
    if (/-$/.test(s)) { neg = true; s = s.slice(0, -1); }
    if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1); }
    if (/^-/.test(s)) { neg = !neg; s = s.slice(1); }
    if (s.includes(',')) s = s.replace(/\./g, '').replace(',', '.');
    const n = Number(s);
    if (isNaN(n)) return NaN;
    return neg ? -n : n;
  }
  const isNum = (v) => typeof v === 'number' || (typeof v === 'string' && /^\s*\(?-?[\d .\u00a0\u202f]+(,\d+)?\)?-?\s*$/.test(v) && /\d/.test(v));

  function periodKey(v) {

    if (v == null) return null;
    if (v instanceof Date) return String(v.getUTCFullYear() % 100).padStart(2, '0') + String(v.getUTCMonth() + 1).padStart(2, '0');
    if (typeof v === 'number') {
      if (Number.isInteger(v) && v >= 1001 && v <= 9912 && v % 100 >= 1 && v % 100 <= 12) return String(v);
      if (Number.isInteger(v) && v >= 200001 && v <= 209912 && v % 100 >= 1 && v % 100 <= 12) return String(v).slice(2);
      return null;
    }
    const s = trim(v);
    let m;
    if ((m = s.match(/^(\d{2})(\d{2})$/)) && +m[2] >= 1 && +m[2] <= 12) return s;
    if ((m = s.match(/^(20\d{2})\s*[-\/ .]?\s*(\d{2})$/)) && +m[2] >= 1 && +m[2] <= 12) return m[1].slice(2) + m[2];
    if ((m = s.match(/^(\d{1,2})\s*[\/.-]\s*(20\d{2})$/)) && +m[1] >= 1 && +m[1] <= 12) return m[2].slice(2) + String(m[1]).padStart(2, '0');
    return null;
  }
  function prevPeriod(p) { let y = +p.slice(0, 2), m = +p.slice(2); m--; if (m === 0) { m = 12; y--; } return String(y).padStart(2, '0') + String(m).padStart(2, '0'); }
  function periodLabel(p) { return `Période ${p} – ${MOIS[+p.slice(2) - 1]} 20${p.slice(0, 2)}`; }
  function periodFile(p) { return `20${p.slice(0, 2)} ${p.slice(2)}`; }
  const accOf = (v) => { const m = trim(v).match(/28[3-9]\d{2}/); return m ? m[0] : null; };
  const normChassis = (v) => trim(v).toUpperCase();
  const lc = (s) => trim(s).toLowerCase();

  async function repairXlsx(orig, out) {
    if (typeof JSZip === 'undefined' || !orig || !out) return out;
    let zo, zn;
    try { zo = await JSZip.loadAsync(orig); zn = await JSZip.loadAsync(out); } catch (e) { return out; }
    try {
      const R = new JSZip();
      for (const [n, f] of Object.entries(zn.files)) if (!f.dir) R.file(n, await f.async('uint8array'), { createFolders: false });
      let wbx = await R.file('xl/workbook.xml').async('string');
      let rels = await R.file('xl/_rels/workbook.xml.rels').async('string');
      let ct = await R.file('[Content_Types].xml').async('string');
      const owb = zo.file('xl/workbook.xml') ? await zo.file('xl/workbook.xml').async('string') : '';
      const orels = zo.file('xl/_rels/workbook.xml.rels') ? await zo.file('xl/_rels/workbook.xml.rels').async('string') : '';
      const extIds = [...owb.matchAll(/<externalReference\b[^>]*r:id="([^"]+)"[^>]*\/>/g)].map((m) => m[1]);
      if (extIds.length && !/<externalReferences/.test(wbx)) {
        let maxId = Math.max(0, ...[...rels.matchAll(/Id="rId(\d+)"/g)].map((m) => +m[1]));
        const refs = [];
        for (const id of extIds) {
          const m = new RegExp(`<Relationship\\b[^>]*Id="${id}"[^>]*>`).exec(orels); if (!m) continue;
          const tg = /Target="([^"]+)"/.exec(m[0]); if (!tg) continue;
          const tgt = tg[1], path = tgt.startsWith('/') ? tgt.slice(1) : 'xl/' + tgt;
          const f = zo.file(path); if (!f) continue;
          R.file(path, await f.async('uint8array'), { createFolders: false });
          const relPath = path.replace(/([^/]+)$/, '_rels/$1.rels'), fr = zo.file(relPath);
          if (fr) R.file(relPath, await fr.async('uint8array'), { createFolders: false });
          const nid = 'rId' + (++maxId);
          rels = rels.replace('</Relationships>', `<Relationship Id="${nid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="${tgt.startsWith('/') ? tgt : tgt}"/></Relationships>`);
          if (!ct.includes(`PartName="/${path}"`)) ct = ct.replace('</Types>', `<Override PartName="/${path}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/></Types>`);
          refs.push(`<externalReference r:id="${nid}"/>`);
        }
        if (refs.length) wbx = wbx.replace('</sheets>', `</sheets><externalReferences>${refs.join('')}</externalReferences>`);
      }

      wbx = wbx.replace(/<definedName\b[^>]*name="_xlnm\._FilterDatabase"[^>]*>[^<]*<\/definedName>/g, '').replace(/<definedNames>\s*<\/definedNames>/, '');

      for (const n of Object.keys(R.files).filter((x) => /^xl\/comments\d*\.xml$/i.test(x))) { const cx = await R.file(n).async('string'); if (/<text\s*\/>/.test(cx)) R.file(n, cx.replace(/<text\s*\/>/g, '<text><r><t xml:space="preserve"> </t></r></text>'), { createFolders: false }); }
      wbx = wbx.replace(/(<definedName\b([^>]*)>)([^<]*)(<\/definedName>)/g, (all, a, attrs, body, c) => {
        let b = body.replace(/(^|[,(+\-*/=:])([A-Za-z0-9_. ]+)!/g, (m, p, nm) => (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(nm) ? m : `${p}&apos;${nm}&apos;!`));
        if (/_xlnm\.Print_Area/.test(attrs)) b = b.replace(/\$([A-Z]{1,3})(\d+)/g, (m, cl, rw) => `$${cl}$${rw}`);
        return a + b + c;
      });
      R.file('xl/workbook.xml', wbx, { createFolders: false }); R.file('xl/_rels/workbook.xml.rels', rels, { createFolders: false }); R.file('[Content_Types].xml', ct, { createFolders: false });
      return await R.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE', compressionOptions: { level: 6 } });
    } catch (e) { return out; }
  }
  async function fixForExcelJS(buf) {
    if (typeof JSZip === 'undefined') return buf;
    let z; try { z = await JSZip.loadAsync(buf); } catch (e) { return buf; }
    const names = Object.keys(z.files), com = names.filter((n) => /^xl\/comments\/[^/]+\.xml$/i.test(n));
    if (!com.length) return buf;
    const ren = new Map(); let k = 0, v = 0;
    for (const n of com) ren.set('/' + n, `/xl/comments${++k}.xml`);
    for (const n of names.filter((x) => /^xl\/drawings\/[^/]+\.vml$/i.test(x) && !/vmlDrawing\d+\.vml$/i.test(x))) ren.set("/" + n, `/xl/drawings/vmlDrawing${9000 + (++v)}.vml`);

    const plainT = (x) => x.replace(/<text>\s*<t(?:\s[^>]*)?>([\s\S]*?)<\/t>\s*<\/text>/g, (m0, t) => {
      let s = t; const mm = /^\[(?:Commentaire à thread|Threaded comment)\][\s\S]*?\n(?:Commentaire|Comment)\s*:\s*\n([\s\S]*)$/.exec(s); if (mm) s = mm[1].replace(/^\s+/gm, '');
      return `<text><r><t xml:space="preserve">${s}</t></r></text>`;
    });
    for (const [from, to] of ren) { const f = z.file(from.slice(1)); if (!f) continue; if (/\.xml$/i.test(to)) z.file(to.slice(1), plainT(await f.async('string'))); else z.file(to.slice(1), await f.async('uint8array')); z.remove(from.slice(1)); }
    const fixT = (t, base) => { const abs = t.startsWith('/') ? t : '/' + base.split('/').slice(0, -1).concat(t.split('/')).reduce((a, p) => (p === '..' ? a.slice(0, -1) : p === '.' ? a : a.concat(p)), []).join('/').replace(/^\/+/, ''); const to = ren.get(abs.startsWith('/') ? abs : '/' + abs); if (!to) return t; const rel = base.split('/').slice(0, -1); return '../' + to.split('/').slice(rel.length).join('/'); };
    for (const n of names.filter((x) => /^xl\/worksheets\/_rels\/[^/]+\.rels$/i.test(x))) {
      let x = await z.file(n).async('string'); const base = 'xl/worksheets/x';
      x = x.replace(/Target="([^"]+)"/g, (m0, t) => `Target="${fixT(t, base)}"`); z.file(n, x);
    }
    let ct = await z.file('[Content_Types].xml').async('string');
    for (const [from, to] of ren) ct = ct.split(`PartName="${from}"`).join(`PartName="${to}"`);
    if (!/Extension="vml"/i.test(ct)) ct = ct.replace('<Types ', '<Types ').replace(/(<Types[^>]*>)/, '$1<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>');
    z.file('[Content_Types].xml', ct);
    return z.generateAsync({ type: 'arraybuffer' });
  }
  async function loadXlsx(buf) {
    const wb = new ExcelJS.Workbook();
    try { await wb.xlsx.load(buf); }
    catch (e) { const fb = await fixForExcelJS(buf); if (fb === buf) throw e; await wb.xlsx.load(fb); wb.fixedComments = true; }
    return wb;
  }
  function sheet(wb, name) {
    const n = lc(name);
    return wb.worksheets.find((w) => lc(w.name) === n) || null;
  }
  function rowValues(ws, r, maxC) {
    const row = ws.getRow(r); const out = [];
    const mc = maxC || ws.actualColumnCount || ws.columnCount;
    for (let c = 1; c <= mc; c++) out.push(cv(row.getCell(c)));
    return out;
  }

  async function readRVX5A(file) {

    let text = null, entry = file.name;
    if (/\.zip$/i.test(file.name)) {
      const zip = await JSZip.loadAsync(file.data);
      const f = Object.values(zip.files).find((z) => !z.dir && /\.P0010(\.TXT)?$/i.test(z.name));
      if (!f) return { error: "Aucun fichier .P0010 trouvé dans l'archive RVX5A." };
      entry = f.name;
      text = await f.async('string');
    } else {
      text = typeof file.data === 'string' ? file.data : new TextDecoder('latin1').decode(file.data);
    }
    const res = parseP0010(text);
    res.entry = entry;
    return res;
  }

  function parseP0010(text) {
    const rawLines = text.replace(/\r/g, '').split('\n');
    while (rawLines.length && rawLines[rawLines.length - 1] === '') rawLines.pop();
    const res = { raw: rawLines, lines: [], period: null, isReport19: false, checks: [], pairs: {} };
    const full = rawLines.join('\n');
    const pm = full.match(/PERIOD\s*:?\s*(\d{4})/);
    if (pm) res.period = pm[1];
    res.isReport19 = /MOVEMENTS IN THE MONTH/i.test(full) && /REPORT\s*(NUMBER|NR|NO|N°|#)?\s*\.?\s*:?\s*0*19\b/i.test(full);
    res.hasMovementsTitle = /MOVEMENTS IN THE MONTH/i.test(full);
    let country = null;
    for (const raw of rawLines) {
      if (/^-?\s*EXPLANATION/.test(raw) || /^.EXPLANATION/.test(raw)) break;
      const line = raw.slice(1);
      const t = line.trim();
      if (!t) continue;
      if (/RVX5A/.test(t) || /^-{5,}$/.test(t) || /CNT_COD|MRT_COD|INV_TYP|ACC_NUM|DESCRIPTION|DEBET|VARIANCE/.test(t) || /^=+$/.test(t)) continue;
      const toks = t.split(/\s+/);
      if (toks.length < 4) continue;
      const a = toks.slice(-3);
      if (!a.every((x) => isNum(x) || x === '-')) continue;
      const [debet, credit, variance] = a.map(num);
      const head = toks.slice(0, -3);
      const headStr = head.join(' ');
      let kind = null;
      if (/TOTAL\s+INVOICE\s+TYPE/i.test(headStr)) kind = 'TOTAL_INVOICE_TYPE';
      else if (/TOTAL\s+COUNTRY/i.test(headStr)) kind = 'TOTAL_COUNTRY';
      else if (/GRAND\s+TOTAL/i.test(headStr)) kind = 'GRAND_TOTAL';
      if (kind) {
        const L = { cnt: '', mrt: '', typ: '', acc: '', cer: '', desc: headStr, debet, credit, variance, kind };
        const ty = headStr.match(/INVOICE\s+TYPE\s*:?\s*([A-Z0-9]{2,4})?/i);
        if (kind === 'TOTAL_INVOICE_TYPE') {
          if (/^\d{3}$/.test(head[0]) && /^[A-Z0-9]{2,4}$/.test(head[2] || '')) { L.cnt = head[0]; L.mrt = head[1]; L.typ = head[2]; L.desc = head.slice(3).join(' '); }
          else if (ty && ty[1]) L.typ = ty[1];
          const pr = headStr.match(/\b(28\d{3})-(\d{3})\b/);
          if (pr) { res.pairs = res.pairs || {}; res.pairs[pr[1]] = pr[1].slice(0, 2) + pr[2]; }
        }
        const cc = headStr.match(/COUNTRY\s*:?\s*(\d{3})/i);
        if (kind === 'TOTAL_COUNTRY' && cc) L.cnt = cc[1];
        res.lines.push(L);
        continue;
      }
      if (head.length < 6 || !/^\d{3}$/.test(head[0])) continue;
      country = head[0];
      res.lines.push({ cnt: head[0], mrt: head[1], typ: head[2], acc: head[3], cer: head[4], desc: head.slice(5).join(' '), debet, credit, variance, kind: 'DETAIL' });
    }

    const ck = [];
    ck.push({ id: '2a', name: 'Rapport « MOVEMENTS IN THE MONTH », report 19', ok: res.isReport19, gap: 0, expl: res.isReport19 ? 'Rapport reconnu.' : (res.hasMovementsTitle ? 'Titre trouvé mais numéro de report 19 non lu.' : "Ce n'est pas le rapport MOVEMENTS IN THE MONTH.") });
    let accD = 0, accT = 0, sumC = 0, worstT = 0, worstC = 0, nT = 0, nC = 0, badT = [], badC = [];
    let badLines = [], worstL = 0;
    let grand = null;
    for (const L of res.lines) {
      if (!eq(L.debet + L.credit, L.variance)) { badLines.push(L); worstL = Math.max(worstL, Math.abs(L.debet + L.credit - L.variance)); }
      if (L.kind === 'DETAIL') accD += L.variance;
      else if (L.kind === 'TOTAL_INVOICE_TYPE') { nT++; const g = accD - L.variance; if (!eq(g, 0)) { badT.push(`${L.typ || '?'} (${fmt(g)})`); worstT = Math.max(worstT, Math.abs(g)); } accT += L.variance; accD = 0; }
      else if (L.kind === 'TOTAL_COUNTRY') { nC++; const g = accT - L.variance; if (!eq(g, 0)) { badC.push(`${L.cnt || '?'} (${fmt(g)})`); worstC = Math.max(worstC, Math.abs(g)); } sumC += L.variance; accT = 0; }
      else if (L.kind === 'GRAND_TOTAL') grand = L.variance;
    }
    ck.push({ id: '2b', name: 'Somme des détails = TOTAL INVOICE TYPE', ok: nT > 0 && badT.length === 0, gap: worstT, expl: nT === 0 ? 'Aucune ligne TOTAL INVOICE TYPE lue.' : (badT.length ? 'Écart sur : ' + badT.join(', ') : `${nT} totaux par type vérifiés.`) });
    ck.push({ id: '2c', name: 'Somme des TOTAL INVOICE TYPE = TOTAL COUNTRY', ok: nC > 0 && badC.length === 0, gap: worstC, expl: nC === 0 ? 'Aucune ligne TOTAL COUNTRY lue.' : (badC.length ? 'Écart sur : ' + badC.join(', ') : `${nC} totaux pays vérifiés.`) });
    const gg = grand == null ? null : sumC - grand;
    ck.push({ id: '2d', name: 'Somme des TOTAL COUNTRY = GRAND TOTAL', ok: grand != null && eq(gg, 0), gap: gg == null ? 0 : Math.abs(gg), expl: grand == null ? 'Ligne GRAND TOTAL non trouvée.' : (eq(gg, 0) ? 'OK.' : `Écart de ${fmt(gg)} €.`) });
    ck.push({ id: '2e', name: 'DEBET + CREDIT = VARIANCE sur chaque ligne', ok: badLines.length === 0, gap: worstL, expl: badLines.length ? `${badLines.length} ligne(s) en écart, ex. ${badLines[0].acc || badLines[0].desc}.` : `${res.lines.length} lignes vérifiées.` });
    res.checks = ck;
    res.grandTotal = grand;
    res.movByAcc = {};
    for (const L of res.lines) if (L.kind === 'DETAIL') { const a = accOf(L.acc) || trim(L.acc); res.movByAcc[a] = (res.movByAcc[a] || 0) + L.variance; }
    res.countries = [...new Set(res.lines.filter((l) => l.kind === 'DETAIL').map((l) => l.cnt))];
    return res;
  }

  function readVierge(wb) {
    const out = { errors: [], master: [], ao: null, vd5aTab: {}, blocks: [], period: null };

    const ym = sheet(wb, 'YrMonth');
    if (ym) {
      outer: for (let r = 1; r <= Math.min(ym.rowCount, 30); r++) for (let c = 1; c <= Math.min(ym.actualColumnCount || 10, 20); c++) {
        const p = periodKey(cv(ym.getRow(r).getCell(c)));
        if (p) { out.period = p; break outer; }
      }

      if (!out.period) outer2: for (let r = 1; r <= Math.min(ym.rowCount, 10); r++) {
        const row = ym.getRow(r); let cy = null, cm = null;
        for (let c = 1; c <= 20; c++) { const t = trim(cv(row.getCell(c))); if (/^(year|année|annee)$/i.test(t) && cy == null) cy = c; else if (/^(month|mois)$/i.test(t) && cm == null) cm = c; }
        if (cy && cm) {
          const y = num(cv(ym.getRow(r + 1).getCell(cy))), mo = num(cv(ym.getRow(r + 1).getCell(cm)));
          if (y >= 2000 && y < 2100 && mo >= 1 && mo <= 12) { out.period = String(y % 100).padStart(2, '0') + String(mo).padStart(2, '0'); break outer2; }
        }
      }
    } else out.errors.push('Onglet YrMonth introuvable.');

    const ms = sheet(wb, 'Master');
    if (!ms) out.errors.push('Onglet Master introuvable.');
    else {
      const hdr = rowValues(ms, 2).map(lc);
      const col = (n) => hdr.findIndex((h) => h === n) + 1;
      const C = { acc: col('account'), amt: col('amount'), cc: col('countrycode'), vad: col('va-date'), yr: col('year'), ch: col('chassis'), ord: col('order'), deb: col('debtor'), end: col('endcustomer'), type: col('type') || col('model') || col('modèle') || col('vehicle type') };
      out.masterCols = C;
      const missing = ['acc', 'amt', 'ch'].filter((k) => !C[k]);
      if (missing.length) out.errors.push('Master : colonnes introuvables en ligne 2 : ' + missing.map((k) => ({ acc: 'Account', amt: 'Amount', ch: 'Chassis' }[k])).join(', '));
      else {
        for (let r = 3; r <= ms.rowCount; r++) {
          const row = ms.getRow(r);
          const a = cv(row.getCell(C.acc)), ch = cv(row.getCell(C.ch));
          if ((a == null || a === '') && (ch == null || ch === '')) continue;
          let yr = C.yr ? cv(row.getCell(C.yr)) : null;
          let vad = C.vad ? cv(row.getCell(C.vad)) : null;
          let y = null;
          if (yr != null && yr !== '' && !isNaN(Number(yr))) y = Number(yr);
          else if (vad instanceof Date) y = vad.getUTCFullYear();
          else if (vad != null && /^\d{4}/.test(trim(vad))) y = Number(trim(vad).slice(0, 4));
          out.master.push({
            row: r, acc: accOf(a) || trim(a), amt: num(cv(row.getCell(C.amt))), cc: C.cc ? num(cv(row.getCell(C.cc))) : 1,
            year: y, delivery: vad instanceof Date ? vad.getUTCFullYear() * 100 + vad.getUTCMonth() + 1 : (vad != null && /^\d{6}/.test(trim(vad)) ? Number(trim(vad).slice(0, 6)) : null), chassis: normChassis(ch), order: C.ord ? trim(cv(row.getCell(C.ord))) : '', debtor: C.deb ? trim(cv(row.getCell(C.deb))) : '', endc: C.end ? trim(cv(row.getCell(C.end))) : '', type: C.type ? trim(cv(row.getCell(C.type))) : '',
          });
        }
      }
    }

    const ao = sheet(wb, 'Account Overview');
    if (!ao) out.errors.push('Onglet Account Overview introuvable.');
    else out.ao = readAO(ao);

    const vd = sheet(wb, 'VD5A');
    if (vd) {
      let n = 0;
      for (let r = 1; r <= vd.rowCount; r++) {
        const row = vd.getRow(r);
        const ak = trim(cv(row.getCell(37)));
        if (ak.length < 25) continue;
        const acc = ak.substring(20, 25);
        if (!/^28\d{3}$/.test(acc)) continue;
        const v = num(cv(row.getCell(27)));
        if (isNaN(v)) continue;
        out.vd5aTab[acc] = (out.vd5aTab[acc] || 0) + v; n++;
      }
      out.vd5aTabRows = n;
    } else out.errors.push('Onglet VD5A introuvable dans le fichier vierge.');

    const ar = sheet(wb, 'Account Reconciliation');
    if (!ar) out.errors.push('Onglet Account Reconciliation introuvable.');
    else out.blocks = readARBlocks(ar);
    return out;
  }

  function readAO(ws) {
    const res = { periodCols: {}, rows: {}, headerRow: null };
    let best = null;
    for (let r = 1; r <= Math.min(ws.rowCount, 25); r++) {
      const vals = rowValues(ws, r);
      const pc = {};
      vals.forEach((v, i) => { const p = periodKey(v); if (p) pc[p] = i + 1; });
      const n = Object.keys(pc).length;
      if (n >= 2 && (!best || n > best.n)) best = { r, pc, n };
    }
    if (!best) { res.error = "Ligne des mois introuvable dans l'Account Overview."; return res; }
    res.headerRow = best.r; res.periodCols = best.pc;
    for (let r = best.r + 1; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      const a = accOf(cv(row.getCell(1))) || accOf(cv(row.getCell(2)));
      if (!a || res.rows[a]) continue;
      const linked = accOf(cv(row.getCell(3)));
      const bal = {};
      for (const [p, c] of Object.entries(best.pc)) { const v = num(cv(row.getCell(c))); bal[p] = isNaN(v) ? 0 : v; }
      const lab = [2, 3, 4].map((c) => cv(row.getCell(c))).find((v) => typeof v === 'string' && !accOf(v));
      res.rows[a] = { linked: linked && linked !== a ? linked : null, bal, label: trim(lab), row: r };
    }
    return res;
  }

  function readARBlocks(ws) {
    const blocks = [];
    const last = ws.rowCount;
    for (let r = 1; r <= last; r++) {
      const row = ws.getRow(r);
      const a = cv(row.getCell(1));
      const acc = a != null && /^\s*28\d{3}\b/.test(trim(a)) ? trim(a).slice(0, 5) : (typeof a === 'number' && a >= 28300 && a <= 28999 ? String(a) : null);
      if (!acc) continue;
      const H = cv(row.getCell(8));
      if (H == null || isNaN(num(H))) continue;

      let tbs = null;
      for (let k = r + 1; k <= Math.min(last, r + 40); k++) {
        const vals = [1, 2, 3, 4].map((c) => trim(cv(ws.getRow(k).getCell(c))));
        if (vals.some((v) => /to be specified/i.test(v))) { tbs = k; break; }
        const a2 = trim(cv(ws.getRow(k).getCell(1)));
        if (/^28\d{3}\b/.test(a2) && k > r) break;
      }
      const label = [2, 3, 4].map((c) => cv(row.getCell(c))).find((v) => typeof v === 'string' && trim(v) && !accOf(v)) || '';
      const first = tbs ? Math.max(r + 1, tbs - 15) : null;
      blocks.push({ acc, label: trim(label), headerRow: r, tbsRow: tbs, firstLine: first, lastLine: tbs ? tbs - 1 : null, E: num(cv(row.getCell(5))) || 0, F: num(cv(row.getCell(6))) || 0, G: num(cv(row.getCell(7))) || 0, H: num(H) || 0 });
    }
    return blocks;
  }

  async function loadXlsxLite(buf) {
    const zip = await JSZip.loadAsync(buf);
    const read = async (p) => { const f = zip.file(p) || zip.file(p.replace(/^\//, '')); return f ? f.async('string') : null; };
    const dec = (t) => t.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, (m, n) => String.fromCharCode(+n)).replace(/&amp;/g, '&');
    const txt = (x) => dec((x.match(/<t[^>]*>([\s\S]*?)<\/t>/g) || []).map((t) => t.replace(/<[^>]+>/g, '')).join(''));
    const ssx = await read('xl/sharedStrings.xml');
    const ss = ssx ? (ssx.match(/<si>[\s\S]*?<\/si>/g) || []).map(txt) : [];
    const wbx = await read('xl/workbook.xml');
    const rels = await read('xl/_rels/workbook.xml.rels') || '';
    const relMap = {};
    for (const m of rels.matchAll(/<Relationship\b[^>]*>/g)) { const id = (m[0].match(/Id="([^"]+)"/) || [])[1], t = (m[0].match(/Target="([^"]+)"/) || [])[1]; if (id && t) relMap[id] = t.replace(/^\/?xl\//, '').replace(/^\//, ''); }
    const sheets = [];
    for (const m of (wbx || '').matchAll(/<sheet\b[^>]*>/g)) {
      const name = dec((m[0].match(/name="([^"]*)"/) || [])[1] || '');
      const rid = (m[0].match(/r:id="([^"]+)"/) || m[0].match(/\bid="([^"]+)"/) || [])[1];
      sheets.push({ name, path: 'xl/' + (relMap[rid] || '') });
    }
    const colNum = (L) => [...L].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
    const worksheets = [];
    for (const sh of sheets) {
      const cells = new Map(), fms = new Map(), shared = new Map(); let maxR = 0, maxC = 0;
      const ws = { name: sh.name, _loaded: false };
      ws._load = async () => {
        if (ws._loaded) return; ws._loaded = true;
        const x = await read(sh.path); if (!x) return;
        for (const m of x.matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
          const a = m[1], body = m[2] || '';
          const ref = (a.match(/\br="([A-Z]+)(\d+)"/) || []); if (!ref[1]) continue;
          const t = (a.match(/\bt="([^"]+)"/) || [])[1];
          const v = (body.match(/<v>([\s\S]*?)<\/v>/) || [])[1];

          const fm = body.match(/<f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/); let ftext = null;
          if (fm) { const si = (fm[1].match(/\bsi="(\d+)"/) || [])[1]; ftext = fm[2] != null && fm[2] !== '' ? dec(fm[2]) : null; if (si != null) { if (ftext) shared.set(si, ftext); else ftext = shared.get(si) || '+1'; } }
          let val = null;
          if (t === 's') val = v != null ? ss[+v] : null;
          else if (t === 'inlineStr') val = txt(body);
          else if (t === 'str' || t === 'e') val = v != null ? dec(v) : null;
          else if (t === 'b') val = v === '1';
          else if (v != null) val = Number(v);
          const r = +ref[2], c = colNum(ref[1]);
          if (ftext != null) { fms.set(r + ':' + c, ftext); if (val == null || val === 0) { const a2 = arithF(ftext); if (a2 != null) val = a2; } }
          cells.set(r + ':' + c, val); if (r > maxR) maxR = r; if (c > maxC) maxC = c;
        }
        ws.rowCount = maxR; ws.actualColumnCount = maxC; ws.columnCount = maxC;
      };
      ws._cells = cells; ws._fms = fms;
      ws.getRow = (r) => ({ getCell: (c) => ({ value: cells.has(r + ':' + c) ? cells.get(r + ':' + c) : null, formula: fms.get(r + ':' + c) }) });
      ws.getCell = () => ({ value: null });
      worksheets.push(ws);
    }
    for (const w of worksheets) await w._load();

    const byName = new Map(worksheets.map((w) => [trim(w.name).toLowerCase(), w]));
    const pending = new Set(); for (const w of worksheets) for (const [k] of w._fms) { const cur = w._cells.get(k); if (cur == null || cur === 0) pending.add(w.name + '|' + k); }
    const REF = /(?:(?:'([^']+)'|([A-Za-z0-9_]+))!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?/g;
    const evalF = (w, f) => {
      let e = String(f).trim().replace(/^=/, ''), empty = false, wait = false;
      if (!/^[-+*/().,:$!'A-Za-z0-9_ ]+$/.test(e) || /[A-Za-z]{2,}\(/.test(e.replace(/SUM\(/gi, ''))) return { v: null };
      const val = (tw, r, c) => { const k = r + ':' + c; if (pending.has(tw.name + '|' + k)) { wait = true; return 0; } const x = tw._cells.get(k); if (typeof x === 'number') return x; if (x == null || x === '') { empty = true; return 0; } return NaN; };
      e = e.replace(/SUM\(([^()]*)\)/gi, (m0, inner) => '(' + inner.split(',').map((part) => part.trim().replace(REF, (m, q, sh, c1, r1, c2, r2) => {
        const tw = q || sh ? byName.get(trim(q || sh).toLowerCase()) : w; if (!tw) return 'NaN';
        let t = 0; const a1 = colNum(c1), a2 = c2 ? colNum(c2) : a1, b1 = +r1, b2 = r2 ? +r2 : b1;
        for (let r = Math.min(b1, b2); r <= Math.max(b1, b2); r++) for (let c = Math.min(a1, a2); c <= Math.max(a1, a2); c++) { const x = tw._cells.get(r + ':' + c); if (pending.has(tw.name + '|' + r + ':' + c)) wait = true; else if (typeof x === 'number') t += x; }
        return '(' + t + ')';
      })).join('+') + ')');
      e = e.replace(REF, (m, q, sh, c1, r1) => { if (/^\d+$/.test(m)) return m; const tw = q || sh ? byName.get(trim(q || sh).toLowerCase()) : w; if (!tw) return 'NaN'; return '(' + val(tw, +r1, colNum(c1)) + ')'; });
      if (wait) return { wait: true };
      const v = arithF(e); return { v, empty };
    };
    for (let pass = 0; pass < 8 && pending.size; pass++) {
      let changed = false;
      for (const w of worksheets) for (const [k, f] of w._fms) {
        const id = w.name + '|' + k; if (!pending.has(id)) continue;
        const r = evalF(w, f); if (r.wait) continue;
        pending.delete(id); changed = true;
        if (r.v != null) { w._cells.set(k, r.v); if (r.empty && r.v === 0) (w._emptyRefs = w._emptyRefs || new Map()).set(k, f); }
      }
      if (!changed) break;
    }
    return { worksheets, lite: true };
  }
  async function loadAny(buf) {
    try { return await loadXlsx(buf); }
    catch (e1) {
      try { const wb = await loadXlsxLite(buf); if (wb.worksheets.length) { wb.fallbackReason = e1.message; return wb; } } catch (e2) {  }
      throw e1;
    }
  }
  const norm = (s) => trim(s).replace(/\s+/g, ' ').toLowerCase();

  async function readGL(file, N, rules) {
    const out = { N, file: file.name, data: file.data, accFromName: null, accInFile: null, tab: null, headerRow: null, groupCol: null, groupColName: null, chassisCol: null, map: new Map(), dups: new Map(), count: 0, errors: [] };
    const base = file.name.replace(/^.*[\\/]/, '');
    const m = base.match(/GL[\s_.-]*(28\d{3})/i) || base.match(/(?:^|\D)(28\d{3})(?:\D|$)/);
    out.accFromName = m ? m[1] : null;
    if (rules && out.accFromName && trim(rules[out.accFromName] || '') === '-') { out.ignored = true; out.groupColName = 'ignoré (règle Paramètres)'; return out; }
    if (/\.(xls|xlsb)$/i.test(base)) { out.errors.push(`Format ${base.split('.').pop()} non lisible : enregistrez le fichier en .xlsx.`); return out; }
    let wb;
    try { wb = await loadAny(file.data); } catch (e) { out.errors.push('Fichier illisible (protégé par mot de passe ou abîmé ?) : ' + e.message); return out; }
    if (wb.fallbackReason) out.readNote = 'lu par le lecteur de secours';
    out.tabs = wb.worksheets.map((w) => w.name);
    const y = String(N);
    let ws = wb.worksheets.find((w) => trim(w.name) === y)
      || wb.worksheets.find((w) => new RegExp('(^|\\D)' + y + '(\\D|$)').test(w.name))
      || wb.worksheets.find((w) => trim(w.name) === y.slice(2));
    if (!ws) { out.errors.push(`Pas d'onglet « ${N} » (onglets trouvés : ${out.tabs.join(', ')}).`); return out; }
    out.tab = ws.name;
    const rule0 = rules && out.accFromName ? trim(rules[out.accFromName] || '') : '';
    if (rule0.startsWith('*')) { out.single = trim(rule0.slice(1)) || 'Groupe unique'; out.groupColName = `groupe unique « ${out.single} » (règle Paramètres)`; out.byRule = true; return out; }
    const width = Math.max(ws.actualColumnCount || 0, ws.columnCount || 0, 30);
    for (let r = 1; r <= Math.min(ws.rowCount, 15) && !out.accInFile; r++) for (const v of rowValues(ws, r, width)) { const mm = trim(v).match(/#\s*(28\d{3})/); if (mm) { out.accInFile = mm[1]; break; } }
    if (!out.accFromName && out.accInFile) out.accFromName = out.accInFile;
    let seenHeaders = null;
    for (let r = 1; r <= Math.min(ws.rowCount, 25); r++) {
      const raw = rowValues(ws, r, width);
      const vals = raw.map(norm);
      const ci = vals.findIndex((v) => /^chass(is|i)?\b/.test(v) || v === 'chassis number' || v === 'chassisnummer');
      if (ci >= 0) {
        out.headerRow = r; out.chassisCol = ci + 1;
        let gi = -1;
        const rule = rules && out.accFromName ? rules[out.accFromName] : null;
        if (rule) { gi = vals.findIndex((v) => v === norm(rule)); if (gi < 0) gi = vals.findIndex((v) => v.startsWith(norm(rule))); if (gi >= 0) out.byRule = true; else out.ruleMissed = rule; }
        if (gi < 0) gi = vals.findIndex((v) => v === 'account reconciliation');
        if (gi < 0) gi = vals.findIndex((v) => v.includes('account reconciliation') || /^account reconcil/.test(v));
        if (gi < 0) gi = raw.findIndex((v) => trim(v).replace(/\s+/g, ' ') === 'DEALER');
        let gname = gi >= 0 ? trim(raw[gi]) : null;
        if (gi < 0) {

          for (const d of [1, 2, 3, -1, -2, -3]) {
            const rr = r + d; if (rr < 1 || rr > ws.rowCount) continue;
            const raw2 = rowValues(ws, rr, width), v2 = raw2.map(norm);
            let g2 = rule ? v2.findIndex((v) => v === norm(rule)) : -1;
            if (g2 < 0) g2 = v2.findIndex((v) => v === 'account reconciliation' || /^account reconcil/.test(v));
            if (g2 >= 0 && g2 !== ci) { gi = g2; gname = trim(raw2[g2]); out.groupHeaderRow = rr; if (rule && v2[g2] === norm(rule)) { out.byRule = true; out.ruleMissed = null; } break; }
          }
        }
        if (gi >= 0) { out.groupCol = gi + 1; out.groupColName = gname; }
        else seenHeaders = raw.map(trim).filter(Boolean);
        break;
      }
    }
    if (!out.headerRow) { out.errors.push(`Ligne d'en-têtes avec « Chassis » introuvable dans les 25 premières lignes de l'onglet « ${ws.name} ».`); return out; }
    if (!out.groupCol) { out.errors.push(`Colonne de groupe introuvable : ni « Account Reconciliation » ni « DEALER »${out.ruleMissed ? ' ni « ' + out.ruleMissed + ' » (règle de ce compte)' : ''} en ligne ${out.headerRow}. En-têtes vus : ${seenHeaders.slice(0, 25).join(' | ')}. Indiquez la colonne de groupe de ce GL dans Paramètres.`); return out; }
    for (let r = out.headerRow + 1; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      const ch = normChassis(cv(row.getCell(out.chassisCol)));
      if (!ch) continue;
      out.count++;
      const g = trim(cv(row.getCell(out.groupCol)));
      if (out.map.has(ch)) out.dups.set(ch, (out.dups.get(ch) || 1) + 1);
      else out.map.set(ch, { group: g, row: r });
    }

    try {
      const hv = rowValues(ws, out.headerRow, width).map(norm);
      const di = hv.findIndex((v) => /^dealer( \/.*)?$/.test(v)), ei = hv.findIndex((v) => /^end ?customer/.test(v));
      const add = (mp, k, g) => { k = nameKey(k); if (!k || !g || /^to be check/i.test(g)) return; if (!mp.has(k)) mp.set(k, new Set()); mp.get(k).add(g); };
      out.dealerG = new Map(); out.endcG = new Map(); out.usedG = new Set(); out.groupIsDealer = (di >= 0 && di + 1 === out.groupCol) || /^dealer( \/.*)?$/.test(norm(out.groupColName || ''));
      for (let r = out.headerRow + 1; r <= ws.rowCount; r++) {
        const row = ws.getRow(r); if (!normChassis(cv(row.getCell(out.chassisCol)))) continue;
        const g = trim(cv(row.getCell(out.groupCol))); if (!g) continue; if (!/^to be check/i.test(g)) out.usedG.add(g);
        if (di >= 0) { const e_ = out.map.get(normChassis(cv(row.getCell(out.chassisCol)))); if (e_ && e_.row === r) e_.dealer = trim(cv(row.getCell(di + 1))); }
        if (di >= 0 && di + 1 !== out.groupCol) add(out.dealerG, keyClient(cv(row.getCell(di + 1))), g);
        if (ei >= 0 && ei + 1 !== out.groupCol) add(out.endcG, keyClient(cv(row.getCell(ei + 1))), g);
      }
      out.histG = [];
      const gn = norm(out.groupColName || '');
      for (const w of wb.worksheets.filter((w) => w !== ws && /^\s*20\d\d\s*$/.test(w.name) && +trim(w.name) < N).sort((a, b) => +trim(b.name) - +trim(a.name))) {
        let hr = null, ce = -1, cg = -1; const wd = Math.min(Math.max(w.actualColumnCount || 0, w.columnCount || 0), 80);
        for (let r = 1; r <= Math.min(w.rowCount, 12) && !hr; r++) { const v = rowValues(w, r, wd).map(norm); if (v.some((x) => /^chass/.test(x))) { hr = r; ce = v.findIndex((x) => /^end ?c|^end s/.test(x)); cg = v.findIndex((x) => x && (x === gn || /^account reconcil/.test(x))); } }
        const mp = new Map();
        if (hr && ce >= 0 && cg >= 0) for (let r = hr + 1; r <= w.rowCount; r++) { const row = w.getRow(r); add(mp, keyClient(cv(row.getCell(ce + 1))), trim(cv(row.getCell(cg + 1)))); }
        out.histG.push({ y: trim(w.name), mp });
      }
    } catch (e) { out.propErr = e.message; }
    try { out.glChecks = glChecks(ws, out, N); } catch (e) { out.glChecks = []; }
    if (!out.count) out.errors.push(`Aucun châssis sous la ligne d'en-têtes ${out.headerRow} (colonne ${out.chassisCol}).`);
    return out;
  }

  function provisionalVierge(S, glByAcc) {
    const tgt = Number('20' + S.period), dec = (S.N - 1) * 100 + 12;
    const vd = new Map();
    for (const v of S.vd5a.rows || []) { if (v.period && v.period !== S.period) continue; if (!vd.has(v.acc)) vd.set(v.acc, new Map()); const m = vd.get(v.acc); const e = m.get(v.chassis) || { amt: 0, debtor: v.debtor, endc: v.endc }; e.amt += v.amt; if (!e.debtor) e.debtor = v.debtor; if (!e.endc) e.endc = v.endc; m.set(v.chassis, e); }
    const known = (a) => (S.rvx.movByAcc && S.rvx.movByAcc[a] != null) || vd.has(a);
    const master = [], linkedOf = {};
    for (const [acc, gl] of Object.entries(glByAcc)) {
      if (!gl || gl.errors.length || gl.single) continue;
      const linked = (S.rvx.pairs && S.rvx.pairs[acc]) || ['285', '284'].map((p) => p + acc.slice(3)).find(known) || '285' + acc.slice(3);
      linkedOf[acc] = linked;
      const bal = new Map(), attr = new Map(), news = new Set();
      for (const x of gl.rowsData || []) { let b = 0; for (const [m, v] of x.mv) if (m >= dec && m < tgt) b += v; bal.set(x.ch, (bal.get(x.ch) || 0) + b); if (!attr.has(x.ch)) attr.set(x.ch, x); }
      const mv = new Map(); for (const a of [acc, linked]) for (const [ch, e] of vd.get(a) || new Map()) { const o = mv.get(ch) || { amt: 0, debtor: e.debtor, endc: e.endc }; o.amt += e.amt; mv.set(ch, o); }
      for (const [ch, e] of mv) { if (!bal.has(ch)) news.add(ch); bal.set(ch, (bal.get(ch) || 0) + e.amt); }
      for (const [ch, b] of bal) {
        if (Math.abs(b) < 0.005) continue;
        const a = attr.get(ch) || {}, e = mv.get(ch) || {};
        master.push({ acc, chassis: ch, amt: r2(b), cc: 1, year: a.year || S.N, delivery: a.delivery || null, order: a.order || '', debtor: a.dealer || e.debtor || '', endc: a.endc || e.endc || '', provisional: true, isNew: news.has(ch) });
      }
    }
    return { master, blocks: [], ao: null, vd5aTab: {}, errors: [], period: S.period, provisional: true, linkedOf };
  }
  function glChecks(ws, gl, N) {
    const ck = [], h = gl.headerRow, width = Math.max(ws.actualColumnCount || 0, ws.columnCount || 0, 30);
    const mc = monthHeaderMap(ws, h, width), dec = (N - 1) * 100 + 12, jan = N * 100 + 1;
    gl.monthCols = mc;
    const ms = [...mc.keys()];
    if (ms.length && !mc.has(jan)) ck.push({ sev: 'KO', name: `En-têtes des mois de l'onglet « ${gl.tab} »`, expl: `La ligne ${h} commence par ${ms.slice(0, 3).join(', ')}… au lieu de ${dec}, ${jan}… (en-têtes de l'année précédente) : corrigez la ligne ${h}, sinon la colonne du mois n'est pas trouvée.` });
    const cols = [...mc.entries()].filter(([m]) => m >= dec && m <= N * 100 + 12);
    const mv = new Map(cols.map(([m]) => [m, 0])), xfer = []; let blank = 0;
    const hc = (re) => { for (let c = 1; c <= Math.min(width, 80); c++) if (re.test(norm(cv(ws.getRow(h).getCell(c))))) return c; return null; };
    const ac = { dealer: hc(/^dealer( \/.*)?$/), endc: hc(/^end ?c/), year: hc(/^year$/), delivery: hc(/^delivery/), order: hc(/^orders?$/) };
    const ym6 = (v) => (v instanceof Date ? v.getUTCFullYear() * 100 + v.getUTCMonth() + 1 : /^\d{6}/.test(trim(v)) ? Number(trim(v).slice(0, 6)) : null);
    gl.rowsData = [];
    for (let r = h + 1; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      if (/movement in the month|closing balance|^total\b/i.test(trim(cv(row.getCell(1))))) break;
      const ch = normChassis(cv(row.getCell(gl.chassisCol)));
      if (!ch) { if (++blank > 15) break; continue; } blank = 0;
      let bal = 0; const rm = new Map(); for (const [m, c] of cols) { const x = num(cv(row.getCell(c))) || 0; mv.set(m, mv.get(m) + Math.abs(x)); bal += x; if (x) rm.set(m, x); }
      const g_ = (k) => (ac[k] ? cv(row.getCell(ac[k])) : null);
      gl.rowsData.push({ r, ch, mv: rm, dealer: trim(g_('dealer')), endc: trim(g_('endc')), year: num(g_('year')) || null, delivery: ym6(g_('delivery')), order: trim(g_('order')) });
      if (/^DUMMY/i.test(ch) || Math.abs(bal) < 0.5) continue;
      for (let c = 1; c <= width; c++) { const t = cv(row.getCell(c)); if (typeof t === 'string' && /x-?fer|transf/i.test(t) && /dummy/i.test(t)) { const d = t.match(/(20\d\d)\s?[-/.]?\s?(0[1-9]|1[0-2])\b/); xfer.push({ chassis: ch, row: r, bal: r2(bal), txt: trim(t), ym: d ? +(d[1] + d[2]) : null }); break; } }
    }
    gl.monthMove = mv; gl.xfer = xfer;
    if (false) ck.push({ sev: 'WARNING', name: 'Transfert vers DUMMY commenté mais non saisi', gap: Math.abs(r2(xfer.reduce((t, x) => t + x.bal, 0))), expl: `${xfer.length} châssis ont un commentaire de transfert vers DUMMY mais un solde encore ouvert (${fmt(r2(xfer.reduce((t, x) => t + x.bal, 0)))} €) : saisir le transfert (sortie sur le châssis, entrée sur la ligne DUMMY).`, where: xfer.slice(0, 12).map((x) => `ligne ${x.row} ${x.chassis} ${fmt(x.bal)} € (« ${x.txt} »)`).join(' ; ') });
    return ck;
  }

  function parseCSV(text) {
    const lines = text.replace(/\r/g, '').split('\n').filter((l) => l.trim() !== '');
    if (!lines.length) return [];
    const head = lines.slice(0, 5).join('\n');
    const delim = (head.match(/;/g) || []).length > (head.match(/,/g) || []).length ? ';' : (head.includes('\t') && !head.includes(',') ? '\t' : ',');
    return lines.map((l) => {
      const out = []; let cur = '', q = false;
      for (let i = 0; i < l.length; i++) {
        const ch = l[i];
        if (q) { if (ch === '"') { if (l[i + 1] === '"') { cur += '"'; i++; } else q = false; } else cur += ch; }
        else if (ch === '"') q = true;
        else if (ch === delim) { out.push(cur); cur = ''; }
        else cur += ch;
      }
      out.push(cur);
      return out;
    });
  }

  const VD5A_STD = ['VD5A', 'Sortkey1', 'Sortkey2', 'Sortkey3', 'Accounting Unit', 'Revenu Country', 'Invoice type', 'Turnover Debtor nr', 'Turnover Debtor name', 'Type name', 'Order number', 'Chassis number', 'Account number', 'Centre number', 'Warranty start date', 'OMS CFO', 'Turnover posting date', 'Paid Status of detailled journal entry', 'Posting Period detailed SA journal entry', 'Reference number of detailled SA journal entry', 'Invoice number of detailled journal entry', 'Description', 'Debit postings', 'Debit postings sign', 'Credit postings', 'Credit postings sign', 'Variance between debit and credit postings', 'Variance sign', 'End customer code', 'End Customer name', 'Debtor nr of detailled SA journal entry', 'Posting date of detailled SA journal entry', 'Sales Channel BP', 'BP End customer Type', 'SA-type debtor det entry', 'Classification type', 'Invoice type description', 'Debtor name of detailled journal entry', 'Company currency code', 'Debit postings in 2nd/market currency', 'Credit postings in 2nd/market currency', 'Variance db and cr postings in 2nd/market currency', '2nd/market currency', 'Market code Z-type', 'SUName', 'ROName'];
  const VD5A_KEYS = {
    chassis: [/^chassis$/i, /chassis/i, /chs/i],
    account: [/^account$/i, /acc.*num/i, /account/i, /compte/i, /g\/?l/i],
    code: [/movement.*code/i, /mvt/i, /code.*mouv/i, /^code$/i, /movement/i, /mouvement/i],
    debit: [/^deb/i, /debit/i],
    credit: [/^cred/i, /credit/i],
    amount: [/^amount$/i, /montant/i, /amount/i, /^variance between debit and credit postings$/i],
    date: [/invoice.*date/i, /date.*fact/i, /bill.*date/i, /^date/i, /date/i],
    debtor: [/^turnover debtor name$/i, /debtor name/i, /debtor/i, /débiteur/i, /debiteur/i],
    endc: [/^end customer name$/i, /end.?customer/i, /client.*final/i],
    period: [/posting period/i, /period/i, /période/i, /periode/i],
  };
  function mapHeader(vals, keys) {
    const res = {}; const used = new Set();
    for (const [k, pats] of Object.entries(keys)) {
      for (const p of pats) { const i = vals.findIndex((v, j) => !used.has(j) && p.test(trim(v))); if (i >= 0) { res[k] = i; used.add(i); break; } }
    }
    return res;
  }
  async function readVD5A(file) {
    let table;

    const u8 = typeof file.data === 'string' ? null : file.data instanceof Uint8Array ? file.data : new Uint8Array(file.data);
    const isZip = u8 && u8[0] === 0x50 && u8[1] === 0x4b, isOle = u8 && u8[0] === 0xd0 && u8[1] === 0xcf;
    if (typeof file.data === 'string' || (!isZip && !isOle)) {
      let text;
      if (typeof file.data === 'string') text = file.data;
      else if (u8[0] === 0xff && u8[1] === 0xfe) text = new TextDecoder('utf-16le').decode(u8);
      else if (u8[0] === 0xfe && u8[1] === 0xff) text = new TextDecoder('utf-16be').decode(u8);
      else if (u8[0] === 0xef && u8[1] === 0xbb && u8[2] === 0xbf) text = new TextDecoder('utf-8').decode(u8);
      else text = new TextDecoder('latin1').decode(u8);
      table = parseCSV(text.replace(/^\uFEFF/, ''));
    } else {
      const wb = await loadAny(file.data);
      const ws = wb.worksheets[0];
      table = [];
      for (let r = 1; r <= ws.rowCount; r++) table.push(rowValues(ws, r));

      const one = table.slice(0, 10).filter((t) => t && t.filter((v) => v != null && v !== '').length === 1 && /[,;\t]/.test(String(t.find((v) => v != null && v !== ''))));
      if (one.length >= 3) table = parseCSV(table.map((t) => String((t || []).find((v) => v != null && v !== '') ?? '')).join('\n'));
    }
    table = table.map((t) => (t || []).map((v) => (typeof v === 'string' ? v.replace(/^\uFEFF/, '') : v)));

    const rawAt = table.slice(0, 5).findIndex((t) => trim(t[0]) === 'VD5A' && t.length >= 25);
    if (rawAt >= 0 && !table.slice(0, 15).some((t) => t.some((v) => /^chassis number$/i.test(trim(v))))) table.splice(rawAt, 0, VD5A_STD.slice());
    let best = null;
    for (let r = 0; r < Math.min(table.length, 15); r++) {
      const m = mapHeader(table[r].map((v) => (typeof v === 'string' ? v : '')), VD5A_KEYS);
      const score = Object.keys(m).length;
      if (!best || score > best.score) best = { r, m, score };
    }
    const out = { rows: [], cols: best ? best.m : {}, headerRow: best ? best.r + 1 : null, errors: [], periods: {} };
    if (!best || best.m.chassis == null || best.m.account == null || (best.m.amount == null && best.m.debit == null)) {
      const l0 = (table[0] || []).map((v) => trim(v)).join(' | ').slice(0, 120);
      out.errors.push(`VD5A : colonnes châssis / compte / montant non reconnues (fichier ${file.name}, ${table.length} lignes, ${(table[0] || []).length} colonnes ; début : « ${l0} »). Déposez le fichier VD5A brut (…P0019.TXT) tel qu'il sort du système, sans l'ouvrir ni l'enregistrer dans Excel.`);
      return out;
    }
    const M = best.m;
    for (let r = best.r + 1; r < table.length; r++) {
      const t = table[r];
      const acc = accOf(t[M.account]);
      const ch = normChassis(t[M.chassis]);
      if (!acc || !ch) continue;
      let amt;
      if (M.amount != null) amt = num(t[M.amount]);
      else { const d = num(t[M.debit]) || 0, c = M.credit != null ? num(t[M.credit]) || 0 : 0; amt = c < 0 ? d + c : d - c; }
      if (isNaN(amt)) continue;
      const row = { acc, chassis: ch, amt, code: M.code != null ? trim(t[M.code]).replace(/\s+/g, ' ') : '', debtor: M.debtor != null ? trim(t[M.debtor]) : '', endc: M.endc != null ? trim(t[M.endc]) : '', line: r + 1 };
      if (M.period != null) { const p = periodKey(t[M.period]); if (p) { row.period = p; out.periods[p] = (out.periods[p] || 0) + 1; } }
      out.rows.push(row);
    }
    const ps = Object.entries(out.periods).sort((a, b) => b[1] - a[1]);
    out.period = ps.length ? ps[0][0] : null;
    out.allPeriods = ps.map((p) => p[0]);
    return out;
  }

  async function readEXP100(file) {
    const wb = await loadAny(file.data);
    const out = { rows: [], period: null, errors: [] };
    let ws = wb.worksheets[0];
    let hdr = null;
    for (const w of wb.worksheets) {
      for (let r = 1; r <= Math.min(w.rowCount, 25); r++) {
        const vals = rowValues(w, r, 80);
        for (const v of vals) { const s = trim(v); const m = s.match(/Time:\s*(\d{4})\/(\d{2})\/01/i); if (m && !out.period) out.period = m[1].slice(2) + m[2]; }
        if (!hdr && vals.some((v) => /chassis/i.test(trim(v)))) { hdr = { r, vals: vals.map(trim) }; ws = w; }
      }
      if (hdr) break;
    }
    if (!hdr) { out.errors.push('EXP100 : ligne d\'en-têtes avec « Chassis » introuvable.'); return out; }
    const ci = hdr.vals.findIndex((v) => /chassis/i.test(v));
    const si = hdr.vals.findIndex((v) => /sub\s*elem/i.test(v));
    let ai = -1;
    for (let i = hdr.vals.length - 1; i >= 0; i--) if (/amount|provision|montant|value|valeur/i.test(hdr.vals[i])) { ai = i; break; }
    out.cols = { chassis: ci, subElem: si, amount: ai };
    if (ai < 0) { out.errors.push('EXP100 : colonne de montant non reconnue.'); }
    for (let r = hdr.r + 1; r <= ws.rowCount; r++) {
      const vals = rowValues(ws, r, Math.max(ci, si, ai) + 1);
      const ch = normChassis(vals[ci]);
      if (!ch || /total/i.test(ch)) continue;
      out.rows.push({ chassis: ch, sub: si >= 0 ? trim(vals[si]) : '', amt: ai >= 0 ? num(vals[ai]) || 0 : 0 });
    }
    return out;
  }

  function splitAR(g, m, prevNames, glDealer) {

    if (!g || !['GAMMA', 'ALPHA', 'BETA', 'ALPHAGROUP', 'BETAGROUP'].includes(compact(g))) return g;
    const d = nameKey(glDealer || '') || nameKey(m.debtor || '');
    const fam = /^ALPHA\b/.test(d) ? 'ALPHA' : /^BETA\b/.test(d) ? 'BETA' : null;
    if (!fam) return g;
    const re = new RegExp('^' + fam + '\\b');
    const hit = prevNames && prevNames.size ? [...prevNames.values()].find((n) => re.test(nameKey(n))) : null;
    return hit || fam + ' Group';
  }

  const TARIFF_ACC = new Set(['28305']);
  function moveRow(pv, m, from, to) {
    const y = m.year == null ? NO_YEAR : m.year, A = pv.groups.get(from);
    if (A) {
      A.amt -= m.amt; A.cnt -= m.cc; A.chassis.delete(m.chassis); A.rows = A.rows.filter((x) => x !== m);
      if (m.debtor && A.debtors.has(m.debtor)) { A.debtors.set(m.debtor, A.debtors.get(m.debtor) - 1); if (!A.debtors.get(m.debtor)) A.debtors.delete(m.debtor); }
      const Y = A.years.get(y); if (Y) { Y.amt -= m.amt; Y.cnt -= m.cc; if (!Y.cnt) A.years.delete(y); }
      if (!A.rows.length) pv.groups.delete(from);
    }
    if (!pv.groups.has(to)) pv.groups.set(to, { name: to, years: new Map(), amt: 0, cnt: 0, chassis: new Map(), debtors: new Map(), rows: [] });
    const B = pv.groups.get(to); if (!B.years.has(y)) B.years.set(y, { amt: 0, cnt: 0 });
    const Y = B.years.get(y); Y.amt += m.amt; Y.cnt += m.cc; B.amt += m.amt; B.cnt += m.cc; B.rows.push(m);
    B.chassis.set(m.chassis, (B.chassis.get(m.chassis) || 0) + m.amt); if (m.debtor) B.debtors.set(m.debtor, (B.debtors.get(m.debtor) || 0) + 1);
  }

  function tariffPass(pv, gl) {
    const auto = new Set(pv.proposed.filter((p) => p.from !== 'saisi').map((p) => p.chassis)), manual = new Set((pv.manual || []).map((p) => p.chassis));
    const skip = (g) => /^DUMMY/.test(g) || g === NOT_FOUND || g === EMPTY_GROUP;
    const key = (a) => Math.round(Math.abs(a));

    const byAmt = new Map(), byAmtY = new Map();
    const inc = (M, k, g) => { if (!M.has(k)) M.set(k, new Map()); const mp = M.get(k); mp.set(g, (mp.get(g) || 0) + 1); };
    for (const [g, G] of pv.groups) { if (skip(g)) continue; for (const m of G.rows) { if (auto.has(m.chassis) || Math.abs(m.amt) < 1) continue; inc(byAmt, key(m.amt), g); inc(byAmtY, m.year + '|' + key(m.amt), g); } }
    const one1 = (mp) => { if (!mp || mp.size !== 1) return null; const [g, n] = [...mp][0]; return n >= 2 ? { g, n } : null; };
    const only = (a, y) => { const ty = one1(byAmtY.get(y + '|' + key(a))); if (ty) return { ...ty, y }; const mpY = byAmtY.get(y + '|' + key(a)); if (mpY && mpY.size > 1) return null; return one1(byAmt.get(key(a))); };
    for (const p of pv.proposed) {
      if (manual.has(p.chassis) || p.from === 'saisi') continue;
      const t = only(p.amt, p.year); if (t && t.g === p.group) { if (p.weak) { p.weak = false; p.from += ', montant confirmé'; } continue; } if (!t) continue;
      moveRow(pv, p.row, p.group, t.g);
      p.from = `montant ${fmt0(Math.abs(p.amt))} € = tarif ${t.g}${t.y ? ' ' + t.y : ''} (${t.n} châssis du GL) ; ${p.from} donnait ${p.group}`; p.group = t.g; p.weak = false;
    }
    for (const m of pv.notFound) {
      const t = only(m.amt, m.year); if (!t) continue;
      const s0 = pv.sugg.get(m.chassis), tf = `montant ${fmt0(Math.abs(m.amt))} € = tarif ${t.g}${t.y ? ' ' + t.y : ''} (${t.n} châssis du GL)`;
      if (s0 && s0.group === t.g) { s0.weak = false; s0.from += ', ' + tf; }
      else pv.sugg.set(m.chassis, { group: t.g, from: tf + (s0 ? ` ; ${s0.from} donnait ${s0.group}` : ''), weak: false });
    }
    pv.tariffWarn = [];
    for (const [g, G] of pv.groups) {
      if (skip(g)) continue;
      for (const m of G.rows) {
        if (auto.has(m.chassis) || pv.ovSet.has(m.chassis) || Math.abs(m.amt) < 1) continue;
        { const rl = ruleLine(pv.acc, m, (gl.map.get(m.chassis) || {}).dealer); if (rl && compact(rl.line) === compact(g)) continue; }
        const mp = byAmtY.get(m.year + '|' + key(m.amt)); if (!mp || (mp.get(g) || 0) > 1) continue;
        const other = [...mp].filter(([h]) => h !== g);
        if (other.length === 1 && other[0][1] >= 3) pv.tariffWarn.push({ chassis: m.chassis, amt: m.amt, group: g, tg: other[0][0], n: other[0][1], debtor: m.debtor, endc: m.endc });
      }
    }
  }
  function buildPivot(acc, master, gl, N, prevNames) {
    const rows = master.filter((m) => m.acc === acc);
    const pv = { acc, labels: new Map(), groups: new Map(), total: 0, count: 0, masterTotal: 0, masterCount: rows.length, notFound: [], proposed: [], manual: [], dups: [], emptyGroup: [], overrides: [], ovSet: new Set(), sugg: new Map(), famWarn: [], debtorFix: [] };
    const seenDup = new Set();
    for (const m of rows) {
      pv.masterTotal += m.amt;
      let g;
      if (m.chassis === 'DUMMY001' || /^DUMMY/.test(m.chassis)) g = m.chassis;
      else {

        const ov = gl.override && gl.override[m.chassis] ? trim(gl.override[m.chassis]) : '';
        const glHit = gl.single ? { group: gl.single } : gl.map.get(m.chassis);
        const hit0 = ov ? { group: ov, override: true } : glHit;

        let hit = hit0;

        if (!ov && glHit && glHit.group && !gl.single) {
          const fx = debtorFix(acc, gl, m.chassis, glHit.group, [m.debtor, glHit.dealer]);
          if (fx) { hit = { group: fx.to, fixed: true }; pv.debtorFix.push({ chassis: m.chassis, amt: m.amt, year: m.year, debtor: fx.debtor, endc: m.endc, from: glHit.group, to: fx.to }); }
        }

        if (acc === BNS_ACC && glHit && glHit.group && !ov) {
          const cg = compact(glHit.group), d = nameKey(glHit.dealer || m.debtor || ''), fam = /^ALPHA\b/.test(d) ? 'ALPHA' : /^BETA\b/.test(d) ? 'BETA' : null;
          if (false) pv.famWarn.push({ chassis: m.chassis, amt: m.amt, year: m.year, group: glHit.group, dealer: glHit.dealer || m.debtor, to: fam === 'ALPHA' ? 'ALPHA' : 'GAMMA' });
        }
        if (ov) { pv.ovSet.add(m.chassis); pv.overrides.push({ chassis: m.chassis, amt: m.amt, year: m.year, debtor: m.debtor, endc: m.endc, from: glHit && glHit.group ? glHit.group : '(absent du GL)', to: ov, inGL: !!(glHit && glHit.group) }); }
        const man = !hit ? trim((gl.manual && gl.manual[m.chassis]) || FIXED_GROUPS[acc + '|' + m.chassis] || '') : '';
        const bR = bnsRec(gl, m.chassis), mP = bR && bR.dealer ? { ...m, debtor: bR.dealer } : m;

        if (!hit && !man) { const sg = proposeGroup(gl, mP, acc); if (sg && sg.group) pv.sugg.set(m.chassis, { group: sg.group, from: sg.from + (bR && bR.dealer ? ` (concession du suivi BNS OTHER : ${bR.dealer})` : ''), weak: !!sg.weak }); }
        const prop = !hit && man ? { group: man, from: 'saisi' } : null;
        if (!hit && prop) { const k = prop.group.replace(/\s+/g, ' ').toLocaleUpperCase('fr'); if (!pv.labels.has(k)) pv.labels.set(k, prop.group.replace(/\s+/g, ' ')); g = pv.labels.get(k); (man ? pv.manual : pv.proposed).push({ chassis: m.chassis, amt: m.amt, year: m.year, debtor: m.debtor, endc: m.endc, group: g, from: prop.from, weak: !!prop.weak && !man, row: m }); }
        else if (!hit) { g = NOT_FOUND; pv.notFound.push(m); }
        else if (!hit.group) { g = EMPTY_GROUP; pv.emptyGroup.push(m); }
        else { const k = hit.group.replace(/\s+/g, ' ').toLocaleUpperCase('fr'); if (!pv.labels.has(k)) pv.labels.set(k, hit.group.replace(/\s+/g, ' ')); g = pv.labels.get(k); }
        if (gl.dups.has(m.chassis) && !seenDup.has(m.chassis)) { seenDup.add(m.chassis); pv.dups.push({ chassis: m.chassis, n: gl.dups.get(m.chassis), amt: 0, group: hit ? hit.group : '' }); }
      }
      if (gl.dups.has(m.chassis)) { const d = pv.dups.find((x) => x.chassis === m.chassis); if (d) d.amt += m.amt; }
      if (!pv.groups.has(g)) pv.groups.set(g, { name: g, years: new Map(), amt: 0, cnt: 0, chassis: new Map(), debtors: new Map(), rows: [] });
      const G = pv.groups.get(g);
      const y = m.year == null ? NO_YEAR : m.year;
      if (!G.years.has(y)) G.years.set(y, { amt: 0, cnt: 0 });
      const Y = G.years.get(y); Y.amt += m.amt; Y.cnt += m.cc;
      G.amt += m.amt; G.cnt += m.cc; G.rows.push(m);
      G.chassis.set(m.chassis, (G.chassis.get(m.chassis) || 0) + m.amt);
      if (m.debtor) G.debtors.set(m.debtor, (G.debtors.get(m.debtor) || 0) + 1);
      pv.total += m.amt; pv.count += m.cc;
    }
    if (TARIFF_ACC.has(acc)) tariffPass(pv, gl);

    if (acc === BNS_ACC && gl.bns && gl.bns.byChassis) {
      const B = { amount: [], absent: [], paid: [] }, net = new Map(), info = new Map();
      for (const m of rows) { if (/^DUMMY/.test(m.chassis)) continue; net.set(m.chassis, r2((net.get(m.chassis) || 0) + m.amt)); if (!info.has(m.chassis)) info.set(m.chassis, m); }
      for (const [ch, a] of net) {
        if (Math.abs(a) < 0.5) continue;
        const m = info.get(ch), recs = gl.bns.byChassis.get(ch);
        if (!recs || !recs.length) { if (m.delivery == null || m.delivery >= 202506) B.absent.push({ chassis: ch, amt: a, debtor: m.debtor, delivery: m.delivery }); continue; }
        const rec = recs[recs.length - 1], ba = recs.reduce((t, x) => t + (Math.abs(num(x.amount)) || 0), 0);
        if (ba && Math.abs(Math.abs(a) - ba) >= 1) B.amount.push({ chassis: ch, amt: a, bns: ba, dealer: rec.dealer, demande: rec.demande });
        const st = recs.map((x) => trim(x.statut)).filter(Boolean).pop() || '';
        if (/pay|paiement/i.test(st) && !/attente/i.test(st)) B.paid.push({ chassis: ch, amt: a, statut: st, demande: rec.demande, dealer: rec.dealer });
      }
      pv.bnsCheck = B;
    }

    pv.dealerWarn = [];
    if (!gl.groupIsDealer && PDF_IDX.idx[acc] && !PDF_IDX.multi.has(acc)) {
      const fixedSet = new Set(pv.debtorFix.map((x) => x.chassis));
      const auto = new Set(pv.proposed.map((p) => p.chassis)), dp = ['GAMMA', 'ALPHA', 'BETA', 'ALPHAGROUP', 'BETAGROUP'];
      for (const [g, G] of pv.groups) {
        if (/^DUMMY/.test(g) || g === NOT_FOUND || g === EMPTY_GROUP) continue;
        for (const m of G.rows) {
          if (auto.has(m.chassis) || pv.ovSet.has(m.chassis) || fixedSet.has(m.chassis)) continue;
          { const rl = ruleLine(acc, m, (gl.map.get(m.chassis) || {}).dealer); if (rl && compact(rl.line) === compact(g)) continue; }
          const bR = bnsRec(gl, m.chassis), pd = pdfDealerAR(acc, (bR && bR.dealer) || m.debtor); if (!pd || pd.ars.length !== 1) continue;
          const ar = pd.ars[0]; if (compact(ar) === compact(g) || (compact(ar) === 'GAMMA' && dp.includes(compact(g)))) continue;
          pv.dealerWarn.push({ chassis: m.chassis, amt: m.amt, year: m.year, group: g, ar, dealer: (bR && bR.dealer ? bR.dealer + ' (suivi BNS)' : pd.dealer), endc: m.endc });
        }
      }
    }

    { const keep = [], prop = new Set(pv.proposed.map((p) => p.chassis));
      for (const p of pv.proposed) {
        if (gl.groupIsDealer) { keep.push(p); continue; }
        const G = pv.groups.get(p.group); const am = G.rows.filter((x) => !prop.has(x.chassis)).map((x) => Math.abs(x.amt)).filter((x) => x > 0.01).sort((x, y) => x - y);
        const med = am.length ? am[Math.floor(am.length / 2)] : null, a = Math.abs(p.amt);
        if (med != null ? a <= med * 20 || Math.sign(p.amt) !== Math.sign(G.rows.find((x) => !prop.has(x.chassis)).amt) : /client final|nom de la ligne/.test(p.from)) { keep.push(p); continue; }
        const m = p.row, y = m.year == null ? NO_YEAR : m.year;
        G.amt -= m.amt; G.cnt -= m.cc; G.chassis.delete(m.chassis); G.rows = G.rows.filter((x) => x !== m);
        const Y = G.years.get(y); if (Y) { Y.amt -= m.amt; Y.cnt -= m.cc; if (!Y.cnt) G.years.delete(y); }
        if (!G.cnt) pv.groups.delete(p.group);
        if (!pv.groups.has(NOT_FOUND)) pv.groups.set(NOT_FOUND, { name: NOT_FOUND, years: new Map(), amt: 0, cnt: 0, chassis: new Map(), debtors: new Map(), rows: [] });
        const N_ = pv.groups.get(NOT_FOUND);
        if (!N_.years.has(y)) N_.years.set(y, { amt: 0, cnt: 0 }); const Yn = N_.years.get(y); Yn.amt += m.amt; Yn.cnt += m.cc;
        N_.amt += m.amt; N_.cnt += m.cc; N_.rows.push(m); N_.chassis.set(m.chassis, (N_.chassis.get(m.chassis) || 0) + m.amt); pv.notFound.push(m);
      }
      pv.proposed = keep; }
    return pv;
  }

  const FIXED_GROUPS = CFG.FIXED_GROUPS || {};

  const LINE_RULES = CFG.LINE_RULES || [];
  function ruleLine(acc, m, dealer) {
    for (const r of LINE_RULES) {
      if (r.acc !== acc) continue;
      const v = r.on === 'endc' ? [m.endc, m.debtor] : [dealer, m.debtor];
      if (v.some((x) => x && r.re.test(nameKey(x)))) return r;
    }
    return null;
  }
  const nameKey = (v) => { const t = String(v == null ? '' : v).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase().replace(/[.,'’()\-_/&]+/g, ' ').replace(/\b(S ?A ?S ?U?|S ?A|SARL|EURL|SNC|SASU|SA)\b/g, ' ').replace(/\b\d{2,3}\b/g, ' ').replace(/\s+/g, ' ').trim(); return t; };

  const REF_MAP = CFG.REF_MAP || {};

  const DEALER_AR = CFG.DEALER_AR || {};

  const LESSORS = CFG.LESSORS || [];
  const compact = (g) => nameKey(g).replace(/[^A-Z0-9]/g, '');
  const dealerAR = (d) => { const k = nameKey(d); if (!k) return null; for (const [ar, ds] of Object.entries(DEALER_AR)) if (ds.some((x) => k === x || k.startsWith(x + ' ') || k.endsWith(' ' + x))) return ar; return null; };
  const isLessor = (d) => { const k = nameKey(d); return !!k && LESSORS.some((x) => k === x || k.startsWith(x)) && !(CFG.LESSOR_EXCEPT_RE && CFG.LESSOR_EXCEPT_RE.test(k)); };
  const STOP = new Set(['TRANSPORT', 'TRANSPORTS', 'TRS', 'TPTS', 'TPT', 'LOGISTIQUE', 'LOGISTICS', 'GROUPE', 'GROUP', 'STE', 'SOCIETE', 'ETS', 'ETABLISSEMENTS', 'ET', 'FILS', 'DE', 'DU', 'DES', 'LA', 'LE', 'LES', 'SERVICE', 'SERVICES', 'FRANCE', 'LOCATION', 'EXPRESS']);
  const sig = (k) => k.split(' ').filter((t) => t.length >= 3 && !STOP.has(t));

  function groupsFor(k, glMap, refMap) {
    if (!k) return null;
    const gs = glMap && glMap.get(k); if (gs && gs.size) return { set: new Set(gs), near: false, src: 'GL' };
    const rs = refMap && refMap[k]; if (rs && rs.length) return { set: new Set(rs), near: false, src: 'ref' };
    const a = sig(k); if (!a.length) return null;
    const near = (keys, get) => { const out = new Set(); for (const k2 of keys) { const b = sig(k2); if (!b.length) continue; const [sh, lo] = a.length <= b.length ? [a, b] : [b, a]; if (sh.every((t) => lo.includes(t))) for (const g of get(k2) || []) out.add(g); } return out; };
    const og = near(glMap ? glMap.keys() : [], (x) => glMap.get(x)); if (og.size) return { set: og, near: true, src: 'GL' };
    const orf = near(Object.keys(refMap || {}), (x) => refMap[x]); return orf.size ? { set: orf, near: true, src: 'ref' } : null;
  }

  const LEARN_KEY = 'frdi_learn_v1';

  const OV_KEY = 'frdi_override_v1';
  function ovGet() { try { return JSON.parse(localStorage.getItem(OV_KEY) || '{}') || {}; } catch (e) { return {}; } }
  function ovSave(acc, o) { try { const A = ovGet(); if (o && Object.keys(o).length) A[acc] = o; else delete A[acc]; localStorage.setItem(OV_KEY, JSON.stringify(A)); } catch (e) {  } }
  function learnGet() { try { return JSON.parse(localStorage.getItem(LEARN_KEY) || '{}') || {}; } catch (e) { return {}; } }
  function learnSave(acc, pairs) {
    try { const L = learnGet(); L[acc] = L[acc] || {}; for (const [endc, g] of pairs) { const k = nameKey(endc); if (k && g) L[acc][k] = g; } localStorage.setItem(LEARN_KEY, JSON.stringify(L)); return true; } catch (e) { return false; }
  }

  const PDF_MAP = CFG.PDF_MAP || { ar: {}, sp: {}, type: {} };
  const PDF_IDX = (() => { const idx = {}; const canon = {}; for (const [sp, d] of Object.entries(PDF_MAP.sp)) canon[nameKey(sp)] = d;
    for (const [acc, ds] of Object.entries(PDF_MAP.ar)) { const m = new Map(); for (const [d, ars] of Object.entries(ds)) m.set(nameKey(d), { dealer: d, ars }); idx[acc] = m; }
    const multi = new Set(Object.entries(PDF_MAP.ar).filter(([, ds]) => Object.values(ds).some((a) => a.length > 1)).map(([a]) => a));
    return { idx, canon, multi }; })();

  const BNS_ALIAS = CFG.BNS_ALIAS || {};
  const BNS_ACC = '28306';
  function bnsRec(gl, ch) { const L = gl && gl.bns && gl.bns.byChassis ? gl.bns.byChassis.get(ch) : null; return L && L.length ? L[L.length - 1] : null; }

  const LINE_RENAME = CFG.LINE_RENAME || {};
  function renameLine(acc, g) {
    const t = trim(g); if (!t) return g;
    for (const r of LINE_RENAME[acc] || []) if (r.re.test(t)) return r.to;
    return g;
  }
  function applyRename(gl) {
    const acc = gl && (gl.accFromName || gl.acc); if (!acc || !LINE_RENAME[acc] || gl.groupIsDealer) return;
    let n = 0;
    for (const v of gl.map.values()) if (v && v.group) { const t = renameLine(acc, v.group); if (t !== v.group) { v.glGroup = v.group; v.group = t; n++; } }
    const rs = (set) => { const out = new Set(); for (const g of set) out.add(renameLine(acc, g)); return out; };
    if (gl.usedG) gl.usedG = rs(gl.usedG);
    for (const mp of [gl.dealerG, gl.endcG]) if (mp) for (const [k, s] of mp) mp.set(k, rs(s));
    for (const hy of gl.histG || []) if (hy.mp) for (const [k, s] of hy.mp) hy.mp.set(k, s instanceof Set ? rs(s) : renameLine(acc, s));
    gl.renamed = n;
  }
  function pdfDealerAR(acc, debtor) {
    const x = pdfDealerAR0(acc, debtor);
    if (!x || !LINE_RENAME[acc]) return x;
    return { ...x, ars: [...new Set(x.ars.map((a) => renameLine(acc, a)))] };
  }
  function pdfDealerAR0(acc, debtor) {
    if (debtor) { const ak = BNS_ALIAS[nameKey(debtor)] || BNS_ALIAS[nameKey(debtor).replace(/\s+\d+$/, '')]; if (ak) debtor = ak; }
    const m = PDF_IDX.idx[acc]; if (!m || !debtor) return null;
    let k = nameKey(debtor); if (m.has(k)) return m.get(k);
    const c = PDF_IDX.canon[k]; if (c && m.has(nameKey(c))) return m.get(nameKey(c));
    for (const [k2, v] of m) { if (k2.split(' ').length >= 2 && (k.startsWith(k2 + ' ') || k2.startsWith(k + ' '))) return v; }
    return null;
  }

  const FIX_FAM = new Set(['GAMMA', 'ALPHA', 'BETA', 'ALPHAGROUP', 'BETAGROUP']);
  function debtorFix(acc, gl, ch, glGroup, debtors) {
    if (!glGroup || !ch || /^DUMMY/.test(ch) || !gl || gl.groupIsDealer || gl.single || !PDF_IDX.idx[acc] || PDF_IDX.multi.has(acc)) return null;
    let pd = null, used = '';
    for (const d of debtors) { if (!d) continue; const x = pdfDealerAR(acc, d); if (x) { pd = x; used = trim(d); break; } }
    if (!pd || pd.ars.length !== 1) return null;
    const ar = pd.ars[0], ca = compact(ar), cg = compact(glGroup);
    if (!ca || ca === cg || (FIX_FAM.has(ca) && FIX_FAM.has(cg))) return null;
    const lab = [...(gl.usedG || [])].find((u) => compact(u) === ca) || ar;
    return { to: lab, ar, debtor: used, dealer: pd.dealer };
  }
  function pdfGroup(gl, ar) { const pool = new Set([...(gl.usedG || [])]); return [...pool].find((g) => compact(g) === compact(ar)) || ar; }

  function proposeGroup(gl, m, acc) {
    { const rl = !/^DUMMY/.test(m.chassis) ? ruleLine(acc, m, m.debtor) : null;
      if (rl) { const lab = [...(gl.usedG || [])].find((u) => compact(u) === compact(rl.line)) || rl.line; return { group: lab, from: rl.why }; } }
    if (gl.dealerG && !gl.groupIsDealer && !/^DUMMY/.test(m.chassis)) {
      const pd = pdfDealerAR(acc, m.debtor);

      const multi = PDF_IDX.multi.has(acc), tp = pd ? (PDF_MAP.type || {})[pd.dealer] : null, isGroup = tp !== 'client' && tp !== 'autre';
      if (pd && pd.ars.length === 1 && (!multi || !isGroup)) return { group: pdfGroup(gl, pd.ars[0]), from: `${isGroup ? 'concession' : 'client direct'} ${pd.dealer} → ${pd.ars[0]} (table Dealer → AR v4, compte ${acc})` };
      if (pd && pd.ars.length > 1 && !TARIFF_ACC.has(acc)) {
        const ag = amountGroup(gl, m, pd.ars.map((a) => pdfGroup(gl, a)));
        if (ag) return { group: ag.group, from: `concession ${pd.dealer} (lignes possibles : ${pd.ars.join(', ')}) ; montant ${fmt(m.amt)} € = montant habituel de ${ag.group} (${ag.n} châssis du GL)` };
      }
      if (!pd && multi && !TARIFF_ACC.has(acc)) {
        const ag = amountGroup(gl, m, null);
        if (ag) return { group: ag.group, from: `montant ${fmt(m.amt)} € = montant habituel de ${ag.group} (${ag.n} châssis du GL) ; concession ${trim(m.debtor)} absente de la table v4 pour ce compte`, weak: true };
      }
      if (pd && pd.ars.length > 1) {
        const r = proposeGroup1(gl, m, acc); if (!r) return r;
        if (!pd.ars.some((a) => compact(a) === compact(r.group)) && !/^montant/.test(r.from)) { r.weak = true; r.from += ` – attention : ${pd.dealer} n'alimente pas ${r.group} dans le compte ${acc} (table v4 : ${pd.ars.join(', ')})`; }
        return r;
      }
    }
    return proposeGroup1(gl, m, acc);
  }

  function amtIndex(gl) {
    if (gl._amtIdx) return gl._amtIdx;
    const idx = new Map();
    for (const x of gl.rowsData || []) {
      const g = (gl.map.get(x.ch) || {}).group; if (!g || /^(DUMMY|TO BE CHECK)/i.test(g)) continue;
      const first = [...x.mv.entries()].sort((a, b) => a[0] - b[0]).find(([, v]) => Math.abs(v) >= 0.5); if (!first) continue;
      const a = Math.round(first[1] * 100) / 100; if (!idx.has(a)) idx.set(a, new Map());
      const mg = idx.get(a); mg.set(g, (mg.get(g) || 0) + 1);
    }
    return (gl._amtIdx = idx);
  }
  function amountGroup(gl, m, cands) {
    const mg = amtIndex(gl).get(Math.round(m.amt * 100) / 100); if (!mg) return null;
    const rows = [...mg.entries()].filter(([g]) => !cands || cands.some((c) => compact(c) === compact(g)));
    const tot = rows.reduce((s, [, n]) => s + n, 0); if (!tot) return null;
    rows.sort((a, b) => b[1] - a[1]);
    const [g, n] = rows[0];
    if (n < 2 || n / tot < (cands ? 0.75 : 0.9)) return null;
    return { group: g, n };
  }
  function fixDealerFlag(gl) {

    const acc = gl && gl.accFromName; if (!acc || !gl.groupIsDealer || !gl.usedG || !PDF_IDX.idx[acc]) return;
    const ars = new Set(), dl = new Set();
    for (const [k, v] of PDF_IDX.idx[acc]) { dl.add(compact(k)); for (const a of v.ars) ars.add(compact(a)); }
    const labs = [...gl.usedG].filter((g) => !/^(DUMMY|TO BE CHECK)/i.test(g));
    const inAR = labs.filter((g) => ars.has(compact(g))), arOnly = inAR.filter((g) => !dl.has(compact(g)));
    if (labs.length >= 4 && inAR.length / labs.length >= 0.7 && arOnly.length >= 2) { gl.groupIsDealer = false; gl.groupIsAR = true; }
  }
  function proposeGroup1(gl, m, acc) {
    if (!gl.dealerG || /^DUMMY/.test(m.chassis)) return null;
    const re_ = groupsFor(nameKey(m.endc), gl.endcG, (REF_MAP[acc] || {}).e);
    const glKnows = re_ && re_.src === 'GL' && !re_.near && re_.set.size === 1;
    if (!glKnows && m.endc && !gl.groupIsDealer) { const lg = (learnGet()[acc] || {})[nameKey(m.endc)]; if (lg) return { group: lg, from: 'client final, choix enregistré' }; }
    const r = proposeGroup0(gl, m, acc); if (!r) return r;
    if (gl.groupIsDealer) return r;
    const fromRef = /client final/.test(r.from) && re_ && re_.src === 'ref' && !/onglet/.test(r.from);
    if (fromRef) r.from += ' (table de référence, ancienne)';
    r.weak = fromRef || /nom proche|nom de la ligne|^concession/.test(r.from);
    return r;
  }
  function proposeGroup0(gl, m, acc) {
    if (!gl.dealerG || /^DUMMY/.test(m.chassis)) return null;
    const one = (r) => (r && r.set.size === 1 ? [...r.set][0] : null);
    const ref = REF_MAP[acc] || {};

    if (gl.groupIsDealer && m.debtor) { const k = nameKey(m.debtor); for (const g of gl.usedG) if (nameKey(g) === k) return { group: g, from: 'concession' }; return { group: trim(m.debtor).replace(/\s+/g, ' '), from: 'concession (nouvelle dans le GL)' }; }
    const re_ = groupsFor(nameKey(m.endc), gl.endcG, ref.e), rd = isLessor(m.debtor) ? null : groupsFor(nameKey(m.debtor), gl.dealerG, ref.d);

    const tAR = isLessor(m.debtor) ? null : dealerAR(m.debtor);
    const pool = new Set([...(gl.usedG || []), ...Object.values(ref.e || {}).flat(), ...Object.values(ref.d || {}).flat()]);
    const tG = tAR ? [...pool].find((g) => compact(g) === compact(tAR)) || null : null;
    const ge = one(re_), gd = one(rd), nr = re_ && re_.near ? ' (nom proche)' : '';
    if (ge && gd) return ge === gd ? { group: ge, from: 'client final et concession' + nr } : byName(gl, m, re_, rd);
    if (ge && /^DEMO/i.test(ge) && !/DEMO/i.test(m.endc || '')) return null;
    if (ge && (!rd || rd.set.has(ge))) return { group: ge, from: 'client final' + nr + (rd ? ', concession compatible' : '') };
    if (tG && rd && rd.set.has(tG) && (!re_ || re_.set.has(tG)) && !(/^DEMO/i.test(tG) && !/DEMO/i.test(m.endc || ''))) return { group: tG, from: 'concession, table Dealer → AR' };
    if (re_ && rd) { const inter = [...re_.set].filter((g) => rd.set.has(g)); if (inter.length === 1 && !(/^DEMO/i.test(inter[0]) && !/DEMO/i.test(m.endc || ''))) return { group: inter[0], from: 'seule ligne commune au client final et à la concession' }; }
    if (re_) return byName(gl, m, re_, rd);
    if (m.endc) for (const { y, mp } of (gl.histG || []).filter((h) => +h.y >= (gl.N || 9999) - 2)) { const st = mp.get(nameKey(m.endc)); if (st) { const g = st.size === 1 ? [...st][0] : null; if (g && gl.usedG.has(g)) return { group: g, from: `client final, onglet ${y}` }; break; } }
    if (gd && !(/^DEMO/i.test(gd) && !/DEMO/i.test(m.endc || ''))) return { group: gd, from: 'concession' };
    if (tG && !re_) return { group: tG, from: 'concession, table Dealer → AR' };
    return byName(gl, m, re_, rd);
  }

  function byName(gl, m, re_, rd) {
    const demo = /DEMO/i.test(m.endc || '');
    let pool = new Set([...(re_ ? re_.set : []), ...(rd ? rd.set : [])]); if (!pool.size) pool = new Set(gl.usedG);
    const toks = new Set([...sig(nameKey(m.debtor)), ...sig(nameKey(m.endc))].filter((t) => t !== 'DEMO'));
    const hit = (g) => sig(nameKey(g)).filter((t) => t !== 'DEMO').some((t) => [...toks].some((x) => x === t || (x.length >= 3 && t.startsWith(x)) || (t.length >= 4 && x.startsWith(t))));
    const c = [...pool].filter((g) => hit(g) && /^DEMO/i.test(g) === demo);
    return c.length === 1 ? { group: c[0], from: 'nom de la ligne = concession / client final' } : null;
  }

  function regroup(S, acc, manual, learnPairs, override) {
    if (learnPairs && learnPairs.length) learnSave(acc, learnPairs);
    const gl = S.glByAcc[acc]; if (!gl) return;
    gl.manual = Object.assign({}, manual || {});
    if (override) { const o = Object.assign({}, gl.override || {}); for (const [ch, g] of Object.entries(override)) { if (g) o[ch] = g; else delete o[ch]; } gl.override = o; ovSave(acc, o); }
    if (acc === BNS_ACC && S.bnsOther) gl.bns = S.bnsOther;
    S.pivots[acc] = buildPivot(acc, S.vierge.master, gl, S.N, S.prevJ && S.prevJ.__names ? S.prevJ.__names[acc] : null);
    const b = S.vierge.blocks.find((x) => x.acc === acc);
    if (b) { S.ar[acc] = buildAR(b, S.pivots[acc], S); applyCommitments(S.ar[acc], S); if (acc === '28308') layout308(S.ar[acc], S); if (acc === '28338') layoutDummyAll(S.ar[acc]); realK(S.ar[acc]); S.ar[acc].draft = true; }

    if (S.validation && S.validation[acc] && S.validation[acc].status !== 'todo') S.validation[acc] = { status: 'todo', reset: true };
    runControls(S); S.stats = buildStats(S);
  }

  function computeAR(S, acc) {
    const gl = S.glByAcc[acc]; const b = S.vierge && S.vierge.blocks.find((x) => x.acc === acc);
    if (!gl || !b || S.vierge.provisional) return null;
    if (acc === BNS_ACC && S.bnsOther) gl.bns = S.bnsOther;
    const pv = buildPivot(acc, S.vierge.master, gl, S.N, S.prevJ && S.prevJ.__names ? S.prevJ.__names[acc] : null);
    S.pivots[acc] = pv;
    const ar = buildAR(b, pv, S); applyCommitments(ar, S);
    if (acc === '28308') layout308(ar, S); if (acc === '28338') layoutDummyAll(ar);
    realK(ar);

    const pvCnt = [...pv.groups.values()].reduce((t, g) => t + (g.cnt || 0), 0);
    const pvAmt = r2([...pv.groups.values()].reduce((t, g) => t + (g.amt || 0), 0));
    const seen = new Set(); let extra = 0;
    for (const L of ar.lines) {
      if (L.sub) continue;
      const ch = L.group && L.group.chassis;
      if (ch) for (const c of (ch instanceof Map ? ch.keys() : ch)) seen.add(typeof c === 'string' ? c : (c && c.chassis) || c);
      else if (L.C === 'Other') extra += L.K || 0;
    }
    const arCnt = seen.size + extra;
    const arAmt = r2(ar.lines.reduce((t, L) => t + (L.sub ? 0 : (L.H || 0)), 0));
    ar.check = { pvCnt, arCnt, pvAmt, arAmt, okCnt: pvCnt === arCnt, okAmt: Math.abs(pvAmt - arAmt) < 1 };
    ar.draft = false; ar.computedAt = new Date().toLocaleString('fr-FR', { dateStyle: 'short', timeStyle: 'short' });
    S.ar[acc] = ar;
    runControls(S); S.stats = buildStats(S);
    return ar;
  }
  function pivotGroupsSorted(pv) {
    return [...pv.groups.values()].sort((a, b) => a.name.localeCompare(b.name, 'fr', { sensitivity: 'base' }));
  }

  function buildAR(block, pv, ctx) {
    const N = ctx.N;
    const lines = [];
    const vdByChassis = ctx.vdByAccChassis[block.acc] || new Map();
    const mk = (G) => {
      let E = 0, F = 0, Gv = 0, un = 0; const ys = [];
      for (const [y, v] of [...G.years.entries()].sort((a, b) => String(a[0]).localeCompare(String(b[0])))) {
        if (y === NO_YEAR || y > N) { un += v.amt; }
        else if (y < N - 1) E += v.amt; else if (y === N - 1) F += v.amt; else Gv += v.amt;
        ys.push([y, v.cnt]);
      }
      const isDummy = /^DUMMY/.test(G.name);
      const L = { C: G.name, E: r2(E), F: r2(F), G: r2(Gv), H: r2(E + F + Gv), J: isDummy ? 'DUMMY' : '', K: isDummy ? 1 : G.cnt, L: isDummy ? r2(G.amt) : null, unplaced: r2(un), group: G, isDummy };
      L.M = L.L != null ? r2(L.K * L.L) : null;
      L.O = L.L != null ? r2(L.H - L.M) : null;
      L.expl = explain(L, ys, G, vdByChassis);
      return L;
    };
    let groups = [...pv.groups.values()];

    {
      const prevL = ctx.prevJ && ctx.prevJ.__lines ? ctx.prevJ.__lines[block.acc] || [] : [];
      const mains = prevL.filter((x) => !x.sub && x.name && !/^DUMMY/i.test(x.name));
      const one = mains.length === 1 && PRESTA_RE.test(mains[0].name) ? mains[0].name : null;
      const toMerge = one ? groups.filter((g) => !/^DUMMY/.test(g.name) && g.name !== NOT_FOUND && g.name !== EMPTY_GROUP) : [];
      if (one && toMerge.length) {
        const M = { name: one, years: new Map(), amt: 0, cnt: 0, chassis: new Map(), debtors: new Map(), rows: [] };
        for (const g of toMerge) {
          for (const [y, v] of g.years) { const Y = M.years.get(y) || { amt: 0, cnt: 0 }; Y.amt += v.amt; Y.cnt += v.cnt; M.years.set(y, Y); }
          for (const [c, a] of g.chassis) M.chassis.set(c, (M.chassis.get(c) || 0) + a);
          for (const [d, n] of g.debtors) M.debtors.set(d, (M.debtors.get(d) || 0) + n);
          M.amt += g.amt; M.cnt += g.cnt; M.rows.push(...g.rows);
        }
        groups = [...groups.filter((g) => !toMerge.includes(g)), M];
      }
    }

    if (block.acc === '28321') {
      const demo = groups.filter((g) => /^DEMO\b/i.test(g.name));
      if (demo.length) {
        const rates = new Set(demo.flatMap((g) => [...g.chassis.values()].map((v) => Math.round(v))));
        const emp = groups.filter((g) => g.name === EMPTY_GROUP && [...g.chassis.values()].every((v) => rates.has(Math.round(v))));
        const M = { name: 'DEMO', years: new Map(), amt: 0, cnt: 0, chassis: new Map(), debtors: new Map(), rows: [] };
        for (const g of [...demo, ...emp]) {
          for (const [y, v] of g.years) { const Y = M.years.get(y) || { amt: 0, cnt: 0 }; Y.amt += v.amt; Y.cnt += v.cnt; M.years.set(y, Y); }
          for (const [c, a] of g.chassis) M.chassis.set(c, (M.chassis.get(c) || 0) + a);
          for (const [d, n] of g.debtors) M.debtors.set(d, (M.debtors.get(d) || 0) + n);
          M.amt += g.amt; M.cnt += g.cnt; M.rows.push(...g.rows);
        }
        groups = [...groups.filter((g) => !demo.includes(g) && !emp.includes(g)), M];
      }
    }
    const dummy = groups.filter((g) => /^DUMMY/.test(g.name)).map(mk);
    const nf = groups.filter((g) => g.name === NOT_FOUND).map(mk);
    const rest = groups.filter((g) => !/^DUMMY/.test(g.name) && g.name !== NOT_FOUND).map(mk).sort((a, b) => Math.abs(b.H + b.unplaced) - Math.abs(a.H + a.unplaced));
    const SLOTS = 15;
    let kept = rest, other = null;
    if (dummy.length + nf.length + rest.length > SLOTS) {
      const slots = SLOTS - 1 - dummy.length - nf.length;
      kept = rest.slice(0, Math.max(0, slots));
      const merged = rest.slice(Math.max(0, slots));
      other = { C: 'Other', E: 0, F: 0, G: 0, H: 0, J: '', K: 0, L: null, M: null, O: null, unplaced: 0 };
      for (const x of merged) { other.E += x.E; other.F += x.F; other.G += x.G; other.H += x.H; other.K += x.K; other.unplaced += x.unplaced; }
      ['E', 'F', 'G', 'H', 'unplaced'].forEach((k) => (other[k] = r2(other[k])));
      other.expl = `Regroupe ${merged.length} petits groupes : ${merged.map((x) => x.C).join(', ')}. J et L à compléter.`;
    }
    lines.push(...dummy, ...kept);
    if (other) lines.push(other);
    lines.push(...nf);
    const sum = (k) => r2(lines.reduce((s, l) => s + (l[k] || 0), 0));
    const gap = { E: r2(block.E - sum('E')), F: r2(block.F - sum('F')), G: r2(block.G - sum('G')), H: r2(block.H - sum('H')), O: sum('O') };
    const ok = eq(gap.E, 0) && eq(gap.F, 0) && eq(gap.G, 0) && eq(gap.H, 0);
    let gapExpl;
    if (ok) gapExpl = 'Somme des lignes = totaux donnés : OK';
    else {
      const parts = ['E', 'F', 'G', 'H'].filter((k) => !eq(gap[k], 0)).map((k) => `${k} : ${fmt(gap[k])} € (${fmt0(gap[k] / 1000)} K€)`);
      const causes = [];
      const un = sum('unplaced');
      if (!eq(un, 0)) causes.push(`${fmt(un)} € sur des lignes du Master sans année de livraison ou postérieures à ${N}`);
      if (!eq(pv.total, block.H)) causes.push(`total du Master (${fmt(pv.total)} €) ≠ H donné (${fmt(block.H)} €)`);
      if (pv.notFound.length) causes.push(`${pv.notFound.length} châssis à choisir (ligne « À choisir »)`);
      gapExpl = `Écart ≠ 0 — ${parts.join(' ; ')}. ` + (causes.length ? 'Cause visible : ' + causes.join(' ; ') + '.' : 'Cause non identifiée : à vérifier.');
    }
    return { acc: block.acc, label: block.label, block, lines, gap, ok, gapExpl, deltaRows: lines.filter((l) => l.O != null && !eq(l.O, 0)).length };
  }

  function explain(L, ys, G, vdByChassis) {
    if (L.isDummy) return `Châssis ${G.name} (ligne technique).`;
    const parts = [];
    const nCh = L.K;
    const yy = ys.filter(([y]) => y !== NO_YEAR);
    if (yy.length === 1 && ys.length === 1) parts.push(`${nCh} châssis livré${nCh > 1 ? 's' : ''} en ${yy[0][0]}`);
    else parts.push(`${nCh} châssis (${ys.map(([y, c], i) => (i === 0 ? `${c} livré${c > 1 ? 's' : ''} en ${y}` : `${c} en ${y}`)).join(', ')})`);
    const deb = [...G.debtors.entries()].sort((a, b) => b[1] - a[1]);
    if (deb.length === 1) parts[0] += `, débiteur ${deb[0][0]}`;
    else if (deb.length > 1) { const top = deb.slice(0, 3).map(([d, c]) => `${c} via ${d}`).join(', '); parts.push(top + (deb.length > 3 ? `, et ${deb.length - 3} autres débiteurs` : '')); }

    const byCode = new Map();
    for (const ch of G.chassis.keys()) {
      const mv = vdByChassis.get(ch); if (!mv) continue;
      for (const m of mv) { if (!byCode.has(m.code)) byCode.set(m.code, { amt: 0, ch: new Set() }); const b = byCode.get(m.code); b.amt += m.amt; b.ch.add(ch); }
    }
    if (byCode.size) parts.push('mouvements du mois : ' + [...byCode.entries()].sort((a, b) => Math.abs(b[1].amt) - Math.abs(a[1].amt)).slice(0, 4).map(([c, b]) => `${c || '(sans code)'} ${fmt(b.amt)} € (${b.ch.size} châssis)`).join(', '));

    const amts = [...G.chassis.values()].map(r2);
    if (amts.length >= 2 && amts.every((a) => a === amts[0])) parts.push(`montant unique observé : ${fmt(amts[0])} € par châssis`);
    const flags = [];
    if (G.name === NOT_FOUND) flags.push('À vérifier : châssis absents du GL');
    if (G.name === EMPTY_GROUP) flags.push('À vérifier : groupe vide dans le GL');
    if (!eq(L.E, 0)) flags.push('Aged : à commenter');
    if (L.H > TOL) flags.push('Solde débiteur');
    if (!eq(L.unplaced, 0)) flags.push(`${fmt(L.unplaced)} € sans année de livraison exploitable`);
    if (L.O != null && !eq(L.O, 0)) flags.push(`Delta ≠ 0 : à commenter (${fmt(L.O)} €)`);
    return parts.join(' ; ') + '.' + (flags.length ? ' ' + flags.join('. ') + '.' : '');
  }

  const keyClient = (s) => trim(s).replace(/\s+/g, ' ').toLocaleUpperCase('fr');
  const FAMILIES = ['XG+', 'XF', 'XG', 'XD', 'CF', 'LF', 'XB'];
  const money = (s) => { const n = num(String(s).replace(/\s/g, '')); return isNaN(n) ? null : n; };

  function readPrevJ(wb) {
    const ws = sheet(wb, 'Account Reconciliation') || wb.worksheets[0];
    const out = {};
    const names = {}, order = {}, lines = {};
    let acc = null, lastKey = null, comCol = null, section = '';
    const comments = {}, subKeys = {};
    for (let r = 1; r <= Math.min(ws.rowCount, 40) && !comCol; r++) { const row = ws.getRow(r); for (let c = 13; c <= 30; c++) if (/comment/i.test(trim(cv(row.getCell(c))))) { comCol = c; break; } }
    if (!comCol) comCol = 16;
    for (let r = 1; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      const a = trim(cv(row.getCell(1)));
      const m = a.match(/^(28\d{3})\b/); if (m && cv(row.getCell(8)) != null) { lastKey = null; section = ''; acc = m[1]; out[acc] = out[acc] || new Map(); names[acc] = names[acc] || new Map(); order[acc] = order[acc] || []; continue; }
      if (!acc) continue;
      const c = trim(cv(row.getCell(3)));
      const j = trim(cv(row.getCell(10)));
      const Kp = num(cv(row.getCell(11))), Lp = num(cv(row.getCell(12)));
      const lc_ = row.getCell(12), Lf_ = !!((lc_.value && typeof lc_.value === 'object' && ('formula' in lc_.value || 'sharedFormula' in lc_.value)) || lc_.formula);
      const kc_ = row.getCell(11), Kf_ = !!((kc_.value && typeof kc_.value === 'object' && ('formula' in kc_.value || 'sharedFormula' in kc_.value)) || kc_.formula);
      const Kv = isNaN(Kp) || cv(row.getCell(11)) == null || cv(row.getCell(11)) === '' ? null : Kp, Lv = isNaN(Lp) || !Lp ? null : Lp;
      if (/to be specified/i.test(c) || /^client/i.test(c)) { lastKey = null; continue; }
      if (!c) {

        if (lastKey && (j || Lv != null)) (lines[acc] = lines[acc] || []).push({ k: lastKey, name: '', j, K: Kv, L: Lv, sub: true });
        const com0 = trim(cv(row.getCell(comCol))); if (lastKey && com0 && comments[acc] && !comments[acc].has(lastKey)) comments[acc].set(lastKey, com0);
        continue;
      }

      const font = row.getCell(3).font || {};
      const noAmt = [5, 6, 7, 8].every((cc) => { const x = num(cv(row.getCell(cc))); return isNaN(x) || Math.abs(x) < 0.5; });
      const noValues = !j && Kv == null && Lv == null && noAmt;
      if (noValues && (font.underline || font.bold || /customers|clients|^section|^direct|^retail|groups?$|groupements?|hauliers|:\s*$/i.test(c))) { lastKey = null; section = c; continue; }
      if (noValues) { if (!/^[-–•]/.test(c)) section = c; continue; }

      if (noAmt && lastKey && keyClient(c) === lastKey) { (lines[acc] = lines[acc] || []).push({ k: lastKey, name: '', j, K: Kv, L: Lv, sub: true }); continue; }
      if (noAmt && lastKey) { (lines[acc] = lines[acc] || []).push({ k: lastKey, name: c, j, K: Kv, L: Lv, sub: true, named: true }); const k2 = keyClient(c); if (!names[acc].has(k2)) { names[acc].set(k2, c); order[acc].push(k2); } (subKeys[acc] = subKeys[acc] || new Set()).add(k2); continue; }
      const k = keyClient(c); lastKey = k;
      if (!names[acc].has(k)) { names[acc].set(k, c); order[acc].push(k); }
      if (j && !out[acc].has(k)) out[acc].set(k, j);
      (lines[acc] = lines[acc] || []).push({ k, name: c, j, K: Kv, L: Lv, Lf: Lf_, Kf: Kf_, H: num(cv(row.getCell(8))), sec: section, grp: /haulier|groups?\b|groupement/i.test(section) && !/customer|client/i.test(section) });
      comments[acc] = comments[acc] || new Map();
      const com = trim(cv(row.getCell(comCol))); if (com && !comments[acc].has(k)) comments[acc].set(k, com);
    }
    Object.defineProperty(out, '__names', { value: names }); Object.defineProperty(out, '__order', { value: order }); Object.defineProperty(out, '__lines', { value: lines }); Object.defineProperty(out, '__comments', { value: comments }); Object.defineProperty(out, '__subKeys', { value: subKeys });
    return out;
  }
  function parseJ(j) {
    const r = { unit: null, fam: {}, forfaits: [], cond: null, amounts: 0 };
    if (!j) return r;
    const t = String(j);
    const cond = t.match(/\d+(?:[.,]\d+)?\s*%|bonus\s+if|target|objectif|#\s*orders|volume/i);
    if (cond) r.cond = cond[0];
    const kv = (v, k) => (v != null && /k/i.test(k || '') ? v * 1000 : v);
    const famRe = /\b(XG\+|XF|XG|XD|CF|LF|XB)\b\s*[:=@]?\s*(?:€\s*)?(\d[\d\s.]*(?:,\d+)?)\s*(k€|K€|k|K|€)?/g;
    let m;
    while ((m = famRe.exec(t))) { const v = kv(money(m[2]), m[3]); if (v != null) r.fam[m[1].toUpperCase()] = v; }
    const fRe = /(congr[eè]s|contest|marketing|forfait|lump\s*sum)[^0-9€]{0,30}(?:€\s*)?(\d[\d\s.]*(?:,\d+)?)\s*(k€|K€|k|K|€)?/gi;
    let tf = t;
    while ((m = fRe.exec(t))) { const v = kv(money(m[2]), m[3]); if (v != null) { r.forfaits.push({ label: m[1], amt: v }); tf = tf.replace(m[0], ' '); } }
    if (!Object.keys(r.fam).length) {
      const u = tf.match(/(?:€\s*)?(\d[\d\s.]*(?:,\d+)?)\s*(k€|K€|k|K|€)?\s*\/\s*(?:u\b|unit|unité|ch[aâ]ssis|truck|camion|véhicule|démo|demo)/i)
        || tf.match(/@\s*(?:€\s*)?(\d[\d\s.]*(?:,\d+)?)\s*(k€|K€|k|K|€)?/i)
        || tf.match(/(\d[\d\s.]*(?:,\d+)?)\s*(k€|K€|€)\s*(?:par|per|each)\s*(?:ch[aâ]ssis|truck|camion|unit|démo|demo)/i);
      if (u) r.unit = kv(money(u[1]), u[2]);
      if (r.unit != null && /up\s*to|per\s*year|\/\s*year|par\s*an|congr|invoice|facture|forfait|lump|plafonn|training|formation/i.test(tf) && !/\/\s*(?:u\b|unit|unité|ch[aâ]ssis|truck|camion|véhicule)/i.test(tf)) { r.forfaitOnly = r.unit; r.unit = null; }
      else if (!r.cond) {

        const all = [...tf.matchAll(/(?:€\s*(\d[\d\s.]*(?:,\d+)?)\s*(k)?|(\d[\d\s.]*(?:,\d+)?)\s*(k€|K€|€))/gi)];
        r.amounts = all.length;
        if (all.length === 1) { const x = all[0]; const v = x[1] != null ? kv(money(x[1]), x[2]) : kv(money(x[3]), x[4]); if (/up\s*to|per\s*year|\/\s*year|par\s*an|congr|invoice|facture|forfait|lump|plafonn|training|formation/i.test(tf)) r.forfaitOnly = v; else r.unit = v; }
      }
    }
    return r;
  }
  function familyOf(type, famMap) {
    const T = trim(type).toUpperCase(); if (!T) return null;
    let best = null;
    for (const [pre, fam] of famMap || []) if (T.startsWith(pre.toUpperCase()) && (!best || pre.length > best[0].length)) best = [pre, fam];
    if (best) return best[1].toUpperCase();
    return FAMILIES.find((x) => T.startsWith(x)) || null;
  }
  const neg = (v) => -Math.abs(v);
  const k1 = (v) => (Math.abs(v) / 1000).toLocaleString('fr-FR', { minimumFractionDigits: 1, maximumFractionDigits: 1 }).replace(/[  ]/g, ' ');

  const CLIENT_ALIASES = CFG.CLIENT_ALIASES || {};

  const ALIAS_TOKENS = CFG.ALIAS_TOKENS || [];
  const canon = (s) => { let t = normClient(s); for (const [re, v] of ALIAS_TOKENS) t = t.replace(re, v); return [...new Set(t.split(' ').filter(Boolean))].join(' '); };
  const normClient = (s) => keyClient(s).normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^A-Z0-9+ ]/g, ' ').replace(/\b(SAS|SA|SNC|SARL|SASU|GROUPE|GROUP|STE|STE\.|ET FILS|FRANCE)\b/g, ' ').replace(/\s+/g, ' ').trim();
  function findPrevJ(prev, name) {
    if (!prev || !prev.size) return null;
    return findIn(prev, name);
  }
  function findIn(prev, name) {
    const k = keyClient(name);
    if (prev.has(k)) return { j: prev.get(k), as: null };
    { const c = canon(name); const e = [...prev.entries()].find(([pk]) => canon(pk) === c && c); if (e) return { j: e[1], as: e[0] }; }
    const n = normClient(name);
    const entries = [...prev.entries()].map(([pk, j]) => ({ pk, j, n: normClient(pk) }));
    let hit = entries.find((e) => e.n === n);
    const al = CLIENT_ALIASES[n] || [];
    if (!hit) hit = entries.find((e) => al.some((a) => e.n === a || e.n.startsWith(a + ' ') || e.n.startsWith(a)) || (CLIENT_ALIASES[e.n] || []).some((a) => n.startsWith(a)));
    if (!hit && n.length >= 3) hit = entries.find((e) => e.n.length >= 3 && (e.n.startsWith(n + ' ') || n.startsWith(e.n + ' ') || e.n === n.split(' ')[0] || n === e.n.split(' ')[0]));
    if (!hit && n.length >= 4) hit = entries.find((e) => e.n.split(' ')[0].length >= 4 && e.n.split(' ')[0] === n.split(' ')[0]);
    return hit ? { j: hit.j, as: hit.pk } : null;
  }

  function splitByPrevTariff(L, entries, N) {

    const G = L.group, buckets = entries.map(() => []);
    for (const [ch, amt] of G.chassis) { let best = 0, d = Infinity; entries.forEach((e, i) => { const x = Math.abs(Math.abs(amt) - Math.abs(e.L)); if (x < d) { d = x; best = i; } }); buckets[best].push(ch); }
    return entries.map((e, i) => {
      const set = new Set(buckets[i]); const rows = G.rows.filter((m) => set.has(m.chassis));
      let E = 0, F = 0, Gv = 0, un = 0, cnt = 0;
      for (const m of rows) { const y = m.year; if (y == null || y > N) un += m.amt; else if (y < N - 1) E += m.amt; else if (y === N - 1) F += m.amt; else Gv += m.amt; cnt += m.cc || 1; }
      const sub = { group: { name: e.name, rows, chassis: new Map([...G.chassis].filter(([c]) => set.has(c))), years: new Map(), debtors: new Map() }, C: L.C, E: r2(E), F: r2(F), G: r2(Gv), H: r2(E + F + Gv), K: cnt, unplaced: r2(un), forcedEntry: e, splitOf: L.C, expl: '' };
      return sub;
    }).filter((x) => x.K > 0 || x.forcedEntry);
  }

  function suspect(L) {
    if (L.M == null || eq(L.H, 0) || Math.abs(L.M) <= 3 * Math.abs(L.H)) return false;
    L.suspect = true; L.O = null; L.toComment = true; return true;
  }

  function applyMulti(L) {
    const parts = L.multi.map((e) => ({ j: e.j || '', K: e.K == null ? 1 : e.K, L: e.L == null ? null : neg(e.L) }));
    parts.forEach((p) => (p.M = p.L == null ? null : r2(p.K * p.L)));
    const tot = r2(parts.reduce((t, p) => t + (p.M || 0), 0));
    L.Kchassis = L.K;
    L.J = parts[0].j || 'Contrat non documenté'; L.K = parts[0].K; L.L = parts[0].L; L.M = parts[0].M;
    L.Mtotal = tot; L.rule = 'multi'; L.srcL = `engagement du mois précédent (${parts.length} lignes)`;
    L.O = r2(L.H - tot); L.toComment = Math.abs(L.O) >= 1;
    L.subLines = parts.slice(1).map((p) => ({ C: '', sub: true, parentC: L.C, E: null, F: null, G: null, H: null, J: p.j, K: p.K, L: p.L, M: p.M, O: null, srcL: '', expl: '', comment: '' }));
    let sentence = `Engagement sur ${parts.length} lignes repris du mois précédent : ${parts.map((p) => k1(p.M || 0)).join(' + ')} = ${k1(tot)} k€ pour une provision de ${k1(L.H)} k€`;
    const fake = { H: L.H, M: tot };
    if (suspect(fake)) { L.suspect = true; L.O = null; L.toComment = true; sentence += `. Calcul suspect (plus de 3 fois H), vérifier J`; }
    else sentence += L.toComment ? ` : engagement ${Math.abs(tot) > Math.abs(L.H) ? 'supérieur' : 'inférieur'} de ${k1(Math.abs(L.O))} k€ à la provision (delta ${fmt(L.O)} €), à commenter` : ', conforme à la provision';
    L.comment = sentence + '.';
    const flags = [`K et L repris du mois précédent (${parts.map((p) => `${p.K} × ${fmt0(Math.abs(p.L || 0))}`).join(', ')}) : à mettre à jour si les quantités ont changé`];
    if (!eq(L.E, 0)) flags.push('Aged : à commenter');
    L.expl = L.comment + ' ' + flags.join('. ') + '.';
  }

  const FORFAIT_RE = /training|formation|invoice|facture|congr[eè]s|contest|up\s*to|forfait|lump\s*sum|per\s*year|par\s*an/i;
  const PRESTA_RE = /made by|preparation|prépa|prestation|on direct sales|all trucks|tous les/i;
  const splitMulti = (c) => String(c).split(/\s*(?:\+|\/|,|&|\bet\b)\s*/i).map((x) => trim(x).replace(/^\d+\s*[x×]?\s*/i, '')).filter((x) => x.length >= 2);
  const inJ = (j, v) => { if (!j || v == null) return false; const a = Math.abs(v); const vs = [String(a), a.toLocaleString('fr-FR').replace(/[  ]/g, ' '), a.toLocaleString('en-US'), String(a).replace(/\B(?=(\d{3})+(?!\d))/g, '.')]; const t = String(j).replace(/[  ]/g, ' '); return vs.some((x) => new RegExp('(^|[^\\d])' + x.replace(/[.]/g, '\\.') + '([^\\d]|$)').test(t)); };
  const shortLabel = (j) => { const t = trim(j).replace(/\s+/g, ' '); if (!t) return ''; const w = t.split(' ').slice(0, 4).join(' '); return w.length < t.length ? w + '…' : w; };

  function prevEngagements(prevLines, curNames) {

    const ents = []; const cur = (curNames || []).map(canon).filter(Boolean);
    const isCur = (n) => { const c = canon(n); if (!c) return false; const f = c.split(' ')[0]; return cur.some((x) => x === c || x.startsWith(c + ' ') || c.startsWith(x + ' ') || (f.length >= 4 && x.split(' ')[0] === f)); };
    for (let x of prevLines) {
      if (x.sub && x.named && !/^exception\b/i.test(x.name) && isCur(x.name)) x = { ...x, sub: false };
      if (x.sub) { const e = ents[ents.length - 1]; if (e) e.parts.push({ j: x.j || x.name, K: x.K, L: x.L, sub: true, note: x.named ? x.name : '' }); continue; }
      const e = { name: x.name, k: x.k, canon: canon(x.name), parts: [{ j: x.j, K: x.K, L: x.L, Lf: x.Lf, Kf: x.Kf }], H: x.H, grp: !!x.grp, sec: x.sec || '' };
      e.exception = /^exception\b/i.test(x.name);
      e.presta = !e.exception && PRESTA_RE.test(x.name);
      const toks = splitMulti(x.name); e.multi = !e.presta && !e.exception && toks.length >= 2 ? toks.map(canon) : null;
      ents.push(e);
    }
    return ents;
  }
  function matchEngagement(ents, name) {
    const c = canon(name); if (!c) return null;
    const k0 = keyClient(name);
    let e = ents.find((x) => x.k === k0);
    if (!e) e = ents.find((x) => !x.presta && !x.exception && x.canon === c);
    const first = c.split(' ')[0];
    if (!e) e = ents.find((x) => !x.presta && !x.exception && !x.multi && x.canon.length >= 3 && (x.canon.startsWith(c + ' ') || c.startsWith(x.canon + ' ') || x.canon.split(' ')[0] === first && first.length >= 4));
    if (!e) e = ents.find((x) => x.multi && x.multi.some((t) => t === c || t.split(' ')[0] === first || c.startsWith(t + ' ') || t.startsWith(c + ' ')));
    if (!e) e = ents.find((x) => (x.presta || x.exception) && x.canon === c);
    return e || null;
  }
  function natureOf(p, avg, allL, nParts) {
    if (p.L == null) return 'none';
    const a = Math.abs(p.L);
    if (p.K === 1 && (FORFAIT_RE.test(p.j || '') || (avg && a > 5 * avg && nParts > 1))) return 'forfait';
    const round = Number.isInteger(a) && a % 10 === 0;
    const repeated = allL.filter((x) => eq(x, a)).length >= 2;
    if (!Number.isInteger(a) && !inJ(p.j, a)) return 'moyenne';
    if (round || inJ(p.j, a) || repeated || nParts > 1) return 'tarif';
    return 'moyenne';
  }

  function netCount(G, H) {
    if (!G || !G.chassis) return null;
    const vals = [...G.chassis.values()].filter((v) => Math.abs(v) > 0.5);
    if (!vals.length) return 0;
    const sg = Math.sign(H) || -1, same = vals.filter((v) => Math.sign(v) === sg).length;
    return Math.max(same - (vals.length - same), 0) || same;
  }
  const AVG_ACC = new Set(['28306', '28313']);

  function layout308(ar, S) {
    const pv = S.pivots && S.pivots[ar.acc]; if (!pv) return;
    const N = S.N, prev = S.prevJ && S.prevJ.__lines ? S.prevJ.__lines[ar.acc] || [] : [];
    const CH_RE = /\b(0[A-Z]\d{6}|[A-Z]{2}\d{6})\b/;
    let rates = prev.filter((x) => x.L != null && x.L < 0 && x.K != null && !CH_RE.test(x.j || '')).map((x) => ({ C: x.name && !/^DUMMY/i.test(x.name) ? x.name : '', j: x.j, L: x.L }));
    const C0 = (rates.find((r) => r.C) || {}).C || 'Quick preparations made by DLR on Direct Sales trucks';
    rates.forEach((r) => { if (!r.C) r.C = C0; });
    if (!rates.length) rates = (CFG.DEFAULT_308_RATES || []).map((r) => ({ C: C0, j: r.j, L: r.L }));
    const specPrev = new Map(); for (const x of prev) { const mm = CH_RE.exec(x.j || ''); if (mm) specPrev.set(mm[1], x); }
    const chs = new Map();
    for (const G of pv.groups.values()) for (const m of G.rows || []) { const x = chs.get(m.chassis) || { amt: 0, year: null, rows: [], debtor: m.debtor }; x.amt += m.amt; if (m.year != null) x.year = m.year; x.rows.push(m); chs.set(m.chassis, x); }
    const mkG = (name) => ({ name, years: new Map(), amt: 0, cnt: 0, chassis: new Map(), debtors: new Map(), rows: [] });
    const addG = (G, ch, x) => { G.chassis.set(ch, r2(x.amt)); G.rows.push(...x.rows); G.amt += x.amt; G.cnt++; const Y = G.years.get(x.year) || { amt: 0, cnt: 0 }; Y.amt += x.amt; Y.cnt++; G.years.set(x.year, Y); if (x.debtor) G.debtors.set(x.debtor, (G.debtors.get(x.debtor) || 0) + 1); };
    const yb = (L, y, a) => { if (y != null && y < N - 1) L.E += a; else if (y === N - 1) L.F += a; else L.G += a; };
    const dG = mkG('DUMMY'), D = { C: 'DUMMY', E: 0, F: 0, G: 0, H: 0, J: '', K: null, L: null, M: 0, O: 0, isDummy: true, group: dG, rule: '308', unplaced: 0 };
    const rL = rates.map((r) => ({ C: r.C, E: 0, F: 0, G: 0, H: 0, J: r.j, K: 0, L: r.L, M: 0, O: 0, group: mkG(r.C), rule: '308', unplaced: 0, Kchassis: 0 }));
    const spec = [];
    for (const [ch, x] of [...chs.entries()].sort((a, b) => String(a[0]).localeCompare(String(b[0])))) {
      if (Math.abs(x.amt) < 0.5) continue;
      const i = /^DUMMY/.test(ch) ? -2 : rates.findIndex((r) => eq(r.L, x.amt));
      if (i >= 0 || i === -2) { yb(D, x.year, x.amt); addG(dG, ch, x); if (i >= 0) { rL[i].K++; rL[i].Kchassis++; addG(rL[i].group, ch, x); } continue; }
      const sp = specPrev.get(ch), Ls = sp && sp.L != null ? sp.L : r2(x.amt);
      const S1 = { C: '', E: 0, F: 0, G: 0, H: 0, J: sp && sp.j ? sp.j : `${ch} / montant hors tarif (${fmt(x.amt)} €) – à commenter`, K: 1, L: Ls, M: Ls, O: 0, group: mkG(ch), rule: '308', unplaced: 0, Kchassis: 1 };
      yb(S1, x.year, x.amt); addG(S1.group, ch, x); spec.push(S1);
    }
    const fin = (L) => { ['E', 'F', 'G'].forEach((k) => (L[k] = r2(L[k]))); L.H = r2(L.E + L.F + L.G); };
    fin(D); D.O = D.H; D.Mtotal = 0;
    D.comment = D.expl = `Tous les châssis au tarif (${dG.cnt}) ; K, L vides, O = H (forme du tableau 28308).`;
    for (const L of rL) { L.M = r2(L.K * L.L); L.Mtotal = L.M; L.O = r2(L.H - L.M); L.comment = L.expl = `${L.K} châssis à ${fmt(L.L)} € = ${fmt(L.M)} €.`; }
    for (const L of spec) { fin(L); L.Mtotal = L.M; L.O = r2(L.H - L.M); L.toComment = Math.abs(L.O) >= 1; L.comment = L.expl = specPrev.has([...L.group.chassis.keys()][0]) ? `Repris du mois précédent ; delta ${fmt(L.O)} €.` : `Châssis à un montant hors tarif : à commenter (delta ${fmt(L.O)} €).`; }
    ar.lines = [D, ...rL.filter((L) => L.K || rates.length <= 2), ...spec];
    const sum = (k) => r2(ar.lines.reduce((s, l) => s + (l[k] || 0), 0)), b = ar.block;
    ar.gap = { E: r2(b.E - sum('E')), F: r2(b.F - sum('F')), G: r2(b.G - sum('G')), H: r2(b.H - sum('H')), O: sum('O') };
    ar.ok = ['E', 'F', 'G', 'H'].every((k) => eq(ar.gap[k], 0));
    ar.gapExpl = ar.ok ? 'Somme des lignes = totaux donnés : OK' : `Écart ≠ 0 — E ${fmt(ar.gap.E)} ; F ${fmt(ar.gap.F)} ; G ${fmt(ar.gap.G)} ; H ${fmt(ar.gap.H)}`;
    ar.layout = '308'; ar.deltaRows = ar.lines.filter((l) => l.O != null && !eq(l.O, 0)).length;
  }

  function layoutDummyAll(ar) {
    const d = ar.lines.find((l) => l.isDummy && !l.sub); if (!d) return;
    const drop = ar.lines.filter((l) => !l.sub && l !== d && l.group && l.C !== 'Other');
    for (const l of drop) { for (const k of ['E', 'F', 'G', 'H']) d[k] = r2((d[k] || 0) + (l[k] || 0)); if (l.group && d.group) { for (const [c, a] of l.group.chassis) d.group.chassis.set(c, a); } }
    ar.lines = ar.lines.filter((l) => !drop.includes(l));
    d.O = r2(d.H - (d.M || 0)); d.toComment = false;
    d.comment = d.expl = `Tous les châssis du compte sur la ligne Dummy (${d.group ? d.group.chassis.size : ''} châssis) ; engagements détaillés en dessous (forme du tableau 28338).`;
    const sum = (k) => r2(ar.lines.reduce((s, l) => s + (l.sub ? 0 : l[k] || 0), 0)), b = ar.block;
    ar.gap = { E: r2(b.E - sum('E')), F: r2(b.F - sum('F')), G: r2(b.G - sum('G')), H: r2(b.H - sum('H')), O: r2(ar.lines.reduce((t, l) => t + (l.O != null ? l.O : 0), 0)) };
    ar.ok = ['E', 'F', 'G', 'H'].every((k) => eq(ar.gap[k], 0));
    ar.gapExpl = ar.ok ? 'Somme des lignes = totaux donnés : OK' : `Écart ≠ 0 — E ${fmt(ar.gap.E)} ; F ${fmt(ar.gap.F)} ; G ${fmt(ar.gap.G)} ; H ${fmt(ar.gap.H)}`;
    ar.layout = 'dummyAll'; ar.deltaRows = ar.lines.filter((l) => l.toComment).length;
  }

  function realK(ar) {
    const ls = ar.lines; let changed = false;
    for (let i = 0; i < ls.length; i++) {
      const L = ls[i];
      if (L.sub || L.isDummy || !L.group || !L.group.chassis || L.C === NOT_FOUND || L.C === EMPTY_GROUP || L.suspect || L.rule === 'fixe') continue;
      const nz = [...L.group.chassis.values()].filter((v) => Math.abs(v) >= 0.5).length;
      if (!nz || L.K === nz) continue;
      const K0 = L.K, subs = []; for (let j = i + 1; j < ls.length && ls[j].sub; j++) subs.push(ls[j]);
      if (L.M == null || L.L == null || L.avgL || L.rule === 3) { L.K = nz; L.L = L.H / nz; L.M = L.H; }
      else if (L.rule === 'kformule' || (K0 !== 1 && Math.abs(K0 * L.L - L.M) < 1)) { L.K = nz; L.M = r2(nz * L.L); }
      else { L.K = nz; L.L = r2(L.M / nz); }
      const tot = r2((L.M || 0) + subs.reduce((t, x) => t + (x.M || 0), 0));
      L.Mtotal = tot; L.Ototal = r2(L.H - tot); L.O = subs.length ? r2(L.H - (L.M || 0)) : L.Ototal; L.toComment = Math.abs(L.Ototal) >= 1;
      L.expl = (L.expl || '') + ` K = ${nz} châssis réels${K0 !== nz ? ` (calcul précédent : ${fmt(K0)})` : ''}.`;
      changed = true;
    }
    if (changed && ar.gap) { ar.gap.O = r2(ls.reduce((t, l) => t + (l.O != null ? l.O : 0), 0)); ar.deltaRows = ls.filter((l) => l.toComment).length; }
  }
  function applyCommitments(ar, S) {
    const prevLines = S.prevJ && S.prevJ.__lines ? S.prevJ.__lines[ar.acc] || [] : [];
    const prevCom = S.prevJ && S.prevJ.__comments ? S.prevJ.__comments[ar.acc] || new Map() : new Map();
    const ents = prevEngagements(prevLines, ar.lines.map((L) => L.C));
    const allL = ents.flatMap((e) => e.parts.map((p) => (p.L == null ? null : Math.abs(p.L)))).filter((x) => x != null);
    const prestas = ents.filter((e) => e.presta), exceptions = ents.filter((e) => e.exception);
    for (const L of ar.lines) {
      if (L.C === NOT_FOUND || L.C === EMPTY_GROUP) continue;
      if (L.isDummy) {

        const ed = ents.find((x) => /^dummy/i.test(x.name));
        const pd = ed ? ed.parts.filter((p) => p.L != null || p.K != null) : [];
        if (!ed || pd.length < 2) continue;
        L.prevKey = ed.k; L.jFound = true;
        const raw = ed.parts.some((p) => p.L != null && p.L < 0) || ed.parts.some((p) => p.K != null && p.K < 0);
        const out = ed.parts.filter((p) => p.j || p.L != null || p.K != null).map((p) => { const Lv = p.L == null ? null : raw ? p.L : -Math.abs(p.L); return { j: p.j || 'DUMMY', K: p.K, L: Lv, M: p.K != null && Lv != null ? r2(p.K * Lv) : null, nature: 'copie', Kprev: true }; });
        L.rule = 'multi';
        finish(L, out, ['DUMMY : engagement détaillé repris ligne à ligne du mois précédent (K et L à mettre à jour)'], prevCom.get(L.prevKey), ed);
        continue;
      }
      const G = L.group, H = L.H;

      const Krows = L.K, Kch = L.K;
      const avg = Kch ? Math.abs(H) / Kch : 0;
      let e = L.C === 'Other' ? null : matchEngagement(ents, L.C);
      let parts = e ? e.parts.map((p) => ({ ...p })) : [];

      if ((!e || e.presta) && prestas.length) { parts = [...(e ? [] : prestas.flatMap((x) => x.parts.map((p) => (p.sub ? { ...p, exc: true } : p)))), ...parts.map((p) => (e && e.presta && p.sub ? { ...p, exc: true } : p)), ...exceptions.flatMap((x) => x.parts.map((p) => ({ ...p, j: p.j || x.name, exc: true })))].map((p) => ({ ...p })); if (!e) e = prestas[0]; }
      L.jFound = !!(e && parts.some((p) => p.j || p.L != null)); L.jMatchedAs = e && e.name !== L.C ? e.name : null; L.prevKey = e ? e.k : null;
      const flags = [];

      if (e && parts.length === 1 && parts[0].Kf && parts[0].L && !parts[0].Lf && Kch && !L.isDummy && ar.acc !== '28305') {
        const Lt = (H < 0 ? -1 : 1) * Math.abs(parts[0].L); L.rule = 'kformule'; L.condTxt = 'K = H / L (formule du mois précédent)';
        { const Kr = Math.max(1, Math.round(H / Lt)); finish(L, [{ j: parts[0].j || 'Contrat non documenté', K: Kr, L: Lt, M: r2(Kr * Lt), nature: 'tarif' }], [...flags, `K arrondi (H / L = ${fmt(Math.round(H / Lt * 100) / 100)}) ; delta = écart d'arrondi`], prevCom.get(L.prevKey), e); } continue;
      }

      if (ar.acc === '28305' && Kch && !L.isDummy) {
        const jt = (parts.find((p) => p.j) || {}).j || (e && e.parts && (e.parts.find((p) => p.j) || {}).j) || 'Contrat non documenté';
        const pL = parts.find((p) => p.L != null && !p.sub), sg = H < 0 ? -1 : 1;

        const hasSec = ents.some((x) => x.sec);
        const isGrp = e ? (hasSec ? e.grp : (CFG.GROUPEMENTS_RE || /(?!)/).test(nameKey(L.C))) : (CFG.GROUPEMENTS_RE || /(?!)/).test(nameKey(L.C));
        if (isGrp) {
          let Lf = pL ? sg * Math.abs(pL.L) : null, src = 'montant du mois précédent';
          if (Lf == null) { const cnt = new Map(); for (const a of G.chassis.values()) { if (Math.abs(a) < 0.5) continue; const k = Math.round(a); cnt.set(k, (cnt.get(k) || 0) + 1); } const top = [...cnt].sort((x, y) => y[1] - x[1])[0]; if (top) { Lf = top[0]; src = `montant le plus fréquent (${top[1]} châssis)`; } }
          if (Lf) { L.rule = 'fixe'; L.condTxt = `Montant fixe par châssis (${src}) : K = H / L`; { const Kr = Math.max(1, Math.round(H / Lf)); finish(L, [{ j: jt, K: Kr, L: Lf, M: r2(Kr * Lf), nature: 'tarif fixe' }], [...flags, `${Kch} châssis réels ; H / L = ${fmt(Math.round((H / Lf) * 100) / 100)} arrondi à ${Kr} ; delta = écart d'arrondi`], prevCom.get(L.prevKey), e); } continue; }
        }

        L.rule = 3; L.avgL = true; L.condTxt = 'Client : L = H / K arrondi à l\'euro (moyenne par châssis)';
        { const Lr = Math.round(H / Kch); finish(L, [{ j: jt, K: Kch, L: Lr, M: r2(Kch * Lr), nature: 'moyenne' }], flags, prevCom.get(L.prevKey), e); } continue;
      }

      if (false && ar.acc === '28313' && Kch) {
        const jt = (parts.find((p) => p.j) || {}).j || (e && e.parts && (e.parts.find((p) => p.j) || {}).j) || 'R&M contracts in progress';
        const N = S.N, yN = G && G.years ? (G.years.get(N) || G.years.get(String(N))) : null;
        const kN = yN ? yN.cnt : 0, aN = yN ? r2(yN.amt) : 0;
        const keepAll = H > 0 || !kN || (CFG.KEEP_ALL_RE || /(?!)/).test(nameKey(L.C));
        if (keepAll) {
          const Lr = H / Kch;
          L.rule = 3; L.avgL = true; L.condTxt = `Ligne gardée en entier : K = tous les châssis (${Kch}), L = H / K, pas d'opportunité`;
          finish(L, [{ j: jt, K: Kch, L: Lr, M: H, nature: 'moyenne' }], flags, prevCom.get(L.prevKey), e);
        } else {
          const Lr = Math.round(aN / kN), M = r2(kN * Lr);
          L.rule = 'opp313'; L.avgL = true; L.condTxt = `K = châssis ${N} encore ouverts (${kN} sur ${Kch}), L = montant ${N} / K arrondi, O = Opportunity (années précédentes)`;
          finish(L, [{ j: jt, K: kN, L: Lr, M, nature: 'moyenne' }], flags, prevCom.get(L.prevKey), e);
          const O = r2(H - M);
          if (Math.abs(O) >= 1) { L.comment = `Opportunity ${(Math.abs(O) / 1000).toFixed(1).replace('.', ',')}k€`; L.toComment = false; }
          L.expl = `${L.condTxt}.` + (Math.abs(O) >= 1 ? ` ${L.comment} (provisions avant ${N} : ${fmt(r2(H - aN))} €).` : '');
        }
        continue;
      }

      if (AVG_ACC.has(ar.acc) && Kch) {
        const jt = (parts.find((p) => p.j) || {}).j || (e && e.parts && (e.parts.find((p) => p.j) || {}).j) || 'Contrat non documenté';
        L.rule = 3; L.avgL = true; L.condTxt = `Règle du compte ${ar.acc} : L = H / K (moyenne par châssis, comme le fichier de référence)`;
        finish(L, [{ j: jt, K: Kch, L: H / Kch, M: H, nature: 'moyenne' }], flags, prevCom.get(L.prevKey), e);
        continue;
      }
      if (!parts.length || parts.every((p) => p.L == null)) {

        const jt = parts.find((p) => p.j) ? parts.find((p) => p.j).j : '';
        const R = parseJ(jt);
        const years = G ? new Set(G.rows.map((m) => m.year).filter((y) => y != null)).size || 1 : 1;
        const forf = R.forfaits.reduce((t, f) => t + f.amt, 0) * years;
        let res = null;
        if (R.forfaitOnly != null && R.unit == null && !Object.keys(R.fam).length) res = [{ j: jt, K: 1, L: neg(R.forfaitOnly), M: r2(neg(R.forfaitOnly) + neg(forf)), nature: 'forfait' }];
        else if (R.unit != null && !R.cond) { const q = (Math.abs(H) - Math.abs(forf)) / R.unit, Ku = Math.abs(q - Math.round(q)) < 0.15 && Math.round(q) > 0 ? Math.round(q) : Kch; res = [{ j: jt, K: Ku, L: neg(R.unit), M: r2(Ku * neg(R.unit) + neg(forf)), nature: 'tarif' }]; }
        else if (Object.keys(R.fam).length && !R.cond && G) {
          let tot = 0, miss = 0;
          for (const m of G.rows) { const f = familyOf(m.type, S.famMap); const v = f != null ? R.fam[f] : undefined; if (v == null) miss++; else tot += v * (m.cc || 1); }
          if (!miss) { const M = r2(neg(tot) + neg(forf)); res = [{ j: jt, K: Kch, L: Kch ? M / Kch : null, M, nature: 'modele' }]; L.avgL = true; flags.push(`tarifs par modèle du contrat (${Object.entries(R.fam).map(([f, v]) => `${f} ${fmt0(v)} €`).join(', ')}), L = moyenne`); }
          else flags.push(`${miss} châssis sans modèle reconnu pour les tarifs par modèle`);
        }
        if (res) { L.rule = res[0].nature === 'modele' ? 2 : 1; if (forf) flags.push(`forfait${R.forfaits.length > 1 ? 's' : ''} ${k1(forf)} k€ inclus`); }
        else {
          L.rule = 3; L.avgL = true; L.condTxt = R.cond ? (/%/.test(R.cond) ? 'Contrat en pourcentage' : 'Condition de volume au contrat') : null;
          res = [{ j: jt || 'Contrat non documenté', K: Kch, L: Kch ? H / Kch : null, M: H, nature: 'moyenne' }];
        }
        finish(L, res, flags, prevCom.get(L.prevKey), e);
        continue;
      }
      const raw = parts.some((p) => p.L != null && p.L < 0) && (parts.some((p) => p.L != null && p.L > 0) || parts.some((p) => p.K != null && p.K < 0));
      if (raw) {

        const out = parts.filter((p) => p.j || p.L != null || p.K != null).map((p) => ({ j: p.j || L.C, K: p.K, L: p.L, M: p.K != null && p.L != null ? r2(p.K * p.L) : null, nature: 'copie', Kprev: true }));
        L.rule = out.length > 1 ? 'multi' : 1; finish(L, out, ['engagement détaillé repris ligne à ligne du mois précédent (K et L à mettre à jour)'], prevCom.get(L.prevKey), e); continue;
      }
      parts.forEach((p) => { p.nature = natureOf(p, avg, allL, parts.length); p.K0 = p.K; });
      if (parts.every((p) => p.nature === 'moyenne' || p.nature === 'none')) {
        const p0 = parts.find((p) => p.j) || parts[0];
        L.J = p0.j || 'Contrat non documenté'; L.L = Kch ? H / Kch : null; L.M = H; L.rule = 3; L.avgL = true;
        finish(L, [{ j: L.J, K: Kch, L: L.L, M: H, nature: 'moyenne' }], flags, prevCom.get(L.prevKey), e);
        continue;
      }

      const tarifs = parts.filter((p) => p.nature === 'tarif');
      const amts = G ? [...G.chassis.values()].map((v) => Math.abs(v)) : [];
      const matches = (p) => amts.some((a) => Math.abs(a - Math.abs(p.L)) <= 1);

      for (let i = parts.length - 1; i >= 0; i--) if (parts[i].exc && !(parts[i].nature === 'tarif' && matches(parts[i]))) parts.splice(i, 1);
      const tarifs2 = parts.filter((p) => p.nature === 'tarif');
      let countable = tarifs2.filter(matches);
      if (!countable.length) countable = tarifs2.filter((p) => !p.sub).slice(0, 1);

      const rowsAmt = G ? [...G.chassis.values()] : [];
      const uniq = []; for (const p of countable) { p.K = 0; const u = uniq.find((x) => eq(Math.abs(x[0].L), Math.abs(p.L))); if (u) u.push(p); else uniq.push([p]); }
      const net = new Map(uniq.map((u) => [u, 0]));
      if (uniq.length === 1) net.set(uniq[0], rowsAmt.length ? rowsAmt.reduce((t, a) => t + a, 0) : H);
      else for (const a of rowsAmt) { let best = uniq[0], d = Infinity; for (const u of uniq) { const x = Math.abs(Math.abs(a) - Math.abs(u[0].L)); if (x < d) { d = x; best = u; } } net.set(best, net.get(best) + a); }

      if (uniq.length === 1 && uniq[0].length === 1 && tarifs2.length === 1 && parts.filter((p) => p.nature !== 'none').length === 1 && Kch) {
        const tar = Math.abs(uniq[0][0].L), Kt = Math.round(Math.abs(net.get(uniq[0])) / tar);
        const atTar = rowsAmt.filter((a) => Math.abs(Math.abs(a) - tar) <= 1).length;
        if (Kt !== Kch && atTar < Kch / 2) {
          flags.push(`tarif ${fmt0(tar)} € du mois précédent : ${atTar} châssis sur ${Kch} à ce montant (H ÷ tarif = ${Kt}), K = châssis du Master`);
          L.rule = 3; L.avgL = true; L.condTxt = `Tarif ${fmt0(tar)} € du mois précédent non appliqué aux châssis du Master`;
          finish(L, [{ j: uniq[0][0].j || 'Contrat non documenté', K: Kch, L: H / Kch, M: H, nature: 'moyenne' }], flags, null, e);
          continue;
        }
      }
      for (const u of uniq) {
        const tar = Math.abs(u[0].L), rawK = Math.abs(net.get(u)) / tar, Ktot = Math.round(rawK);
        if (Math.abs(rawK - Ktot) > 0.15) flags.push(`K arrondi à ${Ktot} (${fmt0(Math.abs(net.get(u)))} € ÷ ${fmt0(tar)} € = ${rawK.toFixed(2).replace('.', ',')} : montants partiels dans le Master)`);
        if (u.length === 1) { u[0].K = Ktot; continue; }

        const main = u.find((p) => !p.sub) || u[0], others = u.filter((p) => p !== main);
        const prevK = (p) => { const o = parts.find((q) => q === p); return o && o.K0 != null ? o.K0 : 0; };
        const sumO = others.reduce((t, p) => t + prevK(p), 0);
        if (sumO <= Ktot) { others.forEach((p) => { p.K = prevK(p); p.Kprev = true; }); main.K = Ktot - sumO; flags.push(`même tarif ${fmt0(tar)} € sur ${u.length} lignes : ${others.map((p) => `« ${shortLabel(p.j)} » garde ${prevK(p)} châssis du mois précédent`).join(', ')}, la ligne client prend le reste (${main.K}) – à vérifier`); }
        else { main.K = Ktot; others.forEach((p) => (p.K = 0)); }
      }
      for (const p of tarifs2) if (!countable.includes(p)) { p.Kprev = true; flags.push(`K à mettre à jour : ${p.K ?? '?'} × ${fmt0(Math.abs(p.L))} € repris du mois précédent (« ${shortLabel(p.j)} »), non comptable dans le Master`); }
      const out = [];
      for (const p of parts) {
        if (p.nature === 'forfait') out.push({ j: p.j, K: 1, L: neg(p.L), M: neg(p.L), nature: 'forfait' });
        else if (p.nature === 'tarif') { if (p.K === 0 && (countable.length > 1 || countable.includes(p) === false && p.K0)) continue; out.push({ j: p.j, K: p.K ?? 0, L: neg(p.L), M: r2((p.K ?? 0) * neg(p.L)), nature: 'tarif', Kprev: p.Kprev }); }
        else if (p.nature === 'none' && p.j && p.sub) out.push({ j: p.j, K: p.K, L: null, M: null, nature: 'none' });
        else if (p.nature === 'moyenne' && p.K != null && p.L != null) { out.push({ j: p.j, K: p.K, L: neg(p.L), M: r2(p.K * neg(p.L)), nature: 'moyenne', Kprev: true }); flags.push(`ligne « ${shortLabel(p.j)} » reprise telle quelle (L non rond au mois précédent)`); }
      }
      if (!out.length) { L.J = parts[0].j || 'Contrat non documenté'; L.L = Kch ? H / Kch : null; L.M = H; L.rule = 3; L.avgL = true; finish(L, [{ j: L.J, K: Kch, L: L.L, M: H, nature: 'moyenne' }], flags, prevCom.get(L.prevKey), e); continue; }
      out.forEach((o) => { if (!o.j) o.j = out[0].j || L.C; });
      L.rule = out.length > 1 ? 'multi' : out[0].nature === 'forfait' ? 1 : 1;
      finish(L, out, flags, prevCom.get(L.prevKey), e);
    }
    function finish(L, out, flags, prevComment, e) {
      const tot = r2(out.reduce((t, o) => t + (o.M || 0), 0));
      L.Kchassis = L.K;
      L.J = out[0].j || 'Contrat non documenté'; L.K = out[0].K; L.L = out[0].L; L.M = out[0].M; L.Mtotal = tot;
      if (out.length > 1) L.rule = 'multi';

      L.subLines = out.slice(1).map((o) => ({ C: '', sub: true, parentC: L.C, E: null, F: null, G: null, H: null, J: o.j, K: o.K, L: o.L, M: o.M, O: o.M != null ? r2(-o.M) : null, expl: '', comment: '', Kprev: o.Kprev }));
      L.Ototal = r2(L.H - tot); L.O = out.length > 1 ? r2(L.H - (L.M || 0)) : L.Ototal; L.toComment = Math.abs(L.Ototal) >= 1;
      const susp = !eq(L.H, 0) && (Math.abs(tot) > 3 * Math.abs(L.H) || Math.abs(tot) < Math.abs(L.H) / 3) && L.rule !== 3 && L.rule !== 'opp313';
      let gap;
      if (susp) { L.suspect = true; L.O = null; L.toComment = true; (L.subLines || []).forEach((s) => (s.O = null)); gap = `calcul suspect – vérifier J (engagement ${k1(tot)} k€ pour une provision de ${k1(L.H)} k€)`; }
      else gap = L.toComment ? `provision ${Math.abs(L.H) < Math.abs(tot) ? 'inférieure' : 'supérieure'} de ${k1(Math.abs(L.Ototal))} k€ (delta total ${fmt(L.Ototal)} €)` : '';
      let sentence;
      if (prevComment) sentence = prevComment.replace(/[.\s]+$/, '') + (gap ? ` ; ${gap}` : '');
      else if (L.rule === 3) sentence = `${L.condTxt || (L.J === 'Contrat non documenté' ? 'Contrat non documenté' : 'Pas de tarif par châssis au mois précédent')}, L = moyenne H / K (${L.Kchassis} châssis)` + (gap ? ` ; ${gap}` : '');
      else if (L.rule === 2) sentence = `Tarifs par modèle du contrat sur ${L.Kchassis} châssis = ${k1(tot)} k€` + (gap ? `, ${gap}` : ', conforme à la provision');
      else if (out.length > 1) sentence = `Engagement ${k1(tot)} k€ (${out.filter((o) => o.M != null && !eq(o.M, 0)).map((o, i) => `${i ? (o.M > 0 ? ' − ' : ' + ') : o.M > 0 ? '− ' : ''}${shortLabel(o.j)} ${k1(o.M)} k€`).join('')})` + (gap ? `, ${gap}` : ', conforme à la provision');
      else sentence = `Engagement ${out[0].nature === 'forfait' ? 'forfaitaire' : `${L.K} × ${fmt0(Math.abs(L.L))} €`} = ${k1(tot)} k€` + (gap ? `, ${gap}` : ', conforme à la provision');
      if (L.H > TOL) sentence += ' ; solde débiteur';
      L.comment = sentence + '.';
      if (L.jMatchedAs) flags.push(`J repris de « ${L.jMatchedAs} » du mois précédent`);
      if (!eq(L.E, 0)) flags.push('Aged : à commenter');
      if (L.toComment && !susp) flags.push('À commenter');
      L.expl = L.comment + (flags.length ? ' ' + flags.join('. ') + '.' : '');
    }

    const names = S.prevJ && S.prevJ.__names ? S.prevJ.__names[ar.acc] : null;
    const order = S.prevJ && S.prevJ.__order ? S.prevJ.__order[ar.acc] : null;
    if (names && names.size) {
      const notClient = new Set([...ents.filter((e) => e.presta || e.exception || e.multi).map((e) => e.k), ...((S.prevJ.__subKeys && S.prevJ.__subKeys[ar.acc]) || [])]);
      const nameMap = new Map([...names.keys()].map((k) => [k, true]));
      for (const L of ar.lines) {
        if (L.C === NOT_FOUND || L.C === EMPTY_GROUP || L.C === 'Other') continue;
        let hit = findIn(nameMap, L.C);
        if (!hit && compact(L.C) === 'GAMMA') { const kg = [...names.keys()].find((x) => /^BETA\b/.test(x)); if (kg) hit = { as: kg }; }
        if (!hit && compact(L.C) === 'ALPHA') { const kg = [...names.keys()].find((x) => /^ALPHA\b/.test(x)); if (kg) hit = { as: kg }; }
        const k = hit ? (hit.as || keyClient(L.C)) : null;
        if (k && names.has(k)) { L.glName = L.C; L.prevIdx = order.indexOf(k); if (names.get(k) !== L.C) { L.C = names.get(k); L.expl += ` Nom du GL : « ${L.glName} ».`; } }
      }
      const rank = (L) => (L.isDummy ? -1 : L.C === NOT_FOUND || L.C === EMPTY_GROUP ? 1e6 + 1 : L.C === 'Other' ? 1e6 : L.prevIdx != null ? L.prevIdx : 1e5);
      ar.lines.sort((a, b) => rank(a) - rank(b) || Math.abs(b.H) - Math.abs(a.H));
      ar.newClients = ar.lines.filter((L) => !L.isDummy && L.prevIdx == null && ![NOT_FOUND, EMPTY_GROUP, 'Other'].includes(L.C)).map((L) => L.C);
      ar.goneClients = order.filter((k) => !notClient.has(k) && !ar.lines.some((L) => L.prevKey === k) && !ar.lines.some((L) => keyClient(L.glName || '') === k || keyClient(L.C) === k)).map((k) => names.get(k)).filter((n) => !/^DUMMY/i.test(n));
    }
    ar.lines = ar.lines.flatMap((L) => (L.subLines ? [L, ...L.subLines] : [L]));
    ar.deltaRows = ar.lines.filter((l) => l.toComment).length;

    ar.gap.O = r2(ar.lines.reduce((t, l) => t + (l.O != null ? l.O : 0), 0));
  }

  const A1 = /((?:'[^']+'|[A-Za-z0-9_.]+)!)?(\$?)([A-Z]{1,3})(\$?)(\d+)(?::(\$?)([A-Z]{1,3})(\$?)(\d+))?(?![A-Za-z0-9_(])/g;
  function mapFormula(f, sheetName, fn) {

    return f.split(/("(?:[^"]|"")*")/).map((part, i) => (i % 2 ? part : part.replace(A1, (m, sh, c1a, c1, r1a, r1, c2a, c2, r2a, r2, off, str) => {
      if (off > 0 && /[A-Za-z0-9_]/.test(str[off - 1])) return m;
      if (sh) { const nm = sh.slice(0, -1).replace(/^'|'$/g, ''); if (nm !== sheetName) return m; }
      const out = fn(+r1, !!r1a, r2 != null ? +r2 : null, !!r2a);
      return `${sh || ''}${c1a}${c1}${r1a}${out[0]}` + (r2 != null ? `:${c2a}${c2}${r2a}${out[1]}` : '');
    }))).join('');
  }

  const shiftForInsert = (f, sheetName, pos, n, ext) => mapFormula(f, sheetName, (r1, a1, r2) => {
    if (r2 == null) return [r1 >= pos ? r1 + n : r1];
    const e0 = ext != null ? Math.min(ext, pos - 1) : pos - 1;
    let s1 = r1 >= pos ? r1 + n : r1, s2 = r2 >= pos ? r2 + n : (r2 >= e0 && r2 <= pos - 1 && r1 < r2 && r1 <= e0 ? pos - 1 + n : r2);
    return [s1, s2];
  });
  const copyRowFormula = (f, sheetName, delta) => mapFormula(f, sheetName, (r1, a1, r2, a2) => [a1 ? r1 : r1 + delta, r2 == null ? null : (a2 ? r2 : r2 + delta)]);

  const xEsc = (s) => String(s).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const xUnesc = (s) => String(s).replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, (m, d) => String.fromCharCode(+d)).replace(/&#x([0-9a-f]+);/gi, (m, d) => String.fromCharCode(parseInt(d, 16))).replace(/&amp;/g, '&');
  const colNumX = (s) => { let n = 0; for (const ch of s) n = n * 26 + ch.charCodeAt(0) - 64; return n; };
  const colLetX = (n) => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };

  function shiftRefsX(f, sheetName, pos, n, own, ext) {
    const e0 = ext != null ? Math.min(ext, pos - 1) : pos - 1;
    return f.split(/("(?:[^"]|"")*")/).map((part, i) => (i % 2 ? part : part.replace(A1, (m, sh, c1a, c1, r1a, r1, c2a, c2, r2a, r2, off, str) => {
      if (off > 0 && /[A-Za-z0-9_.\]]/.test(str[off - 1])) return m;
      if (sh) { const nm = sh.slice(0, -1).replace(/^'|'$/g, '').replace(/''/g, "'"); if (nm !== sheetName) return m; } else if (!own) return m;
      const a = +r1, b = r2 != null ? +r2 : null;
      const s1 = a >= pos ? a + n : a;
      if (b == null) return `${sh || ''}${c1a}${c1}${r1a}${s1}`;
      const s2 = b >= pos ? b + n : (b >= e0 && b <= pos - 1 && a < b && a <= e0 ? pos - 1 + n : b);
      return `${sh || ''}${c1a}${c1}${r1a}${s1}:${c2a}${c2}${r2a}${s2}`;
    }))).join('');
  }

  function translateX(f, dr, dc) {
    return f.split(/("(?:[^"]|"")*")/).map((part, i) => (i % 2 ? part : part.replace(A1, (m, sh, c1a, c1, r1a, r1, c2a, c2, r2a, r2, off, str) => {
      if (off > 0 && /[A-Za-z0-9_.\]]/.test(str[off - 1])) return m;
      const C = (a, c) => (a ? c : colLetX(colNumX(c) + dc)), R = (a, r) => (a ? r : +r + dr);
      return `${sh || ''}${c1a}${C(c1a, c1)}${r1a}${R(r1a, r1)}` + (r2 != null ? `:${c2a}${C(c2a, c2)}${r2a}${R(r2a, r2)}` : '');
    }))).join('');
  }
  const shiftSqref = (s, pos, n, ext) => s.replace(/(\$?)([A-Z]{1,3})(\$?)(\d+)(?::(\$?)([A-Z]{1,3})(\$?)(\d+))?/g, (m, a1, c1, b1, r1, a2, c2, b2, r2) => {
    const x = +r1, y = r2 != null ? +r2 : null, s1 = x >= pos ? x + n : x;
    if (y == null) return `${a1}${c1}${b1}${s1}`;
    const e0 = ext != null ? Math.min(ext, pos - 1) : pos - 1;
    const s2 = y >= pos ? y + n : (y >= e0 && y <= pos - 1 && x < y && x <= e0 ? pos - 1 + n : y);
    return `${a1}${c1}${b1}${s1}:${a2}${c2}${b2}${s2}`;
  });
  function rowsOfX(sd) {
    const rows = []; const re = /<row\b([^>]*?)(\/>|>([\s\S]*?)<\/row>)/g; let m;
    while ((m = re.exec(sd))) { const r = +(/\br="(\d+)"/.exec(m[1]) || [])[1]; rows.push({ r, attrs: m[1], inner: m[3] || '' }); }
    return rows;
  }
  function cellsOfX(inner) {
    const cells = []; const re = /<c\b([^>]*?)(\/>|>([\s\S]*?)<\/c>)/g; let m;
    while ((m = re.exec(inner))) { const ref = (/\br="([A-Z]+)(\d+)"/.exec(m[1]) || []); cells.push({ col: colNumX(ref[1] || 'A'), attrs: m[1], inner: m[3] || '' }); }
    return cells;
  }
  const setAttrX = (attrs, k, v) => (new RegExp(`\\b${k}="[^"]*"`).test(attrs) ? attrs.replace(new RegExp(`\\b${k}="[^"]*"`), v == null ? '' : `${k}="${v}"`) : v == null ? attrs : `${attrs} ${k}="${v}"`).replace(/\s+/g, ' ').replace(/\s$/, '');
  async function patchXlsx(orig, plan) {
    const z = await JSZip.loadAsync(orig);
    const wbx = await z.file('xl/workbook.xml').async('string');
    const rels = await z.file('xl/_rels/workbook.xml.rels').async('string');
    const sheets = [...wbx.matchAll(/<sheet\b([^>]*)\/>/g)].map((m) => ({ name: xUnesc((/\bname="([^"]*)"/.exec(m[1]) || [])[1] || ''), rid: (/\br:id="([^"]*)"/.exec(m[1]) || [])[1] }));
    const relT = (rid) => { const m = new RegExp(`<Relationship\\b[^>]*Id="${rid}"[^>]*>`).exec(rels); if (!m) return null; const t = /Target="([^"]+)"/.exec(m[0])[1]; return t.startsWith('/') ? t.slice(1) : 'xl/' + t.replace(/^\.\//, ''); };
    for (const s of sheets) s.path = relT(s.rid);
    const tgt = sheets.find((s) => s.name === plan.sheet); if (!tgt || !tgt.path || !z.file(tgt.path)) throw new Error('onglet introuvable dans le fichier');
    const P = plan.insert && plan.insert.n > 0 ? plan.insert.pos : null, N = P ? plan.insert.n : 0, E = P && plan.insert.ext != null ? plan.insert.ext : null;

    const fixF = (inner, own, sheetName) => inner.replace(/<f((?:\s[^>]*?)?)(?<!\/)>([^<]*)<\/f>/g, (m, at, tx) => {
      let at2 = at; if (/\bref="/.test(at)) at2 = at.replace(/\bref="([^"]+)"/, (mm, rf) => `ref="${shiftSqref(rf, P, N, E)}"`);
      return `<f${at2}>${xEsc(shiftRefsX(xUnesc(tx), sheetName, P, N, own, E))}</f>`;
    });

    let sx = await z.file(tgt.path).async('string');
    const i0 = sx.indexOf('<sheetData'), i1 = sx.indexOf('</sheetData>');
    if (i0 < 0) throw new Error('sheetData absent');
    const sdOpen = sx.slice(i0, sx.indexOf('>', i0) + 1), selfClosed = /\/>$/.test(sdOpen);
    let pre = sx.slice(0, i0), post = selfClosed ? sx.slice(i0 + sdOpen.length) : sx.slice(i1 + '</sheetData>'.length);
    let rows = selfClosed ? [] : rowsOfX(sx.slice(i0 + sdOpen.length, i1));

    if (P) {
      const masters = new Map();
      for (const rw of rows) for (const c of cellsOfX(rw.inner)) { const m = /<f(\s[^>]*?\bt="shared"[^>]*?)(?<!\/)>([^<]*)<\/f>/.exec(c.inner); if (m && /\bref="/.test(m[1])) { const si = (/\bsi="(\d+)"/.exec(m[1]) || [])[1], rf = /\bref="([^"]+)"/.exec(m[1])[1]; const rr = rf.match(/\d+/g).map(Number); masters.set(si, { r: rw.r, c: c.col, f: xUnesc(m[2]), r1: Math.min(...rr), r2: Math.max(...rr) }); } }
      const split = new Set([...masters].filter(([, v]) => v.r1 < P && v.r2 >= P).map(([k]) => k));
      if (split.size) for (const rw of rows) {
        rw.inner = rw.inner.replace(/<c\b([^>]*?)(\/>|>([\s\S]*?)<\/c>)/g, (m, at, end, inner) => {
          if (!inner) return m; const fm = /<f(\s[^>]*?\bt="shared"[^>]*?)(?:\/>|(?<!\/)>([^<]*)<\/f>)/.exec(inner); if (!fm) return m;
          const si = (/\bsi="(\d+)"/.exec(fm[1]) || [])[1]; if (!split.has(si)) return m;
          const ms = masters.get(si), col = colNumX((/\br="([A-Z]+)/.exec(at) || [])[1]);
          const f = translateX(ms.f, rw.r - ms.r, col - ms.c);
          return `<c${at}>${inner.replace(fm[0], `<f>${xEsc(f)}</f>`)}</c>`;
        });
      }
    }

    for (const rw of rows) {
      const nr = P && rw.r >= P ? rw.r + N : rw.r;
      rw.inner = rw.inner.replace(/(<c\b[^>]*?\br=")([A-Z]+)(\d+)(")/g, (m, a, c, r, b) => `${a}${c}${+r >= (P || Infinity) ? +r + N : r}${b}`);
      if (P) rw.inner = fixF(rw.inner, true, plan.sheet);
      rw.attrs = setAttrX(rw.attrs, 'r', nr); rw.r = nr;
    }

    const byRow = new Map(rows.map((rw) => [rw.r, rw]));
    const tplRow = byRow.get(plan.tplRow); const tplCells = tplRow ? new Map(cellsOfX(tplRow.inner).map((c) => [c.col, c])) : new Map();
    const tplAttrs = tplRow ? tplRow.attrs.replace(/\br="\d+"/, '').replace(/\bspans="[^"]*"/, '') : '';
    for (const [r, cols] of plan.edits) {
      let rw = byRow.get(r);
      if (!rw) { rw = { r, attrs: ` r="${r}"${tplAttrs && plan.newRows.has(r) ? ' ' + tplAttrs.trim() : ''}`, inner: '' }; byRow.set(r, rw); rows.push(rw); }
      const cells = cellsOfX(rw.inner); const cm = new Map(cells.map((c) => [c.col, c]));
      for (const [c, e] of cols) {
        let cell = cm.get(c);
        if (!cell) { const tc = plan.newRows.has(r) ? tplCells.get(c) : null; const s = tc ? (/\bs="(\d+)"/.exec(tc.attrs) || [])[1] : null; cell = { col: c, attrs: ` r="${colLetX(c)}${r}"${s != null ? ` s="${s}"` : ''}`, inner: '' }; cm.set(c, cell); }
        let at = setAttrX(setAttrX(cell.attrs, 't', null), 'cm', null);
        if (e.f != null) cell.inner = `<f>${xEsc(e.f)}</f>`;
        else if (e.v == null || e.v === '') cell.inner = '';
        else if (typeof e.v === 'number') cell.inner = `<v>${Number.isFinite(e.v) ? e.v : 0}</v>`;
        else if (typeof e.v === 'boolean') { at = setAttrX(at, 't', 'b'); cell.inner = `<v>${e.v ? 1 : 0}</v>`; }
        else { at = setAttrX(at, 't', 'inlineStr'); cell.inner = `<is><t xml:space="preserve">${xEsc(e.v)}</t></is>`; }
        cell.attrs = at;
      }
      rw.inner = [...cm.values()].sort((a, b) => a.col - b.col).map((c) => (c.inner ? `<c${c.attrs}>${c.inner}</c>` : `<c${c.attrs}/>`)).join('');
      if (/\bspans="/.test(rw.attrs)) rw.attrs = rw.attrs.replace(/\bspans="[^"]*"/, '');
    }
    rows.sort((a, b) => a.r - b.r);
    const maxR = rows.length ? rows[rows.length - 1].r : 1;
    const sd = '<sheetData>' + rows.map((rw) => (rw.inner ? `<row${rw.attrs}>${rw.inner}</row>` : `<row${rw.attrs}/>`)).join('') + '</sheetData>';
    if (P) {
      const sq = (s) => s.replace(/\b(sqref|ref)="([^"]+)"/g, (m, k, v) => `${k}="${shiftSqref(v, P, N, E)}"`);
      post = post.replace(/<mergeCell\b[^>]*>/g, sq).replace(/<conditionalFormatting\b[^>]*>/g, sq).replace(/<dataValidation\b[^>]*>/g, sq).replace(/<autoFilter\b[^>]*>/g, sq).replace(/<hyperlink\b[^>]*>/g, sq).replace(/<ignoredError\b[^>]*>/g, sq).replace(/<protectedRange\b[^>]*>/g, sq);
      post = post.replace(/<xm:sqref>([^<]*)<\/xm:sqref>/g, (m, v) => `<xm:sqref>${shiftSqref(v, P, N, E)}</xm:sqref>`).replace(/<xm:f>([\s\S]*?)<\/xm:f>/g, (m, t) => `<xm:f>${xEsc(shiftRefsX(xUnesc(t), plan.sheet, P, N, true, E))}</xm:f>`);
      post = post.replace(/<formula>([\s\S]*?)<\/formula>/g, (m, t) => `<formula>${xEsc(shiftRefsX(xUnesc(t), plan.sheet, P, N, true, E))}</formula>`);
      post = post.replace(/<(x14:)?formula1>([\s\S]*?)<\/\1?formula1>/g, (m) => m).replace(/<brk\b([^>]*)\bid="(\d+)"/g, (m, a, id) => `<brk${a}id="${+id >= P ? +id + N : id}"`);
      pre = pre.replace(/<selection\b[^>]*>/g, sq).replace(/(<selection\b[^>]*\bactiveCell=")([A-Z]+)(\d+)(")/g, (m, a, c, r, b) => `${a}${c}${+r >= P ? +r + N : r}${b}`).replace(/(<pane\b[^>]*\btopLeftCell=")([A-Z]+)(\d+)(")/g, (m, a, c, r, b) => `${a}${c}${+r >= P ? +r + N : r}${b}`);
    }
    pre = pre.replace(/<dimension ref="([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?"\s*\/>/, (m, c1, r1, c2, r2) => `<dimension ref="${c1}${r1}:${c2 || c1}${Math.max(maxR, +(r2 || r1))}"/>`);
    z.file(tgt.path, pre + sd + post, { createFolders: false });

    if (P) {
      const srel = tgt.path.replace(/([^/]+)$/, '_rels/$1.rels');
      const sr = z.file(srel) ? await z.file(srel).async('string') : '';
      const dir = tgt.path.replace(/[^/]+$/, '');
      const parts = [...sr.matchAll(/<Relationship\b[^>]*>/g)].map((m) => ({ type: (/Type="([^"]+)"/.exec(m[0]) || [])[1] || '', t: (/Target="([^"]+)"/.exec(m[0]) || [])[1] || '' }))
        .map((x) => ({ ...x, path: x.t.startsWith('/') ? x.t.slice(1) : (dir + x.t).split('/').reduce((a, p) => (p === '..' ? a.slice(0, -1) : p === '.' ? a : a.concat(p)), []).join('/') }));
      for (const p of parts) {
        const f = z.file(p.path); if (!f) continue;
        let x = await f.async('string');
        if (/\/comments$/.test(p.type) || /threadedComment$/.test(p.type)) x = x.replace(/\bref="([^"]+)"/g, (m, v) => `ref="${shiftSqref(v, P, N, E)}"`);
        else if (/vmlDrawing$/.test(p.type)) x = x.replace(/<x:Row>(\d+)<\/x:Row>/g, (m, r) => `<x:Row>${+r >= P - 1 ? +r + N : r}</x:Row>`).replace(/<x:Anchor>([^<]*)<\/x:Anchor>/g, (m, a) => { const v = a.split(',').map((s) => s.trim()); if (v.length === 8) { for (const k of [2, 6]) if (+v[k] >= P - 1) v[k] = String(+v[k] + N); } return `<x:Anchor>${v.join(', ')}</x:Anchor>`; });
        else if (/\/table$/.test(p.type)) x = x.replace(/<(table|autoFilter)\b[^>]*>/g, (m) => m.replace(/\bref="([^"]+)"/, (mm, v) => `ref="${shiftSqref(v, P, N, E)}"`));
        else if (/\/drawing$/.test(p.type)) x = x.replace(/<xdr:row>(\d+)<\/xdr:row>/g, (m, r) => `<xdr:row>${+r >= P - 1 ? +r + N : r}</xdr:row>`);
        else continue;
        z.file(p.path, x, { createFolders: false });
      }

      for (const s of sheets) {
        if (s === tgt || !s.path || !z.file(s.path)) continue;
        const x = await z.file(s.path).async('string');
        if (!x.includes('!')) continue;
        const y = x.replace(/<f((?:\s[^>]*?)?)(?<!\/)>([^<]*)<\/f>/g, (m, at, tx) => `<f${at}>${xEsc(shiftRefsX(xUnesc(tx), plan.sheet, P, N, false, E))}</f>`);
        if (y !== x) z.file(s.path, y, { createFolders: false });
      }
    }

    let w2 = wbx;
    if (P) w2 = w2.replace(/(<definedName\b[^>]*>)([^<]*)(<\/definedName>)/g, (m, a, b, c) => a + xEsc(shiftRefsX(xUnesc(b), plan.sheet, P, N, false, E)) + c);
    if (/<calcPr\b/.test(w2)) w2 = w2.replace(/<calcPr\b([^>]*?)\s*\/>/, (m, a) => `<calcPr${a.replace(/\s*fullCalcOnLoad="[^"]*"/, '')} fullCalcOnLoad="1"/>`);
    else { const ends = ['</definedNames>', '</externalReferences>', '</sheets>'].map((t) => [t, w2.lastIndexOf(t)]).filter(([, i]) => i >= 0).sort((a, b) => b[1] - a[1]); if (ends.length) { const [t, i] = ends[0]; w2 = w2.slice(0, i + t.length) + '<calcPr fullCalcOnLoad="1"/>' + w2.slice(i + t.length); } }
    z.file('xl/workbook.xml', w2, { createFolders: false });
    if (z.file('xl/calcChain.xml')) {
      z.remove('xl/calcChain.xml');
      z.file('xl/_rels/workbook.xml.rels', rels.replace(/<Relationship\b[^>]*calcChain[^>]*\/>/g, ''), { createFolders: false });
      const ct = await z.file('[Content_Types].xml').async('string'); z.file('[Content_Types].xml', ct.replace(/<Override\b[^>]*calcChain[^>]*\/>/g, ''), { createFolders: false });
    }
    return await z.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE', compressionOptions: { level: 6 } });
  }

  async function updateGL(S, acc) {
    const gl = S.glByAcc[acc];
    const res = { acc, errors: [], flagged: [], newRows: [], tbc: 0, formulaSkipped: [] };
    if (!gl || gl.errors.length || !gl.data) { res.errors.push('GL absent ou illisible.'); return res; }
    const wb = new ExcelJS.Workbook();
    try { await wb.xlsx.load(gl.data); } catch (e) {
      try { await wb.xlsx.load(await fixForExcelJS(gl.data)); res.fixedComments = true; }
      catch (e2) { res.errors.push('Le GL ne peut pas être réécrit sans risque (' + e.message + ') : mise à jour à faire à la main.'); return res; }
    }
    const ws = wb.worksheets.find((w) => w.name === gl.tab);
    if (!ws) { res.errors.push(`Onglet « ${gl.tab} » introuvable.`); return res; }
    if (gl.single) return updateAggregateGL(S, acc, gl, wb, ws, res);
    const h = gl.headerRow, cc = gl.chassisCol, width = Math.max(ws.actualColumnCount || 0, ws.columnCount || 0);
    const tgt = Number('20' + S.period);

    const monthCol = monthHeaderMap(ws, h, width);
    const tc = monthCol.get(tgt);
    if (!tc) { res.errors.push(`Colonne ${tgt} introuvable en ligne ${h} de l'onglet « ${gl.tab} ».`); return res; }
    const decPrev = (S.N - 1) * 100 + 12;
    const priorCols = [...monthCol.entries()].filter(([m, c]) => m >= decPrev && m < tgt && c < tc).map(([, c]) => c);
    res.monthCol = tc; res.month = tgt;

    const hdr = (re, exclude) => { for (const rr of [h, h + 1, h + 2, h - 1]) { if (rr < 1) continue; for (let c = 1; c <= Math.min(width, 80); c++) { if (c === exclude) continue; const v = norm(cv(ws.getRow(rr).getCell(c))); if (v && re.test(v)) return c; } } return null; };
    const col = { qty: hdr(/^(euro|qt[eé]?|qty|quantit)/), order: hdr(/^orders?$/), delivery: hdr(/^delivery/), dealer: hdr(/^dealer( \/.*)?$/), endc: hdr(/^end ?customer/), year: hdr(/^year$/) };
    const gcol = gl.groupCol;

    const master = new Map(), info = new Map();
    for (const m of S.vierge.master) if (m.acc === acc) { master.set(m.chassis, r2((master.get(m.chassis) || 0) + m.amt)); if (!info.has(m.chassis)) info.set(m.chassis, m); }

    const isCh = (v) => { const t = normChassis(v); return t.length >= 6 && /\d/.test(t) && /^[A-Z0-9][A-Z0-9_-]*$/.test(t) && !/^(TOTAL|AMOUNT)/.test(t); };
    const rowText = (r) => { const out = []; for (let c = 1; c <= Math.min(width, 12); c++) { const v = cv(ws.getRow(r).getCell(c)); if (typeof v === 'string') out.push(v); } return out.join(' '); };

    let lastData = h, stopRow = ws.rowCount + 1, started = false;
    for (let r = h + 1; r <= ws.rowCount; r++) {
      const ch = cv(ws.getRow(r).getCell(cc));
      if (isCh(ch)) { lastData = r; started = true; continue; }
      if (started && /\b(total|movement in the month|closing balance|opening balance)\b/i.test(rowText(r))) { stopRow = r; break; }
    }
    const sigX = (cell) => { const v = cell.value; return v == null ? '' : typeof v === 'object' ? JSON.stringify(v) : String(v); };
    const snapX = new Map(); for (let r = h + 1; r <= lastData; r++) snapX.set(r, [sigX(ws.getRow(r).getCell(tc)), gcol ? sigX(ws.getRow(r).getCell(gcol)) : '']);

    let prePrior = 0;
    for (let r = h + 1; r <= lastData; r++) { const ch = normChassis(cv(ws.getRow(r).getCell(cc))); if (isCh(ch)) prePrior += priorCols.reduce((t, c) => t + (num(cv(ws.getRow(r).getCell(c))) || 0), 0); }
    const aoRow0 = S.vierge.ao && S.vierge.ao.rows ? S.vierge.ao.rows[acc] : null;
    const aoPrev0 = aoRow0 && aoRow0.bal && aoRow0.bal[S.prev] != null ? aoRow0.bal[S.prev] : null;
    const linked0 = S.pairs && S.pairs[acc] ? S.pairs[acc].linked : null;
    let vdMv = null;
    if (aoPrev0 != null && Math.abs(prePrior - aoPrev0) > 1 && S.vd5a && S.vd5a.rows && S.vd5a.rows.length) {
      vdMv = new Map();
      for (const v of S.vd5a.rows) if ((v.acc === acc || v.acc === linked0) && (!v.period || !S.period || v.period === S.period)) vdMv.set(v.chassis, r2((vdMv.get(v.chassis) || 0) + v.amt));
      res.mode = 'vd5a'; res.prevGap = r2(prePrior - aoPrev0); res.missingPrev = [];
    }
    const seen = new Map(); let sumPrior = 0, sumMonth = 0;
    res.monthList = []; res.firstRow = null; res.lastRow = lastData;
    for (let r = h + 1; r <= lastData; r++) {
      const ch = normChassis(cv(ws.getRow(r).getCell(cc)));
      if (!isCh(ch)) { if (res.firstRow != null) res.monthList.push({ row: r, chassis: '', mv: null }); continue; }
      if (res.firstRow == null) res.firstRow = r;
      const prior = r2(priorCols.reduce((t, c) => t + (num(cv(ws.getRow(r).getCell(c))) || 0), 0));
      sumPrior += prior;
      const cell = ws.getRow(r).getCell(tc);
      const hasF = cell.value && typeof cell.value === 'object' && ('formula' in cell.value || 'sharedFormula' in cell.value);
      if (seen.has(ch)) { if (!hasF) cell.value = 0; seen.get(ch).dup = true; res.monthList.push({ row: r, chassis: ch, prior, master: null, mv: hasF ? null : 0, note: 'doublon : mouvement porté par la ligne ' + seen.get(ch).r }); continue; }
      seen.set(ch, { r, prior });

      const mvCalc = master.has(ch) ? r2(master.get(ch) - prior) : r2(-prior);
      const mv = vdMv ? r2(vdMv.get(ch) || 0) : mvCalc;
      if (!master.has(ch) && !eq(prior, 0) && eq(mv, -prior)) (res.cleared = res.cleared || []).push({ chassis: ch, row: r, solde: prior });
      const ex = cv(cell); const existing = ex == null || ex === '' ? null : num(ex);
      const entry = { row: r, chassis: ch, prior, master: master.has(ch) ? master.get(ch) : 0, mv, existing: isNaN(existing) ? null : existing, cell: null, note: eq(mv, 0) ? '' : mv > 0 ? 'payé ce mois' + (!master.has(ch) && !eq(prior, 0) ? ' (absent du Master)' : '') : 'nouvelle provision' };
      res.monthList.push(entry); seen.get(ch).entry = entry;
      if (hasF) { entry.note = 'cellule avec formule : laissée telle quelle'; entry.mv = null; res.formulaSkipped.push(r); continue; }
      cell.value = mv; sumMonth += mv;
    }

    for (const [ch, o] of seen) if (o.dup && master.has(ch) && !vdMv) {
      let pr = 0; for (let r = h + 1; r <= lastData; r++) if (normChassis(cv(ws.getRow(r).getCell(cc))) === ch) pr += priorCols.reduce((t, c) => t + (num(cv(ws.getRow(r).getCell(c))) || 0), 0);
      const old = num(cv(ws.getRow(o.r).getCell(tc))) || 0; const mv = r2(master.get(ch) - pr);
      ws.getRow(o.r).getCell(tc).value = mv; sumMonth += mv - old; res.flagged.push({ chassis: ch, row: o.r, dup: true });
      if (o.entry) { o.entry.mv = mv; o.entry.note = 'châssis en doublon : cumul de toutes ses lignes'; }
    }
    res.tplFormulaCols = new Set();
    for (let c = 1; c <= width; c++) { const v = ws.getRow(lastData).getCell(c).value; if (v && typeof v === 'object' && ('formula' in v || 'sharedFormula' in v)) res.tplFormulaCols.add(c); }

    let news = [...master.entries()].filter(([ch, v]) => !seen.has(ch) && !eq(v, 0));
    if (vdMv) {

      for (const [ch, v] of news) if (eq(vdMv.get(ch) || 0, 0)) res.missingPrev.push({ chassis: ch, amt: v });
      news = news.filter(([ch]) => !eq(vdMv.get(ch) || 0, 0)).map(([ch]) => [ch, vdMv.get(ch)]);
    }

    const dealerGroups = new Map();
    if (col.dealer && gcol && col.dealer !== gcol) for (let r = h + 1; r <= lastData; r++) {
      const d = keyClient(cv(ws.getRow(r).getCell(col.dealer))), g = trim(cv(ws.getRow(r).getCell(gcol)));
      if (!d || !g) continue; if (!dealerGroups.has(d)) dealerGroups.set(d, new Set()); dealerGroups.get(d).add(g);
    }

    const usedGroups = new Set(); if (gcol) for (let r = h + 1; r <= lastData; r++) { const g = trim(cv(ws.getRow(r).getCell(gcol))); if (g && !/^to be check/i.test(g)) usedGroups.add(g); }
    const histYears = wb.worksheets.filter((w) => w !== ws && /^\s*20\d\d\s*$/.test(w.name) && +trim(w.name) < S.N).sort((a, b) => +trim(b.name) - +trim(a.name));
    const histMaps = [];
    const histGroup = (e) => {
      if (!histMaps.length && histYears.length) for (const w of histYears) {
        let hr = null, ce = null, cg = null; const wd = Math.min(Math.max(w.actualColumnCount || 0, w.columnCount || 0), 80);
        for (let r = 1; r <= Math.min(w.rowCount, 12) && !hr; r++) { const v = []; for (let c = 1; c <= wd; c++) v.push(norm(cv(w.getRow(r).getCell(c)))); if (v.some((x) => /^chass/.test(x))) { hr = r; ce = v.findIndex((x) => /^end ?c|^end s/.test(x)); const gn = norm(gl.groupColName || ''); cg = v.findIndex((x) => x && (x === gn || x === 'account reconciliation' || /^account reconcil/.test(x))); } }
        const mp = new Map();
        if (hr && ce >= 0 && cg >= 0) for (let r = hr + 1; r <= w.rowCount; r++) { const k = keyClient(cv(w.getRow(r).getCell(ce + 1))), g = trim(cv(w.getRow(r).getCell(cg + 1))); if (!k || !g || /^to be check/i.test(g)) continue; if (!mp.has(k)) mp.set(k, new Set()); mp.get(k).add(g); }
        histMaps.push({ y: trim(w.name), mp });
      }
      for (const { y, mp } of histMaps) { const st = mp.get(e); if (st) { if (st.size !== 1) return null; const g = [...st][0]; return usedGroups.has(g) ? { g, y } : null; } }
      return null;
    };

    const endcGroups = new Map();
    if (col.endc && gcol && col.endc !== gcol) for (let r = h + 1; r <= lastData; r++) {
      const e = keyClient(cv(ws.getRow(r).getCell(col.endc))), g = trim(cv(ws.getRow(r).getCell(gcol)));
      if (!e || !g || /^to be check/i.test(g)) continue; if (!endcGroups.has(e)) endcGroups.set(e, new Set()); endcGroups.get(e).add(g);
    }
    if (news.length) {

      const blanks = [];
      for (let r = lastData + 1; r < stopRow && blanks.length < news.length; r++) { const v = cv(ws.getRow(r).getCell(cc)); if (v == null || trim(v) === '') blanks.push(r); else break; }
      const n = news.length - blanks.length;
      const pos = (blanks.length ? blanks[blanks.length - 1] : lastData) + 1;
      const tpl = ws.getRow(lastData); const tplF = {}, tplS = {};
      for (let c = 1; c <= width; c++) { const x = tpl.getCell(c); tplS[c] = JSON.parse(JSON.stringify(x.style || {})); const fv = x.value && typeof x.value === 'object' ? (x.value.formula || (x.value.sharedFormula ? x.formula : null)) : null; if (fv) tplF[c] = fv; }
      if (n > 0) {

        ws.eachRow({ includeEmpty: false }, (row) => row.eachCell({ includeEmpty: false }, (c) => {
          const v = c.value; if (v && typeof v === 'object' && 'sharedFormula' in v) c.value = { formula: c.formula, result: v.result };
        }));
        ws.spliceRows(pos, 0, ...Array.from({ length: n }, () => []));
        ws.eachRow({ includeEmpty: false }, (row, rn) => { if (rn >= pos && rn < pos + n) return; row.eachCell({ includeEmpty: false }, (c) => {
          const v = c.value; if (v && typeof v === 'object' && 'formula' in v) c.value = { formula: shiftForInsert(v.formula, ws.name, pos, n, lastData), result: v.result };
        }); });
        res.inserted = n; res.insPos = pos;
      }
      const targets = [...blanks, ...Array.from({ length: Math.max(0, n) }, (_, i) => pos + i)];
      res.reusedBlank = blanks.length;

      const colProf = (c) => { const pr = { variants: new Map(), L: 0 }; if (!c) return pr; let nn = 0, sp = 0; const L = new Map();
        for (let r = h + 1; r <= lastData; r++) { const v = ws.getRow(r).getCell(c).value; if (typeof v !== 'string' || !v.trim()) continue; nn++; const k = trim(v).toUpperCase(); const vm = pr.variants.get(k) || new Map(); vm.set(v, (vm.get(v) || 0) + 1); pr.variants.set(k, vm); if (/\s$/.test(v)) { sp++; L.set(v.length, (L.get(v.length) || 0) + 1); } }
        if (nn && sp / nn >= 0.9) pr.L = [...L].sort((a, b) => b[1] - a[1])[0][0]; return pr; };
      const profD = colProf(col.dealer), profE = colProf(col.endc);
      const padTo = (s, pr) => { const t = trim(s); const vm = pr.variants.get(t.toUpperCase()); if (vm) return [...vm].sort((a, b) => b[1] - a[1])[0][0]; return pr.L && t.length < pr.L ? t.padEnd(pr.L) : t; };
      res.padded = { dealer: profD.L, endc: profE.L };
      news.forEach(([ch, amt], i) => {
        const r = targets[i], row = ws.getRow(r), m = info.get(ch) || {};
        for (let c = 1; c <= width; c++) {
          const cell = row.getCell(c), empty = cell.value == null || cell.value === '';
          if (Object.keys(tplS[c] || {}).length) cell.style = JSON.parse(JSON.stringify(tplS[c]));
          if (tplF[c] && empty) { let f = copyRowFormula(tplF[c], ws.name, r - lastData); if (res.inserted && r >= pos) f = mapFormula(f, ws.name, (r1, a1, r2, a2) => [a1 && r1 >= pos ? r1 + res.inserted : r1, r2 == null ? null : (a2 && r2 >= pos - 1 ? r2 + res.inserted : r2)]); cell.value = { formula: f }; }
        }
        if (col.qty) row.getCell(col.qty).value = 1;
        row.getCell(cc).value = ch;
        if (col.order && m.order) row.getCell(col.order).value = isNaN(Number(m.order)) ? m.order : Number(m.order);
        if (col.delivery && m.delivery) row.getCell(col.delivery).value = m.delivery;
        if (col.dealer && m.debtor) row.getCell(col.dealer).value = padTo(m.debtor, profD);
        if (col.endc && m.endc) row.getCell(col.endc).value = padTo(m.endc, profE);
        if (col.year && m.year) row.getCell(col.year).value = m.year;
        for (const c of priorCols) row.getCell(c).value = 0;
        row.getCell(tc).value = r2(amt); sumMonth += amt;
        let grp = null, hint = '';
        if (gcol && gcol !== col.dealer) {
          if (/^DUMMY/.test(ch)) grp = ch;
          else {

            const bR = bnsRec(gl, ch), mB = bR && bR.dealer ? { ...m, debtor: bR.dealer } : m;
            const pvS = S.pivots && S.pivots[acc]; let pvG = null; if (pvS) for (const [g, G] of pvS.groups) if (g !== NOT_FOUND && g !== EMPTY_GROUP && G.chassis.has(ch)) { pvG = g; break; }
            let pg = trim((gl.override && gl.override[ch]) || (gl.manual && gl.manual[ch]) || FIXED_GROUPS[acc + '|' + ch] || '') ? { group: trim((gl.override && gl.override[ch]) || (gl.manual && gl.manual[ch]) || FIXED_GROUPS[acc + '|' + ch]), from: 'saisi' }
              : pvG ? { group: pvG, from: 'pivot' } : gl.dealerG ? proposeGroup(gl, mB, acc) : undefined;
            if (pg && pg.from !== 'saisi' && bR && bR.dealer && pg.from !== 'pivot') pg.from += ` (concession du suivi BNS OTHER : ${bR.dealer})`;

            if (pg && /^(ALPHA|BETA)GROUP$/.test(compact(pg.group)) && !(gl.usedG && gl.usedG.has(pg.group))) { const fam = compact(pg.group).slice(0, -5), hit = [...(gl.usedG || [])].find((u) => compact(u) === fam); pg = { ...pg, group: hit || [...(gl.usedG || [])].find((u) => compact(u) === 'GAMMA') || pg.group }; }
            const se = endcGroups.get(keyClient(m.endc)), sd = dealerGroups.get(keyClient(m.debtor));
            const ge = se && se.size === 1 ? [...se][0] : null, gd = sd && sd.size === 1 ? [...sd][0] : null;
            grp = ge && gd ? (ge === gd ? ge : 'To be checked') : ge || gd || 'To be checked';
            let from = ge ? 'client final' : 'concession';

            if (grp === 'To be checked' && !se && m.endc) { const hg = histGroup(keyClient(m.endc)); if (hg) { grp = hg.g; from = `client final, onglet ${hg.y}`; } }
            if (pg !== undefined) { grp = pg ? pg.group : 'To be checked'; from = pg ? pg.from : ''; }

            hint = '';
            if (pg && pg.weak && pg.from !== 'saisi' && pg.from !== 'pivot') { hint = `proposition incertaine : ${pg.group}`; grp = 'To be checked'; }
            else if (pg && pg.from === 'saisi') hint = 'votre choix';
            else if (pg && pg.from === 'pivot') hint = 'ligne du pivot';
            if (grp === 'To be checked') res.tbc++; else (res.guessed = res.guessed || []).push({ chassis: ch, group: grp, from });
          }
          row.getCell(gcol).value = grp;
        }
        const lastCol = Math.max(tc, gcol || 0, ...Object.values(col).filter(Boolean));
        const cells = []; for (let c = 1; c <= lastCol; c++) { const v = row.getCell(c).value; cells.push(v && typeof v === 'object' ? null : v); }
        res.newRows.push({ chassis: ch, row: r, amt: r2(amt), group: grp, dealer: m.debtor, cells, hint });
      });
    }
    {
      const lastCol = Math.max(tc, gcol || 0, ...Object.values(col).filter(Boolean));
      res.layout = []; for (let c = 1; c <= lastCol; c++) { let v = cv(ws.getRow(h).getCell(c)); if ((v == null || v === '') && c === gcol) v = gl.groupColName; res.layout.push(v == null ? '' : String(v)); }

      const tplRow = res.tplFormulaCols || new Set();
      res.segments = []; let st = null;
      for (let c = 1; c <= lastCol + 1; c++) { const isF = c <= lastCol && tplRow.has(c); const inside = c <= lastCol && !isF; if (inside && st == null) st = c; if (!inside && st != null) { res.segments.push([st, c - 1]); st = null; } }
      res.colLetter = (c) => { let t = ''; while (c) { const m = (c - 1) % 26; t = String.fromCharCode(65 + m) + t; c = Math.floor((c - 1) / 26); } return t; };
      res.monthLetter = res.colLetter(tc);
      res.monthList.forEach((e) => { if (e.chassis) e.cell = res.monthLetter + e.row; });
      res.toEnter = res.monthList.filter((e) => e.chassis && e.mv != null && (!eq(e.mv, 0) || (e.existing != null && !eq(e.existing, 0))));
      res.testMode = res.monthList.some((e) => e.existing != null && !eq(e.existing, 0));
      const cmp = res.monthList.filter((e) => e.chassis && e.mv != null && (!eq(e.mv, 0) || (e.existing != null && !eq(e.existing, 0))));
      res.alreadySame = cmp.filter((e) => eq(e.existing || 0, e.mv)).length;
      res.alreadyDiff = cmp.length - res.alreadySame;
      res.existingTotal = r2(res.monthList.reduce((t, e) => t + (e.chassis && e.existing ? e.existing : 0), 0));
    }

    res.regrouped = [];
    if (gcol) {
      const want = new Map(Object.entries(gl.override || {}).map(([c, g]) => [normChassis(c), trim(renameLine(acc, g))]));

      for (let r = h + 1; r <= lastData; r++) {
        const row = ws.getRow(r), ch = normChassis(cv(row.getCell(cc))); if (!ch || want.has(ch) || !info.has(ch)) continue;
        const fx = debtorFix(acc, gl, ch, trim(cv(row.getCell(gcol))), [info.get(ch).debtor, col.dealer ? trim(cv(row.getCell(col.dealer))) : '']);
        if (fx) want.set(ch, fx.to);
      }
      if (LINE_RENAME[acc]) for (let r = h + 1; r <= lastData; r++) {
        const row = ws.getRow(r), ch = normChassis(cv(row.getCell(cc))); if (!ch || want.has(ch)) continue;
        const g0 = trim(cv(row.getCell(gcol))), g1 = renameLine(acc, g0); if (g0 && g1 !== g0) want.set(ch, g1);
      }
      const done = new Set(res.newRows.map((n) => n.chassis));
      for (let r = h + 1; r <= lastData; r++) {
        const row = ws.getRow(r), ch = normChassis(cv(row.getCell(cc))); if (!ch || !want.has(ch) || done.has(ch)) continue;
        const old = trim(cv(row.getCell(gcol))), g = want.get(ch); if (old === g) continue;
        row.getCell(gcol).value = g; done.add(ch);
        res.regrouped.push({ chassis: ch, row: r, from: old, to: g, cell: res.colLetter ? res.colLetter(gcol) + r : '' });
      }
    }
    wb.calcProperties = Object.assign({}, wb.calcProperties, { fullCalcOnLoad: true });

    const masterTot = r2([...master.values()].reduce((t, v) => t + v, 0));
    const flaggedTot = 0;
    let glTot = 0; const lastAfter = lastData + (res.inserted || 0) + news.length;
    for (let r = h + 1; r <= lastAfter + 2; r++) { const ch = cv(ws.getRow(r).getCell(cc)); if (!isCh(ch)) continue; glTot += [...priorCols, tc].reduce((t, c) => t + (num(cv(ws.getRow(r).getCell(c))) || 0), 0); }
    res.glTotal = r2(glTot);
    res.masterTotal = masterTot;
    res.H = (S.vierge.blocks.find((b) => b.acc === acc) || {}).H;
    let mt = 0; for (let r = h + 1; r <= lastAfter + 2; r++) { const ch = cv(ws.getRow(r).getCell(cc)); if (isCh(ch)) mt += num(cv(ws.getRow(r).getCell(tc))) || 0; }
    res.monthTotal = r2(mt);
    res.linked = S.pairs && S.pairs[acc] ? S.pairs[acc].linked : null;
    res.rvxMain = r2(S.rvx.movByAcc[acc] || 0);
    res.rvxLinked = r2(res.linked ? S.rvx.movByAcc[res.linked] || 0 : 0);
    res.rvxMove = r2(res.rvxMain + res.rvxLinked);
    res.okBalance = eq(res.glTotal, masterTot) && (res.H == null || eq(masterTot, res.H));
    res.gapExplainedByFlagged = !res.okBalance && eq(res.glTotal - flaggedTot, masterTot);
    res.okMove = eq(res.monthTotal, res.rvxMove);
    res.prevTotal = r2(sumPrior);
    const aoRow = S.vierge.ao && S.vierge.ao.rows ? S.vierge.ao.rows[acc] : null;
    res.aoPrev = aoRow && aoRow.bal[S.prev] != null ? r2(aoRow.bal[S.prev]) : null;
    res.prevLabel = S.prev;
    res.okPrev = res.aoPrev == null ? null : eq(res.prevTotal, res.aoPrev);
    if (res.mode === 'vd5a') { res.balanceGap = r2(res.glTotal - masterTot); res.gapIsOld = eq(res.balanceGap, res.prevGap) || eq(res.balanceGap - (res.monthTotal - res.rvxMove), res.prevGap); res.missingPrevTotal = r2((res.missingPrev || []).reduce((t, x) => t + x.amt, 0)); }
    const base = gl.file.replace(/^.*[\\/]/, '').replace(/\.[^.]+$/, '');
    res.fname = `${base} – maj ${tgt}.xlsx`;
    res.sentence = `${acc} : colonne ${tgt} remplie, ${res.newRows.length} nouveau${res.newRows.length > 1 ? 'x' : ''} châssis ajouté${res.newRows.length > 1 ? 's' : ''}${res.newRows.length ? ` dont ${res.tbc} To be checked` : ''}, solde GL ${eq(res.glTotal, masterTot) ? '= Master' + (res.H == null || eq(masterTot, res.H) ? ' = ' + fmt0(masterTot) + ' ✓' : ' = ' + fmt0(masterTot) + ' mais ≠ H ' + fmt0(res.H) + ' ✗') : fmt0(res.glTotal) + ' ≠ Master ' + fmt0(masterTot) + ' ✗' + (res.gapExplainedByFlagged ? ' (écart = châssis signalés)' : '')}${(res.cleared || []).length ? `, ${res.cleared.length} châssis payé${res.cleared.length > 1 ? 's' : ''} ce mois` : ''}.`;
    {
      const plan = { sheet: ws.name, insert: res.inserted ? { pos: res.insPos, n: res.inserted, ext: lastData } : null, tplRow: lastData, edits: new Map(), newRows: new Set() };
      const put = (r, c, cell) => { const v = cell.value; let e;
        if (v && typeof v === 'object') { if ('formula' in v || 'sharedFormula' in v) e = { f: v.formula || cell.formula }; else if (v instanceof Date) e = { v: (v.getTime() - Date.UTC(1899, 11, 30)) / 86400000 }; else if (v.richText) e = { v: v.richText.map((t) => t.text).join('') }; else if ('result' in v) e = { v: v.result }; else e = { v: v.text != null ? String(v.text) : '' }; }
        else e = { v };
        if (!plan.edits.has(r)) plan.edits.set(r, new Map()); plan.edits.get(r).set(c, e); };
      for (const [r, [s0, g0]] of snapX) { const row = ws.getRow(r); if (sigX(row.getCell(tc)) !== s0) put(r, tc, row.getCell(tc)); if (gcol && sigX(row.getCell(gcol)) !== g0) put(r, gcol, row.getCell(gcol)); }
      for (const n of res.newRows) { plan.newRows.add(n.row); const row = ws.getRow(n.row); for (let c = 1; c <= width; c++) { const cell = row.getCell(c); if (cell.value != null && cell.value !== '') put(n.row, c, cell); } }
      try { res.buf = await patchXlsx(gl.data, plan); res.writeMode = 'patch'; if (root.__FRDI_TEST) res._ws = ws; }
      catch (e) { res.patchError = e.message; res.buf = await repairXlsx(gl.data, await wb.xlsx.writeBuffer()); res.writeMode = 'exceljs'; }
    }
    return res;
  }

  async function updateAggregateGL(S, acc, gl, wb, ws, res) {
    const tgt = Number('20' + S.period), decPrev = (S.N - 1) * 100 + 12;
    let h = null; const monthCol = new Map();
    for (let r = 1; r <= Math.min(ws.rowCount, 15) && h == null; r++) {
      const mc = monthHeaderMap(ws, r, Math.max(ws.actualColumnCount || 0, 20));
      if (mc.size >= 3) { h = r; mc.forEach((c, n) => monthCol.set(n, c)); }
    }
    const tc = h ? monthCol.get(tgt) : null;
    if (!tc) { res.errors.push(`Colonne ${tgt} introuvable dans l'onglet « ${gl.tab} ».`); return res; }
    const priorCols = [...monthCol.entries()].filter(([m, c]) => m >= decPrev && m < tgt && c < tc).map(([, c]) => c);
    const snapA = new Map(); for (let r = h + 1; r <= ws.rowCount; r++) { const v = ws.getRow(r).getCell(tc).value; snapA.set(r, v == null ? '' : typeof v === 'object' ? JSON.stringify(v) : String(v)); }
    const letter = (c) => { let t = ''; while (c) { const m = (c - 1) % 26; t = String.fromCharCode(65 + m) + t; c = Math.floor((c - 1) / 26); } return t; };
    const label = (r) => [1, 2, 3, 4, 5, 6, 7].map((c) => trim(cv(ws.getRow(r).getCell(c)))).filter(Boolean).join(' ');

    const rows = [];
    for (let r = h + 1; r <= ws.rowCount; r++) {
      const L = label(r); if (/movement in the month|closing balance|^total\b/i.test(L)) break;
      if (!L || /^#\d|^BS -/i.test(L)) continue;
      rows.push({ r, L, prior: r2(priorCols.reduce((t, c) => t + (num(cv(ws.getRow(r).getCell(c))) || 0), 0)) });
    }
    res.uncalc = [];
    for (const x of rows) for (const [m, c] of monthCol) {
      if (m < decPrev || m > tgt) continue;
      const cell = ws.getRow(x.r).getCell(c), raw = cell.value;
      if ((((raw && typeof raw === 'object' && ('formula' in raw || 'sharedFormula' in raw)) || cell.formula) && cv(cell) == null) || (ws._emptyRefs && ws._emptyRefs.has(x.r + ':' + c))) res.uncalc.push({ cell: (res.colLetter || ((k) => { let t = ''; while (k) { const q = (k - 1) % 26; t = String.fromCharCode(65 + q) + t; k = Math.floor((k - 1) / 26); } return t; }))(c) + x.r, month: m, line: x.L, f: (raw && raw.formula) || cell.formula || ('formule partagée ' + (raw && raw.sharedFormula)) });
    }
    const find = (re) => rows.find((x) => re.test(x.L));
    const rProv = find(/PROV/i), rPaid = find(/FACTURE|PAY/i), rWup = find(/W\/UP|W\/OFF|WUP/i), rTbc = find(/TO BE CHECKED/i);
    res.linked = S.pairs && S.pairs[acc] ? S.pairs[acc].linked : null;
    res.rvxMain = r2(S.rvx.movByAcc[acc] || 0); res.rvxLinked = r2(res.linked ? S.rvx.movByAcc[res.linked] || 0 : 0); res.rvxMove = r2(res.rvxMain + res.rvxLinked);
    const prevTotal = r2(rows.reduce((t, x) => t + x.prior, 0));
    const masterTot = S.vierge.provisional ? r2(prevTotal + res.rvxMove) : r2(S.vierge.master.filter((m) => m.acc === acc).reduce((t, m) => t + m.amt, 0));
    const resid = r2(masterTot - prevTotal - res.rvxMove);
    const plan = [];
    if (rProv) plan.push([rProv, res.rvxMain, `mouvement ${acc} du mois (RVX5A)`]);
    if (rPaid) plan.push([rPaid, res.rvxLinked, `mouvement ${res.linked || 'compte lié'} du mois (RVX5A)`]);
    if (!eq(resid, 0)) plan.push([rWup || rTbc, resid, `écart Master − GL − RVX5A : à confirmer (W/UP ou à vérifier)`]);
    res.monthList = []; res.toEnter = []; res.formulaSkipped = [];
    for (const [x, v, note] of plan) {
      if (!x) continue;
      const cell = ws.getRow(x.r).getCell(tc); const ex = cv(cell); const isF = cell.value && typeof cell.value === 'object' && ('formula' in cell.value || 'sharedFormula' in cell.value);
      const e = { row: x.r, chassis: x.L, mv: r2(v), existing: ex == null || ex === '' ? null : num(ex), cell: letter(tc) + x.r, note: note + (isF ? ' — la cellule contient une formule dans le GL : vérifier qu\'elle donne ce montant' : '') };
      if (!isF) cell.value = r2(v); else res.formulaSkipped.push(x.r);
      res.monthList.push(e); res.toEnter.push(e);
    }
    res.month = tgt; res.monthLetter = letter(tc); res.firstRow = rows.length ? rows[0].r : h + 1; res.lastRow = rows.length ? rows[rows.length - 1].r : h + 1;
    res.monthTotal = r2(plan.reduce((t, p) => t + (p[0] ? p[1] : 0), 0));
    res.okMove = eq(resid, 0);
    res.glTotal = r2(prevTotal + res.monthTotal); res.masterTotal = masterTot; res.H = (S.vierge.blocks.find((b) => b.acc === acc) || {}).H;
    res.okBalance = eq(res.glTotal, masterTot) && (res.H == null || eq(masterTot, res.H));
    res.prevTotal = prevTotal; res.prevLabel = S.prev;
    const aoRow = S.vierge.ao && S.vierge.ao.rows ? S.vierge.ao.rows[acc] : null;
    res.aoPrev = aoRow && aoRow.bal[S.prev] != null ? r2(aoRow.bal[S.prev]) : null; res.okPrev = res.aoPrev == null ? null : eq(prevTotal, res.aoPrev);
    res.testMode = res.toEnter.some((e) => e.existing != null && !eq(e.existing, 0));
    res.alreadySame = res.toEnter.filter((e) => eq(e.existing || 0, e.mv)).length; res.alreadyDiff = res.toEnter.length - res.alreadySame;
    res.existingTotal = r2(res.toEnter.reduce((t, e) => t + (e.existing || 0), 0));
    res.newRows = []; res.flagged = []; res.cleared = []; res.tbc = 0; res.aggregate = true; res.segments = []; res.layout = []; res.tplFormulaCols = new Set(); res.colLetter = letter;
    res.gapResid = resid;
    res.sentence = `${acc} : colonne ${tgt} – ${rProv ? `« ${rProv.L.split(' ')[0] === 'PROV' ? 'Prov générées' : rProv.L} » ${fmt0(res.rvxMain)}` : ''}${rPaid ? `, « Factures payées » ${fmt0(res.rvxLinked)}` : ''}${!eq(resid, 0) ? `, écart à confirmer ${fmt(resid)}` : ''} ; solde GL ${fmt(res.glTotal)} ${eq(res.glTotal, masterTot) ? '= Master ✓' : '≠ Master ' + fmt(masterTot) + ' (écart ' + fmt(r2(res.glTotal - masterTot)) + ')'}.`;
    wb.calcProperties = Object.assign({}, wb.calcProperties, { fullCalcOnLoad: true });
    const base = gl.file.replace(/^.*[\\/]/, '').replace(/\.[^.]+$/, '');
    res.fname = `${base} – maj ${tgt}.xlsx`;
    {
      const plan = { sheet: ws.name, insert: null, tplRow: h, edits: new Map(), newRows: new Set() };
      for (const [r, s0] of snapA) { const v = ws.getRow(r).getCell(tc).value; const s1 = v == null ? '' : typeof v === 'object' ? JSON.stringify(v) : String(v); if (s1 !== s0 && (v == null || typeof v !== 'object')) plan.edits.set(r, new Map([[tc, { v }]])); }
      try { res.buf = await patchXlsx(gl.data, plan); res.writeMode = 'patch'; }
      catch (e) { res.patchError = e.message; res.buf = await repairXlsx(gl.data, await wb.xlsx.writeBuffer()); res.writeMode = 'exceljs'; }
    }
    return res;
  }

  async function exportGLChanges(S) {
    const wb = new ExcelJS.Workbook();
    const ups = Object.values(S.glUpdates || {}).filter((u) => !u.errors || !u.errors.length);
    const month = '20' + S.period;
    const w0 = wb.addWorksheet('Résumé');
    w0.getCell('A1').value = `Mises à jour des GL – ${month}`; w0.getCell('A1').font = { bold: true, size: 13, color: { argb: COL.navy } };
    w0.getCell('A2').value = 'Ce que la contrôleuse recopie dans chaque GL : colonne du mois, nouveaux châssis. Aucun GL n\'a été modifié.'; w0.getCell('A2').font = { italic: true };
    let r = 4;
    for (const u of Object.values(S.glUpdates || {})) { w0.getCell(r++, 1).value = u.errors && u.errors.length ? `${u.acc} : ${u.errors.join(' ')}` : u.sentence; }
    w0.getColumn(1).width = 140;
    for (const u of ups) {
      const ws = wb.addWorksheet(u.acc);
      ws.getCell('A1').value = u.sentence; ws.getCell('A1').font = { bold: true, color: { argb: COL.navy } };
      let row = 3;
      const sec = (t) => { const c = ws.getCell(row++, 1); c.value = t; c.font = { bold: true, size: 12, color: { argb: COL.navy } }; };
      sec('Contrôles');
      [[`Total de la colonne ${u.month}`, u.monthTotal, `mouvement RVX5A ${u.acc} + ${u.linked || 'compte lié'} : ${fmt(u.rvxMain)} + ${fmt(u.rvxLinked)} = ${fmt(u.rvxMove)}`, u.okMove], ['Solde GL après mise à jour', u.glTotal, `Master ${fmt(u.masterTotal)}${u.H != null ? ' · H ' + fmt(u.H) : ''}`, u.okBalance], ['Nouveaux châssis', u.newRows.length, `dont ${u.tbc} To be checked`, true], ['Châssis soldés ce mois', (u.cleared || []).length, '', true]].forEach(([a, b, c, ok]) => {
        const x = ws.getRow(row++); x.values = [a, b, c, ok ? 'OK' : 'KO']; x.getCell(2).numFmt = NF_WORK; x.getCell(4).fill = fill(ok ? COL.ok : COL.ko); x.getCell(4).font = { bold: true, color: { argb: COL.white } };
      });
      row++;
      sec(`1. Mouvements du mois à saisir dans la colonne ${u.month} (colonne ${u.monthLetter}) – ${u.toEnter.length} cellule(s) ; les autres châssis n'ont pas bougé`);
      headerRow(ws, row++, ['Cellule du GL', 'Ligne', 'Châssis', 'Valeur à saisir', 'Remarque', 'Déjà dans le GL']);
      for (const e of u.toEnter) { const x = ws.getRow(row++); x.values = [e.cell, e.row, e.chassis, e.mv, e.note || '', e.existing]; [4, 6].forEach((c) => (x.getCell(c).numFmt = NF_WORK)); x.getCell(1).font = { bold: true }; if (e.existing != null) x.getCell(6).font = { color: { argb: eq(e.existing, e.mv) ? 'FF2E7D32' : COL.red } }; }
      row++;
      if (u.newRows.length) {
        sec(`2. Nouveaux châssis – lignes à ajouter en bas du bloc (colonnes du GL ; ne pas coller sur les colonnes à formule : ${[...(u.tplFormulaCols || [])].filter((c) => c <= u.layout.length).map(u.colLetter).join(', ') || 'aucune'})`);
        headerRow(ws, row++, u.layout.map((t, i) => `${u.colLetter(i + 1)} ${t}`));
        for (const n of u.newRows) { const x = ws.getRow(row++); x.values = n.cells; if (n.group === 'To be checked') { const gi = u.layout.findIndex((t, i) => n.cells[i] === 'To be checked'); if (gi >= 0) x.getCell(gi + 1).fill = fill('FFFDE9D9'); } }
        row++;
      }
      if ((u.cleared || []).length) {
        sec('Pour information : châssis payés ce mois (déjà compris dans le point 1)');
        headerRow(ws, row++, ['Ligne du GL', 'Châssis', 'Cumul avant ce mois', 'Mouvement saisi']);
        for (const c of u.cleared) { const x = ws.getRow(row++); x.values = [c.row, c.chassis, c.solde, -c.solde]; [3, 4].forEach((k) => (x.getCell(k).numFmt = NF_WORK)); }
      }
      [14, 10, 16, 16, 34, 16].forEach((w, i) => (ws.getColumn(i + 1).width = w));
    }
    const buf = await wb.xlsx.writeBuffer();
    return { buf, fname: `Mises à jour GL ${month}.xlsx` };
  }

  function codeMatchers(list) {
    return list.map((s) => trim(s)).filter(Boolean).map((s) => {
      let star = s.endsWith('*') || s.endsWith('…');
      if (star) s = s.replace(/[*…]+$/, '');
      let re = s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&').replace(/aa/g, '\\d{2}').replace(/mm/g, '\\d{2}').replace(/\s+/g, '\\s+');
      return new RegExp('^' + re + (star ? '' : '$'), 'i');
    });
  }

  async function run(inputs, opts) {
    opts = opts || {};
    const S = { inputs: {}, blocking: [], warnings: [], controls: [], pivots: {}, ar: {}, gls: [], validation: opts.validation || {}, codes: opts.codes || DEFAULT_CODES };
    const miss = [];
    if (!inputs.rvx5a) miss.push('RVX5A (archive ZIP)');
    if (!inputs.vd5a) miss.push('VD5A');
    if (!inputs.exp100) miss.push('EXP100 Export View INVOICED');
    if (!inputs.gls || !inputs.gls.length) miss.push('Dossier GL');
    if (miss.length) { S.blocking.push('Fichier(s) manquant(s) : ' + miss.join(', ') + '.'); return S; }

    S.rvx = await readRVX5A(inputs.rvx5a);
    if (S.rvx.error) { S.blocking.push(S.rvx.error); return S; }
    S.period = S.rvx.period;
    let vwb = null;
    if (inputs.vierge) { try { vwb = await loadAny(inputs.vierge.data); } catch (e) { S.blocking.push('Fichier vierge illisible : ' + e.message); return S; } }
    S.vierge = vwb ? readVierge(vwb) : { master: [], blocks: [], ao: null, vd5aTab: {}, errors: [], period: null, provisional: true };
    if (!S.period) S.period = S.vierge.period;
    if (!S.period) { S.blocking.push('Période introuvable (ni « PERIOD » dans le .P0010, ni onglet YrMonth).'); return S; }
    S.N = 2000 + +S.period.slice(0, 2);
    S.prev = prevPeriod(S.period);
    try { S.vd5a = await readVD5A(inputs.vd5a); } catch (e) { S.vd5a = { rows: [], errors: ['VD5A illisible : ' + e.message], cols: {} }; }
    S.prevJ = null;
    if (inputs.prevAR) { try { S.prevJ = readPrevJ(await loadAny(inputs.prevAR.data)); } catch (e) { S.warnings.push('Réconciliation du mois précédent illisible : ' + e.message); } }
    S.bnsOther = null;
    { const bf = inputs.bnsOther || inputs.pay_other; if (bf && root.FRDI_PAY) { try { S.bnsOther = await root.FRDI_PAY.readBnsOther(bf); (S.bnsOther.errors || []).forEach((e) => S.warnings.push(e)); } catch (e) { S.warnings.push('Suivi BNS OTHER illisible : ' + e.message); } } }
    S.famMap = opts.famMap || [];
    try { S.exp = await readEXP100(inputs.exp100); } catch (e) { S.exp = { rows: [], errors: ['EXP100 illisible : ' + e.message] }; }
    S.glRules = Object.assign({}, DEFAULT_GL_RULES, opts.glRules || {});
    for (const g of inputs.gls) { const gl = await readGL(g, S.N, S.glRules); try { fixDealerFlag(gl); applyRename(gl); } catch (e) {  } S.gls.push(gl); }
    S.vierge.errors.forEach((e) => S.warnings.push(e));
    (S.vd5a.errors || []).forEach((e) => S.warnings.push(e));
    (S.exp.errors || []).forEach((e) => S.warnings.push(e));

    S.vdByAccChassis = {};
    for (const r of S.vd5a.rows) {
      if (!S.vdByAccChassis[r.acc]) S.vdByAccChassis[r.acc] = new Map();
      const m = S.vdByAccChassis[r.acc];
      if (!m.has(r.chassis)) m.set(r.chassis, []);
      m.get(r.chassis).push(r);
    }

    const glByAcc = {};
    for (const g of S.gls) { if (g.accFromName && !g.ignored) { const cur = glByAcc[g.accFromName]; if (!cur || (cur.errors.length && !g.errors.length)) glByAcc[g.accFromName] = g; } }
    S.glByAcc = glByAcc;
    if (S.bnsOther && glByAcc[BNS_ACC]) glByAcc[BNS_ACC].bns = S.bnsOther;
    { const ovs = ovGet(); for (const [a, g] of Object.entries(glByAcc)) if (g && ovs[a]) { g.override = Object.assign({}, ovs[a], g.override || {}); for (const k of Object.keys(g.override)) g.override[k] = renameLine(a, g.override[k]); } }
    if (S.vierge.provisional) {
      const pv0 = provisionalVierge(S, glByAcc); Object.assign(S.vierge, pv0);
      S.warnings.unshift(`Fichier vierge non fourni : Master PROVISOIRE = solde de chaque châssis dans le GL à fin ${S.prev} + mouvements ${S.period} du VD5A (compte + compte lié). La mise à jour des GL peut être faite ; les totaux et le tableau AR seront définitifs avec le fichier vierge (relancez la préparation quand il arrive).`);
    }

    const seenB = new Set();
    S.vierge.blocks = S.vierge.blocks.filter((b) => (seenB.has(b.acc) ? false : seenB.add(b.acc)));

    for (const a of Object.keys(glByAcc).sort()) {
      if (S.vierge.blocks.some((b) => b.acc === a)) continue;
      const rows = S.vierge.master.filter((m) => m.acc === a);
      const sumY = (f) => r2(rows.filter(f).reduce((t, m) => t + m.amt, 0));
      const aoRow = S.vierge.ao && S.vierge.ao.rows ? S.vierge.ao.rows[a] : null;
      const fromName = (glByAcc[a].file.replace(/\.[^.]+$/, '').split(/\s+-\s+/)[1] || '').trim();
      S.vierge.blocks.push({ acc: a, label: (aoRow && aoRow.label) || fromName, synthetic: true, headerRow: null, tbsRow: null,
        E: sumY((m) => m.year != null && m.year < S.N - 1), F: sumY((m) => m.year === S.N - 1), G: sumY((m) => m.year === S.N), H: sumY(() => true) });
    }
    S.vierge.blocks.forEach((b) => (b.treat = !eq(b.H, 0) || !!glByAcc[b.acc]));
    S.accounts = S.vierge.blocks.filter((b) => b.treat).map((b) => b.acc);
    S.glNoBlock = Object.keys(glByAcc).filter((a) => !S.vierge.blocks.some((b) => b.acc === a));

    for (const acc of S.vierge.provisional ? [] : S.accounts) {
      const gl = glByAcc[acc];
      if (!gl || gl.errors.length) continue;
      if (acc === BNS_ACC && S.bnsOther) gl.bns = S.bnsOther;
      S.pivots[acc] = buildPivot(acc, S.vierge.master, gl, S.N, S.prevJ && S.prevJ.__names ? S.prevJ.__names[acc] : null);
      if (!S.validation[acc]) S.validation[acc] = { status: 'todo' };
    }

    for (const b of S.vierge.blocks) {
      if (!b.treat || S.vierge.provisional) continue;
      if (S.pivots[b.acc]) { S.ar[b.acc] = buildAR(b, S.pivots[b.acc], S); applyCommitments(S.ar[b.acc], S); if (b.acc === '28308') layout308(S.ar[b.acc], S); if (b.acc === '28338') layoutDummyAll(S.ar[b.acc]); realK(S.ar[b.acc]); }
    }
    runControls(S);
    S.stats = buildStats(S);
    return S;
  }

  function C(S, o) { S.controls.push(Object.assign({ account: '', gap: 0, where: '' }, o)); }

  function runControls(S) {
    S.controls = [];
    const ok = (b) => (b ? 'OK' : null);
    const P = S.period;

    const per = [
      ['RVX5A (.P0010, PERIOD)', S.rvx.period],
      ['VD5A (période comptable)', S.vd5a.period],
      ['EXP100 (Time:)', S.exp.period],
      ['Fichier vierge (onglet YrMonth)', S.vierge.period],
    ];
    for (const [n, p] of per) {
      if (!p) C(S, { num: 1, sev: 'KO', res: n.startsWith('VD5A') ? 'WARNING' : 'KO', name: 'Même période', expl: `Période non lue dans ${n} : à vérifier à la main.`, where: n });
      else C(S, { num: 1, sev: 'KO', res: p === P ? 'OK' : 'KO', name: 'Même période', expl: p === P ? `${n} : ${p}.` : `${n} porte sur ${p} au lieu de ${P}.`, where: n });
    }
    if (S.vd5a.allPeriods && S.vd5a.allPeriods.length > 1) C(S, { num: 1, sev: 'KO', res: 'WARNING', name: 'Même période', expl: `Le VD5A contient plusieurs périodes : ${S.vd5a.allPeriods.join(', ')}.`, where: 'VD5A' });
    for (const g of S.gls) if (!g.ignored) C(S, { num: 1, sev: 'KO', res: g.tab ? 'OK' : 'KO', account: g.accFromName || '', name: `Onglet ${S.N} dans le GL`, expl: g.tab ? `Onglet « ${g.tab} » trouvé.` : `Pas d'onglet ${S.N} (onglets : ${(g.tabs || []).join(', ')}).`, where: g.file });

    for (const c of S.rvx.checks) C(S, { num: 2, sev: 'KO', res: c.ok ? 'OK' : 'KO', name: 'IMPORTS – ' + c.name, gap: c.gap, expl: c.expl, where: 'RVX5A ' + (S.rvx.entry || '') });

    const vdTot = {};
    for (const r of S.vd5a.rows) vdTot[r.acc] = (vdTot[r.acc] || 0) + r.amt;
    const accs3 = [...new Set([...Object.keys(S.rvx.movByAcc), ...Object.keys(vdTot)])].filter((a) => /^28\d{3}$/.test(a)).sort();
    for (const a of accs3) {
      const g = r2((S.rvx.movByAcc[a] || 0) - (vdTot[a] || 0));
      C(S, { num: 3, sev: 'KO', res: eq(g, 0) ? 'OK' : 'KO', account: a, name: 'Mouvements RVX5A = VD5A', gap: Math.abs(g), expl: `RVX5A ${fmt(S.rvx.movByAcc[a] || 0)} € ; VD5A ${fmt(vdTot[a] || 0)} €.`, where: 'IMPORTS ; VD5A' });
    }

    S.pairs = {};
    const ao = S.vierge.ao;
    const knownAcc = new Set([...Object.keys(S.rvx.movByAcc), ...(ao && ao.rows ? Object.keys(ao.rows) : [])]);
    for (const a of S.accounts) {
      let linked = ao && ao.rows && ao.rows[a] ? ao.rows[a].linked : null, deduced = false;
      if (!linked && S.rvx.pairs && S.rvx.pairs[a]) linked = S.rvx.pairs[a];
      if (!linked) {
        const s = a.slice(3);
        const c285 = '285' + s, c284 = '284' + s;
        linked = knownAcc.has(c285) ? c285 : knownAcc.has(c284) ? c284 : c285;
        deduced = true;
        C(S, { num: 19, sev: 'WARNING', res: 'WARNING', account: a, name: 'Compte lié déduit', expl: `Paire absente de l'Account Overview : ${a} ↔ ${linked} déduite (même terminaison, 285 testé avant 284).`, where: 'Account Overview, colonne C' });
      }
      S.pairs[a] = { linked, deduced };
    }

    const aoOk = ao && !ao.error && ao.periodCols[P];
    for (const a of S.accounts) {
      const row = ao && ao.rows ? ao.rows[a] : null;
      if (S.vierge.provisional) { C(S, { num: 4, sev: 'INFO', res: 'INFO', account: a, name: 'Solde M-1 + mouvements = solde M', expl: 'En attente du fichier vierge (Account Overview) : contrôle fait à la relance.', where: 'Fichier vierge' }); continue; }
      if (!aoOk || !row) {
        C(S, { num: 4, sev: 'KO', res: 'KO', account: a, name: 'Solde M-1 + mouvements = solde M', expl: !aoOk ? `Account Overview : colonne ${P} introuvable${ao && ao.error ? ' (' + ao.error + ')' : ''}.` : `Compte absent de l'Account Overview.`, where: 'Account Overview' });
        C(S, { num: 5, sev: 'KO', res: 'KO', account: a, name: 'Onglet VD5A = solde M', expl: 'Solde M non lisible dans l\'Account Overview.', where: 'Account Overview' });
        continue;
      }
      const M = row.bal[P] || 0, M1 = row.bal[S.prev];
      const lk = S.pairs[a].linked;
      const mv = (S.rvx.movByAcc[a] || 0) + (S.rvx.movByAcc[lk] || 0);
      if (M1 == null) C(S, { num: 4, sev: 'KO', res: 'KO', account: a, name: 'Solde M-1 + mouvements = solde M', expl: `Colonne ${S.prev} absente de l'Account Overview.`, where: 'Account Overview' });
      else { const g = r2(M1 + mv - M); C(S, { num: 4, sev: 'KO', res: eq(g, 0) ? 'OK' : 'KO', account: a, name: 'Solde M-1 + mouvements = solde M', gap: Math.abs(g), expl: `${fmt(M1)} + ${fmt(mv)} (dont ${lk} : ${fmt(S.rvx.movByAcc[lk] || 0)}) = ${fmt(M1 + mv)} ; solde M ${fmt(M)}.`, where: `Account Overview ${S.prev}/${P} ; IMPORTS` }); }
      const vt = S.vierge.vd5aTab[a];
      if (vt == null && eq(M, 0)) C(S, { num: 5, sev: 'KO', res: 'OK', account: a, name: 'Onglet VD5A = solde M', expl: 'Aucune ligne dans l\'onglet VD5A et solde M nul.', where: 'Fichier vierge, onglet VD5A' });
      else if (vt == null) C(S, { num: 5, sev: 'KO', res: 'KO', account: a, name: 'Onglet VD5A = solde M', expl: 'Aucune ligne de ce compte lue dans l\'onglet VD5A du fichier vierge (colonnes AK/AA).', where: 'Fichier vierge, onglet VD5A' });
      else { const g = r2(vt - M); C(S, { num: 5, sev: 'KO', res: eq(g, 0) ? 'OK' : 'KO', account: a, name: 'Onglet VD5A = solde M', gap: Math.abs(g), expl: `VD5A ${fmt(vt)} € ; solde M ${fmt(M)} €.`, where: 'Fichier vierge, onglets VD5A et Account Overview' }); }
      if (M1 != null) {
        const v = M - M1; const pct = M1 !== 0 ? Math.abs(v / M1) : (v !== 0 ? Infinity : 0);
        const big = Math.abs(v) > 100000 || pct > 0.2;
        C(S, { num: 16, sev: 'INFO', res: big ? 'INFO' : 'OK', account: a, name: 'Gros mouvement', gap: Math.abs(v), expl: `Variation ${fmt(v)} € (${isFinite(pct) ? (pct * 100).toFixed(1).replace('.', ',') + ' %' : 'n.d.'}) par rapport à ${S.prev}.`, where: 'Account Overview' });
      }
    }

    for (const a of S.accounts) {
      const gl = S.glByAcc[a];
      if (!gl) C(S, { num: 6, sev: 'KO', res: 'KO', account: a, name: 'GL présent et colonne de groupe', expl: `Aucun GL ${a} dans le dossier : tableau non rempli.`, where: 'Dossier GL' });
      else if (gl.errors.length) C(S, { num: 6, sev: 'KO', res: 'KO', account: a, name: 'GL présent et colonne de groupe', expl: gl.errors.join(' '), where: gl.file });
      else if (gl.accInFile && gl.accInFile !== a) C(S, { num: 6, sev: 'KO', res: 'KO', account: a, name: 'GL présent et colonne de groupe', expl: `Le nom du fichier indique ${a} mais l'onglet porte #${gl.accInFile}.`, where: gl.file });
      else C(S, { num: 6, sev: 'KO', res: 'OK', account: a, name: 'GL présent et colonne de groupe', expl: `Colonne « ${gl.groupColName} »${gl.byRule ? ' (règle Paramètres)' : ''} (en-têtes ligne ${gl.headerRow}).${gl.accInFile ? '' : ' Mention #compte non trouvée en haut de l\'onglet.'}`, where: gl.file });
      const pv = S.pivots[a];
      const blk = S.vierge.blocks.find((b) => b.acc === a);
      if (pv) {
        const g = r2(pv.total - blk.H);
        const okc = eq(g, 0) && eq(pv.total, pv.masterTotal);
        pv.c7 = okc;
        C(S, { num: 7, sev: 'KO', res: okc ? 'OK' : 'KO', account: a, name: 'Total pivot = Master = H', gap: Math.abs(g), expl: `Pivot ${fmt(pv.total)} € / ${pv.count} châssis ; Master ${fmt(pv.masterTotal)} € / ${pv.masterCount} lignes ; H ${fmt(blk.H)} €.`, where: 'Onglet Pivots par compte' });
        const nfAmt = pv.notFound.reduce((s, m) => s + m.amt, 0);
        { const wk = pv.proposed.filter((p) => p.weak); if (wk.length) C(S, { num: 26, sev: 'WARNING', res: 'WARNING', account: a, name: 'Nouveaux châssis à confirmer', gap: Math.abs(wk.reduce((s, m) => s + m.amt, 0)), expl: `${wk.length} nouveaux châssis rangés avec une information faible (table de référence ancienne, nom approchant, concession seule) : à confirmer dans l'onglet Pivots, le choix est ensuite retenu pour ce client final.`, where: wk.slice(0, 12).map((p) => `${p.chassis} → ${p.group} (${p.endc || p.debtor || ''})`).join(', ') }); }
        if (pv.proposed.length) C(S, { num: 8, sev: 'WARNING', res: 'OK', account: a, name: 'Nouveaux châssis rangés d\'après le Master', gap: Math.abs(pv.proposed.reduce((s, m) => s + m.amt, 0)), expl: `${pv.proposed.length} châssis absents du GL rangés d\'après leur client final / concession déjà présents dans le GL (modifiable dans l\'onglet Pivots).`, where: pv.proposed.slice(0, 15).map((p) => `${p.chassis} → ${p.group}`).join(', ') });
        { const gl = S.glByAcc[a];
          if (gl && gl.glChecks) for (const k of gl.glChecks) C(S, { num: 22, sev: k.sev === 'KO' ? 'KO' : 'WARNING', res: k.sev === 'KO' ? 'KO' : 'WARNING', account: a, name: k.name, gap: k.gap || 0, expl: k.expl, where: k.where || '' });
          const tgt = Number('20' + S.period);

          const xf = gl && gl.xfer ? gl.xfer.filter((x) => x.ym == null || x.ym <= tgt) : [];
          if (xf.length) { const tot = r2(xf.reduce((t, x) => t + x.bal, 0)); C(S, { num: 20, sev: 'WARNING', res: 'WARNING', account: a, name: 'Transfert vers DUMMY commenté mais non saisi', gap: Math.abs(tot), expl: `${xf.length} châssis ont un commentaire de transfert vers DUMMY (mois passé ou en cours) mais un solde encore ouvert (${fmt(tot)} €) : saisir le transfert (sortie sur le châssis, entrée sur la ligne DUMMY).`, where: xf.slice(0, 12).map((x) => `ligne ${x.row} ${x.chassis} ${fmt(x.bal)} € (« ${x.txt} »)`).join(' ; ') }); }

          if (gl && gl.monthMove) {
            const past = [...gl.monthMove.entries()].filter(([m]) => m >= S.N * 100 + 1 && m < tgt).sort((x, y) => x[0] - y[0]);
            const trail = []; for (let i = past.length - 1; i >= 0 && past[i][1] < 0.5; i--) trail.unshift(past[i][0]);
            const before = past.slice(0, past.length - trail.length), activeR = before.length ? before.filter(([, v]) => v >= 0.5).length / before.length : 0;
            if (trail.length && before.length >= 3 && activeR >= 0.6) C(S, { num: 21, sev: 'WARNING', res: 'WARNING', account: a, name: 'Dernier mois sans aucun mouvement dans le GL', gap: 0, expl: `Colonne${trail.length > 1 ? 's' : ''} ${trail.join(', ')} entièrement vide${trail.length > 1 ? 's' : ''} alors que le compte a bougé ${Math.round(activeR * 100)} % des mois précédents : mois non saisi ? Comparez avec le RVX5A / l'Account Overview.`, where: '' });
          } }
        if (pv.famWarn && pv.famWarn.length) C(S, { num: 27, sev: 'WARNING', res: 'WARNING', account: a, name: 'ALPHA / GAMMA : concession ≠ ligne du GL', gap: Math.abs(r2(pv.famWarn.reduce((t, x) => t + x.amt, 0))), expl: `${pv.famWarn.length} châssis rangés « ALPHA » (ALPHA Group) dans le GL alors que leur concession est BETA : ligne à vérifier dans le GL (l'outil garde le GL tel qu'il est). Les concessions ALPHA TRUCKS rangées GAMMA sont normales (règle permanente).`, where: pv.famWarn.slice(0, 12).map((x) => `${x.chassis} ${fmt(x.amt)} € rangé ${x.group}, concession ${x.dealer}`).join(' ; ') });
        if (pv.bnsCheck) { const B = pv.bnsCheck, sm = (L) => Math.abs(r2(L.reduce((t, x) => t + x.amt, 0)));
          if (B.paid.length) C(S, { num: 23, sev: 'WARNING', res: 'WARNING', account: a, name: 'Suivi BNS OTHER : châssis payés encore provisionnés', gap: sm(B.paid), expl: `${B.paid.length} châssis ont le statut « Payé » / « En Paiement » dans le suivi BNS OTHER mais une provision encore ouverte dans le Master : transfert vers DUMMY (onglet « XFER CHASSIS TO DUMMY ») à faire ou à vérifier.`, where: B.paid.slice(0, 12).map((x) => `${x.chassis} ${fmt(x.amt)} € (${x.statut}, ${x.demande || 's.n.'})`).join(' ; ') });
          if (B.amount.length) C(S, { num: 23, sev: 'WARNING', res: 'WARNING', account: a, name: 'Suivi BNS OTHER : montant différent du Master', gap: Math.abs(r2(B.amount.reduce((t, x) => t + Math.abs(x.amt) - x.bns, 0))), expl: `${B.amount.length} châssis ont un montant BNS OTHER différent de la provision du Master (commentaire modifié ou provision à corriger).`, where: B.amount.slice(0, 12).map((x) => `${x.chassis} Master ${fmt(x.amt)} / suivi ${fmt(x.bns)} (${x.dealer})`).join(' ; ') });
          if (B.absent.length) C(S, { num: 23, sev: 'WARNING', res: 'WARNING', account: a, name: 'Suivi BNS OTHER : châssis provisionnés absents du suivi', gap: sm(B.absent), expl: `${B.absent.length} châssis livrés depuis juin 2025 ont une provision dans le Master mais aucune ligne dans le suivi BNS OTHER : provision sans dossier, ou BNS CUST à basculer (onglet SWITCH).`, where: B.absent.slice(0, 12).map((x) => `${x.chassis} ${fmt(x.amt)} € (${x.debtor || ''}${x.delivery ? ', ' + x.delivery : ''})`).join(' ; ') });
        }
        if (pv.debtorFix && pv.debtorFix.length) C(S, { num: 28, sev: 'WARNING', res: 'WARNING', account: a, name: 'Ligne corrigée d\'après le débiteur', gap: Math.abs(r2(pv.debtorFix.reduce((s, w) => s + w.amt, 0))), expl: `${pv.debtorFix.length} châssis rangés dans le GL sur une autre ligne que celle de leur débiteur (table Dealer → AR v4) : l'outil les met sur la ligne du débiteur dans le pivot et dans le GL du mois suivant. Bouton « garder » pour conserver la ligne du GL.`, where: pv.debtorFix.slice(0, 12).map((w) => `${w.chassis} ${fmt(w.amt)} € (${w.debtor}) : ${w.from} → ${w.to}`).join(' ; ') });
        if (pv.dealerWarn && pv.dealerWarn.length) C(S, { num: 24, sev: 'WARNING', res: 'WARNING', account: a, name: 'Ligne du GL ≠ ligne du dealer (table v4)', gap: Math.abs(pv.dealerWarn.reduce((s, w) => s + w.amt, 0)), expl: `${pv.dealerWarn.length} châssis du GL rangés sur une autre ligne que celle de leur dealer dans la table Dealer → AR : à corriger dans le GL ou à justifier.`, where: pv.dealerWarn.slice(0, 10).map((w) => `${w.chassis} ${fmt(w.amt)} € (${w.dealer}) rangé ${w.group}, table : ${w.ar}`).join(' ; ') });
        if (pv.tariffWarn && pv.tariffWarn.length) C(S, { num: 25, sev: 'WARNING', res: 'WARNING', account: a, name: 'Montant du châssis ≠ tarif de son groupement', gap: Math.abs(pv.tariffWarn.reduce((s, w) => s + w.amt, 0)), expl: `${pv.tariffWarn.length} châssis du GL ont un montant qui n'existe que dans un autre groupement : groupement à vérifier dans le GL.`, where: pv.tariffWarn.slice(0, 10).map((w) => `${w.chassis} ${fmt(w.amt)} € rangé ${w.group}, tarif ${w.tg}`).join(' ; ') });
        C(S, { num: 8, sev: 'WARNING', res: pv.notFound.length ? 'WARNING' : 'OK', account: a, name: 'Châssis à choisir', gap: Math.abs(nfAmt), expl: pv.notFound.length ? `${pv.notFound.length} châssis du Master à ranger : client final et concession inconnus du GL ou dans des groupes différents, groupe à choisir dans l'onglet Pivots.` : 'Tous les châssis sont trouvés.', where: pv.notFound.length ? `GL ${a}, onglet ${S.N} ; Master, châssis ${pv.notFound.slice(0, 8).map((m) => m.chassis).join(', ')}${pv.notFound.length > 8 ? '…' : ''}` : '' });
        if (pv.emptyGroup.length) C(S, { num: 8, sev: 'WARNING', res: 'WARNING', account: a, name: 'Groupe vide dans le GL', gap: Math.abs(pv.emptyGroup.reduce((s, m) => s + m.amt, 0)), expl: `${pv.emptyGroup.length} châssis trouvés dans le GL mais sans groupe renseigné.`, where: `GL ${a} : ${pv.emptyGroup.slice(0, 8).map((m) => m.chassis).join(', ')}` });
        C(S, { num: 9, sev: 'WARNING', res: pv.dups.length ? 'WARNING' : 'OK', account: a, name: 'Châssis en doublon dans le GL', gap: Math.abs(pv.dups.reduce((s, d) => s + d.amt, 0)), expl: pv.dups.length ? `${pv.dups.length} châssis en doublon : première occurrence retenue.` : 'Aucun doublon.', where: pv.dups.length ? `GL ${a} : ${pv.dups.slice(0, 8).map((d) => d.chassis).join(', ')}` : '' });

        const debCh = [];
        const byCh = new Map();
        for (const m of S.vierge.master) if (m.acc === a) byCh.set(m.chassis, (byCh.get(m.chassis) || 0) + m.amt);
        for (const [ch, v] of byCh) if (v > TOL && !/^DUMMY/.test(ch)) debCh.push([ch, v]);
        const debG = [...pv.groups.values()].filter((G) => G.amt > TOL);
        C(S, { num: 13, sev: 'WARNING', res: debCh.length || debG.length ? 'WARNING' : 'OK', account: a, name: 'Position débitrice', gap: debCh.reduce((s, x) => s + x[1], 0), expl: debCh.length || debG.length ? `${debCh.length} châssis et ${debG.length} groupe(s) en solde positif${debG.length ? ' (' + debG.map((g) => g.name).join(', ') + ')' : ''}.` : 'Aucun solde positif.', where: debCh.length ? 'Master : ' + debCh.slice(0, 8).map((x) => x[0]).join(', ') : '' });
      }
      if (blk) C(S, { num: 14, sev: 'WARNING', res: eq(blk.E, 0) ? 'OK' : 'WARNING', account: a, name: 'Montant Aged (E ≠ 0)', gap: Math.abs(blk.E), expl: eq(blk.E, 0) ? 'Pas de montant Aged.' : `${fmt(blk.E)} € sur des camions livrés avant ${S.N - 1} : à commenter.`, where: blk.synthetic ? 'Master (pas de bloc dans le fichier vierge)' : `Account Reconciliation, ligne ${blk.headerRow}` });
      const ar = S.ar[a];
      if (ar) C(S, { num: 15, sev: 'WARNING', res: ar.ok ? 'OK' : 'WARNING', account: a, name: 'Lignes = totaux donnés (E, F, G, H)', gap: Math.max(...['E', 'F', 'G', 'H'].map((k) => Math.abs(ar.gap[k]))), expl: ar.gapExpl, where: 'Onglet Account Reconciliation, ligne Écart' });
    }

    for (const g of S.gls) {
      if (g.ignored) C(S, { num: 17, sev: 'INFO', res: 'INFO', account: g.accFromName, name: 'GL ignoré', expl: `GL ignoré par la règle « ${g.accFromName} = - » (Paramètres).`, where: g.file });
      else if (g.accFromName && S.vierge.blocks.some((b) => b.acc === g.accFromName && b.synthetic)) C(S, { num: 17, sev: 'WARNING', res: 'WARNING', account: g.accFromName, name: 'Pas de bloc dans le fichier vierge', expl: `Aucun bloc ${g.accFromName} dans l'onglet Account Reconciliation du fichier vierge : pivot et tableau faits quand même, totaux E, F, G, H calculés depuis le Master (pas de total donné à comparer). Bloc à créer dans le fichier.`, where: g.file });
      if (!g.accFromName) C(S, { num: 6, sev: 'KO', res: 'WARNING', name: 'GL non identifié', expl: `Numéro de compte illisible dans le nom « ${g.file} » : fichier ignoré.`, where: g.file });
    }

    const expCh = new Map();
    for (const r of S.exp.rows) expCh.set(r.chassis, (expCh.get(r.chassis) || 0) + r.amt);
    const frin = new Map(); const vdAll = new Map(); const frinByAcc = {};
    for (const r of S.vd5a.rows) {
      vdAll.set(r.chassis, (vdAll.get(r.chassis) || 0) + r.amt);
      if (/^FRIN$/i.test(r.code)) { frin.set(r.chassis, (frin.get(r.chassis) || 0) + r.amt); (frinByAcc[r.acc] = frinByAcc[r.acc] || new Set()).add(r.chassis); }
    }
    const accs10 = Object.keys(frinByAcc).sort();
    if (!accs10.length) C(S, { num: 10, sev: 'WARNING', res: 'OK', name: 'Châssis FRIN absent de l\'EXP100', expl: 'Aucun mouvement FRIN dans le VD5A.', where: 'VD5A' });
    for (const a of accs10) {
      const miss = [...frinByAcc[a]].filter((ch) => !expCh.has(ch));
      C(S, { num: 10, sev: 'WARNING', res: miss.length ? 'WARNING' : 'OK', account: a, name: 'Châssis FRIN absent de l\'EXP100', expl: miss.length ? `${miss.length} châssis facturés (FRIN) absents de l'EXP100.` : `${frinByAcc[a].size} châssis FRIN tous présents dans l'EXP100.`, where: miss.length ? 'VD5A : ' + miss.slice(0, 8).join(', ') + (miss.length > 8 ? '…' : '') : '' });
    }
    const noMv = [], diff = [];
    for (const [ch, v] of expCh) {
      if (!vdAll.has(ch)) noMv.push(ch);
      else if (frin.has(ch) && !eq(Math.abs(frin.get(ch)), Math.abs(v))) diff.push([ch, Math.abs(frin.get(ch)) - Math.abs(v)]);
    }
    C(S, { num: 11, sev: 'WARNING', res: noMv.length || diff.length ? 'WARNING' : 'OK', name: 'EXP100 vs VD5A', gap: diff.reduce((s, d) => s + Math.abs(d[1]), 0), expl: noMv.length || diff.length ? `${noMv.length} châssis de l'EXP100 sans mouvement dans le VD5A ; ${diff.length} avec un montant différent (comparaison en valeur absolue, tous éléments de prix confondus).` : `${expCh.size} châssis de l'EXP100 retrouvés avec le même montant.`, where: [...noMv.slice(0, 5), ...diff.slice(0, 5).map((d) => d[0])].join(', ') });

    const mt = codeMatchers(S.codes);
    const unk = new Map();
    for (const r of S.vd5a.rows) if (r.code && !mt.some((re) => re.test(r.code))) { if (!unk.has(r.code)) unk.set(r.code, { n: 0, amt: 0, acc: new Set() }); const u = unk.get(r.code); u.n++; u.amt += r.amt; u.acc.add(r.acc); }
    if (!unk.size) C(S, { num: 12, sev: 'WARNING', res: 'OK', name: 'Code de mouvement connu', expl: 'Tous les codes du VD5A sont dans la liste de référence.', where: 'Paramètres' });
    for (const [code, u] of unk) C(S, { num: 12, sev: 'WARNING', res: 'WARNING', account: [...u.acc].join(', '), name: 'Code de mouvement inconnu', gap: Math.abs(u.amt), expl: `Code « ${code} » hors liste : ${u.n} ligne(s), ${fmt(u.amt)} €.`, where: 'VD5A ; liste dans Paramètres' });

    refreshControl18(S);
    sortControls(S);
  }

  function refreshControl18(S) {
    S.controls = S.controls.filter((c) => c.num !== 18);
    for (const a of Object.keys(S.pivots)) {
      const v = S.validation[a] || { status: 'todo' };
      C(S, { num: 18, sev: 'WARNING', res: v.status === 'ok' ? 'OK' : 'WARNING', account: a, name: 'Pivot validé', expl: v.status === 'ok' ? `Validé par ${v.by} le ${v.at}.` : v.status === 'review' ? `Marqué « À revoir » : ${v.comment}` : 'Pivot non validé.', where: 'Onglet Pivots par compte' });
    }
    sortControls(S);
  }
  function sortControls(S) {
    const o = { KO: 0, WARNING: 1, INFO: 2, OK: 3 };
    S.controls.sort((a, b) => o[a.res] - o[b.res] || String(a.account).localeCompare(String(b.account)) || a.num - b.num);
  }

  function buildStats(S) {
    const st = {};
    const uniq = (arr) => new Set(arr).size;
    const det = S.rvx.lines.filter((l) => l.kind === 'DETAIL');
    const sumPos = (a) => a.filter((x) => x > 0).reduce((s, x) => s + x, 0), sumNeg = (a) => a.filter((x) => x < 0).reduce((s, x) => s + x, 0);
    st.A = [
      { file: 'RVX5A ' + (S.rvx.entry || ''), period: S.rvx.period, lines: det.length, uniq: uniq(det.map((l) => l.cer)), uniqLabel: 'CER_NUM uniques', debit: det.reduce((s, l) => s + l.debet, 0), credit: det.reduce((s, l) => s + l.credit, 0), net: det.reduce((s, l) => s + l.variance, 0) },
      { file: 'VD5A', period: S.vd5a.period, lines: S.vd5a.rows.length, uniq: uniq(S.vd5a.rows.map((r) => r.chassis)), debit: sumPos(S.vd5a.rows.map((r) => r.amt)), credit: sumNeg(S.vd5a.rows.map((r) => r.amt)), net: S.vd5a.rows.reduce((s, r) => s + r.amt, 0) },
      { file: 'EXP100 Export View INVOICED', period: S.exp.period, lines: S.exp.rows.length, uniq: uniq(S.exp.rows.map((r) => r.chassis)), debit: sumPos(S.exp.rows.map((r) => r.amt)), credit: sumNeg(S.exp.rows.map((r) => r.amt)), net: S.exp.rows.reduce((s, r) => s + r.amt, 0) },
      { file: 'Fichier vierge – Master', period: S.vierge.period, lines: S.vierge.master.length, uniq: uniq(S.vierge.master.map((m) => m.chassis)), debit: sumPos(S.vierge.master.map((m) => m.amt)), credit: sumNeg(S.vierge.master.map((m) => m.amt)), net: S.vierge.master.reduce((s, m) => s + m.amt, 0) },
    ];
    st.GL = S.gls.map((g) => ({ file: g.file, acc: g.accFromName, tab: g.tab, count: g.count, uniq: g.map.size, groupCol: g.groupColName ? `${g.groupColName}` : '—', errors: g.errors.join(' ') }));
    st.B = S.accounts.map((a) => {
      const lk = S.pairs[a].linked; const row = S.vierge.ao && S.vierge.ao.rows ? S.vierge.ao.rows[a] : null;
      const blk = S.vierge.blocks.find((b) => b.acc === a);
      return { acc: a, linked: lk + (S.pairs[a].deduced ? ' (déduit)' : ''), label: (row && row.label) || (blk && blk.label) || '', mv: S.rvx.movByAcc[a] || 0, mvl: S.rvx.movByAcc[lk] || 0, m1: row ? row.bal[S.prev] : null, m: row ? row.bal[S.period] : null };
    });
    const accsC = [...new Set(S.vd5a.rows.map((r) => r.acc))].sort();
    st.C = accsC.map((a) => {
      const rows = S.vd5a.rows.filter((r) => r.acc === a);
      const real = rows.filter((r) => !/^DUMMY/.test(r.chassis));
      const byCh = new Map(); for (const m of S.vierge.master) if (m.acc === a) byCh.set(m.chassis, (byCh.get(m.chassis) || 0) + m.amt);
      return {
        acc: a, uniq: uniq(real.map((r) => r.chassis)),
        newCh: uniq(real.filter((r) => /^FRIN$/i.test(r.code)).map((r) => r.chassis)),
        pay: uniq(real.filter((r) => !/^FRIN$/i.test(r.code) && r.amt > 0).map((r) => r.chassis)),
        deb: [...byCh.entries()].filter(([ch, v]) => v > TOL && !/^DUMMY/.test(ch)).length,
        dummy: rows.filter((r) => /^DUMMY/.test(r.chassis)).length,
      };
    });
    const D = new Map();
    for (const r of S.vd5a.rows) {
      const k = r.acc + '|' + r.code; if (!D.has(k)) D.set(k, { acc: r.acc, code: r.code, n: 0, debit: 0, credit: 0, net: 0 });
      const d = D.get(k); d.n++; if (r.amt > 0) d.debit += r.amt; else d.credit += r.amt; d.net += r.amt;
    }
    st.D = [...D.values()].sort((a, b) => a.acc.localeCompare(b.acc) || Math.abs(b.net) - Math.abs(a.net));
    return st;
  }

  const COL = { navy: 'FF14305C', blue: 'FF2B5997', red: 'FFE2353B', white: 'FFFFFFFF', ko: 'FFE2353B', warn: 'FFF4A340', ok: 'FF5FAF5F', info: 'FFBDD7EE', light: 'FFE8EEF6', grey: 'FFD9D9D9' };
  const FMT_EUR = '# ##0,00'.replace(/ /g, ' ');
  const NF_WORK = '#,##0.00';
  const NF_K = '"€" #,##0,_);("€" #,##0,)';
  const NF_L = '"€" #,##0_);("€" #,##0)';
  const fill = (argb) => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });

  function headerRow(ws, r, values, startCol) {
    const row = ws.getRow(r);
    values.forEach((v, i) => { const c = row.getCell((startCol || 1) + i); c.value = v; c.font = { bold: true, color: { argb: COL.white } }; c.fill = fill(COL.navy); c.alignment = { vertical: 'middle', wrapText: true }; });
  }
  function title(ws, S) { const c = ws.getCell('A1'); c.value = periodLabel(S.period); c.font = { bold: true, size: 12, color: { argb: COL.navy } }; }

  async function exportWorkbook(S, who) {
    refreshControl18(S);
    const wb = new ExcelJS.Workbook();
    wb.creator = who || 'Préparation FR DI';
    wb.created = new Date();
    const fname = `Préparation FR DI ${periodFile(S.period)}.xlsx`;

    const w2 = wb.addWorksheet('Pivots par compte');
    title(w2, S);
    const nVal = Object.values(S.validation).filter((v) => v.status === 'ok').length;
    w2.getCell('A2').value = `${nVal} / ${Object.keys(S.pivots).length} pivots validés`; w2.getCell('A2').font = { italic: true };
    let r = 4;
    w2.getColumn(1).width = 36; w2.getColumn(2).width = 18; w2.getColumn(3).width = 22; w2.getColumn(4).width = 40;
    for (const a of S.accounts) {
      const blk = S.vierge.blocks.find((b) => b.acc === a);
      const t = w2.getCell(r, 1); t.value = `${a} – ${periodFile(S.period)}${blk && blk.label ? ' – ' + blk.label : ''}`; t.font = { bold: true, size: 12, color: { argb: COL.navy } }; r++;
      const pv = S.pivots[a];
      if (!pv) { w2.getCell(r, 1).value = 'Pas de pivot : GL absent ou illisible (voir Contrôles et alertes).'; w2.getCell(r, 1).font = { color: { argb: COL.red } }; r += 2; continue; }
      headerRow(w2, r++, ['Étiquettes de lignes', 'Somme de Amount', 'Somme de CountryCode']);
      for (const G of pivotGroupsSorted(pv)) {
        const gr = w2.getRow(r++); gr.values = [G.name, r2(G.amt), G.cnt]; gr.font = { bold: true }; gr.getCell(2).numFmt = NF_WORK;
        for (const [y, v] of [...G.years.entries()].sort((x, z) => String(x[0]).localeCompare(String(z[0])))) {
          const yr = w2.getRow(r++); yr.values = [String(y), r2(v.amt), v.cnt]; yr.getCell(1).alignment = { indent: 2 }; yr.getCell(2).numFmt = NF_WORK;
        }
      }
      const tr = w2.getRow(r++); tr.values = ['Total général', r2(pv.total), pv.count]; tr.font = { bold: true }; tr.getCell(2).numFmt = NF_WORK; [1, 2, 3].forEach((c) => (tr.getCell(c).border = { top: { style: 'thin' } }));
      const c7 = w2.getRow(r++); c7.getCell(1).value = `Contrôle 7 : pivot ${fmt(pv.total)} € = Master ${fmt(pv.masterTotal)} € = H ${fmt(blk.H)} € → ${pv.c7 ? 'OK' : 'KO'} ; à choisir : ${pv.notFound.length} ; doublons : ${pv.dups.length}`; c7.getCell(1).font = { color: { argb: pv.c7 ? 'FF2E7D32' : COL.red } };
      if (pv.manual && pv.manual.length) { w2.getCell(r++, 1).value = 'Nouveaux châssis absents du GL – groupe saisi dans l\'outil :'; for (const p of pv.manual) { const x = w2.getRow(r++); x.values = ['  ' + p.chassis, p.amt, p.year, p.debtor, p.endc, '→ ' + p.group, 'saisi']; x.getCell(2).numFmt = NF_WORK; } }
      if (pv.proposed.length) { w2.getCell(r++, 1).value = 'Nouveaux châssis rangés d\'après le Master (client final / concession) :'; for (const p of pv.proposed) { const x = w2.getRow(r++); x.values = ['  ' + p.chassis, p.amt, p.year, p.debtor, p.endc, '→ ' + p.group, p.from]; x.getCell(2).numFmt = NF_WORK; } }
      if (pv.notFound.length) { w2.getCell(r++, 1).value = 'Châssis à choisir (groupe introuvable) :'; for (const m of pv.notFound) { const x = w2.getRow(r++); x.values = ['  ' + m.chassis, m.amt, m.year, m.debtor]; x.getCell(2).numFmt = NF_WORK; } }
      if (pv.dups.length) { w2.getCell(r++, 1).value = 'Châssis en doublon dans le GL (1re occurrence retenue) :'; for (const d of pv.dups) { const x = w2.getRow(r++); x.values = ['  ' + d.chassis, r2(d.amt), d.n + ' occurrences', d.group]; x.getCell(2).numFmt = NF_WORK; } }
      const v = S.validation[a] || { status: 'todo' };
      const sc = w2.getCell(r++, 1);
      sc.value = v.status === 'ok' ? `Statut : Validé par ${v.by} le ${v.at}` : v.status === 'review' ? `À revoir : ${v.comment} (${v.by}, ${v.at})` : 'Statut : À valider';
      sc.font = { bold: true, color: { argb: v.status === 'ok' ? 'FF2E7D32' : v.status === 'review' ? COL.red : 'FF7F7F7F' } };
      r += 2;
    }

    const w1 = wb.addWorksheet('IMPORTS');
    title(w1, S);
    w1.getCell('C2').value = `IMPORTS ${periodFile(S.period)}`; w1.getCell('C2').font = { bold: true, size: 12 };
    headerRow(w1, 3, ['CNT_COD', 'MRT_COD', 'INV_TYP', 'ACC_NUM', 'CER_NUM', 'DESCRIPTION', 'DEBET', 'CREDIT', 'VARIANCE', 'Type de ligne']);
    r = 4;
    for (const L of S.rvx.lines) {
      const row = w1.getRow(r++);
      row.values = [L.cnt, L.mrt, L.typ, L.acc, L.cer, L.desc, L.debet, L.credit, L.variance, L.kind === 'DETAIL' ? 'DETAIL' : L.kind];
      [1, 2, 3, 4, 5].forEach((c) => (row.getCell(c).numFmt = '@'));
      [7, 8, 9].forEach((c) => (row.getCell(c).numFmt = NF_WORK));
      if (L.kind !== 'DETAIL') row.font = { bold: true };
    }
    w1.columns.forEach((c, i) => (c.width = [9, 9, 9, 10, 12, 34, 14, 14, 14, 20][i] || 10));
    w1.autoFilter = { from: 'A3', to: 'J3' };
    w1.views = [{ state: 'frozen', ySplit: 3 }];
    w1.pageSetup = { orientation: 'landscape', scale: 80, fitToPage: false, paperSize: 9 };
    w1.headerFooter = { oddFooter: '&C&F' };

    const w3 = wb.addWorksheet('Contrôles et alertes');
    title(w3, S);
    const cnt = (x) => S.controls.filter((c) => c.res === x).length;
    w3.getCell('A2').value = `KO : ${cnt('KO')}   ·   WARNING : ${cnt('WARNING')}   ·   INFO : ${cnt('INFO')}   ·   OK : ${cnt('OK')}`; w3.getCell('A2').font = { bold: true };
    headerRow(w3, 4, ['#', 'Gravité si échec', 'Compte', 'Contrôle', 'Résultat', 'Écart (€)', 'Explication', 'Où regarder']);
    r = 5;
    for (const c of S.controls) {
      const row = w3.getRow(r++);
      row.values = [c.num, c.sev, c.account, c.name, c.res, r2(c.res === 'OK' ? 0 : c.gap || 0), c.expl, c.where];
      row.getCell(6).numFmt = NF_WORK;
      const col = { KO: COL.ko, WARNING: COL.warn, OK: COL.ok, INFO: COL.info }[c.res];
      row.getCell(5).fill = fill(col); row.getCell(5).font = { bold: true, color: { argb: c.res === 'INFO' ? 'FF000000' : COL.white } };
      row.alignment = { vertical: 'top', wrapText: true };
    }
    [5, 14, 10, 34, 11, 14, 70, 45].forEach((w, i) => (w3.getColumn(i + 1).width = w));
    w3.autoFilter = { from: 'A4', to: 'H4' };
    w3.views = [{ state: 'frozen', ySplit: 4 }];

    const w4 = wb.addWorksheet('Statistiques fichiers');
    title(w4, S);
    r = 3;
    const sec = (t) => { const c = w4.getCell(r++, 1); c.value = t; c.font = { bold: true, size: 12, color: { argb: COL.navy } }; };
    sec('Tableau A – Volumes par fichier');
    headerRow(w4, r++, ['Fichier', 'Période lue', 'Lignes de détail', 'Châssis uniques', 'Total débit', 'Total crédit', 'Total net']);
    for (const x of S.stats.A) { const row = w4.getRow(r++); row.values = [x.file, x.period || 'non lue', x.lines, x.uniq + (x.uniqLabel ? ' (' + x.uniqLabel + ')' : ''), r2(x.debit), r2(x.credit), r2(x.net)]; [5, 6, 7].forEach((c) => (row.getCell(c).numFmt = NF_WORK)); }
    headerRow(w4, r++, ['GL', 'Compte', `Onglet ${S.N}`, 'Lignes', 'Châssis uniques', 'Colonne de groupe', 'Problème']);
    for (const g of S.stats.GL) { const row = w4.getRow(r++); row.values = [g.file, g.acc, g.tab || '—', g.count, g.uniq, g.groupCol, g.errors]; }
    r++;
    sec('Tableau B – Comptes liés');
    headerRow(w4, r++, ['Compte principal', 'Compte lié', 'Libellé', 'Mouv. 283xx (€)', 'Mouv. compte lié (€)', 'Mouv. total (€)', `Solde M-1 (${S.prev})`, `Solde M (${S.period})`]);
    for (const x of S.stats.B) { const row = w4.getRow(r++); row.values = [x.acc, x.linked, x.label, r2(x.mv), r2(x.mvl), r2(x.mv + x.mvl), x.m1 == null ? 'n.d.' : r2(x.m1), x.m == null ? 'n.d.' : r2(x.m)]; [4, 5, 6, 7, 8].forEach((c) => (row.getCell(c).numFmt = NF_WORK)); }
    r++;
    sec('Tableau C – Châssis par compte');
    headerRow(w4, r++, ['Compte', 'Châssis uniques avec mouvement', 'dont nouveaux (FRIN)', 'dont paiement ou reprise', 'Châssis en position débitrice', 'Lignes DUMMY (à part)']);
    for (const x of S.stats.C) w4.getRow(r++).values = [x.acc, x.uniq, x.newCh, x.pay, x.deb, x.dummy];
    r++;
    sec('Tableau D – Mouvements par code');
    headerRow(w4, r++, ['Compte', 'Code mouvement', 'Lignes', 'Débit', 'Crédit', 'Net']);
    for (const x of S.stats.D) { const row = w4.getRow(r++); row.values = [x.acc, x.code || '(vide)', x.n, r2(x.debit), r2(x.credit), r2(x.net)]; [4, 5, 6].forEach((c) => (row.getCell(c).numFmt = NF_WORK)); }
    [34, 26, 26, 22, 20, 20, 18, 18].forEach((w, i) => (w4.getColumn(i + 1).width = w));

    const w5 = wb.addWorksheet('Account Reconciliation');
    title(w5, S);
    w5.getCell('A2').value = 'all amounts x 1,000, except amounts per chassis — coller C, E, F, G, J, K, L (H, M, O sont des formules dans le fichier vierge ; Explication jamais collée)'; w5.getCell('A2').font = { italic: true, size: 9 };
    const N = S.N;
    const hdr5 = { 16: 'Commentaire (Comment if Aged and/or if Delta)', 1: 'Compte', 3: 'C – Client / groupement', 5: `E – <${N - 1}`, 6: `F – ${N - 1}`, 7: `G – ${N}`, 8: 'H – Total', 10: 'J – Engagement', 11: 'K – # châssis', 12: 'L – Par châssis', 13: 'M – Montant', 15: 'O – Delta', 17: 'Explication (ne pas coller)' };
    const hr = w5.getRow(4);
    for (let c = 1; c <= 17; c++) { const cell = hr.getCell(c); cell.value = hdr5[c] || ''; cell.font = { bold: true, color: { argb: COL.white } }; cell.fill = fill(COL.navy); cell.alignment = { wrapText: true, vertical: 'middle' }; }
    hr.height = 30;
    w5.views = [{ state: 'frozen', ySplit: 4 }];
    r = 6;
    for (const b of S.vierge.blocks) {
      if (!b.treat) continue;
      const tr5 = w5.getRow(r); const top = r;
      [[1, b.acc], [3, b.label], [5, b.E], [6, b.F], [7, b.G], [8, b.H]].forEach(([c, v]) => (tr5.getCell(c).value = v));
      for (let c = 1; c <= 17; c++) { tr5.getCell(c).fill = fill(COL.light); tr5.getCell(c).font = { bold: true, color: { argb: COL.navy } }; }
      [5, 6, 7, 8].forEach((c) => (tr5.getCell(c).numFmt = NF_K));
      tr5.getCell(17).value = b.synthetic ? 'Pas de bloc dans le fichier vierge : totaux calculés depuis le Master (à créer dans le fichier).' : `Totaux donnés (fichier vierge, ligne ${b.headerRow}) : E ${fmt(b.E)} · F ${fmt(b.F)} · G ${fmt(b.G)} · H ${fmt(b.H)}${b.tbsRow ? ` — 15 lignes ${b.firstLine}-${b.lastLine}, « To be specified » ligne ${b.tbsRow}` : ''}`;
      tr5.getCell(17).font = { italic: true, size: 9, color: { argb: COL.navy } };
      r++;
      const ar = S.ar[b.acc];
      const v = S.validation[b.acc] || { status: 'todo' };
      if (!ar) { const x = w5.getRow(r++); x.getCell(3).value = 'GL absent ou illisible : tableau non rempli'; x.getCell(3).font = { bold: true, color: { argb: COL.red } }; r++; continue; }
      if (v.status !== 'ok') { const x = w5.getRow(r++); x.getCell(3).value = 'Pivot non validé'; x.getCell(3).font = { bold: true, color: { argb: COL.red } }; x.getCell(17).value = v.status === 'review' ? `À revoir : ${v.comment}` : 'Validez le pivot dans l\'onglet Pivots par compte puis exportez à nouveau.'; r++; continue; }
      const first = r;
      for (const L of ar.lines) {
        const x = w5.getRow(r);
        x.getCell(3).value = L.C;
        if (!L.sub) { x.getCell(5).value = L.E; x.getCell(6).value = L.F; x.getCell(7).value = L.G; x.getCell(8).value = { formula: `SUM(E${r}:G${r})`, result: L.H }; }
        if (L.J) { x.getCell(10).value = L.J; x.getCell(10).alignment = { wrapText: true, vertical: 'top' }; }
        if (L.comment && !L.sub) { x.getCell(16).value = L.comment; x.getCell(16).alignment = { wrapText: true, vertical: 'top' }; }
        if (L.toComment) { x.getCell(15).fill = fill('FFFDE9D9'); }
        x.getCell(11).value = L.K;
        if (L.L != null) { x.getCell(12).value = L.isDummy ? L.L : r2(L.L); x.getCell(13).value = L.isDummy ? { formula: `K${r}*L${r}`, result: L.M } : L.M; }
        if (L.suspect && !L.sub) { x.getCell(15).value = 'calcul suspect'; x.getCell(15).font = { bold: true, color: { argb: COL.red } }; }
        if (L.O != null) { x.getCell(15).value = { formula: `H${r}-M${r}`, result: L.O }; x.getCell(15).font = { color: { argb: L.toComment ? COL.red : 'FF2E7D32' } }; }
        [5, 6, 7, 8, 10, 13, 15].forEach((c) => (x.getCell(c).numFmt = NF_K));
        x.getCell(12).numFmt = NF_L;
        x.getCell(17).value = L.expl; x.getCell(17).alignment = { wrapText: true, vertical: 'top' };
        r++;
      }
      const last = r - 1;
      const g = w5.getRow(r);
      g.getCell(3).value = 'Écart';
      ['E', 'F', 'G', 'H'].forEach((k, i) => { const c = g.getCell(5 + i); c.value = { formula: `${k}${top}-SUM(${k}${first}:${k}${last})`, result: ar.gap[k] }; c.numFmt = NF_K; c.font = { bold: true, color: { argb: eq(ar.gap[k], 0) ? 'FF2E7D32' : COL.red } }; });
      { const c = g.getCell(15); c.value = { formula: `SUM(O${first}:O${last})`, result: ar.gap.O || 0 }; c.numFmt = NF_K; c.font = { bold: true, color: { argb: eq(ar.gap.O || 0, 0) ? 'FF2E7D32' : COL.red } }; }
      { const c = g.getCell(13); c.value = { formula: `SUM(M${first}:M${last})`, result: r2(ar.lines.reduce((t, l) => t + (l.M || 0), 0)) }; c.numFmt = NF_K; c.font = { bold: true }; }
      { const c = g.getCell(11); c.value = { formula: `SUM(K${first}:K${last})`, result: ar.lines.reduce((t, l) => t + (typeof l.K === 'number' ? l.K : 0), 0) }; c.font = { bold: true }; }
      g.getCell(17).value = ar.gapExpl + (ar.deltaRows ? ` ${ar.deltaRows} ligne(s) « À commenter » (O > 1 k€).` : '');
      g.getCell(17).font = { bold: true, color: { argb: ar.ok ? 'FF2E7D32' : COL.red } };
      g.getCell(3).font = { bold: true };
      for (let c = 3; c <= 15; c++) g.getCell(c).border = { top: { style: 'thin' } };
      r += 2;
    }
    [9, 2, 30, 2, 12, 12, 12, 12, 2, 34, 10, 13, 12, 2, 10, 14, 90].forEach((w, i) => (w5.getColumn(i + 1).width = w));

    const w6 = wb.addWorksheet('Rapport brut');
    title(w6, S);
    r = 3;
    for (const l of S.rvx.raw) { const c = w6.getCell(r++, 1); c.value = l; c.font = { name: 'Consolas', size: 9 }; }
    w6.getColumn(1).width = 140;

    for (const w of wb.worksheets) w.properties.tabColor = { argb: w.name === 'Pivots par compte' ? COL.red : COL.navy };
    const buf = await wb.xlsx.writeBuffer();
    return { buf, fname };
  }

  function summary(S) {
    const ko = S.controls.filter((c) => c.res === 'KO').length, wa = S.controls.filter((c) => c.res === 'WARNING').length;
    const gaps = Object.values(S.ar).filter((a) => !a.ok).map((a) => a.acc);
    return [
      `Période traitée : ${S.period} (${MOIS[+S.period.slice(2) - 1]} ${S.N}), ${S.accounts.length} comptes à traiter.`,
      `Alertes : ${ko} KO, ${wa} WARNING.`,
      gaps.length ? `Comptes avec un écart : ${gaps.join(', ')}.` : 'Aucun compte avec un écart (toutes les lignes retombent sur les totaux donnés).',
    ];
  }

  root.FRDI = { computeAR, _patchXlsx: patchXlsx, _shiftForInsert: shiftForInsert, _pdfDealerAR: pdfDealerAR, _PDF_IDX: PDF_IDX, _compact: compact, _fixForExcelJS: fixForExcelJS, _updateGL: updateGL, _provisionalVierge: provisionalVierge, _applyCommitments: applyCommitments, _readGL: readGL, _buildPivot: buildPivot, _nameKey: nameKey, _keyClient: keyClient, _buildAR: buildAR, regroup, _loadLite: loadXlsxLite, _applyC: applyCommitments, _readPrevJ: readPrevJ, exportGLChanges, updateGL, _shift: shiftForInsert, _copyF: copyRowFormula, _parseJ: parseJ, _findPrevJ: findPrevJ, DEFAULT_GL_RULES, run, exportWorkbook, refreshControl18, summary, parseP0010, periodLabel, periodFile, pivotGroupsSorted, fmt, fmt0, DEFAULT_CODES, NOT_FOUND, eq, r2, MOIS };
})(typeof window !== 'undefined' ? window : globalThis);
