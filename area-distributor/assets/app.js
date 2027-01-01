/* Target Setting Tool – UI. Developed by Ta Thi Thu Minh
 * Luồng: Target Region − (CP + Ecom) → chia Area (Split + Adjust = Target GT) → chia NPP (Split + Adjust = Final) → + CP + Ecom = Target NPP tổng
 */
(function () {
  'use strict';
  const E = window.Engine, $ = (s) => document.querySelector(s), $$ = (s) => [...document.querySelectorAll(s)];
  const K = E.K;
  const XLSX_URL = 'https://cdn.jsdelivr.net/npm/xlsx-js-style@1.2.0/dist/xlsx.bundle.js';
  const S = { mont: {}, raw: {}, unit: 'case', src: 'tab', ctx: null, areaRows: [], nppRows: [], coRows: [], co: {}, areaAdj: {}, nppAdj: {}, outAdj: {}, outRows: [], outRes: null, outLimit: 300, user: null, token: null, viewer: false, snap: null, vMonth: null, dirty: new Set(), meta: {} };

  /* ---------- formatting ---------- */
  const fm = (m) => (m ? String(m % 100).padStart(2, '0') + '/' + Math.floor(m / 100) : '–');
  const nf0 = new Intl.NumberFormat('vi-VN', { maximumFractionDigits: 0 });
  const nf1 = new Intl.NumberFormat('vi-VN', { minimumFractionDigits: 1, maximumFractionDigits: 1 });
  const fn = (v) => (v == null || isNaN(v) ? '–' : S.unit === 'hl' ? nf1.format(v) : nf0.format(Math.round(v)));
  const fs = (v) => (!v ? '–' : (v > 0 ? '+' : '') + fn(v));
  const fp = (g) => (g == null || !isFinite(g) ? '–' : (g >= 0 ? '+' : '') + nf1.format(g * 100) + '%');
  const gcell = (g) => `<td class="g ${g == null || !isFinite(g) ? 'na' : g < 0 ? 'neg' : 'pos'}">${fp(g)}</td>`;
  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const u = (v, sku) => (v == null ? null : S.unit === 'hl' ? v * E.hlOf(S.ctx, sku) : v);
  const unitName = () => (S.unit === 'hl' ? 'HL' : 'case');
  const toast = (t) => { const el = $('#toast'); el.textContent = t; el.hidden = false; clearTimeout(toast._t); toast._t = setTimeout(() => (el.hidden = true), 2600); };
  const coll = new Intl.Collator('vi', { numeric: true });

  /* ---------- file reading (worker with fallback) ---------- */
  function readAoaMain(buf) {
    const wb = XLSX.read(buf, { type: 'array' });
    return wb.SheetNames.map((n) => ({ name: n, aoa: XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: null }) }));
  }
  function readAoa(file) {
    return file.arrayBuffer().then((buf) => new Promise((resolve, reject) => {
      let w;
      try {
        const code = `importScripts(${JSON.stringify(XLSX_URL)});onmessage=function(e){try{var wb=XLSX.read(e.data,{type:'array'});postMessage({ok:1,aoa:wb.SheetNames.map(function(n){return {name:n,aoa:XLSX.utils.sheet_to_json(wb.Sheets[n],{header:1,raw:true,defval:null})}})})}catch(err){postMessage({ok:0,msg:String(err)})}}`;
        w = new Worker(URL.createObjectURL(new Blob([code], { type: 'text/javascript' })));
      } catch (e) { w = null; }
      const copy = buf.slice(0);
      if (!w) { setTimeout(() => { try { resolve(readAoaMain(copy)); } catch (e) { reject(e); } }, 30); return; }
      w.onmessage = (e) => { w.terminate(); e.data.ok ? resolve(e.data.aoa) : reject(new Error(e.data.msg)); };
      w.onerror = (ev) => { ev.preventDefault(); w.terminate(); try { resolve(readAoaMain(copy)); } catch (e) { reject(e); } };
      w.postMessage(buf, [buf]);
    }));
  }

  /* ---------- load handlers ---------- */
  const status = (id, cls, txt) => { const s = $('#' + id); s.textContent = txt; const d = s.closest('.drop'); if (d) d.className = 'drop' + (d.dataset.slim ? ' slim' : '') + (cls ? ' ' + cls : ''); };
  // thử từng sheet trong file, lấy sheet đầu tiên đọc được
  const PARSERS = { mont: (a) => E.parseMONT(a), so: (a) => E.compactSO(a), m1: (a) => E.parseM1(a), region: (a) => E.parseAreaTarget(a, $('#optRegionKind').value), area: (a) => E.parseAreaTarget(a, $('#optAreaKind').value), co: (a) => E.parseCO(a), tip: (a) => E.parseTIP(a), mdm: (a) => E.parseMDM(a) };
  function pickSheet(key, input) {
    const sheets = Array.isArray(input) && input.length && input[0] && input[0].aoa ? input : [{ name: '', aoa: input || [] }];
    let firstErr = null;
    for (const sh of sheets) { try { PARSERS[key](sh.aoa); return sh.aoa; } catch (e) { if (!firstErr) firstErr = e; } }
    const head = ((sheets[0].aoa || []).find((r) => r && r.some((x) => x != null && x !== '')) || []).filter((x) => x != null && x !== '').slice(0, 8).join(' | ');
    throw new Error((firstErr ? firstErr.message : 'File trống.') + (head ? ` Dòng đầu file: ${head}` : ' File không có dữ liệu.'));
  }
  // Admin đang xem bản phát hành mà nạp file: chuyển sang làm việc trên máy này, giữ source đã lưu + Adjust/CP của máy chủ
  async function serverToLocal() {
    const m = S.vMonth || S.month; const srvAdj = { a: S.areaAdj, n: S.nppAdj, o: S.outAdj }; const snapCo = (S.snap && S.snap.co) || [];
    const rec = m ? await dbGet(m).catch(() => null) : null;
    leaveServerView(); renderAcct();
    if (rec) {
      await setMonth(m, true);
      try { const j = await api('get', { month: m }); applyServerAdjust(j.adjust); } catch (e) { /* chưa phát hành */ }
      toast('Đã chuyển sang dữ liệu lưu trên máy này và lấy Adjust mới nhất từ máy chủ');
    } else {
      if (m) setMonth(m, false);
      S.areaAdj = srvAdj.a || {}; S.nppAdj = srvAdj.n || {}; S.outAdj = srvAdj.o || {};
      snapCo.forEach((c) => { if (c.cp || c.ecom) S.co[K(c.npp, c.sku)] = { cp: c.cp || 0, ecom: c.ecom || 0 }; });
      toast('Máy này chưa có file gốc: nạp thêm Target Region, Target M-1 và Sale Out. Adjust và CP của máy chủ được giữ nguyên.');
    }
  }
  function loadAoa(key, input, fname) {
    const sid = { region: 'sRegion', m1: 'sM1', so: 'sSO', area: 'sArea', co: 'sCO', mont: 'sMont', tip: 'sTip', mdm: 'sMdm' }[key];
    if (S.adminServer) { let aoa; try { aoa = pickSheet(key, input); } catch (e) { status(sid, 'err', e.message); return; } serverToLocal().then(() => loadAoa(key, aoa, fname)); return; }
    try {
      const aoa = pickSheet(key, input);
      if (key === 'mont') { S.raw.mont = E.parseMONT(aoa); S.raw.montName = fname; }
      if (key === 'mdm') { S.raw.mdm = E.parseMDM(aoa); S.raw.mdmName = fname; labelMdm(); S.outStale = true; renderOutlet(); scheduleSave(); return; }
      if (key === 'tip') { S.raw.tip = E.parseTIP(aoa); S.raw.tipName = fname; labelTip(); recompute(); scheduleSave(); return; }
      if (key === 'so') { S.raw.so = E.compactSO(aoa); S.raw.soName = fname; labelSO(); }
      if (key === 'm1') { S.raw.m1 = E.parseM1(aoa); S.raw.m1Name = fname; labelM1(); if (!S.month) setMonth(E.nextMonth(S.raw.m1.month), false); }
      if (key === 'region') { S.raw.regionAoa = aoa; S.raw.regionName = fname; S.areaAdj = {}; }
      if (key === 'area') { S.raw.areaAoa = aoa; S.raw.areaName = fname; S.src = 'file'; $('#srcToggle').checked = true; toast('Thẻ Target Distributor chuyển sang dùng file Target Area'); }
      if (key === 'co') {
        const c = E.parseCO(aoa); S.co = {}; Object.keys(c).forEach((k) => { if (c[k].cp || c[k].ecom) S.co[k] = { cp: Math.round(c[k].cp), ecom: Math.round(c[k].ecom) }; });
        S.raw.coName = fname; $('#sCO').textContent = `${fname} · ${Object.keys(S.co).length} dòng NPP × SKU`;
      }
      S.nppAdj = {};
      recompute(); scheduleSave(); pullAdjust();
    } catch (e) { if (key === 'co') $('#sCO').textContent = e.message; else status(sid, 'err', e.message); }
  }
  function bindFile(inputId, key, sid) {
    $(inputId).addEventListener('change', (ev) => {
      const f = ev.target.files[0]; if (!f) return;
      if (key === 'co') $('#sCO').textContent = `Đang đọc ${f.name}…`; else status(sid, 'busy', `Đang đọc ${f.name}…`);
      readAoa(f).then((aoa) => loadAoa(key, aoa, f.name)).catch((e) => (key === 'co' ? ($('#sCO').textContent = 'Không đọc được file: ' + e.message) : status(sid, 'err', 'Không đọc được file: ' + e.message)));
      ev.target.value = '';
    });
  }
  const labelSO = () => { const so = S.raw.so; if (so) status('sSO', 'ok', `${S.raw.soName || 'Sale Out'} · ${fm(so.months[0])}–${fm(so.months[so.months.length - 1])} · ${Object.keys(so.names).length} NPP`); else status('sSO', '', 'Chưa chọn file'); };
  const labelM1 = () => { const m = S.raw.m1; if (m) status('sM1', 'ok', `${S.raw.m1Name || 'Target M-1'} · Target ${fm(m.month)} · ${new Set(m.rows.map((r) => r.npp)).size} NPP`); else status('sM1', '', 'Chưa chọn file'); };
  const labelTip = () => { const t = S.raw.tip; if (!t) { status('sTip', '', 'Chưa chọn file'); return; } const m = S.month; const cur = m && t.byMonth[m] ? t.byMonth[m] : null; const n = cur ? Object.keys(cur).length : 0; const v = cur ? Object.values(cur).reduce((a, b) => a + b, 0) : 0;
    status('sTip', cur ? 'ok' : 'err', `${S.raw.tipName || 'TIP'} · ${t.n} outlet · tháng ${t.months.map(fm).join(', ')}${cur ? ` · ${fm(m)}: ${nf0.format(n)} outlet, ${nf0.format(v)} case` : m ? ` · Không có cột tháng ${fm(m)}` : ''}`); };
  const labelMdm = () => { const m = S.raw.mdm; if (!m) { status('sMdm', '', 'Chưa chọn file'); return; } status('sMdm', 'ok', `${S.raw.mdmName || 'MDM'} · ${nf0.format(m.n)} outlet · ${nf0.format(Object.keys(m.vos).length)} outlet con SubD (VOS)${m.areas.length ? ' · ' + m.areas.join(', ') : ''}`); };
  function opts() {
    const map = {};
    $('#optMap').value.split(/[,;\n]/).forEach((p) => { const m = p.split('>').map((x) => x.trim()); if (m[0] && m[1]) map[m[0]] = m[1]; });
    return { segment: $('#optSegment').value, ecomKeywords: $('#optKeep').value.split(','), mapping: map, M: S.month || null, montOutlets: S.raw.mont ? new Set(S.raw.mont.outlets) : null, excludeMontBase: $('#optMontBase').checked };
  }

  /* ---------- Company/Office helpers ---------- */
  const nppArea = (n) => { const c = S.ctx; if (!c) return ''; for (const a of Object.keys(c.active)) if (c.active[a].includes(n)) return a; return ''; };
  const coOf = (npp, sku) => { const c = S.co[K(npp, sku)] || {}; return { cp: c.cp || 0, ecom: c.ecom || 0, mont: S.mont[K(npp, sku)] || 0 }; };
  const coTot = (k) => { const c = S.co[k] || {}; return (c.cp || 0) + (c.ecom || 0) + (S.mont[k] || 0); };
  const coAllKeys = () => [...new Set(Object.keys(S.co).concat(Object.keys(S.mont)))];
  function coBySku() { const o = {}; coAllKeys().forEach((k) => { const s = k.split('\t')[1]; o[s] = (o[s] || 0) + coTot(k); }); return o; }
  function coByAreaSku() { const o = {}; coAllKeys().forEach((k) => { const [n, s] = k.split('\t'); const a = nppArea(n); if (!a) return; const kk = K(a, s); o[kk] = (o[kk] || 0) + coTot(k); }); return o; }
  function coKeys() { return coAllKeys().filter((k) => coTot(k)).map((k) => { const [n, s] = k.split('\t'); return K(nppArea(n), n, s); }).filter((k) => !k.startsWith('\t')); }
  function regionSkus() {
    if (S.viewer) return Object.assign({}, (S.snap && S.snap.region) || {});
    const R = S.raw.region; const o = {}; if (!R) return o;
    if (R.format === 'area') Object.keys(R.byArea).forEach((k) => { const s = k.split('\t')[1]; o[s] = (o[s] || 0) + R.byArea[k]; }); else Object.assign(o, R.region);
    return o;
  }

  /* ---------- compute ---------- */
  function recompute() {
    if (S.viewer) { viewerCompute(); return; }
    const { m1, so } = S.raw;
    if (S.raw.regionAoa) {
      try { S.raw.region = E.parseAreaTarget(S.raw.regionAoa, $('#optRegionKind').value); status('sRegion', 'ok', `${S.raw.regionName} · ${S.raw.region.kindUsed} · ${S.raw.region.areas.length || 'Region'} Area · ${S.raw.region.skus.length} SKU`); }
      catch (e) { S.raw.region = null; status('sRegion', 'err', e.message); }
    }
    if (S.raw.areaAoa) {
      try { S.raw.areaExt = E.parseAreaTarget(S.raw.areaAoa, $('#optAreaKind').value); status('sArea', 'ok', `${S.raw.areaName} · ${S.raw.areaExt.kindUsed}`); }
      catch (e) { S.raw.areaExt = null; status('sArea', 'err', e.message); }
    }
    if (!S.raw.regionAoa) status('sRegion', '', 'Chưa chọn file');
    if (!S.raw.areaAoa) status('sArea', '', 'Chưa chọn file');
    if (!S.raw.coName) $('#sCO').textContent = '';
    S.ctx = m1 && so ? E.attachSellers(E.buildContext(m1, so, opts())) : null;
    const c = S.ctx; monthNote(); buildMont(); S._outBase = null; labelTip();
    $('#period').innerHTML = c ? `Tháng chia <b>${fm(c.M)}</b> · M-1 ${fm(c.M1)} · L3M ${fm(c.L3M[0])}–${fm(c.L3M[c.L3M.length - 1])} · LY ${fm(c.LY)}${c.hasLY ? '' : ' (chưa có SO)'}` : 'Chưa có dữ liệu';
    buildCoRows();
    computeArea();
    computeNpp();
    renderAll();
  }
  // MONT: hl theo NPP × SKU -> Case (chia HL/Case), áp dụng gộp NPP và đổi mã SKU
  function buildMont() {
    S.mont = {}; S.montNotes = []; const m = S.raw.mont; const c = S.ctx; const unk = new Set();
    if (!m || !c) { labelMont(); return; }
    const map = opts().mapping; const smap = {};
    $('#optMontSku').value.split(/[,;\n]/).forEach((p) => { const x = p.split('>').map((y) => y.trim()); if (x[0] && x[1]) smap[x[0]] = x[1]; });
    const reg = regionSkus();
    // SB (Strongbow gộp) -> tách theo tỷ trọng Target Region của các SKU Strongbow (mã bắt đầu bằng S)
    const sbSkus = Object.keys(reg).filter((x) => /^S/.test(x) && x !== 'SB' && reg[x] > 0);
    const sbW = sbSkus.map((x) => reg[x] * E.hlOf(c, x)); const sbT = sbW.reduce((a, b) => a + b, 0);
    const hlBy = {}; // npp\tsku -> hl
    Object.keys(m.byNppSku).forEach((k) => {
      let [n, sku] = k.split('\t'); n = map[n] || n; sku = smap[sku] || sku; const v = m.byNppSku[k];
      if (sku === 'SB' && !reg.SB && sbT > 0) { sbSkus.forEach((x, i) => { hlBy[K(n, x)] = (hlBy[K(n, x)] || 0) + (v * sbW[i]) / sbT; }); return; }
      hlBy[K(n, sku)] = (hlBy[K(n, sku)] || 0) + v;
    });
    if (sbT > 0 && Object.keys(m.byNppSku).some((k) => k.endsWith('\tSB'))) S.montNotes.push('SB tách theo tỷ trọng ' + sbSkus.join('/'));
    Object.keys(hlBy).forEach((k) => { const sku = k.split('\t')[1]; if (!c.hl[sku] && !(sku in { HA12: 1 })) unk.add(sku); const v = Math.round(hlBy[k] / E.hlOf(c, sku)); if (v) S.mont[k] = v; });
    // MONT > Target Region của SKU: quy về đúng số Region
    const bySku = {}; Object.keys(S.mont).forEach((k) => { const sku = k.split('\t')[1]; (bySku[sku] = bySku[sku] || []).push(k); });
    Object.keys(bySku).forEach((sku) => {
      const keys = bySku[sku]; const tot = keys.reduce((a, k) => a + S.mont[k], 0); const R = Math.round(reg[sku] || 0);
      if (S.raw.region && tot > R) {
        const sp = R > 0 ? E.lrSplit(R, keys.map((k) => S.mont[k])) : keys.map(() => 0);
        keys.forEach((k, i) => { if (sp[i]) S.mont[k] = sp[i]; else delete S.mont[k]; });
        S.montNotes.push(`${sku} ${nf0.format(tot)} → ${nf0.format(R)}`);
      }
    });
    S.montUnknown = [...unk]; labelMont();
  }
  function labelMont() {
    const m = S.raw.mont; if (!m) { status('sMont', '', 'Chưa chọn file'); return; }
    let hl = 0; Object.values(m.byNppSku).forEach((v) => (hl += v)); let cs = 0; Object.values(S.mont).forEach((v) => (cs += v));
    status('sMont', 'ok', `${S.raw.montName || 'MONT'} · ${m.outlets.length} outlet · ${nf1.format(hl)} hl${S.ctx ? ' ≈ ' + nf0.format(cs) + ' case' : ''}${S.montNotes && S.montNotes.length ? ' · Quy đổi: ' + S.montNotes.join('; ') : ''}${S.montUnknown && S.montUnknown.length ? ' · SKU chưa có HL/Case: ' + S.montUnknown.join(', ') : ''}`);
  }
  function buildCoRows() {
    S.coRows = []; const c = S.ctx; if (!c) return;
    const reg = regionSkus(); const skus = new Set(Object.keys(reg).filter((s) => reg[s] > 0));
    coAllKeys().forEach((k) => skus.add(k.split('\t')[1]));
    Object.keys(c.active).forEach((a) => c.active[a].forEach((n) => skus.forEach((s) => {
      const ref = E.coRef(c, a, n, s); const v = coOf(n, s);
      if (!reg[s] && !v.cp && !v.ecom && !v.mont && !ref.cp && !ref.ecom && !ref.mont) return;
      S.coRows.push({ area: a, npp: n, sku: s, refCp: ref.cp, refEcom: ref.ecom, refMont: ref.mont || 0, reg: reg[s] || 0 });
    })));
    const w = reg; S.coRows.sort((x, y) => coll.compare(x.area, y.area) || coll.compare(x.npp, y.npp) || (w[y.sku] || 0) - (w[x.sku] || 0) || coll.compare(x.sku, y.sku));
  }
  function computeArea() {
    if (S.viewer) { S.areaRows = S.snap ? S.snap.areaRows.map((r) => Object.assign({}, r)) : []; splitCoArea(); sortRows(S.areaRows); return; }
    const c = S.ctx; S.areaRows = c && S.raw.region ? E.splitArea(c, S.raw.region, coBySku()) : [];
    const coA = coByAreaSku();
    const have = new Set(S.areaRows.map((r) => K(r.area, r.sku)));
    Object.keys(coA).forEach((k) => { if (!have.has(k) && S.areaRows.length) { const [a, s] = k.split('\t'); S.areaRows.push({ area: a, sku: s, input: null, split: 0, t1: 0, rule: 'Chỉ có CP/Ecom' }); } });
    S.areaRows.forEach((r) => { Object.assign(r, E.metrics(c, r.area, null, r.sku)); });
    splitCoArea(); sortRows(S.areaRows);
  }
  function splitCoArea() {
    const acc = {}; coAllKeys().forEach((k) => { const [n, s] = k.split('\t'); const a = nppArea(n); if (!a) return; const v = coOf(n, s); const o = acc[K(a, s)] || (acc[K(a, s)] = { cp: 0, ecom: 0, mont: 0 }); o.cp += v.cp; o.ecom += v.ecom; o.mont += v.mont; });
    S.areaRows.forEach((r) => { const o = acc[K(r.area, r.sku)] || { cp: 0, ecom: 0, mont: 0 }; r.cp = o.cp; r.ecom = o.ecom; r.mont = o.mont; r.co = o.cp + o.ecom + o.mont; });
  }
  const aAdj = (r) => S.areaAdj[K(r.area, r.sku)] || 0;
  const aFin = (r) => r.split + aAdj(r);
  const aTot = (r) => aFin(r) + r.co;
  const nAdj = (r) => S.nppAdj[K(r.area, r.npp, r.sku)] || 0;
  const nFin = (r) => r.split + nAdj(r);
  const nTot = (r) => nFin(r) + r.cp + r.ecom + (r.mont || 0);

  function areaTargetsForNpp() {
    if (S.viewer && S.snap && S.snap.areaFile) {
      // máy chủ trả areaFile của cả Region: chỉ giữ các Area thuộc phạm vi tài khoản
      const ok = new Set((S.snap.plan || []).map((p) => p.area)); const t = {};
      Object.keys(S.snap.areaFile).forEach((k) => { if (ok.has(k.split('\t')[0])) t[k] = S.snap.areaFile[k]; }); return t;
    }
    if (S.src === 'file' && !S.viewer) {
      if (!S.raw.areaExt) return null; const coA = coByAreaSku(); const t = {};
      Object.keys(S.raw.areaExt.byArea).forEach((k) => { t[k] = Math.max(0, Math.round(S.raw.areaExt.byArea[k]) - (coA[k] || 0)); });
      return t;
    }
    if (!S.areaRows.length) return null;
    const t = {}; S.areaRows.forEach((r) => { t[K(r.area, r.sku)] = aFin(r); }); return t;
  }
  function computeNpp() {
    if (S.viewer) {
      const t = S.snap ? areaTargetsForNpp() : null;
      S.nppRows = t ? E.applyPlan(S.snap.plan, t) : [];
      S.nppRows.forEach((r) => { const v = coOf(r.npp, r.sku); r.cp = v.cp; r.ecom = v.ecom; r.mont = v.mont; });
      sortRows(S.nppRows); S.nppTargets = t; S.outStale = true; return;
    }
    const t = S.ctx ? areaTargetsForNpp() : null;
    S.nppRows = t ? E.splitNpp(S.ctx, t, coKeys()) : [];
    S.nppRows.forEach((r) => { Object.assign(r, E.metrics(S.ctx, r.area, r.npp, r.sku)); const v = coOf(r.npp, r.sku); r.cp = v.cp; r.ecom = v.ecom; r.mont = v.mont; });
    sortRows(S.nppRows); S.nppTargets = t; S.outStale = true;
  }
  function sortRows(rows) {
    const w = {}; rows.forEach((r) => { w[r.sku] = (w[r.sku] || 0) + (r.split || 0) + (r.t1 || 0); });
    rows.sort((a, b) => coll.compare(a.area, b.area) || coll.compare(a.npp || '', b.npp || '') || (w[b.sku] - w[a.sku]) || coll.compare(a.sku, b.sku));
  }

  /* ---------- aggregation & KPI ---------- */
  function agg(rows, f) {
    const o = { input: 0, hasInput: false, split: 0, adj: 0, fin: 0, cp: 0, ecom: 0, mont: 0, co: 0, tot: 0, t1: 0, l3m: 0, ly: 0 };
    rows.forEach((r) => {
      const x = (v) => u(v, r.sku);
      if (r.input != null) { o.input += x(r.input); o.hasInput = true; }
      o.split += x(r.split); o.adj += x(f.adj(r)); o.fin += x(f.fin(r)); o.tot += x(f.tot(r));
      if (r.cp != null) { o.cp += x(r.cp); o.ecom += x(r.ecom); o.mont += x(r.mont || 0); o.co += x(r.cp + r.ecom + (r.mont || 0)); }
      o.t1 += x(r.t1); o.l3m += x(r.l3m); if (r.ly != null) o.ly += x(r.ly);
    });
    if (!(S.ctx && S.ctx.hasLY)) o.ly = null; return o;
  }
  const gCells = (o) => gcell(E.growth(o.tot, o.t1)) + gcell(E.growth(o.tot, o.l3m)) + gcell(E.growth(o.tot, o.ly));
  function kpiHtml(o, label) {
    return `<div class="kpi main"><div class="k-l">${label}</div><div class="k-v">${fn(o.tot)} <span style="font-size:13px;font-weight:500">${S.unit === 'hl' ? 'HL' : 'Case'}</span></div><div class="k-s">Gồm MONT + Ecom + CP: ${fn(o.co)}</div></div>
      <div class="kpi"><div class="k-l">So với Target M-1</div><div class="k-v">${fp(E.growth(o.tot, o.t1))}</div><div class="k-s">M-1: ${fn(o.t1)}</div></div>
      <div class="kpi"><div class="k-l">So với SO L3M</div><div class="k-v">${fp(E.growth(o.tot, o.l3m))}</div><div class="k-s">BQ L3M: ${fn(o.l3m)}</div></div>
      <div class="kpi"><div class="k-l">So với cùng kỳ (LY)</div><div class="k-v">${fp(E.growth(o.tot, o.ly))}</div><div class="k-s">LY: ${fn(o.ly)}</div></div>`;
  }
  function fillSelect(sel, vals) {
    const el = $(sel), cur = el.value, first = el.options[0].outerHTML;
    el.innerHTML = first + vals.map((v) => `<option${v === cur ? ' selected' : ''}>${esc(v)}</option>`).join('');
  }
  const adjInput = (k, v, ov, lv, sku) => {
    const m = S.meta[(lv || '') + '|' + k]; const dirty = S.dirty.has((lv || '') + '|' + k);
    const tip = S.unit === 'hl' ? 'Đang nhập theo HL, tool tự quy đổi về Case' : m ? `Cập nhật bởi ${m.by} lúc ${new Date(m.at).toLocaleString('vi-VN')}` : '';
    const ro = !canEdit(lv);
    const hl = S.unit === 'hl'; const shown = hl ? Math.round((v || 0) * E.hlOf(S.ctx, sku) * 100) / 100 : v || 0;
    return `<td class="adj"><input type="number" step="${hl ? '0.01' : '1'}" value="${shown}" data-k="${esc(k)}" data-sku="${esc(sku || '')}" class=""${ov ? 'chg' : ''}${dirty ? ' dirty' : ''}" ${m ? `data-by="${esc(m.by)}"` : ''} title="${esc(ro ? 'Tài khoản chỉ được xem ở cấp này' : tip)}" ${ro ? 'disabled' : ''}></td>`;
  };
  const canEdit = (lv) => !S.user || S.user.role === 'ADMIN' || S.user.role === 'RCM' || (S.user.role === 'ASM' && (lv === 'NPP' || lv === 'OUTLET'));
  const ruleTd = (r) => `<td class="l rule ${/Fallback|Chỉ có/.test(r.rule) ? 'fb' : ''}">${esc(r.rule)}</td>`;

  /* ---------- COMPANY/OFFICE render ---------- */
  function renderCo() {
    const c = S.ctx;
    if (!c) { $('#coKpi').innerHTML = ''; $('#coDet').innerHTML = ''; $('#coAlert').hidden = true; $('#coLead').textContent = 'Nạp Target M-1 và Sale Out để hiện danh sách NPP × ShortCode cần nhập CP và Ecom.'; return; }
    $('#coLead').textContent = 'Nhập CP và Ecom theo NPP × ShortCode (Case); MONT lấy từ file Forecast MONT (hl, tự đổi sang Case). Tổng CP + Ecom + MONT được trừ khỏi Target Region trước khi chia Area, sau đó cộng lại cho đúng NPP.';
    let cp = 0, ec = 0, mt = 0; Object.keys(S.co).forEach((k) => { const s = k.split('\t')[1]; cp += u(S.co[k].cp || 0, s); ec += u(S.co[k].ecom || 0, s); }); Object.keys(S.mont).forEach((k) => (mt += u(S.mont[k], k.split('\t')[1])));
    const reg = regionSkus(); let rt = 0; Object.keys(reg).forEach((s) => (rt += u(reg[s], s)));
    $('#coKpi').innerHTML = `<div class="kpi main"><div class="k-l">Tổng MONT + Ecom + CP</div><div class="k-v">${fn(cp + ec + mt)}</div><div class="k-s">${rt ? fp((cp + ec + mt) / rt).replace('+', '') + ' Target Region' : 'Chưa có Target Region'}</div></div>
      <div class="kpi"><div class="k-l">MONT</div><div class="k-v">${fn(mt)}</div><div class="k-s">${S.raw.mont ? 'Từ file Forecast MONT' : 'Chưa nạp file MONT'}</div></div>
      <div class="kpi"><div class="k-l">Ecom</div><div class="k-v">${fn(ec)}</div><div class="k-s">Shopee, Lazada</div></div>
      <div class="kpi"><div class="k-l">CP</div><div class="k-v">${fn(cp)}</div><div class="k-s">Chương trình mua hàng CP</div></div>`;
    const over = Object.entries(coBySku()).filter(([s, v]) => S.raw.region && v > Math.round(reg[s] || 0));
    const al = $('#coAlert'); al.hidden = !over.length; if (over.length) { al.className = 'alert'; al.innerHTML = `<b>${over.length} SKU</b> có MONT + Ecom + CP lớn hơn Target Region: ${over.map(([s, v]) => `${esc(s)} (${nf0.format(v)} > ${nf0.format(reg[s] || 0)})`).join(', ')}. Phần chia cho Area của SKU này sẽ bằng 0.`; }
    fillSelect('#coFiltA', [...new Set(S.coRows.map((r) => r.area))]); fillSelect('#coFiltN', [...new Set(S.coRows.map((r) => r.npp))].sort(coll.compare));
    renderCoDetail();
  }
  function coRowHtml(r) {
    const v = coOf(r.npp, r.sku); const k = K(r.npp, r.sku); const dis = S.unit === 'hl' ? 'disabled title="Chuyển về Case để nhập"' : '';
    return `<tr data-k="${esc(k)}"><td class="l">${esc(r.area)}</td><td class="l" title="${esc(c_name(r.npp))}">${esc(r.npp)}</td><td class="l"><b>${esc(r.sku)}</b></td><td class="ro">${fn(u(r.refMont, r.sku))}</td><td class="ro">${fn(u(r.refEcom, r.sku))}</td><td class="ro">${fn(u(r.refCp, r.sku))}</td>
      <td class="coc">${fn(u(v.mont, r.sku))}</td>
      <td class="adj coc"><input type="number" min="0" step="1" value="${v.ecom || ''}" placeholder="0" data-k="${esc(k)}" data-f="ecom" class="${v.ecom ? 'chg' : ''}" ${dis}></td>
      <td class="adj coc"><input type="number" min="0" step="1" value="${v.cp || ''}" placeholder="0" data-k="${esc(k)}" data-f="cp" class="${v.cp ? 'chg' : ''}" ${dis}></td>
      <td class="fin" data-c="t">${fn(u(v.cp + v.ecom + v.mont, r.sku))}</td></tr>`;
  }
  const c_name = (n) => (S.ctx && S.ctx.nppName[n]) || n;
  function renderCoDetail() {
    const fa = $('#coFiltA').value, fnp = $('#coFiltN').value, q = $('#coSku').value.trim().toUpperCase(), only = $('#coOnly').checked;
    const rows = S.coRows.filter((r) => (!fa || r.area === fa) && (!fnp || r.npp === fnp) && (!q || r.sku.toUpperCase().includes(q)) && (!only || coTot(K(r.npp, r.sku))));
    $('#coDet').innerHTML = `<thead><tr><th class="l">Area</th><th class="l">NPP</th><th class="l">ShortCode</th><th>L3M MONT</th><th>L3M Ecom</th><th>L3M CP</th><th class="coh">MONT</th><th class="coh">Ecom</th><th class="coh">CP</th><th>Tổng</th></tr></thead><tbody>${rows.map(coRowHtml).join('') || '<tr><td colspan="10" class="l muted">Không có dòng phù hợp.</td></tr>'}</tbody>`;
  }

  /* ---------- filters ---------- */
  const F = { aA: '', aS: '', nA: '', nN: '', nS: '' };
  const fArea = (r) => (!F.aA || r.area === F.aA) && (!F.aS || r.sku === F.aS);
  const fNpp = (r) => (!F.nA || r.area === F.nA) && (!F.nN || r.npp === F.nN) && (!F.nS || r.sku === F.nS);
  const filtTxt = (parts) => { const p = parts.filter(Boolean); return p.length ? ' · Lọc: ' + p.map(esc).join(', ') : ''; };
  function skuOrder(rows) { const w = {}; rows.forEach((r) => { w[r.sku] = (w[r.sku] || 0) + (r.split || 0) + (r.t1 || 0); }); return [...new Set(rows.map((r) => r.sku))].sort((x, y) => (w[y] - w[x]) || coll.compare(x, y)); }


  /* ---------- sắp xếp bảng chi tiết khi bấm tiêu đề ---------- */
  const SORTK = ['split', 'adj', 'fin', 'mont', 'ecom', 'cp', 'tot', 't1', 'l3m', 'ly', 'g1', 'gL', 'gY'];
  function sumO(rs, F2) {
    const o = { split: 0, adj: 0, fin: 0, mont: 0, ecom: 0, cp: 0, tot: 0, t1: 0, l3m: 0, ly: 0 };
    rs.forEach((r) => { const f = (v) => u(v || 0, r.sku); o.split += f(r.split); o.adj += f(F2.adj(r)); o.fin += f(F2.fin(r)); o.mont += f(r.mont); o.ecom += f(r.ecom); o.cp += f(r.cp); o.tot += f(F2.tot(r)); o.t1 += f(r.t1); o.l3m += f(r.l3m); o.ly += f(r.ly); });
    o.g1 = E.growth(o.tot, o.t1); o.gL = E.growth(o.tot, o.l3m); o.gY = E.growth(o.tot, o.ly); return o;
  }
  const sortVal = (rs, F2, k) => { const v = sumO(rs, F2)[k]; return v == null ? -Infinity : v; };
  function sortBy(arr, key, dir) { return arr.map((x, i) => [x, key(x), i]).sort((a, b) => (typeof a[1] === 'string' ? coll.compare(a[1], b[1]) : a[1] - b[1]) * dir || a[2] - b[2]).map((x) => x[0]); }
  function sortHead(cols, st) {
    return cols.map(([label, k, cls]) => { const on = st && st.k === k; return `<th class="${cls || ''} sortable${on ? ' sorted' : ''}" data-sk="${k}" title="Bấm để sắp xếp">${label}<span class="sar">${on ? (st.d > 0 ? '▲' : '▼') : '↕'}</span></th>`; }).join('');
  }
  function onSortClick(tbl, stKey, render) {
    $(tbl).addEventListener('click', (e) => {
      const th = e.target.closest('th[data-sk]'); if (!th) return;
      const k = th.dataset.sk; const st = S[stKey];
      S[stKey] = !st || st.k !== k ? { k, d: SORTK.includes(k) ? -1 : 1 } : st.d === (SORTK.includes(k) ? -1 : 1) ? { k, d: -st.d } : null;
      render();
    });
  }

  /* cố định các cột bên trái đến hết cột "Target GT" khi cuộn ngang */
  function freeze(sel) {
    const t = $(sel); if (!t || !t.tHead) return;
    const ths = [...t.tHead.rows[0].cells]; const idx = ths.findIndex((c) => (c.dataset.sk === 'fin') || c.textContent.trim() === 'Target GT');
    if (idx < 0 || !t.offsetParent) return;
    const wrapW = t.parentElement.clientWidth; const off = [0];
    ths.forEach((c, i) => (off[i + 1] = off[i] + c.offsetWidth));
    let n = idx + 1; while (n > 1 && off[n] > wrapW * 0.6) n--; // màn hình hẹp: cố định ít cột hơn
    [...t.rows].forEach((tr) => {
      let col = 0;
      [...tr.cells].forEach((td) => {
        const span = td.colSpan || 1;
        td.classList.remove('frz', 'frz-last'); td.style.left = '';
        if (col < n) { td.classList.add('frz'); td.style.left = off[col] + 'px'; if (col + span >= n) td.classList.add('frz-last'); }
        col += span;
      });
    });
  }
  window.addEventListener('resize', () => { clearTimeout(freeze._t); freeze._t = setTimeout(() => ['#areaSum', '#areaDet', '#nppSum', '#nppDet'].forEach(freeze), 150); });

  /* sticky total strip */
  function totStrip(el, chips, total, label) {
    const g = (o) => [['vs M-1', E.growth(o.tot, o.t1)], ['vs L3M', E.growth(o.tot, o.l3m)], ['vs LY', E.growth(o.tot, o.ly)]]
      .map(([k, v]) => `<div class="gl"><span>${k}</span><b class="${v == null ? '' : v < 0 ? 'dn' : 'up'}">${fp(v)}</b></div>`).join('');
    const d = (o) => { const adj = Math.round(o.adj); return `<div class="adjl">${adj ? `<span class="${adj > 0 ? 'up' : 'dn'}">Adjust ${fs(o.adj)}</span>` : '&nbsp;'}</div>${g(o)}`; };
    const st = total.state || (Math.round(total.adjNet || 0) !== 0 ? 'bad' : 'ok'); const bad = st === 'bad'; const warn = st === 'warn';
    el.style.gridTemplateColumns = `repeat(${chips.length + 1}, minmax(140px, 1fr))`;
    el.innerHTML = `<div class="tchip main ${bad ? 'bad' : warn ? 'warn' : ''}"><div class="n">Total Target</div><div class="v">${fn(total.tot)}</div><div class="d"><div class="adjl">${bad ? `Adjust chưa cân: ${fs(total.adjNet)}` : warn ? `Lệch nhỏ: ${fs(total.adjNet)}` : 'Adjust đã cân'}</div>${g(total)}</div></div>` +
      chips.map((c) => `<div class="tchip"><div class="n">${esc(c.name)}</div><div class="v">${fn(c.o.tot)}</div><div class="d">${d(c.o)}</div></div>`).join('');
  }

  /* ---------- AREA render ---------- */
  const AF = { adj: aAdj, fin: aFin, tot: aTot };
  const AREA_TOL = 5; // lệch tổng Adjust ≤ ±5 case/SKU ở thẻ Area: chỉ cảnh báo vàng
  function areaChecks() {
    if (S.viewer && S.user && S.user.role === 'ASM') return [];
    const reg = regionSkus(); const co = coBySku(); const fin = {};
    S.areaRows.forEach((r) => { fin[r.sku] = (fin[r.sku] || 0) + aFin(r); });
    return Object.keys(reg).map((s) => ({ sku: s, target: Math.max(0, Math.round(reg[s]) - Math.round(co[s] || 0)), fin: fin[s] || 0 })).filter((x) => x.target !== x.fin);
  }
  function renderArea() {
    if (!(S.ctx && S.areaRows.length)) { ['#areaKpi', '#areaSum', '#areaDet', '#areaConcl', '#areaTot'].forEach((s) => ($(s).innerHTML = '')); $('#areaAlert').hidden = true; $('#areaLead').textContent = 'Nạp đủ 3 file Target Region, Target M-1 và Sale Out để tool chia Target Region xuống Area.'; return; }
    fillSelect('#areaFilt', [...new Set(S.areaRows.map((r) => r.area))]); fillSelect('#areaSku', skuOrder(S.areaRows));
    F.aA = $('#areaFilt').value; F.aS = $('#areaSku').value;
    const rows = S.areaRows.filter(fArea); const areas = [...new Set(rows.map((r) => r.area))];
    const hasIn = S.raw.region.format === 'area';
    // total strip: chips theo Area (áp lọc SKU), tổng Region
    const rS = S.areaRows.filter((r) => !F.aS || r.sku === F.aS);
    const totAll = agg(rS, AF); totAll.adjNet = rS.reduce((a, r) => a + aAdj(r), 0);
    { const c0 = areaChecks().filter((c) => !F.aS || c.sku === F.aS); totAll.state = c0.some((c) => Math.abs(c.fin - c.target) > AREA_TOL) ? 'bad' : c0.length ? 'warn' : Math.round(totAll.adjNet) ? 'bad' : 'ok'; }
    totStrip($('#areaTot'), [...new Set(rS.map((r) => r.area))].map((a) => ({ name: a, o: agg(rS.filter((r) => r.area === a), AF) })), totAll, `Total Target ${fm(S.ctx.M)}${F.aS ? ' · ' + esc(F.aS) : ''}`);
    let h = `<thead><tr><th class="l">Area</th>${hasIn ? '<th>Target input</th>' : ''}<th>Target Split</th><th>Adjust (+/-)</th><th>Target GT</th><th class="coh">MONT</th><th class="coh">Ecom</th><th class="coh">CP</th><th class="grp">Target Area tổng</th><th>Target M-1</th><th>SO L3M</th><th>SO cùng kỳ (LY)</th><th>M vs M-1</th><th>M vs L3M</th><th>M vs LY</th></tr></thead><tbody>`;
    const line = (name, o, cls) => `<tr class="${cls || ''}"><td class="l">${esc(name)}</td>${hasIn ? `<td>${fn(o.input)}</td>` : ''}<td>${fn(o.split)}</td><td>${fs(o.adj)}</td><td>${fn(o.fin)}</td><td class="coc">${fn(o.mont)}</td><td class="coc">${fn(o.ecom)}</td><td class="coc">${fn(o.cp)}</td><td><b>${fn(o.tot)}</b></td><td>${fn(o.t1)}</td><td>${fn(o.l3m)}</td><td>${fn(o.ly)}</td>${gCells(o)}</tr>`;
    const per = areas.map((a) => ({ a, o: agg(rows.filter((r) => r.area === a), AF) }));
    per.forEach((x) => (h += line(x.a, x.o)));
    const tot = agg(rows, AF); h += line(F.aA || F.aS ? 'Tổng (theo lọc)' : 'Tổng Region', tot, 'tot');
    $('#areaSum').innerHTML = h + '</tbody>'; freeze('#areaSum');
    $('#areaKpi').innerHTML = kpiHtml(tot, `Target ${fm(S.ctx.M)}${filtTxt([F.aA, F.aS]) || ' – Region'}`);
    const ch = areaChecks(); const al = $('#areaAlert'); al.hidden = false;
    const chBad = ch.filter((c) => Math.abs(c.fin - c.target) > AREA_TOL), chWarn = ch.filter((c) => Math.abs(c.fin - c.target) <= AREA_TOL);
    if (!chBad.length && chWarn.length) { al.className = 'alert warn'; al.innerHTML = `<b>${chWarn.length} SKU</b> lệch nhỏ (trong ±${AREA_TOL} case): ` + chWarn.slice(0, 12).map((c) => `${esc(c.sku)} (${c.fin - c.target > 0 ? '+' : ''}${nf0.format(c.fin - c.target)})`).join(', ') + (chWarn.length > 12 ? '…' : ''); }
    else if (ch.length) { al.className = 'alert'; al.innerHTML = `<b>${chBad.length} SKU</b> có tổng Adjust chưa về 0${chWarn.length ? ` (thêm ${chWarn.length} SKU lệch nhỏ ±${AREA_TOL})` : ''}: ` + chBad.slice(0, 12).map((c) => `${esc(c.sku)} (${c.fin - c.target > 0 ? '+' : ''}${nf0.format(c.fin - c.target)} case)`).join(', ') + (chBad.length > 12 ? '…' : ''); }
    else { al.className = 'alert ok'; al.textContent = 'Tổng Adjust từng SKU bằng 0: Target Area tổng khớp Target Region.'; }
    const v = per.map((x) => ({ ...x, g: E.growth(x.o.tot, x.o.ly) })).filter((x) => x.g != null).sort((x, y) => y.g - x.g);
    let li = `<li>Target ${fm(S.ctx.M)}${filtTxt([F.aA, F.aS])}: ${fn(tot.tot)} ${unitName()} (gồm CP + Ecom ${fn(tot.co)}), ${fp(E.growth(tot.tot, tot.t1))} so với M-1, ${fp(E.growth(tot.tot, tot.l3m))} so với L3M, ${fp(E.growth(tot.tot, tot.ly))} so với cùng kỳ.</li>`;
    if (v.length > 1) li += `<li>Tăng mạnh nhất so với cùng kỳ: ${esc(v[0].a)} (${fp(v[0].g)}); thấp nhất: ${esc(v[v.length - 1].a)} (${fp(v[v.length - 1].g)}). Dùng cột Adjust nếu cần cân lại.</li>`;
    li += ch.length ? `<li>Còn ${ch.length} SKU có tổng Adjust ≠ 0, cần cân lại trước khi chia NPP.</li>` : '<li>Tổng Adjust bằng 0, Target GT sẵn sàng chuyển sang thẻ Target Distributor.</li>';
    $('#areaConcl').innerHTML = `<h3>Kết luận</h3><ul>${li}</ul>`;
    $('#areaLead').textContent = '';
    renderAreaDetail();
  }
  function areaRowHtml(r) {
    const k = K(r.area, r.sku); const o = { tot: u(aTot(r), r.sku), t1: u(r.t1, r.sku), l3m: u(r.l3m, r.sku), ly: u(r.ly, r.sku) };
    return `<tr data-k="${esc(k)}"><td class="l">${esc(r.area)}</td><td class="l"><b>${esc(r.sku)}</b></td><td>${fn(u(r.split, r.sku))}</td>
      ${adjInput(k, aAdj(r), k in S.areaAdj, 'AREA', r.sku)}<td class="fin">${fn(u(aFin(r), r.sku))}</td><td class="coc">${fn(u(r.mont, r.sku))}</td><td class="coc">${fn(u(r.ecom, r.sku))}</td><td class="coc">${fn(u(r.cp, r.sku))}</td><td><b>${fn(o.tot)}</b></td>
      <td>${fn(o.t1)}</td><td>${fn(o.l3m)}</td><td>${fn(o.ly)}</td>${gCells(o)}</tr>`;
  }
  function grpRow(label, rs, F2, cols, tol) {
    const o = agg(rs, F2); const net = rs.reduce((a, r) => a + F2.adj(r), 0); const n = Math.abs(Math.round(net));
    const bad = n > (tol || 0); const warn = !bad && n > 0;
    return `<tr class="grp ${bad ? 'bad' : warn ? 'warn' : ''}"><td class="l" colspan="${cols}">${label}${bad ? ' · Adjust chưa về 0' : warn ? ' · Lệch nhỏ' : ''}</td><td>${fn(o.split)}</td><td class="adjsum">${fs(S.unit === 'hl' ? o.adj : net)}</td><td>${fn(o.fin)}</td><td class="coc">${fn(o.mont)}</td><td class="coc">${fn(o.ecom)}</td><td class="coc">${fn(o.cp)}</td><td><b>${fn(o.tot)}</b></td><td>${fn(o.t1)}</td><td>${fn(o.l3m)}</td><td>${fn(o.ly)}</td>${gCells(o)}</tr>`;
  }
  function renderAreaDetail() {
    const rows = S.areaRows.filter(fArea); let body = ''; const st = S.sortA;
    let skus = skuOrder(rows);
    if (st && st.k === 'sku') skus = sortBy(skus, (x) => x, st.d);
    else if (st && st.k !== 'area') skus = sortBy(skus, (x) => sortVal(rows.filter((r) => r.sku === x), AF, st.k), st.d);
    skus.forEach((s) => {
      let rs = rows.filter((r) => r.sku === s);
      if (st && st.k === 'area') rs = sortBy(rs, (r) => r.area, st.d); else if (st && st.k !== 'sku') rs = sortBy(rs, (r) => sortVal([r], AF, st.k), st.d);
      body += rs.map(areaRowHtml).join(''); body += grpRow(`Tổng ${esc(s)}`, rs, AF, 2, AREA_TOL);
    });
    $('#areaDet').innerHTML = `<thead><tr>${sortHead([['Area', 'area', 'l'], ['ShortCode', 'sku', 'l'], ['Target Split', 'split'], ['Adjust (+/-)', 'adj'], ['Target GT', 'fin'], ['MONT', 'mont', 'coh'], ['Ecom', 'ecom', 'coh'], ['CP', 'cp', 'coh'], ['Target Area tổng', 'tot', 'grp'], ['Target M-1', 't1'], ['SO L3M', 'l3m'], ['SO LY', 'ly'], ['M vs M-1', 'g1'], ['M vs L3M', 'gL'], ['M vs LY', 'gY']], st)}</tr></thead><tbody>${body || '<tr><td colspan="15" class="l muted">Không có dòng phù hợp.</td></tr>'}</tbody>`;
    freeze('#areaDet');
  }

  /* ---------- NPP render ---------- */
  const NF = { adj: nAdj, fin: nFin, tot: nTot };
  function nppChecks() {
    const t = S.nppTargets || {}; const fin = {};
    S.nppRows.forEach((r) => { const k = K(r.area, r.sku); fin[k] = (fin[k] || 0) + nFin(r); });
    return Object.keys(t).filter((k) => Math.round(t[k] || 0) !== Math.round(fin[k] || 0)).map((k) => ({ k, target: Math.round(t[k]), fin: fin[k] || 0 }));
  }
  function renderNpp() {
    ['#nppKpi', '#nppSum', '#nppDet', '#nppConcl', '#nppTot'].forEach((s) => ($(s).innerHTML = '')); $('#nppAlert').hidden = true;
    $('#srcNote').textContent = S.src === 'file' ? (S.raw.areaExt ? `· Đang dùng file ${S.raw.areaName} (${S.raw.areaExt.kindUsed}), tool tự trừ MONT + Ecom + CP của từng Area.` : '· Chưa có file Target Area: nạp ở thẻ 1. Raw Data.') : '· Đang tắt: dùng cột Target GT ở thẻ Target Area.';
    $('#srcCard').hidden = !(S.user && S.user.role === 'ADMIN');
    $('#srcToggle').disabled = !!S.viewer;
    if (S.viewer && S.snap) {
      const f = !!S.snap.areaFile; $('#srcToggle').checked = f;
      $('#srcNote').textContent = (f ? '· Bản phát hành đang chia NPP theo file Target Area.' : '· Bản phát hành đang chia NPP theo cột Target GT ở thẻ Target Area.') + ' Muốn đổi: bấm "Nạp file trên máy này" hoặc mở máy có file gốc, chỉnh rồi phát hành lại.';
    }
    if (!(S.ctx && S.nppRows.length)) { $('#nppLead').textContent = S.src === 'file' ? 'Cần Target M-1, Sale Out và file Target Area để chia xuống Distributor.' : 'Cần Target M-1, Sale Out và kết quả ở thẻ Target Area để chia xuống Distributor.'; return; }
    fillSelect('#nppFiltA', [...new Set(S.nppRows.map((r) => r.area))]);
    fillSelect('#nppFiltN', [...new Set(S.nppRows.filter((r) => !$('#nppFiltA').value || r.area === $('#nppFiltA').value).map((r) => r.npp))].sort(coll.compare));
    fillSelect('#nppSku', skuOrder(S.nppRows));
    F.nA = $('#nppFiltA').value; F.nN = $('#nppFiltN').value; F.nS = $('#nppSku').value;
    const rows = S.nppRows.filter(fNpp); const areas = [...new Set(rows.map((r) => r.area))];
    // total strip: chips theo NPP (áp lọc Area + SKU)
    const rS = S.nppRows.filter((r) => (!F.nA || r.area === F.nA) && (!F.nS || r.sku === F.nS));
    const totAll = agg(rS, NF); totAll.adjNet = rS.reduce((a, r) => a + nAdj(r), 0);
    totStrip($('#nppTot'), [...new Set(rS.map((r) => r.npp))].map((n) => ({ name: n, o: agg(rS.filter((r) => r.npp === n), NF) })), totAll, `Total Target ${fm(S.ctx.M)}${F.nA ? ' · ' + esc(F.nA) : ''}${F.nS ? ' · ' + esc(F.nS) : ''}`);
    let h = `<thead><tr><th class="l">Area</th><th class="l">NPP</th><th>Target Split</th><th>Adjust (+/-)</th><th>Target GT</th><th class="coh">MONT</th><th class="coh">Ecom</th><th class="coh">CP</th><th class="grp">Target NPP tổng</th><th>Target M-1</th><th>SO L3M</th><th>SO cùng kỳ (LY)</th><th>M vs M-1</th><th>M vs L3M</th><th>M vs LY</th></tr></thead><tbody>`;
    const line = (a, n, o, cls) => `<tr class="${cls || ''}"><td class="l">${esc(a)}</td><td class="l">${esc(n)}</td><td>${fn(o.split)}</td><td>${fs(o.adj)}</td><td>${fn(o.fin)}</td><td class="coc">${fn(o.mont)}</td><td class="coc">${fn(o.ecom)}</td><td class="coc">${fn(o.cp)}</td><td><b>${fn(o.tot)}</b></td><td>${fn(o.t1)}</td><td>${fn(o.l3m)}</td><td>${fn(o.ly)}</td>${gCells(o)}</tr>`;
    const per = [];
    areas.forEach((a) => {
      const ra = rows.filter((r) => r.area === a); const npps = [...new Set(ra.map((r) => r.npp))];
      npps.forEach((n) => { const o = agg(ra.filter((r) => r.npp === n), NF); per.push({ n, o, g: E.growth(o.tot, o.ly) }); h += line(a, n, o); });
      h += line(a, 'Tổng Area', agg(ra, NF), 'sub');
    });
    const tot = agg(rows, NF); h += line(F.nA || F.nN || F.nS ? 'Tổng (theo lọc)' : 'Tổng Region', '', tot, 'tot');
    $('#nppSum').innerHTML = h + '</tbody>'; freeze('#nppSum');
    $('#nppKpi').innerHTML = kpiHtml(tot, `Target ${fm(S.ctx.M)}${filtTxt([F.nA, F.nN, F.nS]) || ' – Distributor'}`);
    const ch = nppChecks(); const al = $('#nppAlert'); al.hidden = false;
    if (ch.length) { al.className = 'alert'; al.innerHTML = `<b>${ch.length} dòng Area × SKU</b> có tổng Adjust NPP chưa về 0: ` + ch.slice(0, 12).map((c) => `${esc(c.k.replace('\t', ' · '))} (${c.fin - c.target > 0 ? '+' : ''}${nf0.format(c.fin - c.target)})`).join(', ') + (ch.length > 12 ? '…' : ''); }
    else { al.className = 'alert ok'; al.textContent = 'Tổng Adjust NPP bằng 0 ở mọi Area × SKU; CP + Ecom đã cộng vào NPP được chỉ định.'; }
    const v = per.filter((x) => x.g != null).sort((x, y) => y.g - x.g);
    let li = `<li>${per.length} NPP${filtTxt([F.nA, F.nN, F.nS])} nhận Target ${fm(S.ctx.M)}: ${fn(tot.tot)} ${unitName()} (CP ${fn(tot.cp)}, Ecom ${fn(tot.ecom)}), ${fp(E.growth(tot.tot, tot.t1))} so với M-1, ${fp(E.growth(tot.tot, tot.ly))} so với cùng kỳ.</li>`;
    if (v.length > 1) li += `<li>Tăng mạnh nhất so với cùng kỳ: ${esc(v[0].n)} (${fp(v[0].g)}); thấp nhất: ${esc(v[v.length - 1].n)} (${fp(v[v.length - 1].g)}).</li>`;
    const fb = rows.filter((r) => /Fallback/.test(r.rule) && r.split > 0).length;
    if (fb) li += `<li>${fb} dòng không có Sale Out 3 tháng nên chia theo phương án dự phòng (Target M-1; chi tiết ở file Excel xuất ra).</li>`;
    li += ch.length ? `<li>Còn ${ch.length} dòng có tổng Adjust ≠ 0, cần cân lại.</li>` : '<li>Tổng NPP đã khớp Target Area.</li>';
    $('#nppConcl').innerHTML = `<h3>Kết luận</h3><ul>${li}</ul>`;
    $('#nppLead').textContent = '';
    renderNppDetail();
  }
  function nppRowHtml(r) {
    const k = K(r.area, r.npp, r.sku); const o = { tot: u(nTot(r), r.sku), t1: u(r.t1, r.sku), l3m: u(r.l3m, r.sku), ly: u(r.ly, r.sku) };
    return `<tr data-k="${esc(k)}"><td class="l">${esc(r.area)}</td><td class="l" title="${esc(r.name)}">${esc(r.npp)}</td><td class="l"><b>${esc(r.sku)}</b></td><td>${fn(u(r.split, r.sku))}</td>
      ${adjInput(k, nAdj(r), k in S.nppAdj, 'NPP', r.sku)}<td class="fin">${fn(u(nFin(r), r.sku))}</td><td class="coc">${fn(u(r.mont || 0, r.sku))}</td><td class="coc">${fn(u(r.ecom, r.sku))}</td><td class="coc">${fn(u(r.cp, r.sku))}</td><td><b>${fn(o.tot)}</b></td>
      <td>${fn(o.t1)}</td><td>${fn(o.l3m)}</td><td>${fn(o.ly)}</td>${gCells(o)}</tr>`;
  }
  function renderNppDetail() {
    const rows = S.nppRows.filter(fNpp); let body = ''; const order = skuOrder(S.nppRows); const st = S.sortN;
    let areas = [...new Set(rows.map((r) => r.area))]; if (st && st.k === 'area') areas = sortBy(areas, (x) => x, st.d);
    areas.forEach((a) => {
      const ra = rows.filter((r) => r.area === a); let skus = order.filter((s) => ra.some((r) => r.sku === s));
      if (st && st.k === 'sku') skus = sortBy(skus, (x) => x, st.d);
      else if (st && SORTK.includes(st.k)) skus = sortBy(skus, (x) => sortVal(ra.filter((r) => r.sku === x), NF, st.k), st.d);
      skus.forEach((s) => {
      let rs = ra.filter((r) => r.sku === s); if (!rs.length) return;
      if (st && st.k === 'npp') rs = sortBy(rs, (r) => r.npp, st.d); else if (st && SORTK.includes(st.k)) rs = sortBy(rs, (r) => sortVal([r], NF, st.k), st.d);
      body += rs.map(nppRowHtml).join('');
      body += grpRow(`Tổng ${esc(a)} · ${esc(s)}`, rs, NF, 3);
      });
    });
    $('#nppDet').innerHTML = `<thead><tr>${sortHead([['Area', 'area', 'l'], ['NPP', 'npp', 'l'], ['ShortCode', 'sku', 'l'], ['Target Split', 'split'], ['Adjust (+/-)', 'adj'], ['Target GT', 'fin'], ['MONT', 'mont', 'coh'], ['Ecom', 'ecom', 'coh'], ['CP', 'cp', 'coh'], ['Target NPP tổng', 'tot', 'grp'], ['Target M-1', 't1'], ['SO L3M', 'l3m'], ['SO LY', 'ly'], ['M vs M-1', 'g1'], ['M vs L3M', 'gL'], ['M vs LY', 'gY']], st)}</tr></thead><tbody>${body || '<tr><td colspan="16" class="l muted">Không có dòng phù hợp.</td></tr>'}</tbody>`;
    freeze('#nppDet');
  }

  function renderAll() {
    $('#btnExport').disabled = !S.ctx;
    renderCo(); renderArea(); renderNpp(); renderOutlet();
  }

  /* ---------- edits (update in place, keep focus) ---------- */
  function swapRow(tr, html) {
    const tmp = document.createElement('tbody'); tmp.innerHTML = html; const fresh = tmp.firstElementChild;
    [...tr.children].forEach((td, i) => { if (!td.classList.contains('adj')) td.innerHTML = fresh.children[i].innerHTML; });
  }
  function onCo(ev) {
    const inp = ev.target; if (!inp.matches('td.adj input')) return;
    const k = inp.dataset.k, f = inp.dataset.f; const v = Math.max(0, Math.round(+inp.value || 0));
    const o = S.co[k] || { cp: 0, ecom: 0 }; o[f] = v; if (o.cp || o.ecom) S.co[k] = o; else delete S.co[k];
    inp.value = v || ''; inp.classList.toggle('chg', !!v);
    const r = S.coRows.find((x) => K(x.npp, x.sku) === k); if (r) swapRow(inp.closest('tr'), coRowHtml(r));
    S.nppAdj = {}; computeArea(); computeNpp();
    const sc = $('#coDet').parentElement.scrollTop, act = k + '|' + f;
    renderCo(); renderArea(); renderNpp(); scheduleSave();
    $('#coDet').parentElement.scrollTop = sc;
    const [kk, ff] = act.split('|'); const nf = S.nextFocus; S.nextFocus = null;
    const el = nf && nf.tbl === '#coDet' ? document.querySelector(`#coDet input[data-k="${CSS.escape(nf.k)}"][data-f="${nf.f}"]`) : document.querySelector(`#coDet input[data-k="${CSS.escape(kk)}"][data-f="${ff}"]`);
    if (el) { el.focus(); el.select(); }
  }
  function onAdj(ev, level) {
    const inp = ev.target; if (!inp.matches('td.adj input')) return;
    const k = inp.dataset.k; const raw = +inp.value || 0; const v = S.unit === 'hl' ? Math.round(raw / (E.hlOf(S.ctx, inp.dataset.sku) || 1)) : Math.round(raw);
    const ov = level === 'area' ? S.areaAdj : level === 'outlet' ? S.outAdj : S.nppAdj; if (v) ov[k] = v; else delete ov[k];
    if (S.user) { S.dirty.add((level === 'area' ? 'AREA' : level === 'outlet' ? 'OUTLET' : 'NPP') + '|' + k); syncStatus(); }
    scheduleSave();
    const tbl = level === 'area' ? '#areaDet' : level === 'outlet' ? '#outDet' : '#nppDet'; const sc = $(tbl).parentElement.scrollTop, ws = window.scrollY;
    if (level === 'area') { if (S.viewer || S.src === 'tab') { computeNpp(); renderNpp(); } renderArea(); } else if (level === 'outlet') renderOutlet(true); else { renderNpp(); S.outStale = true; renderOutlet(); }
    window.scrollTo(0, ws); restore(tbl, sc, k);
  }
  function restore(tbl, sc, k) {
    $(tbl).parentElement.scrollTop = sc;
    const nf = S.nextFocus; S.nextFocus = null;
    const sel = nf && nf.tbl === tbl ? `${tbl} input[data-k="${CSS.escape(nf.k)}"]${nf.f ? `[data-f="${nf.f}"]` : ''}` : k ? `${tbl} input[data-k="${CSS.escape(k)}"]` : null;
    const el = sel && document.querySelector(sel); if (el) { el.focus(); el.select(); }
  }
  // Enter: sang ô Adjust/CP/Ecom kế tiếp (cùng cột); click vào ô: chọn toàn bộ số
  function onEnter(e) {
    if (e.key !== 'Enter' || !e.target.matches('td.adj input')) return;
    e.preventDefault();
    const inp = e.target; const tbl = '#' + inp.closest('table').id; const f = inp.dataset.f || '';
    const list = [...document.querySelectorAll(`${tbl} td.adj input${f ? `[data-f="${f}"]` : ''}`)].filter((x) => !x.disabled);
    const nx = list[list.indexOf(inp) + (e.shiftKey ? -1 : 1)];
    S.nextFocus = nx ? { tbl, k: nx.dataset.k, f } : null;
    inp.blur(); // phát sinh change nếu số đã đổi -> vẽ lại bảng -> restore() đặt con trỏ vào ô kế tiếp
    setTimeout(() => { if (S.nextFocus && nx && document.body.contains(nx)) { nx.focus(); nx.select(); } S.nextFocus = null; }, 0);
  }
  ['#areaDet', '#nppDet', '#coDet', '#outDet'].forEach((t) => $(t).addEventListener('keydown', onEnter));
  document.addEventListener('focusin', (e) => { if (e.target.matches && e.target.matches('td.adj input')) setTimeout(() => e.target.select(), 0); });
  document.addEventListener('mouseup', (e) => { if (e.target.matches && e.target.matches('td.adj input')) e.preventDefault(); });

  /* ---------- export ---------- */
  /* ---------- xuất Excel: Tổng quan + Chi tiết, có công thức, định dạng như web ---------- */
  const NUMF = '#,##0;-#,##0;', HLF = '#,##0.0;-#,##0.0;', PCTF = '[Color10]+0.0%;[Red]-0.0%;', ADJF = '[Color10]+#,##0;[Red]-#,##0;';
  const BD = { style: 'thin', color: { rgb: 'E1E6DC' } }; const BORDER = { top: BD, bottom: BD, left: BD, right: BD };
  const XS = {
    head: { font: { bold: true, color: { rgb: 'FFFFFF' }, name: 'Calibri', sz: 10 }, fill: { fgColor: { rgb: '194818' } }, alignment: { horizontal: 'center', vertical: 'center', wrapText: true }, border: BORDER },
    headKey: { font: { bold: true, color: { rgb: 'FFFFFF' }, name: 'Calibri', sz: 10 }, fill: { fgColor: { rgb: '005B24' } }, alignment: { horizontal: 'center', vertical: 'center', wrapText: true }, border: BORDER },
    cell: { font: { name: 'Calibri', sz: 10 }, border: BORDER },
    text: { font: { name: 'Calibri', sz: 10 }, border: BORDER, alignment: { horizontal: 'left' } },
    bold: { font: { name: 'Calibri', sz: 10, bold: true }, border: BORDER },
    adj: { font: { name: 'Calibri', sz: 10, color: { rgb: '0000FF' } }, fill: { fgColor: { rgb: 'FFF8E1' } }, border: BORDER },
    fin: { font: { name: 'Calibri', sz: 10, bold: true, color: { rgb: '194818' } }, border: BORDER },
    co: { font: { name: 'Calibri', sz: 10 }, fill: { fgColor: { rgb: 'F1F7EA' } }, border: BORDER },
    sub: { font: { name: 'Calibri', sz: 10, bold: true }, fill: { fgColor: { rgb: 'F3F6F0' } }, border: BORDER },
    tot: { font: { name: 'Calibri', sz: 10, bold: true, color: { rgb: '194818' } }, fill: { fgColor: { rgb: 'EEF6E6' } }, border: BORDER },
    title: { font: { name: 'Calibri', sz: 13, bold: true, color: { rgb: '005B24' } } },
    note: { font: { name: 'Calibri', sz: 9, italic: true, color: { rgb: '5F6B5F' } } },
  };
  /* dựng sheet: rows là mảng hàng, mỗi ô là giá trị hoặc {v, f, z, s}; opts.head = số dòng tiêu đề trên cùng */
  function sheetOf(rows, widths, startRow) {
    const ws = {}; let maxC = 0;
    rows.forEach((row, r) => row.forEach((x, c) => {
      if (x == null || x === '') return; maxC = Math.max(maxC, c);
      const cell = typeof x === 'object' ? Object.assign({}, x) : { v: x };
      if (cell.v == null || cell.v === '') cell.v = cell.f ? 0 : '';
      cell.t = typeof cell.v === 'number' ? 'n' : 's';
      ws[XLSX.utils.encode_cell({ r, c })] = cell;
    }));
    ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: Math.max(rows.length - 1, 0), c: maxC } });
    if (widths) ws['!cols'] = widths.map((w) => ({ wch: w }));
    const h = startRow || 0; ws['!autofilter'] = { ref: XLSX.utils.encode_range({ s: { r: h, c: 0 }, e: { r: rows.length - 1, c: maxC } }) };
    ws['!rows'] = []; ws['!rows'][h] = { hpt: 30 };
    return ws;
  }
  const hdr = (names, keyCols) => names.map((n, i) => ({ v: n, s: (keyCols || []).includes(i) ? XS.headKey : XS.head }));
  const cN = (v, s, z) => ({ v: Math.round(v || 0), z: z || NUMF, s: s || XS.cell });
  const cF = (f, v, s, z) => ({ f, v: v == null || v === '' ? undefined : v, z: z || NUMF, s: s || XS.cell });
  const gv = (a, b) => { const v = E.growth(a, b); return v == null ? '' : Math.round(v * 10000) / 10000; };
  const pctF = (num, den, v, s) => cF(`IF(${den}>0,${num}/${den}-1,"")`, v, s || XS.cell, PCTF);
  const L = (i) => XLSX.utils.encode_col(i);
  const fileName = (kind) => `Target_${S.ctx.M}_${kind}.xlsx`;
  const titleRows = (t) => [[{ v: t, s: XS.title }], [{ v: `Tháng ${fm(S.ctx.M)} · M-1 ${fm(S.ctx.M1)} · L3M ${S.ctx.L3M.map(fm).join(', ')} · LY ${fm(S.ctx.LY)} · Ô vàng cột Adjust sửa tay được, các cột còn lại tự tính lại.`, s: XS.note }], []];

  /* ---- Area: chi tiết (Area × SKU) + tổng quan (theo Area) + kiểm tra theo SKU ---- */
  function areaBook(wb) {
    const H0 = 3; // 3 dòng tiêu đề trước bảng
    const rows = S.areaRows.slice().sort((a, b) => coll.compare(a.area, b.area) || (b.split - a.split));
    // A Area B SKU C Split D Adjust E Final F CP G Ecom H MONT I Tổng J M-1 K L3M L LY M-O growth P HL/Case Q Tổng HL
    const det = titleRows('Chi tiết Target Area × SKU');
    det.push(hdr(['Area', 'ShortCode', 'Target Split', 'Adjust (+/-)', 'Target GT', 'MONT', 'Ecom', 'CP', 'Target Area tổng', 'Target M-1', 'SO L3M', 'SO LY', 'vs M-1', 'vs L3M', 'vs LY', 'HL/Case', 'Target Area tổng (HL)'], [8]));
    const r0 = H0 + 2; // dòng Excel đầu tiên có số
    rows.forEach((r, i) => {
      const R = r0 + i, adj = aAdj(r), fin = r.split + adj, tot = fin + r.cp + r.ecom + r.mont, f = E.hlOf(S.ctx, r.sku);
      det.push([{ v: r.area, s: XS.text }, { v: r.sku, s: XS.bold }, cN(r.split), cN(adj, XS.adj, ADJF), cF(`C${R}+D${R}`, fin, XS.fin), cN(r.mont, XS.co), cN(r.ecom, XS.co), cN(r.cp, XS.co), cF(`E${R}+F${R}+G${R}+H${R}`, tot, XS.bold),
        cN(r.t1), { v: r.l3m || 0, z: NUMF, s: XS.cell }, r.ly == null ? '' : cN(r.ly), pctF(`I${R}`, `J${R}`, gv(tot, r.t1)), pctF(`I${R}`, `K${R}`, gv(tot, r.l3m)), pctF(`I${R}`, `L${R}`, gv(tot, r.ly)),
        { v: f, z: '0.0000', s: XS.cell }, cF(`I${R}*P${R}`, tot * f, XS.cell, HLF)]);
    });
    const rL = r0 + rows.length - 1; const rng = (c) => `ChiTiet_Area!$${c}$${r0}:$${c}$${rL}`;
    // tổng quan theo Area
    const areas = [...new Set(rows.map((r) => r.area))];
    const sum = titleRows('Tổng quan Target theo Area');
    sum.push(hdr(['Area', 'Target Split', 'Adjust (+/-)', 'Target GT', 'MONT', 'Ecom', 'CP', 'Target Area tổng', 'Target M-1', 'SO L3M', 'SO LY', 'vs M-1', 'vs L3M', 'vs LY', 'Target Area tổng (HL)'], [7]));
    const map = { B: 'C', C: 'D', D: 'E', E: 'F', F: 'G', G: 'H', H: 'I', I: 'J', J: 'K', K: 'L', O: 'Q' };
    const cols = ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K'];
    areas.forEach((a, i) => {
      const R = r0 + i; const row = [{ v: a, s: XS.bold }];
      cols.forEach((c) => row.push(cF(`SUMIFS(${rng(map[c])},${rng('A')},$A${R})`, undefined, c === 'H' ? XS.bold : c === 'C' ? XS.adj : 'EFG'.includes(c) ? XS.co : XS.cell, c === 'C' ? ADJF : NUMF)));
      row.push(pctF(`H${R}`, `I${R}`), pctF(`H${R}`, `J${R}`), pctF(`H${R}`, `K${R}`), cF(`SUMIFS(${rng('Q')},${rng('A')},$A${R})`, undefined, XS.cell, HLF));
      sum.push(row);
    });
    const T = r0 + areas.length; const tr = [{ v: 'Tổng Region', s: XS.tot }];
    cols.forEach((c) => tr.push(cF(`SUM(${c}${r0}:${c}${T - 1})`, undefined, XS.tot, c === 'C' ? ADJF : NUMF)));
    tr.push(pctF(`H${T}`, `I${T}`, '', XS.tot), pctF(`H${T}`, `J${T}`, '', XS.tot), pctF(`H${T}`, `K${T}`, '', XS.tot), cF(`SUM(O${r0}:O${T - 1})`, undefined, XS.tot, HLF));
    sum.push(tr);
    // kiểm tra theo SKU: tổng Target Area tổng phải bằng Target Region
    const reg = regionSkus(); const skus = Object.keys(reg).filter((x) => reg[x]).sort((a, b) => reg[b] - reg[a]);
    const chk = titleRows('Kiểm tra tổng theo SKU (Lệch phải bằng 0)');
    chk.push(hdr(['ShortCode', 'Target Region', 'Tổng Target Area', 'Lệch', 'Tổng Adjust']));
    skus.forEach((x, i) => { const R = r0 + i; chk.push([{ v: x, s: XS.bold }, cN(reg[x]), cF(`SUMIFS(${rng('I')},${rng('B')},$A${R})`), cF(`C${R}-B${R}`, undefined, XS.bold, ADJF), cF(`SUMIFS(${rng('D')},${rng('B')},$A${R})`, undefined, XS.cell, ADJF)]); });
    const CT = r0 + skus.length; chk.push([{ v: 'Tổng', s: XS.tot }, ...['B', 'C', 'D', 'E'].map((c) => cF(`SUM(${c}${r0}:${c}${CT - 1})`, undefined, XS.tot, c === 'B' || c === 'C' ? NUMF : ADJF))]);
    XLSX.utils.book_append_sheet(wb, sheetOf(sum, [12, 12, 11, 12, 9, 9, 9, 15, 12, 13, 11, 9, 9, 9, 15], H0), 'TongQuan_Area');
    XLSX.utils.book_append_sheet(wb, sheetOf(det, [10, 11, 12, 11, 12, 9, 9, 9, 15, 12, 13, 11, 9, 9, 9, 9, 15], H0), 'ChiTiet_Area');
    XLSX.utils.book_append_sheet(wb, sheetOf(chk, [11, 13, 15, 10, 12], H0), 'KiemTra_SKU');
  }

  /* ---- Distributor: chi tiết (NPP × SKU) + tổng quan (theo NPP, có tổng Area) + kiểm tra Area × SKU ---- */
  function nppBook(wb) {
    const H0 = 3; const r0 = H0 + 2;
    const rows = S.nppRows.slice();
    // A Area B NPP C Name D SKU E Split F Adjust G Final H CP I Ecom J MONT K Tổng L M-1 M L3M N LY O-Q growth R HL/Case S Tổng HL
    const det = titleRows('Chi tiết Target Distributor × SKU');
    det.push(hdr(['Area', 'NPP', 'Distributor_Name', 'ShortCode', 'Target Split', 'Adjust (+/-)', 'Target GT', 'MONT', 'Ecom', 'CP', 'Target NPP tổng', 'Target M-1', 'SO L3M', 'SO LY', 'vs M-1', 'vs L3M', 'vs LY', 'HL/Case', 'Target NPP tổng (HL)'], [10]));
    rows.forEach((r, i) => {
      const R = r0 + i, adj = nAdj(r), fin = r.split + adj, tot = fin + r.cp + r.ecom + (r.mont || 0), f = E.hlOf(S.ctx, r.sku);
      det.push([{ v: r.area, s: XS.text }, { v: r.npp, s: XS.text }, { v: r.name, s: XS.text }, { v: r.sku, s: XS.bold }, cN(r.split), cN(adj, XS.adj, ADJF), cF(`E${R}+F${R}`, fin, XS.fin), cN(r.mont, XS.co), cN(r.ecom, XS.co), cN(r.cp, XS.co), cF(`G${R}+H${R}+I${R}+J${R}`, tot, XS.bold),
        cN(r.t1), { v: r.l3m || 0, z: NUMF, s: XS.cell }, r.ly == null ? '' : cN(r.ly), pctF(`K${R}`, `L${R}`, gv(tot, r.t1)), pctF(`K${R}`, `M${R}`, gv(tot, r.l3m)), pctF(`K${R}`, `N${R}`, gv(tot, r.ly)),
        { v: f, z: '0.0000', s: XS.cell }, cF(`K${R}*R${R}`, tot * f, XS.cell, HLF)]);
    });
    const rL = r0 + rows.length - 1; const rng = (c) => `ChiTiet_NPP!$${c}$${r0}:$${c}$${rL}`;
    const sum = titleRows('Tổng quan Target theo Distributor');
    sum.push(hdr(['Area', 'NPP', 'Target Split', 'Adjust (+/-)', 'Target GT', 'MONT', 'Ecom', 'CP', 'Target NPP tổng', 'Target M-1', 'SO L3M', 'SO LY', 'vs M-1', 'vs L3M', 'vs LY', 'Target NPP tổng (HL)'], [8]));
    const map = { C: 'E', D: 'F', E: 'G', F: 'H', G: 'I', H: 'J', I: 'K', J: 'L', K: 'M', L: 'N', P: 'S' };
    const cols = ['C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L'];
    let R = r0;
    const addRow = (lab, crit, style) => {
      const row = [{ v: lab[0], s: style || XS.text }, { v: lab[1], s: style || XS.text }];
      cols.forEach((c) => row.push(cF(`SUMIFS(${rng(map[c])},${crit})`, undefined, style || (c === 'I' ? XS.bold : c === 'D' ? XS.adj : 'FGH'.includes(c) ? XS.co : XS.cell), c === 'D' ? ADJF : NUMF)));
      row.push(pctF(`I${R}`, `J${R}`, '', style), pctF(`I${R}`, `K${R}`, '', style), pctF(`I${R}`, `L${R}`, '', style), cF(`SUMIFS(${rng('S')},${crit})`, undefined, style || XS.cell, HLF));
      sum.push(row); R++;
    };
    [...new Set(rows.map((r) => r.area))].forEach((a) => {
      [...new Set(rows.filter((r) => r.area === a).map((r) => r.npp))].forEach((n) => addRow([a, n], `${rng('A')},"${a}",${rng('B')},"${n}"`));
      addRow([a, 'Tổng Area'], `${rng('A')},"${a}"`, XS.sub);
    });
    addRow(['Tổng Region', ''], `${rng('A')},"<>"`, XS.tot);
    // kiểm tra Area × SKU: tổng Target GT các NPP phải bằng Target GT Area
    const t = S.nppTargets || {}; const keys = Object.keys(t).filter((k) => t[k]).sort(coll.compare);
    const chk = titleRows('Kiểm tra Target GT NPP theo Area × SKU (Lệch phải bằng 0)');
    chk.push(hdr(['Area', 'ShortCode', 'Target GT', 'Tổng NPP', 'Lệch', 'Tổng Adjust NPP']));
    keys.forEach((k, i) => { const [a, x] = k.split('\t'); const RR = r0 + i; chk.push([{ v: a, s: XS.text }, { v: x, s: XS.bold }, cN(t[k]), cF(`SUMIFS(${rng('G')},${rng('A')},$A${RR},${rng('D')},$B${RR})`), cF(`D${RR}-C${RR}`, undefined, XS.bold, ADJF), cF(`SUMIFS(${rng('F')},${rng('A')},$A${RR},${rng('D')},$B${RR})`, undefined, XS.cell, ADJF)]); });
    XLSX.utils.book_append_sheet(wb, sheetOf(sum, [12, 11, 12, 11, 12, 9, 9, 9, 15, 12, 13, 11, 9, 9, 9, 15], H0), 'TongQuan_NPP');
    XLSX.utils.book_append_sheet(wb, sheetOf(det, [10, 8, 30, 11, 12, 11, 12, 9, 9, 9, 15, 12, 13, 11, 9, 9, 9, 9, 15], H0), 'ChiTiet_NPP');
    XLSX.utils.book_append_sheet(wb, sheetOf(chk, [10, 11, 15, 18, 10, 14], H0), 'KiemTra_AreaSKU');
  }
  /* Tổng quan theo Area dựng từ ChiTiet_NPP (dùng cho file Xuất Distributor) */
  function areaSumFromNpp(wb) {
    const H0 = 3, r0 = H0 + 2; const rL = r0 + S.nppRows.length - 1; const rng = (c) => `ChiTiet_NPP!$${c}$${r0}:$${c}$${rL}`;
    const sum = titleRows('Tổng quan Target theo Area');
    sum.push(hdr(['Area', 'Target Split', 'Adjust (+/-)', 'Target GT', 'MONT', 'Ecom', 'CP', 'Target Area tổng', 'Target M-1', 'SO L3M', 'SO LY', 'vs M-1', 'vs L3M', 'vs LY', 'Target Area tổng (HL)'], [7]));
    const map = { B: 'E', C: 'F', D: 'G', E: 'H', F: 'I', G: 'J', H: 'K', I: 'L', J: 'M', K: 'N', O: 'S' };
    const cols = ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K'];
    const areas = [...new Set(S.nppRows.map((r) => r.area))];
    areas.forEach((a, i) => {
      const R = r0 + i; const row = [{ v: a, s: XS.bold }];
      cols.forEach((c) => row.push(cF(`SUMIFS(${rng(map[c])},${rng('A')},$A${R})`, undefined, c === 'H' ? XS.bold : c === 'C' ? XS.adj : 'EFG'.includes(c) ? XS.co : XS.cell, c === 'C' ? ADJF : NUMF)));
      row.push(pctF(`H${R}`, `I${R}`), pctF(`H${R}`, `J${R}`), pctF(`H${R}`, `K${R}`), cF(`SUMIFS(${rng('S')},${rng('A')},$A${R})`, undefined, XS.cell, HLF));
      sum.push(row);
    });
    const T = r0 + areas.length; const tr = [{ v: 'Tổng Region', s: XS.tot }];
    cols.forEach((c) => tr.push(cF(`SUM(${c}${r0}:${c}${T - 1})`, undefined, XS.tot, c === 'C' ? ADJF : NUMF)));
    tr.push(pctF(`H${T}`, `I${T}`, '', XS.tot), pctF(`H${T}`, `J${T}`, '', XS.tot), pctF(`H${T}`, `K${T}`, '', XS.tot), cF(`SUM(O${r0}:O${T - 1})`, undefined, XS.tot, HLF));
    sum.push(tr);
    XLSX.utils.book_append_sheet(wb, sheetOf(sum, [12, 12, 11, 12, 9, 9, 9, 15, 12, 13, 11, 9, 9, 9, 15], H0), 'TongQuan_Area');
  }
  function exportLevel(level) {
    const wb = XLSX.utils.book_new();
    if (level === 'area') areaBook(wb); else { areaSumFromNpp(wb); nppBook(wb); }
    XLSX.writeFile(wb, fileName(level === 'area' ? 'Area' : 'Distributor'));
    toast('Đã xuất file Excel');
  }
  function exportAll() {
    const c = S.ctx; const wb = XLSX.utils.book_new();
    if (S.areaRows.length && !(S.viewer && S.user && S.user.role === 'ASM')) areaBook(wb);
    if (S.nppRows.length) nppBook(wb);
    if (S.areaRows.length && !(S.viewer && S.user && S.user.role === 'ASM')) {
      // định dạng upload Item_Code × Area, Final lấy theo công thức từ ChiTiet_Area
      const areas = [...new Set(S.areaRows.map((r) => r.area))]; const skus = [...new Set(S.areaRows.map((r) => r.sku))].sort(coll.compare);
      const n = S.areaRows.length; const rng = (cc) => `ChiTiet_Area!$${cc}$5:$${cc}$${4 + n}`;
      const hd = ['Item_Code', 'GAP_Item']; areas.forEach((a) => hd.push(a + '\nSystem_Target', a + '\nFinal_Target', a + '\nGAP_Target'));
      const up = [hdr(hd)];
      skus.forEach((x, i) => { const R = i + 2; const row = [{ v: x, s: XS.bold }, cN(0)]; areas.forEach((a, j) => { const r = S.areaRows.find((y) => y.area === a && y.sku === x); const fin = r ? aTot(r) : 0; const sys = r ? (r.input != null ? r.input : fin) : 0; const cs = L(2 + j * 3), cf = L(3 + j * 3);
        row.push(cN(sys), cF(`SUMIFS(${rng('I')},${rng('A')},"${a}",${rng('B')},$A${R})`, fin, XS.bold), cF(`${cf}${R}-${cs}${R}`, fin - sys, XS.cell, ADJF)); }); up.push(row); });
      XLSX.utils.book_append_sheet(wb, sheetOf(up, [11, 9].concat(areas.flatMap(() => [13, 13, 11]))), 'Area_Upload');
    }
    if (!S.viewer && S.coRows.length) {
      const coA = [hdr(['Area', 'NPP', 'Distributor_Name', 'ShortCode', 'L3M MONT', 'L3M Ecom', 'L3M CP', 'MONT', 'Ecom', 'CP', 'Tổng MONT + Ecom + CP'])];
      S.coRows.filter((r) => coTot(K(r.npp, r.sku)) || r.refCp || r.refEcom || r.refMont).forEach((r, i) => { const v = coOf(r.npp, r.sku), R = i + 2; coA.push([{ v: r.area, s: XS.text }, { v: r.npp, s: XS.text }, { v: c_name(r.npp), s: XS.text }, { v: r.sku, s: XS.bold }, cN(r.refMont), cN(r.refEcom), cN(r.refCp), cN(v.mont, XS.co), cN(v.ecom, XS.adj), cN(v.cp, XS.adj), cF(`H${R}+I${R}+J${R}`, v.cp + v.ecom + v.mont, XS.bold)]); });
      XLSX.utils.book_append_sheet(wb, sheetOf(coA, [10, 8, 30, 11, 11, 11, 11, 10, 10, 10, 18]), 'Company_Office_MONT');
    }
    const info = [['Target Setting Tool'], ['Tháng chia', fm(c.M)], ['M-1', fm(c.M1)], ['L3M', c.L3M.map(fm).join(', ')], ['LY', fm(c.LY)], ['Segment loại khỏi tỷ trọng', $('#optSegment').value], ['Outlet Ecom', $('#optKeep').value], ['Gộp NPP', $('#optMap').value], ['File MONT', S.raw.montName || '–'], ['Nguồn Target Area cho NPP', S.viewer ? 'Bản phát hành trên máy chủ' : S.src === 'file' ? 'File: ' + (S.raw.areaName || '') + ' (trừ CP + Ecom + MONT)' : 'Thẻ Target Area (Target GT)'], ['Lưu ý', 'Sửa Adjust ở sheet ChiTiet: Target GT, Target tổng, tỷ lệ và sheet TongQuan tự tính lại. Chia lại NPP theo Area mới cần làm trên tool.'], [], ['Developed by Ta Thi Thu Minh']];
    XLSX.utils.book_append_sheet(wb, sheetOf(info.map((r, i) => r.map((v) => ({ v, s: i === 0 ? XS.title : XS.text }))), [28, 70]), 'Thong_tin');
    wb.Workbook = { CalcPr: { fullCalcOnLoad: true } };
    XLSX.writeFile(wb, fileName('ToanBo'));
    toast('Đã xuất file Excel');
  }
  function exportTemplate() {
    const aoa = [['Area', 'NPP', 'Distributor_Name', 'ShortCode', 'CP', 'Ecom', 'L3M CP (tham khảo)', 'L3M Ecom (tham khảo)']];
    S.coRows.forEach((r) => { const v = coOf(r.npp, r.sku); aoa.push([r.area, r.npp, c_name(r.npp), r.sku, v.cp || null, v.ecom || null, Math.round(r.refCp), Math.round(r.refEcom)]); });
    const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), 'CP_Ecom');
    XLSX.writeFile(wb, `CP_Ecom_${S.ctx.M}.xlsx`);
  }


  /* ---------- lưu source theo tháng (IndexedDB trên trình duyệt) ---------- */
  const DBN = 'target-area-distributor', ST = 'months';
  let dbp = null;
  function db() {
    if (dbp) return dbp;
    dbp = new Promise((res, rej) => {
      if (!window.indexedDB) return rej(new Error('Trình duyệt không hỗ trợ lưu dữ liệu'));
      const r = indexedDB.open(DBN, 1);
      r.onupgradeneeded = () => r.result.createObjectStore(ST, { keyPath: 'month' });
      r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
    });
    return dbp;
  }
  const tx = (mode, fn) => db().then((d) => new Promise((res, rej) => { const t = d.transaction(ST, mode); const st = t.objectStore(ST); const q = fn(st); t.oncomplete = () => res(q && q.result); t.onerror = () => rej(t.error); }));
  const dbGet = (m) => tx('readonly', (st) => st.get(m));
  const dbAll = () => tx('readonly', (st) => st.getAll());
  const dbPut = (rec) => tx('readwrite', (st) => st.put(rec));
  const dbDel = (m) => tx('readwrite', (st) => st.delete(m));

  function settings() { return { regionKind: $('#optRegionKind').value, areaKind: $('#optAreaKind').value, segment: $('#optSegment').value, keep: $('#optKeep').value, map: $('#optMap').value, montSku: $('#optMontSku').value, montBase2: $('#optMontBase').checked, hot: $('#optHot').value, src: S.src }; }
  function record() {
    const R = S.raw;
    return { month: S.month, savedAt: Date.now(),
      files: { region: R.regionAoa ? { name: R.regionName, aoa: R.regionAoa } : null, m1: R.m1 ? { name: R.m1Name, data: R.m1 } : null,
        so: R.so ? { name: R.soName, data: R.so } : null, area: R.areaAoa ? { name: R.areaName, aoa: R.areaAoa } : null, mont: R.mont ? { name: R.montName, data: R.mont } : null, tip: R.tip ? { name: R.tipName, data: R.tip } : null, mdm: R.mdm ? { name: R.mdmName, data: R.mdm } : null, co: R.coName || null },
      co: S.co, areaAdj: S.areaAdj, nppAdj: S.nppAdj, outAdj: S.outAdj, settings: settings() };
  }
  let saveT = null;
  function scheduleSave() {
    if (S.viewer || !S.month || S.loading) return;
    clearTimeout(saveT); $('#saveStatus').textContent = 'Đang lưu…';
    saveT = setTimeout(() => {
      const hasAny = S.raw.regionAoa || S.raw.m1 || S.raw.so || S.raw.areaAoa || S.raw.mont || S.raw.tip || S.raw.mdm || Object.keys(S.co).length;
      if (!hasAny) { $('#saveStatus').textContent = `Tháng ${fm(S.month)} chưa có source`; return; }
      dbPut(record()).then(() => { $('#saveStatus').textContent = `Đã lưu source tháng ${fm(S.month)} lúc ${new Date().toLocaleTimeString('vi-VN', { hour: '2-digit', minute: '2-digit' })}`; renderSaved(); })
        .catch((e) => { $('#saveStatus').textContent = 'Không lưu được: ' + e.message; });
    }, 700);
  }
  function applyRecord(rec) {
    const f = rec ? rec.files : {};
    S.raw = {};
    if (f.region) { S.raw.regionAoa = f.region.aoa; S.raw.regionName = f.region.name; }
    if (f.m1) { S.raw.m1 = f.m1.data; S.raw.m1Name = f.m1.name; }
    if (f.so) { S.raw.so = f.so.data; S.raw.soName = f.so.name; }
    if (f.area) { S.raw.areaAoa = f.area.aoa; S.raw.areaName = f.area.name; }
    if (f.mont) { S.raw.mont = f.mont.data; S.raw.montName = f.mont.name; }
    if (f.tip) { S.raw.tip = f.tip.data; S.raw.tipName = f.tip.name; }
    if (f.mdm) { S.raw.mdm = f.mdm.data; S.raw.mdmName = f.mdm.name; }
    if (f.co) S.raw.coName = f.co;
    S.co = (rec && rec.co) || {}; S.areaAdj = (rec && rec.areaAdj) || {}; S.nppAdj = (rec && rec.nppAdj) || {}; S.outAdj = (rec && rec.outAdj) || {};
    const st = rec && rec.settings;
    if (st) {
      $('#optRegionKind').value = st.regionKind; $('#optAreaKind').value = st.areaKind; $('#optSegment').value = st.segment; $('#optKeep').value = st.keep; $('#optMap').value = st.map; if (st.montSku != null) $('#optMontSku').value = st.montSku; $('#optMontBase').checked = st.montBase2 != null ? !!st.montBase2 : true; if (st.hot) $('#optHot').value = st.hot;
      S.src = st.src || 'tab'; $('#srcToggle').checked = S.src === 'file';
    }
    labelM1(); labelSO(); labelMdm();
    if (S.raw.coName) $('#sCO').textContent = `${S.raw.coName} · ${Object.keys(S.co).length} dòng NPP × SKU`;
  }
  function setMonth(m, load) {
    S.month = m; $('#monthM').value = m ? `${Math.floor(m / 100)}-${String(m % 100).padStart(2, '0')}` : '';
    try { localStorage.setItem('tad_last_month', String(m)); } catch (e) { /* bỏ qua */ }
    if (!load) { scheduleSave(); return Promise.resolve(); }
    S.loading = true; const nppKeep = S.nppAdj, areaKeep = S.areaAdj;
    return dbGet(m).catch(() => null).then((rec) => {
      applyRecord(rec); S.loading = false; S.recSavedAt = rec ? rec.savedAt : 0;
      // recompute giữ Adjust đã lưu
      recompute(); S.areaAdj = rec ? rec.areaAdj || {} : {}; S.nppAdj = rec ? rec.nppAdj || {} : {}; S.outAdj = rec ? rec.outAdj || {} : {};
      computeArea(); computeNpp(); renderAll(); void nppKeep; void areaKeep;
      $('#saveStatus').textContent = rec ? `Đã mở source tháng ${fm(m)} (lưu lúc ${new Date(rec.savedAt).toLocaleString('vi-VN')})` : `Tháng ${fm(m)} chưa có source, nạp file để bắt đầu`;
    });
  }
  function monthNote() {
    const el = $('#monthNote'); const c = S.ctx;
    if (!S.month) { el.className = 'muted small month-note'; el.textContent = 'Chọn tháng M (hoặc nạp file Target M-1, tool tự chọn tháng kế tiếp). Source của mỗi tháng được lưu trên trình duyệt này.'; return; }
    let t = `M-1: ${fm(E.prevMonth(S.month))} · LY: ${fm(S.month - 100)}`; let warn = false;
    if (c) t += ` · L3M: ${c.L3M.map(fm).join(', ')}${c.hasLY ? '' : ' · chưa có Sale Out cùng kỳ'}`;
    if (S.raw.m1 && S.raw.m1.month !== E.prevMonth(S.month)) { t += ` · Lưu ý: file Target M-1 đang là tháng ${fm(S.raw.m1.month)}, khác M-1.`; warn = true; }
    if (c && c.L3M.length < 3) { t += ' · File Sale Out chưa đủ 3 tháng trước M-1.'; warn = true; }
    el.className = 'small month-note ' + (warn ? 'warn' : 'muted'); el.textContent = t;
  }
  function renderSaved() {
    dbAll().then((list) => {
      list.sort((a, b) => b.month - a.month);
      $('#savedWrap').hidden = !list.length; if (!list.length) return;
      const nm = (x) => (x && x.name ? esc(x.name) : '<span class="muted">–</span>');
      $('#savedTbl').innerHTML = `<thead><tr><th class="l">Tháng</th><th class="l">Target Region</th><th class="l">Target M-1</th><th class="l">Sale Out</th><th class="l">File Target Area</th><th>CP/Ecom</th><th class="l">Lưu lúc</th><th></th></tr></thead><tbody>` +
        list.map((r) => `<tr class="${r.month === S.month ? 'cur' : ''}"><td class="l"><b>${fm(r.month)}</b></td><td class="l">${nm(r.files.region)}</td><td class="l">${nm(r.files.m1)}</td><td class="l">${nm(r.files.so)}</td><td class="l">${nm(r.files.area)}</td><td>${Object.keys(r.co || {}).length} dòng</td><td class="l">${new Date(r.savedAt).toLocaleString('vi-VN')}</td>
          <td class="l"><button class="btn ghost sm" data-open="${r.month}" ${r.month === S.month ? 'disabled' : ''}>Mở</button> <button class="btn ghost sm del" data-del="${r.month}">Xoá</button></td></tr>`).join('') + '</tbody>';
    }).catch(() => { $('#savedWrap').hidden = true; });
  }


  /* ---------- máy chủ: đăng nhập, phát hành, đồng bộ ---------- */
  const serverUrl = () => ($('#optServer').value.trim() || (window.TST_CONFIG && window.TST_CONFIG.serverUrl) || '');
  async function api(action, body) {
    const url = serverUrl(); if (!url) throw new Error('Chưa cấu hình link máy chủ (Thiết lập nguyên tắc chia → Link máy chủ)');
    const res = await fetch(url, { method: 'POST', body: JSON.stringify(Object.assign({ action, token: S.token }, body || {})) });
    const j = await res.json();
    if (!j.ok) { if (/đăng nhập/i.test(j.error || '') && action !== 'login') { logout(true); } throw new Error(j.error || 'Lỗi máy chủ'); }
    return j;
  }
  function saveSession() { try { if (S.token) localStorage.setItem('tad_session', JSON.stringify({ token: S.token, user: S.user })); else localStorage.removeItem('tad_session'); } catch (e) { /* bỏ qua */ } }
  function renderAcct() {
    const u = S.user;
    $('#acct').innerHTML = u ? `<span class="who"><b>${esc(u.name)}</b> · ${esc(u.role)}${u.areas && u.areas.length ? ' · ' + esc(u.areas.join(', ')) : ''}</span><button class="btn light" id="btnLogout">Đăng xuất</button>` : '<button class="btn light" id="btnLogin">Đăng nhập</button>';
    $('#syncWrap').hidden = !u; $('#vMonthWrap').hidden = !S.viewer; $('#btnLocal').hidden = !(S.adminServer && S.hasLocal);
    if (S.adminServer) $('#saveStatus').textContent = 'Máy này chưa có file gốc: thẻ Target Area / Distributor đang hiển thị bản đã phát hành trên máy chủ. Nạp file bên dưới để tính lại trên máy này.'; $('#srcCard').hidden = !(u && u.role === 'ADMIN'); $('#srvAdmin').hidden = !(u && u.role === 'ADMIN');
    // thẻ theo vai trò
    const show = { co: !S.viewer || S.adminServer, area: !(S.viewer && u.role === 'ASM'), npp: true, outlet: true };
    $$('.tab').forEach((b) => (b.hidden = !show[b.dataset.tab]));
    const cur = $('.tab.on'); if (!cur || cur.hidden) $$('.tab').find((b) => !b.hidden).click();
    syncStatus();
  }
  function syncStatus() {
    const el = $('#syncStat'); if (!el) return; const n = S.dirty.size;
    el.className = 'small' + (n ? ' warn' : ' muted');
    el.textContent = n ? `${n} thay đổi chưa đồng bộ` : S.lastSync ? `Đã đồng bộ ${new Date(S.lastSync).toLocaleTimeString('vi-VN', { hour: '2-digit', minute: '2-digit' })}` : '';
    if (S.viewer && S.pubAt) { el.textContent += (el.textContent ? ' · ' : '') + 'Bản phát hành ' + (() => { const d = new Date(S.pubAt), z = (x) => String(x).padStart(2, '0'); return `${z(d.getHours())}:${z(d.getMinutes())} ${z(d.getDate())}/${z(d.getMonth() + 1)}`; })(); el.title = 'Thời điểm Admin phát hành bản đang xem'; }
  }
  function applyServerAdjust(list) {
    const pend = { AREA: S.areaAdj, NPP: S.nppAdj, OUTLET: S.outAdj };
    S.areaAdj = {}; S.nppAdj = {}; S.outAdj = {}; S.meta = {};
    (list || []).forEach((a) => {
      if (a.level === 'AREA') { const k = K(a.area, a.sku); if (a.value) S.areaAdj[k] = a.value; S.meta['AREA|' + k] = { by: a.by, at: a.at }; }
      else if (a.level === 'OUTLET' || String(a.sku).includes('@')) { const [sku, ...o] = String(a.sku).split('@'); const k = K(a.area, a.npp, sku, o.join('@')); if (a.value) S.outAdj[k] = a.value; S.meta['OUTLET|' + k] = { by: a.by, at: a.at }; }
      else { const k = K(a.area, a.npp, a.sku); if (a.value) S.nppAdj[k] = a.value; S.meta['NPP|' + k] = { by: a.by, at: a.at }; }
    });
    // giữ các ô đang sửa mà chưa đồng bộ
    const dst = { AREA: S.areaAdj, NPP: S.nppAdj, OUTLET: S.outAdj };
    S.dirty.forEach((d) => { const [lv, ...rest] = d.split('|'); const k = rest.join('|'); const src = pend[lv]; if (src && dst[lv]) { if (k in src) dst[lv][k] = src[k]; else delete dst[lv][k]; } });
    S.outStale = true;
  }
  function changesPayload() {
    return [...S.dirty].map((d) => {
      const [lv, ...rest] = d.split('|'); const k = rest.join('|'); const p = k.split('\t');
      if (lv === 'OUTLET') return { level: 'OUTLET', area: p[0], npp: p[1], sku: p[2] + '@' + p[3], value: S.outAdj[k] || 0 };
      return lv === 'AREA' ? { level: 'AREA', area: p[0], sku: p[1], value: S.areaAdj[k] || 0 } : { level: 'NPP', area: p[0], npp: p[1], sku: p[2], value: S.nppAdj[k] || 0 };
    });
  }
  const curMonth = () => (S.viewer ? S.vMonth : S.month);
  async function doSync(quiet) {
    if (!S.user) return; const m = curMonth(); if (!m) return toast('Chưa chọn tháng');
    $('#btnSync').disabled = true; $('#syncStat').textContent = 'Đang đồng bộ…';
    try {
      const changes = changesPayload();
      const j = await api('sync', { month: m, changes });
      S.dirty.clear(); applyServerAdjust(j.adjust); S.lastSync = Date.now();
      computeNpp(); renderAll(); scheduleSave();
      if (!quiet) toast(j.rejected ? `Đã đồng bộ ${j.applied} ô; ${j.rejected} ô ngoài phạm vi quyền bị bỏ qua` : `Đã đồng bộ (${j.applied} ô thay đổi)`);
    } catch (e) { toast('Không đồng bộ được: ' + e.message); }
    finally { $('#btnSync').disabled = false; syncStatus(); }
  }
  function buildSnapshot() {
    const c = S.ctx; const keys = coKeys();
    const t = areaTargetsForNpp() || {};
    const skus = new Set(S.areaRows.map((r) => r.sku).concat(S.nppRows.map((r) => r.sku)));
    const hl = {}; skus.forEach((x) => (hl[x] = E.hlOf(c, x)));
    const names = {}; S.nppRows.forEach((r) => (names[r.npp] = r.name));
    const co = coAllKeys().map((k) => { const [n, sku] = k.split('\t'); const v = coOf(n, sku); return { area: nppArea(n), npp: n, sku, cp: v.cp, ecom: v.ecom, mont: v.mont }; });
    return {
      month: S.month, meta: { M: c.M, M1: c.M1, L3M: c.L3M, LY: c.LY, hasLY: c.hasLY }, hl, active: c.active, nppName: names,
      regionName: regionName(), region: regionSkus(), areaInput: S.raw.region && S.raw.region.format === 'area',
      areaRows: S.areaRows.map((r) => ({ area: r.area, sku: r.sku, input: r.input, split: r.split, t1: r.t1, l3m: r.l3m, ly: r.ly, co: r.co, cp: r.cp, ecom: r.ecom, mont: r.mont, rule: r.rule })),
      plan: E.nppPlan(c, E.areaSkuSet(c, t, keys), keys), co,
      areaFile: S.src === 'file' ? t : null,
      out: outSnapshot(),
    };
  }
  async function doPublish() {
    if (!S.ctx || !S.areaRows.length) return toast('Cần đủ dữ liệu ở thẻ Raw Data trước khi phát hành');
    $('#btnPublish').disabled = true; $('#srvStat').textContent = 'Đang phát hành…';
    try {
      const snap = buildSnapshot();
      await api('publish', { month: S.month, snapshot: snap });
      try { localStorage.setItem('tad_mypub_' + S.month, String(Date.now())); } catch (e) { /* bỏ qua */ }
      // đẩy Adjust đang có ở máy này mà máy chủ chưa có
      const cur = await api('get', { month: S.month }); const has = new Set(cur.adjust.map((a) => a.level + '|' + (a.level === 'AREA' ? K(a.area, a.sku) : K(a.area, a.npp, a.sku))));
      Object.keys(S.areaAdj).forEach((k) => { if (!has.has('AREA|' + k)) S.dirty.add('AREA|' + k); });
      Object.keys(S.nppAdj).forEach((k) => { if (!has.has('NPP|' + k)) S.dirty.add('NPP|' + k); });
      const hasO = new Set(cur.adjust.filter((a) => a.level === 'OUTLET' || String(a.sku).includes('@')).map((a) => { const [sku, ...o] = String(a.sku).split('@'); return K(a.area, a.npp, sku, o.join('@')); }));
      Object.keys(S.outAdj).forEach((k) => { if (!hasO.has(k)) S.dirty.add('OUTLET|' + k); });
      await doSync(true);
      $('#srvStat').textContent = `Đã phát hành tháng ${fm(S.month)} lúc ${new Date().toLocaleTimeString('vi-VN', { hour: '2-digit', minute: '2-digit' })}. RCM/ASM đăng nhập là thấy số mới.`;
      toast('Đã phát hành lên máy chủ');
    } catch (e) { $('#srvStat').textContent = 'Không phát hành được: ' + e.message; }
    finally { $('#btnPublish').disabled = false; }
  }
  /* Giữ Target Area tổng như bản trên máy chủ (bản phát hành + Adjust đã đồng bộ): tính lại Adjust Area */
  async function matchServerTotals() {
    if (!S.ctx || !S.areaRows.length || S.viewer) return toast('Cần dữ liệu ở thẻ Raw Data trên máy này');
    if (!confirm('Tính lại Adjust ở thẻ Target Area để Target Area tổng bằng số trên máy chủ (bản đã phát hành + Adjust đồng bộ gần nhất)? Adjust Area hiện tại trên máy này sẽ bị thay.')) return;
    $('#btnMatch').disabled = true; $('#srvStat').textContent = 'Đang lấy số trên máy chủ…';
    try {
      const j = await api('get', { month: S.month }); const sn = j.snapshot;
      const adjA = {}; let lastAt = null;
      j.adjust.forEach((a) => { if (a.level === 'AREA') { adjA[K(a.area, a.sku)] = a.value; } if (!lastAt || new Date(a.at) > new Date(lastAt)) lastAt = a.at; });
      const old = {}; sn.areaRows.forEach((r) => { const k = K(r.area, r.sku); old[k] = r.split + (adjA[k] || 0) + (r.co || 0); });
      let changed = 0, oldT = 0, newT = 0; const miss = [];
      S.areaRows.forEach((r) => {
        const k = K(r.area, r.sku);
        if (!(k in old)) { if (r.split || r.co) miss.push(k.replace('\t', ' · ')); return; }
        const need = Math.round(old[k] - r.split - r.co); const cur = aAdj(r);
        if (need !== cur) { if (need) S.areaAdj[k] = need; else delete S.areaAdj[k]; S.dirty.add('AREA|' + k); changed++; }
      });
      // SKU có dòng mới (không có trên máy chủ): bù phần chênh vào Area lớn nhất của SKU đó để tổng SKU vẫn bằng Target Region
      const reg = regionSkus(); const fixes = [];
      [...new Set(S.areaRows.map((r) => r.sku))].forEach((sku) => {
        const rs = S.areaRows.filter((r) => r.sku === sku); const R = Math.round(reg[sku] || 0);
        const t = rs.reduce((x, r) => x + aTot(r), 0); const d = Math.round(t - R); if (!d || !R) return;
        const big = rs.filter((r) => K(r.area, r.sku) in old).sort((x, y) => aTot(y) - aTot(x))[0]; if (!big) return;
        const k = K(big.area, sku); const v = aAdj(big) - d; if (v) S.areaAdj[k] = v; else delete S.areaAdj[k]; S.dirty.add('AREA|' + k);
        fixes.push(`${big.area} · ${sku} ${d > 0 ? '−' : '+'}${nf0.format(Math.abs(d))}`);
      });
      Object.values(old).forEach((v) => (oldT += v)); S.areaRows.forEach((r) => (newT += aTot(r)));
      computeNpp(); renderAll(); scheduleSave(); syncStatus();
      $('#srvStat').textContent = `Đã chỉnh ${changed} ô Adjust Area theo bản máy chủ (phát hành ${new Date(j.publishedAt).toLocaleString('vi-VN')}${lastAt ? ', Adjust đồng bộ gần nhất ' + new Date(lastAt).toLocaleString('vi-VN') : ''}). Tổng máy chủ ${nf0.format(oldT)} · tổng hiện tại ${nf0.format(newT)}${miss.length ? ' · Dòng mới (không có trên máy chủ): ' + miss.slice(0, 6).join(', ') : ''}${fixes.length ? ' · Bù để khớp Target Region: ' + fixes.join(', ') : ''}. Kiểm tra rồi bấm Đồng bộ, sau đó Phát hành.`;
    } catch (e) { $('#srvStat').textContent = 'Không lấy được số máy chủ: ' + e.message; }
    finally { $('#btnMatch').disabled = false; }
  }
  async function showLog() {
    $('#mLog').hidden = false; $('#logTbl').innerHTML = '<tbody><tr><td class="l muted">Đang tải…</td></tr></tbody>';
    try {
      const j = await api('log', { month: S.month });
      $('#logTbl').innerHTML = `<thead><tr><th class="l">Thời gian</th><th class="l">Người sửa</th><th class="l">Vai trò</th><th class="l">Cấp</th><th class="l">Area</th><th class="l">NPP</th><th class="l">SKU</th><th>Cũ</th><th>Mới</th></tr></thead><tbody>` +
        (j.log.map((r) => `<tr><td class="l">${new Date(r.time).toLocaleString('vi-VN')}</td><td class="l">${esc(r.user)}</td><td class="l">${esc(r.role)}</td><td class="l">${esc(r.level)}</td><td class="l">${esc(r.area)}</td><td class="l">${esc(r.npp)}</td><td class="l">${esc(r.sku)}</td><td>${fs(+r.old)}</td><td>${fs(+r.value)}</td></tr>`).join('') || '<tr><td colspan="9" class="l muted">Chưa có thay đổi.</td></tr>') + '</tbody>';
    } catch (e) { $('#logTbl').innerHTML = `<tbody><tr><td class="l">${esc(e.message)}</td></tr></tbody>`; }
  }
  /* RCM/ASM: dựng lại từ bản phát hành */
  function viewerCompute() {
    const sn = S.snap;
    if (!sn) { S.ctx = null; S.areaRows = []; S.nppRows = []; renderAll(); return; }
    S.ctx = Object.assign({}, sn.meta, { hl: sn.hl, active: sn.active, nppName: sn.nppName });
    S.co = {}; S.mont = {}; (sn.co || []).forEach((x) => { if (x.cp || x.ecom) S.co[K(x.npp, x.sku)] = { cp: x.cp, ecom: x.ecom }; if (x.mont) S.mont[K(x.npp, x.sku)] = x.mont; });
    S.raw = { region: { format: sn.areaInput ? 'area' : 'region' } };
    $('#period').innerHTML = `Tháng chia <b>${fm(sn.meta.M)}</b> · M-1 ${fm(sn.meta.M1)} · L3M ${fm(sn.meta.L3M[0])}–${fm(sn.meta.L3M[sn.meta.L3M.length - 1])} · LY ${fm(sn.meta.LY)}`;
    computeArea(); computeNpp(); renderAll();
  }
  async function loadViewerMonths(pick) {
    const j = await api('months'); const ms = j.months || [];
    $('#vMonth').innerHTML = ms.map((m) => `<option value="${m.month}">${fm(m.month)}</option>`).join('') || '<option value="">Chưa có tháng phát hành</option>';
    const m = pick && ms.some((x) => x.month === pick) ? pick : ms.length ? ms[0].month : null;
    if (m) { $('#vMonth').value = String(m); await openViewerMonth(m); } else { S.snap = null; viewerCompute(); }
  }
  async function openViewerMonth(m) {
    if (S.dirty.size && !confirm(`Còn ${S.dirty.size} thay đổi chưa đồng bộ. Bỏ qua và mở tháng khác?`)) { $('#vMonth').value = String(S.vMonth); return; }
    toast('Đang tải số tháng ' + fm(m) + '…');
    const j = await api('get', { month: m });
    S.vMonth = m; S.pubAt = j.publishedAt ? new Date(j.publishedAt).getTime() : 0; S.snap = j.snapshot; S.dirty.clear(); applyServerAdjust(j.adjust); S.lastSync = Date.now();
    try { localStorage.setItem('tad_viewer_month', String(m)); } catch (e) { /* bỏ qua */ }
    viewerCompute(); syncStatus();
  }
  function logout(expired) {
    if (!expired && S.dirty.size && !confirm(`Còn ${S.dirty.size} thay đổi chưa đồng bộ. Vẫn đăng xuất?`)) return;
    S.dirty.clear(); S.user = null; S.token = null; saveSession();
    try { if (expired) sessionStorage.setItem('tad_msg', 'Phiên đăng nhập đã hết hạn, vui lòng đăng nhập lại'); } catch (e) { /* bỏ qua */ }
    location.reload();
  }
  function leaveServerView() {
    S.viewer = false; S.adminServer = false; S.snap = null; S.raw = {}; S.co = {}; S.mont = {}; S.areaAdj = {}; S.nppAdj = {}; S.outAdj = {}; S.ctx = null; S._outBase = null;
    $('#vMonthWrap').hidden = true;
  }
  async function pullAdjust() {
    if (!S.user || S.user.role !== 'ADMIN' || S.viewer || !S.month || S.dirty.size) return;
    try { const j = await api('get', { month: S.month }); applyServerAdjust(j.adjust); computeNpp(); renderAll(); S.lastSync = Date.now(); syncStatus(); scheduleSave(); } catch (e) { /* tháng chưa phát hành */ }
  }
  async function afterLogin() {
    S.viewer = S.user.role !== 'ADMIN';
    document.body.classList.remove('locked'); $('#mLogin').hidden = true;
    renderAcct();
    if (!S.viewer && !S.month) {
      let last = null; try { last = +localStorage.getItem('tad_last_month') || null; } catch (e) { /* bỏ qua */ }
      monthNote(); renderSaved(); if (last) await setMonth(last, true); renderSaved();
    }
    // Admin mở ở máy chưa có file gốc: tự mở bản đã phát hành trên máy chủ
    let forceLocal = false; try { forceLocal = sessionStorage.getItem('tad_local') === '1'; } catch (e) { /* bỏ qua */ }
    let newer = null;
    if (!S.viewer && !forceLocal && S.ctx && S.areaRows.length && S.month) {
      try {
        const j0 = await api('months'); const e0 = (j0.months || []).find((x) => x.month === S.month);
        let mine = 0; try { mine = +localStorage.getItem('tad_mypub_' + S.month) || 0; } catch (e) { /* bỏ qua */ }
        if (e0 && e0.at && new Date(e0.at).getTime() > Math.max(S.recSavedAt || 0, mine) + 2 * 60000) newer = e0;
      } catch (e) { /* bỏ qua */ }
    }
    if (!S.viewer && !forceLocal && (newer || !(S.ctx && S.areaRows.length))) {
      try {
        const j = await api('months');
        if (j.months && j.months.length) {
          S.hasLocal = !!newer;
          S.viewer = true; S.adminServer = true; S.raw = {}; S.areaAdj = {}; S.nppAdj = {}; renderAcct();
          let lastV = null; try { lastV = +localStorage.getItem('tad_viewer_month') || null; } catch (e) { /* bỏ qua */ }
          await loadViewerMonths(lastV || S.month);
          renderAcct(); const ta = $('.tab[data-tab=area]'); if (ta) ta.click();
          toast(newer ? 'Máy chủ có bản phát hành mới hơn dữ liệu trên máy này: đang mở bản phát hành' : 'Máy này chưa có file gốc: đang mở bản đã phát hành trên máy chủ');
          return;
        }
      } catch (e) { /* chưa có bản phát hành */ }
    }
    if (S.viewer) {
      S.raw = {}; S.areaAdj = {}; S.nppAdj = {};
      let last = null; try { last = +localStorage.getItem('tad_viewer_month') || null; } catch (e) { /* bỏ qua */ }
      try { await loadViewerMonths(last); } catch (e) { toast(e.message); }
    } else if (S.month) {
      try { const j = await api('get', { month: S.month }); applyServerAdjust(j.adjust); computeNpp(); renderAll(); S.lastSync = Date.now(); syncStatus(); } catch (e) { /* tháng chưa phát hành: giữ số trên máy */ }
    }
  }

  async function checkNewPublish() {
    if (!S.user || !S.viewer || !S.vMonth || document.hidden) return;
    try {
      const j = await api('months'); const e = (j.months || []).find((x) => x.month === S.vMonth);
      if (!e || !e.at || new Date(e.at).getTime() <= (S.pubAt || 0) + 1000) return;
      if (S.dirty.size) return toast('Admin vừa phát hành bản mới. Bấm Đồng bộ để lưu thay đổi, rồi tải lại trang để xem bản mới');
      await openViewerMonth(S.vMonth); toast('Đã tải bản phát hành mới của Admin');
    } catch (e) { /* bỏ qua */ }
  }
  document.addEventListener('visibilitychange', () => { if (!document.hidden) checkNewPublish(); });
  setInterval(checkNewPublish, 5 * 60000);

  /* ---------- 4. TARGET OUTLET ---------- */
  const hotList = () => $('#optHot').value.split(/[,;\s]+/).map((x) => x.trim()).filter(Boolean);
  // MONT theo outlet (hl) sau khi đổi mã SKU và tách SB như buildMont → trọng số chia MONT xuống outlet
  function montOutletRows() {
    const m = S.raw.mont; const c = S.ctx; if (!m || !m.rows || !c) return [];
    const smap = {}; $('#optMontSku').value.split(/[,;\n]/).forEach((p) => { const x = p.split('>').map((y) => y.trim()); if (x[0] && x[1]) smap[x[0]] = x[1]; });
    const reg = regionSkus(); const sbSkus = Object.keys(reg).filter((x) => /^S/.test(x) && x !== 'SB' && reg[x] > 0);
    const sbW = sbSkus.map((x) => reg[x] * E.hlOf(c, x)); const sbT = sbW.reduce((a, b) => a + b, 0);
    const out = [];
    m.rows.forEach((r) => {
      const sku = smap[r.sku] || r.sku;
      if (sku === 'SB' && !reg.SB && sbT > 0) sbSkus.forEach((x, i) => out.push({ outlet: r.outlet, npp: r.npp, sku: x, v: (r.v * sbW[i]) / sbT, name: r.name }));
      else out.push({ outlet: r.outlet, npp: r.npp, sku, v: r.v, name: r.name });
    });
    return out;
  }
  function outBase() {
    if (S.viewer) return S.snap && S.snap.out ? S.snap.out.base : null;
    if (S._outBase) return S._outBase;
    const c = S.ctx; if (!c || !S.raw.so) return null;
    const o = opts();
    S._outBase = E.buildOutBase(S.raw.so, { L3M: c.L3M, LY: c.LY, mapping: o.mapping, segment: o.segment, ecomKeywords: o.ecomKeywords, montOutlets: new Set((S.raw.mont ? S.raw.mont.outlets : []).map(E.idOf)), mont: montOutletRows() });
    return S._outBase;
  }
  function tipNow() {
    if (S.viewer) { const t = S.snap && S.snap.out; return { tip: (t && t.tip) || {}, area: (t && t.tipArea) || {} }; }
    const t = S.raw.tip; const m = S.month; if (!t || !m || !t.byMonth[m]) return { tip: {}, area: {} };
    return { tip: t.byMonth[m], area: t.area };
  }
  // chỉ giữ phần base của các NPP đang chia (gọn bản phát hành)
  function trimBase(b, npps) {
    const keepN = new Set(npps); const ni = new Map(); const npL = []; const oi = new Map(); const oL = []; const si = new Map(); const sL = [];
    const nI = (n) => { let i = ni.get(n); if (i == null) { i = npL.length; npL.push(n); ni.set(n, i); } return i; };
    const oI = (i0) => { let i = oi.get(i0); if (i == null) { i = oL.length; oL.push(b.o[i0]); oi.set(i0, i); } return i; };
    const sI = (x) => { let i = si.get(x); if (i == null) { i = sL.length; sL.push(x); si.set(x, i); } return i; };
    const bb = []; b.b.forEach(([o0, n0, s0, l3, ly]) => { const n = b.npps[n0]; if (keepN.has(n)) bb.push([oI(o0), nI(n), sI(b.skus[s0]), l3, ly]); });
    const mw = []; b.mw.forEach(([o0, n0, s0, w]) => { const n = b.npps[n0]; if (keepN.has(n)) mw.push([oI(o0), nI(n), sI(b.skus[s0]), w]); });
    const hist = {}; const tips = tipNow().tip; Object.keys(tips).forEach((oid) => { if (b.hist[oid]) hist[oid] = b.hist[oid]; });
    return { v: 1, L3M: b.L3M, LY: b.LY, o: oL, npps: npL, skus: sL, b: bb, mw, hist };
  }
  // outlet con SubD (VOS) liên quan: outlet TIP + outlet có Sale Out
  function vosNow(base) {
    if (S.viewer) return (S.snap && S.snap.out && S.snap.out.vos) || {};
    const m = S.raw.mdm; if (!m) return {}; const v = {}; const t = tipNow().tip;
    Object.keys(t).forEach((o) => { if (m.vos[o]) v[o] = m.vos[o]; });
    if (base) base.o.forEach((x) => { if (m.vos[x[0]]) v[x[0]] = m.vos[x[0]]; });
    return v;
  }
  function outSnapshot() {
    const b = outBase(); if (!b) return null; const t = tipNow(); const tb = trimBase(b, [...new Set(S.nppRows.map((r) => r.npp))]);
    return { base: tb, tip: t.tip, tipArea: t.area, hot: hotList(), vos: vosNow(tb) };
  }
  const oAdj = (r) => S.outAdj[K(r.area, r.npp, r.sku, r.outlet)] || 0;
  const oFin = (r) => r.split + oAdj(r);
  function computeOutlet() {
    S.outStale = false; const b = outBase();
    if (!b || !S.nppRows.length) { S.outRes = null; S.outRows = []; return; }
    const targets = S.nppRows.map((r) => ({ area: r.area, npp: r.npp, sku: r.sku, gt: nFin(r), mont: r.mont || 0, ecom: r.ecom || 0, cp: r.cp || 0 }));
    const t = tipNow(); const hot = S.viewer && S.snap && S.snap.out && S.snap.out.hot ? S.snap.out.hot : hotList();
    S.outRes = E.splitOutlet(b, targets, t.tip, t.area, { hot, vos: vosNow(b) });
    S.outRows = S.outRes.rows;
    const w = {}; S.outRows.forEach((r) => { w[r.sku] = (w[r.sku] || 0) + r.split; });
    S.outRows.sort((a, b2) => coll.compare(a.area, b2.area) || coll.compare(a.npp, b2.npp) || (w[b2.sku] - w[a.sku]) || coll.compare(a.sku, b2.sku) || (b2.split - a.split) || (b2.l3m - a.l3m));
  }
  const CHS = ['GT', 'MONT', 'Ecom', 'CP'];
  function outFilter() {
    const F = { a: $('#outFiltA').value, n: $('#outFiltN').value, c: $('#outFiltC').value, s: $('#outSku').value, t: $('#outTip').value, q: $('#outQ').value.trim().toLowerCase() };
    return { F, fn: (r) => (!F.a || r.area === F.a) && (!F.n || r.npp === F.n) && (!F.c || r.ch === F.c) && (!F.s || r.sku === F.s) && (!F.t || (F.t === '1' ? r.tip > 0 : !r.tip)) && (!F.q || r.outlet.toLowerCase().includes(F.q) || String(r.name || '').toLowerCase().includes(F.q)) };
  }
  function outChecks() {
    // tổng outlet theo NPP × SKU phải bằng Target NPP tổng (Adjust outlet về 0)
    const fin = {}, adj = {}; S.outRows.forEach((r) => { const k = K(r.npp, r.sku); fin[k] = (fin[k] || 0) + oFin(r); adj[k] = (adj[k] || 0) + oAdj(r); });
    const un = {}; (S.outRes ? S.outRes.unassigned : []).forEach((x) => { const k = K(x.npp, x.sku); un[k] = (un[k] || 0) + x.v; });
    const bad = []; S.nppRows.forEach((r) => { const k = K(r.npp, r.sku); const T = Math.round(nTot(r)); const d = Math.round((fin[k] || 0) + (un[k] || 0) - T); if (d) bad.push({ npp: r.npp, sku: r.sku, d, adj: adj[k] || 0 }); });
    return bad;
  }
  function renderOutlet(force) {
    const pane = $('#pane-outlet'); if (!pane.classList.contains('on') && !force) { S.outStale = true; return; }
    if (S.outStale || !S.outRes || !force) { if (S.outStale || !S.outRes) computeOutlet(); }
    const res = S.outRes;
    if (!res) {
      $('#outTot').innerHTML = ''; $('#outSum').innerHTML = ''; $('#outTipTbl').innerHTML = ''; $('#outDet').innerHTML = ''; $('#outMore').innerHTML = ''; $('#outAlert').hidden = true;
      $('#outLead').textContent = S.viewer ? 'Bản phát hành này chưa có dữ liệu outlet. Admin cần phát hành lại sau khi cập nhật tool.' : 'Cần Sale Out và Target Distributor để chia xuống outlet. Nạp thêm file Target TIP (tuỳ chọn) ở thẻ 1. Raw Data.';
      return;
    }
    $('#outLead').textContent = '';
    const { F, fn: keep } = outFilter();
    fillSelect('#outFiltA', [...new Set(S.outRows.map((r) => r.area))].sort(coll.compare));
    fillSelect('#outFiltN', [...new Set(S.outRows.filter((r) => !F.a || r.area === F.a).map((r) => r.npp))].sort(coll.compare));
    fillSelect('#outSku', skuOrder(S.outRows.map((r) => ({ sku: r.sku, split: r.split, t1: 0 }))));
    const rows = S.outRows.filter(keep);
    // tổng: theo NPP
    const sm = (rs) => { const o = { split: 0, adj: 0, fin: 0, l3m: 0, ly: 0, n: new Set() }; rs.forEach((r) => { const x = (v) => u(v, r.sku); o.split += x(r.split); o.adj += x(oAdj(r)); o.fin += x(oFin(r)); o.l3m += x(r.l3m); o.ly += x(r.ly); if (oFin(r)) o.n.add(r.outlet); }); return o; };
    const chip = (name, o, main) => `<div class="tchip${main ? ' main' : ''}"><div class="n">${esc(name)}</div><div class="v">${fn(o.fin)}</div><div class="d"><div class="adjl">${nf0.format(o.n.size)} outlet${Math.round(o.adj) ? ` · Adjust ${fs(o.adj)}` : ''}</div><div class="gl"><span>vs L3M</span><b class="${(E.growth(o.fin, o.l3m) || 0) < 0 ? 'dn' : 'up'}">${fp(E.growth(o.fin, o.l3m))}</b></div><div class="gl"><span>vs LY</span><b class="${(E.growth(o.fin, o.ly) || 0) < 0 ? 'dn' : 'up'}">${fp(E.growth(o.fin, o.ly))}</b></div></div></div>`;
    const npps = [...new Set(rows.map((r) => r.npp))];
    const tEl = $('#outTot'); tEl.style.gridTemplateColumns = `repeat(${npps.length + 1}, minmax(140px, 1fr))`;
    tEl.innerHTML = chip('Total Target Outlet', sm(rows), true) + npps.map((n) => chip(n, sm(rows.filter((r) => r.npp === n)))).join('');
    // cảnh báo
    const bad = outChecks().filter((x) => (!F.n || x.npp === F.n) && (!F.s || x.sku === F.s)); const tips = res.tips.filter((t) => (!F.a || t.area === F.a));
    const short = tips.filter((t) => !t.vos && tipFin(t) < t.T); const vosT = tips.filter((t) => t.vos); const un = res.unassigned.filter((x) => !F.n || x.npp === F.n);
    const al = $('#outAlert'); al.hidden = false; const msg = [];
    if (bad.length) msg.push(`<b>${bad.length} dòng NPP × SKU</b> có tổng Adjust outlet chưa về 0: ` + bad.slice(0, 10).map((x) => `${esc(x.npp)} · ${esc(x.sku)} (${x.d > 0 ? '+' : ''}${nf0.format(x.d)})`).join(', ') + (bad.length > 10 ? '…' : ''));
    if (vosT.length && !bad.length && !short.length && !un.length) { /* chỉ thông tin, không phải lỗi */ }
    if (short.length) msg.push(`<b>${short.length} outlet TIP</b> chưa đủ Target TIP (Target NPP của SKU không đủ hoặc do Adjust).`);
    if (un.length) msg.push(`<b>${un.length} dòng chưa phân bổ được</b> xuống outlet: ` + un.slice(0, 6).map((x) => `${esc(x.npp)} · ${esc(x.sku)} · ${x.ch} ${nf0.format(x.v)} (${esc(x.why)})`).join('; ') + (un.length > 6 ? '…' : ''));
    if (msg.length) { al.className = 'alert'; al.innerHTML = msg.join('<br>'); }
    else { al.className = 'alert ok'; al.textContent = `Tổng Target outlet khớp Target NPP tổng${tips.length - vosT.length ? `; ${tips.length - vosT.length} outlet TIP đều đủ Target TIP` : ''}${vosT.length ? `; ${vosT.length} outlet TIP là outlet con SubD nên không chia (số đã nằm trong SubD cha)` : ''}.`; }
    // tổng hợp NPP × kênh
    const tgt = {}; S.nppRows.forEach((r) => { const x = (v) => u(v || 0, r.sku); const o = tgt[r.npp] || (tgt[r.npp] = { GT: 0, MONT: 0, Ecom: 0, CP: 0 }); o.GT += x(nFin(r)); o.MONT += x(r.mont); o.Ecom += x(r.ecom); o.CP += x(r.cp); });
    const tipBy = {}; tips.forEach((t) => t.npps.forEach((x) => { const o = tipBy[x.npp] || (tipBy[x.npp] = { n: 0, T: 0 }); o.n++; o.T += x.T; }));
    let h = '<thead><tr><th class="l">Area</th><th class="l">NPP</th><th class="l">Kênh</th><th>Target NPP</th><th>Target Split</th><th>Adjust (+/-)</th><th class="grp">Target Outlet</th><th>Lệch</th><th>Số outlet</th><th>Outlet TIP</th><th>Target TIP</th><th>SO L3M</th><th>SO LY</th><th>vs L3M</th><th>vs LY</th></tr></thead><tbody>';
    const line = (a, n, ch, T, o, tipO, cls) => { const d = Math.round(o.fin - T); return `<tr class="${cls || ''}${d && S.unit === 'case' ? ' bad' : ''}"><td class="l">${esc(a)}</td><td class="l">${esc(n)}</td><td class="l">${esc(ch)}</td><td>${fn(T)}</td><td>${fn(o.split)}</td><td>${fs(o.adj)}</td><td><b>${fn(o.fin)}</b></td><td>${S.unit === 'case' ? fs(d) : '–'}</td><td>${nf0.format(o.n.size)}</td><td>${tipO ? nf0.format(tipO.n) : '–'}</td><td>${tipO ? fn(tipO.T) : '–'}</td><td>${fn(o.l3m)}</td><td>${fn(o.ly)}</td>${gcell(E.growth(o.fin, o.l3m))}${gcell(E.growth(o.fin, o.ly))}</tr>`; };
    npps.forEach((n) => {
      const rn = rows.filter((r) => r.npp === n); const a = rn[0].area; const tg = tgt[n] || {};
      CHS.forEach((ch) => { if (F.c && F.c !== ch) return; const rc = rn.filter((r) => r.ch === ch); if (!rc.length && !tg[ch]) return; h += line(a, n, ch, F.s ? sumT(n, F.s, ch) : tg[ch] || 0, sm(rc), ch === 'GT' ? tipBy[n] : null); });
      h += line(a, n, 'Tổng NPP', F.s ? CHS.reduce((x, ch) => x + (F.c && F.c !== ch ? 0 : sumT(n, F.s, ch)), 0) : CHS.reduce((x, ch) => x + (F.c && F.c !== ch ? 0 : tg[ch] || 0), 0), sm(rn), tipBy[n], 'sub');
    });
    $('#outSum').innerHTML = h + '</tbody>';
    // outlet TIP
    const tl = tips.filter((t) => !F.n || t.npps.some((x) => x.npp === F.n)).filter((t) => !F.q || t.oid.toLowerCase().includes(F.q) || String(t.name || '').toLowerCase().includes(F.q));
    tl.sort((x, y) => (!!x.vos - !!y.vos) || (tipFin(x) - x.T) - (tipFin(y) - y.T) || y.T - x.T);
    const tipC = tips.filter((t) => !t.vos);
    $('#outTipNote').textContent = tips.length ? `${tipC.length} outlet được chia · Target TIP ${nf0.format(tipC.reduce((a, t) => a + t.T, 0))} case · ${short.length ? short.length + ' outlet chưa đủ' : 'đều đủ TIP'}${vosT.length ? ` · ${vosT.length} outlet con SubD không chia (${nf0.format(vosT.reduce((a, t) => a + t.T, 0))} case)` : ''}` : 'Chưa có file Target TIP cho tháng này';
    $('#outTipTbl').innerHTML = tips.length ? `<thead><tr><th class="l">Outlet</th><th class="l">Tên outlet</th><th class="l">Area</th><th class="l">NPP</th><th>Target TIP</th><th>Target Outlet</th><th>Chênh</th><th class="l">Xác định NPP</th><th class="l">Cơ cấu SKU</th></tr></thead><tbody>` +
      tl.map((t) => { if (t.vos) return `<tr class="muted-row"><td class="l">${esc(t.oid)}</td><td class="l">${esc(t.name || '')}</td><td class="l">${esc(t.area)}</td><td class="l">–</td><td>${nf0.format(t.T)}</td><td>–</td><td>–</td><td class="l">Outlet con SubD: không chia</td><td class="l">SubD cha ${esc(t.vos.parent)} · ${esc(t.vos.parentName)}</td></tr>`;
        const f = tipFin(t); const d = f - t.T; return `<tr class="${d < 0 ? 'bad' : ''}"><td class="l">${esc(t.oid)}</td><td class="l">${esc(t.name || '')}</td><td class="l">${esc(t.area)}</td><td class="l">${esc(t.npps.map((x) => x.npp).join(', ') || '–')}</td><td>${nf0.format(t.T)}</td><td><b>${nf0.format(f)}</b></td><td>${d ? (d > 0 ? '+' : '') + nf0.format(d) : '–'}</td><td class="l">${esc(t.miss || t.how)}</td><td class="l">${esc([...new Set(t.npps.map((x) => x.mixHow))].join(', '))}</td></tr>`; }).join('') + '</tbody>' : '';
    renderOutletDetail();
  }
  const tipFin = (t) => S.outRows.reduce((a, r) => a + (r.outlet === t.oid && r.ch === 'GT' ? oFin(r) : 0), 0);
  function sumT(n, sku, ch) { const r = S.nppRows.find((x) => x.npp === n && x.sku === sku); if (!r) return 0; const v = ch === 'GT' ? nFin(r) : ch === 'MONT' ? r.mont || 0 : ch === 'Ecom' ? r.ecom || 0 : r.cp || 0; return u(v, sku); }
  function renderOutletDetail() {
    if (!S.outRes) return; const { fn: keep } = outFilter(); const st = S.sortO;
    const rows = S.outRows.filter(keep); let body = ''; let shown = 0; const lim = S.outLimit;
    const val = (r, k) => ({ split: u(r.split, r.sku), adj: u(oAdj(r), r.sku), fin: u(oFin(r), r.sku), l3m: u(r.l3m, r.sku), ly: u(r.ly, r.sku), tip: r.tip, gL: E.growth(oFin(r), r.l3m) ?? -Infinity, gY: E.growth(oFin(r), r.ly) ?? -Infinity, outlet: r.outlet, name: r.name || '', ch: r.ch }[k]);
    const groups = new Map(); rows.forEach((r) => { const g = K(r.area, r.npp, r.sku); if (!groups.has(g)) groups.set(g, []); groups.get(g).push(r); });
    for (const [g, rs0] of groups) {
      if (shown >= lim) break;
      const rs = st && st.k in { split: 1, adj: 1, fin: 1, l3m: 1, ly: 1, tip: 1, gL: 1, gY: 1, outlet: 1, name: 1, ch: 1 } ? sortBy(rs0, (r) => val(r, st.k), st.d) : rs0;
      const take = rs.slice(0, Math.max(0, lim - shown)); shown += take.length;
      body += take.map((r) => { const k = K(r.area, r.npp, r.sku, r.outlet); const o = { fin: u(oFin(r), r.sku), l3m: u(r.l3m, r.sku), ly: u(r.ly, r.sku) };
        return `<tr data-k="${esc(k)}"><td class="l">${esc(r.npp)}</td><td class="l">${esc(r.outlet)}</td><td class="l oname" title="${esc(r.seg || '')}">${esc(r.name || '')}</td><td class="l">${esc(r.ch)}</td><td>${r.tip ? nf0.format(r.tip) : ''}</td><td class="l"><b>${esc(r.sku)}</b></td><td>${fn(u(r.split, r.sku))}</td>${adjInput(k, oAdj(r), k in S.outAdj, 'OUTLET', r.sku)}<td class="fin">${fn(o.fin)}</td><td>${fn(o.l3m)}</td><td>${fn(o.ly)}</td>${gcell(E.growth(o.fin, o.l3m))}${gcell(E.growth(o.fin, o.ly))}</tr>`; }).join('');
      if (take.length === rs.length) {
        const [a, n, sku] = g.split('\t'); const all = S.outRows.filter((r) => r.npp === n && r.sku === sku); const net = all.reduce((x, r) => x + oAdj(r), 0);
        const o = { split: 0, fin: 0, l3m: 0, ly: 0 }; rs.forEach((r) => { o.split += u(r.split, r.sku); o.fin += u(oFin(r), r.sku); o.l3m += u(r.l3m, r.sku); o.ly += u(r.ly, r.sku); });
        const bad = Math.round(net) !== 0; void a;
        body += `<tr class="grp ${bad ? 'bad' : ''}"><td class="l" colspan="6">Tổng ${esc(n)} · ${esc(sku)}${rs.length < all.length ? ' (theo lọc)' : ''}${bad ? ' · Adjust chưa về 0' : ''}</td><td>${fn(o.split)}</td><td class="adjsum">${fs(S.unit === 'hl' ? u(net, sku) : net)}</td><td>${fn(o.fin)}</td><td>${fn(o.l3m)}</td><td>${fn(o.ly)}</td>${gcell(E.growth(o.fin, o.l3m))}${gcell(E.growth(o.fin, o.ly))}</tr>`;
      }
    }
    $('#outDet').innerHTML = `<thead><tr>${sortHead([['NPP', 'npp', 'l'], ['Outlet', 'outlet', 'l'], ['Tên outlet', 'name', 'l'], ['Kênh', 'ch', 'l'], ['Target TIP', 'tip'], ['ShortCode', 'sku', 'l'], ['Target Split', 'split'], ['Adjust (+/-)', 'adj'], ['Target Outlet', 'fin'], ['SO L3M', 'l3m'], ['SO LY', 'ly'], ['vs L3M', 'gL'], ['vs LY', 'gY']], st)}</tr></thead><tbody>${body || '<tr><td class="l muted" colspan="13">Không có dòng phù hợp bộ lọc</td></tr>'}</tbody>`;
    $('#outMore').innerHTML = rows.length > shown ? `<span class="muted small">Đang hiện ${nf0.format(shown)} / ${nf0.format(rows.length)} dòng.</span> <button class="btn ghost sm">Hiện thêm 500 dòng</button> <span class="muted small">Dùng bộ lọc Distributor, SKU hoặc tìm outlet để thu gọn.</span>` : rows.length ? `<span class="muted small">${nf0.format(rows.length)} dòng</span>` : '';
    freezeOut();
  }
  // cố định 3 cột đầu (NPP, Outlet, Tên outlet)
  function freezeOut() {
    const t = $('#outDet'); if (!t || !t.tHead || !t.offsetParent) return;
    const ths = [...t.tHead.rows[0].cells]; const off = [0]; ths.forEach((c, i) => (off[i + 1] = off[i] + c.offsetWidth));
    const n = t.parentElement.clientWidth < 700 ? 2 : 3;
    [...t.rows].forEach((tr) => { let col = 0; [...tr.cells].forEach((td) => { const span = td.colSpan || 1; if (col < n) { td.classList.add('frz'); td.style.left = off[col] + 'px'; if (col + span >= n) td.classList.add('frz-last'); } else { td.classList.remove('frz', 'frz-last'); td.style.left = ''; } col += span; }); });
  }

  const regionName = () => (S.viewer ? S.snap && S.snap.regionName : S.raw.m1 && S.raw.m1.region) || '';
  /* ---- Xuất Target Outlet (tổng): 2 sheet, mỗi outlet 1 dòng, SKU theo cột ---- */
  function exportOutletWide() {
    if (S.outStale || !S.outRes) computeOutlet(); if (!S.outRes) return toast('Chưa có dữ liệu outlet');
    const reg = regionName(); const rows = S.outRows;
    const skus = skuOrder(rows.map((r) => ({ sku: r.sku, split: oFin(r), t1: 0 })));
    const H = ['Region', 'Area', 'NPP', 'Outlet Code', 'Tên outlet', 'Segment', 'Kênh', 'Target'].concat(skus);
    const col = (i) => XLSX.utils.encode_col(i); const c0 = 8, cL = c0 + skus.length - 1;
    const build = (filter) => {
      const m = new Map();
      rows.forEach((r) => { if (!filter(r)) return; const v = oFin(r); const k = K(r.area, r.npp, r.outlet, r.ch); let o = m.get(k); if (!o) { o = { r, v: {} }; m.set(k, o); } o.v[r.sku] = (o.v[r.sku] || 0) + v; });
      const list = [...m.values()].filter((o) => Object.values(o.v).some((x) => x));
      list.sort((a, b) => coll.compare(a.r.area, b.r.area) || coll.compare(a.r.npp, b.r.npp) || coll.compare(a.r.ch, b.r.ch) || coll.compare(a.r.outlet, b.r.outlet));
      const out = [hdr(H)];
      list.forEach((o, i) => { const R = i + 2; const tot = Object.values(o.v).reduce((a, b) => a + b, 0);
        out.push([{ v: reg, s: XS.text }, { v: o.r.area, s: XS.text }, { v: o.r.npp, s: XS.text }, { v: o.r.outlet, s: XS.text }, { v: o.r.name || '', s: XS.text }, { v: o.r.seg || '', s: XS.text }, { v: o.r.ch, s: XS.text }, cF(`SUM(${col(c0)}${R}:${col(cL)}${R})`, tot, XS.fin)].concat(skus.map((x) => (o.v[x] ? cN(o.v[x]) : '')))); });
      const n = list.length + 1;
      out.push([{ v: 'Tổng', s: XS.tot }, '', '', '', '', '', '', cF(`SUM(H2:H${n})`, undefined, XS.tot)].concat(skus.map((x, j) => cF(`SUM(${col(c0 + j)}2:${col(c0 + j)}${n})`, undefined, XS.tot))));
      return out;
    };
    const tipSet = new Set(S.outRes.tips.filter((t) => !t.vos).map((t) => t.oid));
    const widths = [12, 8, 7, 12, 30, 16, 7, 11].concat(skus.map(() => 8));
    const wb = XLSX.utils.book_new();
    const sheet = (rows2) => { const ws = sheetOf(rows2, widths, 0); ws['!freeze'] = { xSplit: 5, ySplit: 1 }; ws['!views'] = [{ state: 'frozen', xSplit: 5, ySplit: 1 }]; return ws; };
    XLSX.utils.book_append_sheet(wb, sheet(build((r) => tipSet.has(r.outlet) && r.ch === 'GT')), 'Target_TIP');
    XLSX.utils.book_append_sheet(wb, sheet(build(() => true)), 'Target_Outlet');
    wb.Workbook = { CalcPr: { fullCalcOnLoad: true } };
    XLSX.writeFile(wb, fileName('Outlet_Tong')); toast('Đã xuất file Target Outlet tổng');
  }
  /* ---- Xuất Outlet: tổng quan NPP × kênh, outlet TIP, chi tiết outlet × SKU (có công thức) ---- */
  function exportOutlet() {
    if (S.outStale || !S.outRes) computeOutlet(); if (!S.outRes) return toast('Chưa có dữ liệu outlet');
    const wb = XLSX.utils.book_new(); const H0 = 3, r0 = H0 + 2; const rows = S.outRows;
    const det = titleRows('Chi tiết Target Outlet × SKU');
    // A Area B NPP C Outlet D Tên E Segment F Kênh G TIP H SKU I Split J Adjust K Final L L3M M LY N vs L3M O vs LY
    det.push(hdr(['Area', 'NPP', 'Outlet Code', 'Tên outlet', 'Segment', 'Kênh', 'Target TIP (outlet)', 'ShortCode', 'Target Split', 'Adjust (+/-)', 'Target Outlet', 'SO L3M', 'SO LY', 'vs L3M', 'vs LY'], [10]));
    rows.forEach((r, i) => { const R = r0 + i, adj = oAdj(r), fin = r.split + adj;
      det.push([{ v: r.area, s: XS.text }, { v: r.npp, s: XS.text }, { v: r.outlet, s: XS.text }, { v: r.name || '', s: XS.text }, { v: r.seg || '', s: XS.text }, { v: r.ch, s: XS.text }, r.tip ? cN(r.tip) : '', { v: r.sku, s: XS.bold }, cN(r.split), cN(adj, XS.adj, ADJF), cF(`I${R}+J${R}`, fin, XS.fin), { v: Math.round(r.l3m * 10) / 10, z: NUMF, s: XS.cell }, cN(r.ly), pctF(`K${R}`, `L${R}`, gv(fin, r.l3m)), pctF(`K${R}`, `M${R}`, gv(fin, r.ly))]); });
    const rL = r0 + rows.length - 1; const rng = (c) => `ChiTiet_Outlet!$${c}$${r0}:$${c}$${rL}`;
    const sum = titleRows('Tổng quan Target Outlet theo Distributor × Kênh');
    sum.push(hdr(['Area', 'NPP', 'Kênh', 'Target NPP', 'Target Split', 'Adjust (+/-)', 'Target Outlet', 'Lệch', 'SO L3M', 'SO LY', 'vs L3M', 'vs LY'], [6]));
    const tg = {}; S.nppRows.forEach((r) => { const o = tg[r.npp] || (tg[r.npp] = { area: r.area, GT: 0, MONT: 0, Ecom: 0, CP: 0 }); o.GT += nFin(r); o.MONT += r.mont || 0; o.Ecom += r.ecom || 0; o.CP += r.cp || 0; });
    let R = r0;
    Object.keys(tg).sort(coll.compare).forEach((n) => {
      const first = R;
      CHS.forEach((ch) => { if (!tg[n][ch] && !rows.some((r) => r.npp === n && r.ch === ch)) return; const cr = `${rng('B')},"${n}",${rng('F')},"${ch}"`;
        sum.push([{ v: tg[n].area, s: XS.text }, { v: n, s: XS.text }, { v: ch, s: XS.text }, cN(tg[n][ch]), cF(`SUMIFS(${rng('I')},${cr})`), cF(`SUMIFS(${rng('J')},${cr})`, undefined, XS.adj, ADJF), cF(`SUMIFS(${rng('K')},${cr})`, undefined, XS.bold), cF(`G${R}-D${R}`, undefined, XS.cell, ADJF), cF(`SUMIFS(${rng('L')},${cr})`), cF(`SUMIFS(${rng('M')},${cr})`), pctF(`G${R}`, `I${R}`), pctF(`G${R}`, `J${R}`)]); R++; });
      sum.push([{ v: tg[n].area, s: XS.sub }, { v: n, s: XS.sub }, { v: 'Tổng NPP', s: XS.sub }, ...['D', 'E', 'F', 'G', 'H', 'I', 'J'].map((c) => cF(`SUM(${c}${first}:${c}${R - 1})`, undefined, XS.sub, c === 'F' || c === 'H' ? ADJF : NUMF)), pctF(`G${R}`, `I${R}`, '', XS.sub), pctF(`G${R}`, `J${R}`, '', XS.sub)]); R++;
    });
    const tips = S.outRes.tips; const tipS = titleRows('Outlet TIP: Target Outlet phải ≥ Target TIP');
    tipS.push(hdr(['Outlet Code', 'Tên outlet', 'Area', 'NPP', 'Target TIP', 'Target Outlet (GT)', 'Chênh', 'Xác định NPP', 'Cơ cấu SKU'], [5]));
    tips.forEach((t, i) => { const RR = r0 + i; if (t.vos) { tipS.push([{ v: t.oid, s: XS.text }, { v: t.name || '', s: XS.text }, { v: t.area, s: XS.text }, { v: '', s: XS.text }, cN(t.T), cN(0), '', { v: 'Outlet con SubD: không chia', s: XS.text }, { v: `SubD cha ${t.vos.parent} · ${t.vos.parentName}`, s: XS.text }]); return; } tipS.push([{ v: t.oid, s: XS.text }, { v: t.name || '', s: XS.text }, { v: t.area, s: XS.text }, { v: t.npps.map((x) => x.npp).join(', '), s: XS.text }, cN(t.T), cF(`SUMIFS(${rng('K')},${rng('C')},$A${RR},${rng('F')},"GT")`, tipFin(t), XS.bold), cF(`F${RR}-E${RR}`, undefined, XS.cell, ADJF), { v: t.miss || t.how, s: XS.text }, { v: [...new Set(t.npps.map((x) => x.mixHow))].join(', '), s: XS.text }]); });
    XLSX.utils.book_append_sheet(wb, sheetOf(sum, [10, 8, 10, 12, 12, 11, 13, 10, 12, 11, 9, 9], H0), 'TongQuan_Outlet');
    if (tips.length) XLSX.utils.book_append_sheet(wb, sheetOf(tipS, [12, 34, 9, 9, 11, 14, 9, 22, 26], H0), 'Outlet_TIP');
    XLSX.utils.book_append_sheet(wb, sheetOf(det, [9, 7, 12, 34, 18, 7, 10, 10, 11, 11, 12, 10, 10, 9, 9], H0), 'ChiTiet_Outlet');
    if (S.outRes.unassigned.length) { const ua = [hdr(['NPP', 'ShortCode', 'Kênh', 'Số chưa phân bổ', 'Lý do'])]; S.outRes.unassigned.forEach((x) => ua.push([{ v: x.npp, s: XS.text }, { v: x.sku, s: XS.bold }, { v: x.ch, s: XS.text }, cN(x.v), { v: x.why, s: XS.text }])); XLSX.utils.book_append_sheet(wb, sheetOf(ua, [8, 11, 8, 15, 40]), 'Chua_phan_bo'); }
    wb.Workbook = { CalcPr: { fullCalcOnLoad: true } };
    XLSX.writeFile(wb, fileName('Outlet')); toast('Đã xuất file Excel');
  }

  onSortClick('#areaDet', 'sortA', renderAreaDetail);
  onSortClick('#nppDet', 'sortN', renderNppDetail);

  /* ---------- wiring ---------- */
  bindFile('#fRegion', 'region', 'sRegion'); bindFile('#fM1', 'm1', 'sM1'); bindFile('#fSO', 'so', 'sSO'); bindFile('#fArea', 'area', 'sArea'); bindFile('#fMont', 'mont', 'sMont'); bindFile('#fCO', 'co', 'sCO'); bindFile('#fTip', 'tip', 'sTip'); bindFile('#fMdm', 'mdm', 'sMdm');
  $('#optRegionKind').addEventListener('change', () => { S.areaAdj = {}; S.nppAdj = {}; recompute(); scheduleSave(); });
  $('#optHot').addEventListener('change', () => { S.outStale = true; renderOutlet(); scheduleSave(); });
  ['#optSegment', '#optKeep', '#optMap', '#optMontSku', '#optMontBase'].forEach((s) => $(s).addEventListener('change', () => { S.areaAdj = {}; S.nppAdj = {}; recompute(); scheduleSave(); }));
  $('#optAreaKind').addEventListener('change', () => { S.nppAdj = {}; recompute(); scheduleSave(); });
  $$('.tab').forEach((b) => b.addEventListener('click', () => { $$('.tab').forEach((x) => x.classList.toggle('on', x === b)); $$('.pane').forEach((p) => p.classList.toggle('on', p.id === 'pane-' + b.dataset.tab)); ['#areaSum', '#areaDet', '#nppSum', '#nppDet'].forEach(freeze); if (b.dataset.tab === 'outlet') renderOutlet(); }));
  $$('#unit button').forEach((b) => b.addEventListener('click', () => { $$('#unit button').forEach((x) => x.classList.toggle('on', x === b)); S.unit = b.dataset.u; renderAll(); }));
  $('#srcToggle').addEventListener('change', (e) => { if (e.target.checked && !S.raw.areaExt) { toast('Chưa có file Target Area: nạp ở thẻ 1. Raw Data'); } S.src = e.target.checked ? 'file' : 'tab'; S.nppAdj = {}; computeNpp(); renderNpp(); scheduleSave(); });
  $('#coFiltA').addEventListener('change', renderCoDetail); $('#coFiltN').addEventListener('change', renderCoDetail); $('#coSku').addEventListener('input', renderCoDetail); $('#coOnly').addEventListener('change', renderCoDetail);
  ['#areaFilt', '#areaSku'].forEach((x) => $(x).addEventListener('change', renderArea));
  $('#areaClearF').addEventListener('click', () => { $('#areaFilt').value = ''; $('#areaSku').value = ''; renderArea(); });
  $('#nppFiltA').addEventListener('change', () => { $('#nppFiltN').value = ''; renderNpp(); });
  ['#nppFiltN', '#nppSku'].forEach((x) => $(x).addEventListener('change', renderNpp));
  $('#nppClearF').addEventListener('click', () => { $('#nppFiltA').value = ''; $('#nppFiltN').value = ''; $('#nppSku').value = ''; renderNpp(); });
  $('#coDet').addEventListener('change', onCo);
  $('#areaDet').addEventListener('change', (e) => onAdj(e, 'area')); $('#nppDet').addEventListener('change', (e) => onAdj(e, 'npp'));
  $('#coFill').addEventListener('click', () => { if (!S.ctx) return; S.coRows.forEach((r) => { const cp = Math.round(r.refCp), ec = Math.round(r.refEcom); const k = K(r.npp, r.sku); if (cp > 0 || ec > 0) S.co[k] = { cp: Math.max(0, cp), ecom: Math.max(0, ec) }; else delete S.co[k]; }); S.nppAdj = {}; recompute(); scheduleSave(); toast('Đã điền CP/Ecom theo SO L3M'); });
  $('#coClear').addEventListener('click', () => { S.co = {}; S.raw.coName = null; S.nppAdj = {}; recompute(); scheduleSave(); toast('Đã xoá số CP/Ecom'); });
  $('#coTpl').addEventListener('click', () => { if (!S.ctx) return toast('Cần nạp Target M-1 và Sale Out trước'); try { exportTemplate(); } catch (e) { toast('Lỗi: ' + e.message); } });
  $('#areaReset').addEventListener('click', () => { S.areaAdj = {}; S.nppAdj = {}; computeNpp(); renderAll(); scheduleSave(); toast('Đã đặt lại Adjust Area'); });
  $('#outDet').addEventListener('change', (e) => onAdj(e, 'outlet'));
  $('#outReset').addEventListener('click', () => { if (!confirm('Đặt lại toàn bộ Adjust outlet về 0?')) return; Object.keys(S.outAdj).forEach((k) => S.user && S.dirty.add('OUTLET|' + k)); S.outAdj = {}; renderOutlet(true); scheduleSave(); syncStatus(); toast('Đã đặt lại Adjust outlet'); });
  ['#outFiltA', '#outFiltN', '#outFiltC', '#outSku', '#outTip'].forEach((x) => $(x).addEventListener('change', () => { if (x === '#outFiltA') $('#outFiltN').value = ''; S.outLimit = 300; renderOutlet(true); }));
  let outQT = null; $('#outQ').addEventListener('input', () => { clearTimeout(outQT); outQT = setTimeout(() => { S.outLimit = 300; renderOutlet(true); }, 250); });
  $('#outClearF').addEventListener('click', () => { ['#outFiltA', '#outFiltN', '#outFiltC', '#outSku', '#outTip', '#outQ'].forEach((x) => ($(x).value = '')); S.outLimit = 300; renderOutlet(true); });
  $('#outMore').addEventListener('click', (e) => { if (e.target.closest('button')) { S.outLimit += 500; renderOutletDetail(); } });
  onSortClick('#outDet', 'sortO', renderOutletDetail);
  $('#nppReset').addEventListener('click', () => { S.nppAdj = {}; computeNpp(); renderNpp(); S.outStale = true; renderOutlet(); scheduleSave(); toast('Đã đặt lại Adjust Distributor'); });
  $('#btnExport').addEventListener('click', (e) => { e.stopPropagation(); const m = $('#exportMenu'); m.hidden = !m.hidden; const asm = !!(S.user && S.user.role === 'ASM'); $('#expArea').hidden = asm; $('#expAll').hidden = asm; });
  document.addEventListener('click', () => ($('#exportMenu').hidden = true));
  $('#exportMenu').addEventListener('click', (e) => {
    const b = e.target.closest('button[data-exp]'); if (!b) return;
    try { const k = b.dataset.exp; if (S.user && S.user.role === 'ASM' && k !== 'npp' && k !== 'outlet' && k !== 'outletw') return toast('Tài khoản ASM chỉ xuất được Distributor và Outlet'); if (k === 'all') exportAll(); else if (k === 'outlet') exportOutlet(); else if (k === 'outletw') exportOutletWide(); else exportLevel(k); } catch (err) { toast('Lỗi xuất file: ' + err.message); }
  });

  $('#monthM').addEventListener('change', (e) => {
    const v = e.target.value; if (!v) return; const m = +v.replace('-', '');
    if (S.adminServer) { leaveServerView(); S.month = null; }
    if (m === S.month) return;
    clearTimeout(saveT);
    const hasAny = S.raw.regionAoa || S.raw.m1 || S.raw.so || S.raw.areaAoa || S.raw.mont || Object.keys(S.co).length;
    const prev = S.month && !S.loading && hasAny ? dbPut(record()).catch(() => null) : Promise.resolve();
    prev.then(() => setMonth(m, true)).then(renderSaved);
  });
  $('#savedTbl').addEventListener('click', (e) => {
    const b = e.target.closest('button'); if (!b) return;
    if (b.dataset.open) { $('#monthM').value = `${b.dataset.open.slice(0, 4)}-${b.dataset.open.slice(4)}`; $('#monthM').dispatchEvent(new Event('change')); }
    if (b.dataset.del) {
      const m = +b.dataset.del;
      if (!confirm(`Xoá source đã lưu của tháng ${fm(m)}? Thao tác này không hoàn tác được.`)) return;
      dbDel(m).then(() => { if (m === S.month) $('#saveStatus').textContent = `Đã xoá source tháng ${fm(m)} (dữ liệu đang mở sẽ được lưu lại nếu bạn chỉnh tiếp)`; renderSaved(); });
    }
  });
  // mở lại tháng gần nhất đã làm
  (function init() {
    let last = null; try { last = +localStorage.getItem('tad_last_month') || null; } catch (e) { /* bỏ qua */ }
    monthNote(); renderSaved();
    void last; // dữ liệu chỉ mở sau khi đăng nhập (xem afterLogin)
  })();

  // đăng nhập
  document.addEventListener('click', (e) => {
    if (e.target.id === 'btnLogin') { $('#mLogin').hidden = false; $('#lgErr').textContent = ''; $('#lgUser').focus(); }
    if (e.target.id === 'btnLogout') logout(false);
  });
  $('#lgCancel').addEventListener('click', () => { if (!document.body.classList.contains('locked')) $('#mLogin').hidden = true; });
  $('#fLogin').addEventListener('submit', async (e) => {
    e.preventDefault(); $('#lgOk').disabled = true; $('#lgErr').textContent = '';
    try {
      const j = await api('login', { username: $('#lgUser').value, password: $('#lgPass').value });
      S.token = j.token; S.user = j.user; saveSession(); $('#mLogin').hidden = true; $('#lgPass').value = '';
      await afterLogin();
    } catch (err) { $('#lgErr').textContent = err.message; }
    finally { $('#lgOk').disabled = false; }
  });
  $('#btnSync').addEventListener('click', () => doSync(false));
  $('#btnLocal').addEventListener('click', () => { if (S.dirty.size && !confirm(`Còn ${S.dirty.size} thay đổi chưa đồng bộ. Vẫn chuyển?`)) return; try { sessionStorage.setItem('tad_local', '1'); } catch (e) { /* bỏ qua */ } location.reload(); });
  $('#btnPublish').addEventListener('click', doPublish); $('#btnMatch').addEventListener('click', matchServerTotals);
  $('#btnLog').addEventListener('click', showLog); $('#logClose').addEventListener('click', () => ($('#mLog').hidden = true));
  $('#vMonth').addEventListener('change', (e) => openViewerMonth(+e.target.value).catch((err) => toast(err.message)));
  $('#optServer').addEventListener('change', () => { try { localStorage.setItem('tad_server', $('#optServer').value.trim()); } catch (e) { /* bỏ qua */ } });
  window.addEventListener('beforeunload', (e) => { if (S.dirty.size) { e.preventDefault(); e.returnValue = ''; } });
  (function initSession() {
    try { $('#optServer').value = localStorage.getItem('tad_server') || ''; } catch (e) { /* bỏ qua */ }
    let ss = null; try { ss = JSON.parse(localStorage.getItem('tad_session') || 'null'); } catch (e) { /* bỏ qua */ }
    if (ss && ss.user && ss.user.exp > Date.now()) { S.token = ss.token; S.user = ss.user; setTimeout(() => afterLogin().catch((e) => toast(e.message)), 0); }
    else { document.body.classList.add('locked'); $('#mLogin').hidden = false; setTimeout(() => $('#lgUser').focus(), 50); }
    try { const m = sessionStorage.getItem('tad_msg'); if (m) { $('#lgErr').textContent = m; sessionStorage.removeItem('tad_msg'); } } catch (e) { /* bỏ qua */ }
    renderAcct();
  })();

  window.App = { loadAoa, state: S, recompute, setMonth, _viewer: (snap, adj, user) => { S.user = user; S.viewer = true; S.snap = snap; applyServerAdjust(adj); renderAcct(); viewerCompute(); }, _snapshot: () => buildSnapshot() }; // test hook
})();
