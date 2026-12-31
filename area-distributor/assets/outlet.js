/* Target Setting Tool – chia Target Distributor xuống Outlet (không dùng DOM).
 * - Outlet có Target TIP (tổng mọi SKU) được ưu tiên chia trước, đủ số TIP nếu Target NPP còn đủ.
 * - Phần còn lại chia cho các outlet khác theo Sale Out L3M, tách riêng từng kênh GT / MONT / Ecom / CP.
 * Developed by Ta Thi Thu Minh
 */
(function (root) {
  'use strict';
  const E = root.Engine;
  const K = E.K, lrSplit = E.lrSplit, nppCode = E.nppCode;
  const norm = (s) => String(s == null ? '' : s).replace(/\s+/g, ' ').trim().toLowerCase();
  const num = (v) => { if (v == null || v === '') return 0; if (typeof v === 'number') return isFinite(v) ? v : 0; const n = parseFloat(String(v).replace(/,/g, '')); return isFinite(n) ? n : 0; };
  const sum = (a) => a.reduce((x, y) => x + y, 0);
  const idOf = (v) => String(v == null ? '' : v).trim().replace(/\.0+$/, '');

  /* File TIP: Region | Area | Outlet Code | SchemeLevel | DisplayVolume | 202701 | 202702 | ... (case/tháng) */
  function parseTIP(aoa) {
    for (let i = 0; i < Math.min(aoa.length, 30); i++) {
      const row = (aoa[i] || []).map((x) => String(x == null ? '' : x).trim());
      const jO = row.findIndex((x) => /^outlet[ _]?(code|id)$/i.test(x) || /^mã outlet$/i.test(x));
      if (jO < 0) continue;
      const jA = row.findIndex((x) => /^area(_name)?$/i.test(x)); const jL = row.findIndex((x) => /^schemelevel$/i.test(x));
      const mc = []; row.forEach((x, j) => { if (/^20\d{4}$/.test(x)) mc.push({ j, m: +x }); });
      if (!mc.length) throw new Error('File TIP cần các cột tháng dạng 202701, 202702…');
      const byMonth = {}; mc.forEach((c) => (byMonth[c.m] = {})); const area = {}, level = {}; let n = 0;
      for (let r = i + 1; r < aoa.length; r++) {
        const rr = aoa[r]; if (!rr) continue; const o = idOf(rr[jO]); if (!o) continue; n++;
        if (jA >= 0) area[o] = String(rr[jA] || '').trim(); if (jL >= 0) level[o] = String(rr[jL] || '').trim();
        mc.forEach((c) => { const v = Math.round(num(rr[c.j])); if (v > 0) byMonth[c.m][o] = (byMonth[c.m][o] || 0) + v; });
      }
      return { months: mc.map((c) => c.m), byMonth, area, level, n };
    }
    throw new Error('Không tìm thấy cột "Outlet Code" trong file TIP.');
  }

  /* File Relationship MDM: OutletID | Customer_Name | Relationship Type (VDO/VOS) | ParentID | ParentName
   * VOS = outlet con lấy hàng qua SubD (số đã nằm trong Sale Out của SubD cha) → không chia số */
  function parseMDM(aoa) {
    for (let i = 0; i < Math.min(aoa.length, 30); i++) {
      const row = (aoa[i] || []).map((x) => norm(x));
      const jO = row.indexOf('outletid'), jT = row.indexOf('relationship type'), jP = row.indexOf('parentid');
      if (jO < 0 || jT < 0 || jP < 0) continue;
      const jN = row.indexOf('customer_name'), jPN = row.indexOf('parentname'), jA = row.indexOf('area_name');
      const vos = {}; let n = 0; const areas = new Set();
      for (let r = i + 1; r < aoa.length; r++) {
        const rr = aoa[r]; if (!rr) continue; const o = idOf(rr[jO]); if (!o) continue; n++;
        if (jA >= 0 && rr[jA]) areas.add(String(rr[jA]).trim());
        if (norm(rr[jT]) === 'vos') vos[o] = { parent: idOf(rr[jP]), parentName: jPN >= 0 ? String(rr[jPN] || '').trim() : '', name: jN >= 0 ? String(rr[jN] || '').trim() : '' };
      }
      return { vos, n, areas: [...areas] };
    }
    throw new Error('File Relationship MDM cần các cột OutletID, Relationship Type, ParentID.');
  }

  /* Gom Sale Out theo NPP × Outlet × SKU (L3M, LY) và thông tin outlet.
   * opts: { L3M, LY, mapping, segment, ecomKeywords, montOutlets:Set, mont:[{outlet,npp,sku,v,name}] } */
  function buildOutBase(so, opts) {
    const map = opts.mapping || {}; const L3 = new Set(opts.L3M); const seg0 = norm(opts.segment || '').replace(/\s/g, '');
    const kws = (opts.ecomKeywords || []).map(norm).filter(Boolean); const montSet = opts.montOutlets || new Set();
    const o = []; const oIdx = new Map(); const npps = []; const nIdx = new Map(); const skus = []; const sIdx = new Map();
    const ix = (arr, m, v) => { let i = m.get(v); if (i == null) { i = arr.length; arr.push(v); m.set(v, i); } return i; };
    const info = {}; // oid -> {name, seg, area, m}
    const acc = new Map(); const hist = {}; // oid -> {npp, m}
    if (so && so.v === 2) {
      const d = so.dict;
      for (let r = 0; r < so.len; r++) {
        const m = so.M[r]; const oid = d.o[so.O[r]]; if (!oid) continue;
        const npp0 = d.n[so.N[r]]; const npp = map[npp0] || npp0;
        const h = hist[oid]; if (!h || m >= h.m) hist[oid] = { npp, m };
        const isL3 = L3.has(m), isLY = m === opts.LY; if (!isL3 && !isLY) continue;
        const inf = info[oid]; const nm = d.nm ? d.nm[so.NM[r]] : ''; const on = d.on ? d.on[so.ON[r]] : '';
        if (!inf || m >= inf.m) info[oid] = { name: on || nm || (inf && inf.name) || '', seg: d.s[so.S[r]], area: d.a[so.A[r]], m };
        const key = oid + '\t' + npp + '\t' + d.k[so.K[r]]; let a = acc.get(key); if (!a) { a = [0, 0]; acc.set(key, a); }
        if (isL3) a[0] += so.Q[r]; else a[1] += so.Q[r];
      }
    }
    const chOf = (oid, inf) => {
      if (montSet.has(oid)) return 'MONT';
      const isCO = seg0 && norm(inf.seg).replace(/\s/g, '') === seg0; if (!isCO) return 'GT';
      return kws.some((k) => norm(inf.name).includes(k)) ? 'Ecom' : 'CP';
    };
    const b = [];
    acc.forEach((a, key) => {
      const [oid, npp, sku] = key.split('\t'); const inf = info[oid];
      let oi = oIdx.get(oid); if (oi == null) { oi = o.length; o.push([oid, inf.name, inf.seg, chOf(oid, inf), inf.area]); oIdx.set(oid, oi); }
      b.push([oi, ix(npps, nIdx, npp), ix(skus, sIdx, sku), Math.round(a[0] * 100) / 100, Math.round(a[1] * 100) / 100]);
    });
    const mw = [];
    (opts.mont || []).forEach((x) => {
      const oid = idOf(x.outlet); if (!oid || !(x.v > 0)) return;
      let oi = oIdx.get(oid); if (oi == null) { oi = o.length; o.push([oid, x.name || '', 'MONT', 'MONT', '']); oIdx.set(oid, oi); }
      o[oi][3] = 'MONT';
      mw.push([oi, ix(npps, nIdx, map[x.npp] || x.npp), ix(skus, sIdx, x.sku), Math.round(x.v * 1e4) / 1e4]);
    });
    const histN = {}; Object.keys(hist).forEach((oid) => { histN[oid] = hist[oid].npp; });
    return { v: 1, L3M: opts.L3M.slice(), LY: opts.LY, o, npps, skus, b, mw, hist: histN };
  }

  /* targets: [{area, npp, sku, gt, mont, ecom, cp}]  tip: {oid: case}  tipArea: {oid: area}
   * opts: { hot:[skus], tipOnlyArea? } → { rows, tips, unassigned } */
  function splitOutlet(base, targets, tip, tipArea, opts) {
    opts = opts || {}; const hot = (opts.hot || []).filter(Boolean);
    const o = base.o.map((x) => x.slice()); const oIdx = new Map(o.map((x, i) => [x[0], i]));
    const nL3 = base.L3M.length || 1;
    const tg = {}; const nppArea = {}; const areaNpps = {};
    targets.forEach((t) => {
      tg[K(t.npp, t.sku)] = t; nppArea[t.npp] = t.area;
      (areaNpps[t.area] = areaNpps[t.area] || {}); areaNpps[t.area][t.npp] = (areaNpps[t.area][t.npp] || 0) + Math.max(0, t.gt || 0);
    });
    // base theo NPP
    const B = {}; // npp -> {rows:[{oi,sku,l3,ly}], bySku:{sku:[...]}, byO:{oi:{sku:l3}}}
    const getB = (n) => B[n] || (B[n] = { bySku: {}, byO: {}, lyOf: {} });
    const vos = opts.vos || {}; // outlet con của SubD: không chia số
    base.b.forEach(([oi, ni, si, l3, ly]) => {
      if (vos[o[oi][0]]) return;
      const n = base.npps[ni], s = base.skus[si]; const g = getB(n);
      (g.bySku[s] = g.bySku[s] || []).push(oi); (g.byO[oi] = g.byO[oi] || {})[s] = l3; g.lyOf[oi + '\t' + s] = ly;
    });
    const MW = {}; base.mw.forEach(([oi, ni, si, w]) => { const k = K(base.npps[ni], base.skus[si]); (MW[k] = MW[k] || []).push([oi, w]); });
    const res = new Map(); // key oi\tnpp\tsku -> {split, ch, tip}
    const put = (oi, npp, sku, v, ch) => { if (!v && oi >= 0) return; const k = oi + '\t' + npp + '\t' + sku; const r = res.get(k); if (r) r.split += v; else res.set(k, { oi, npp, sku, split: v, ch }); };
    const unassigned = [];
    const cpIdx = {}; const cpOi = (n) => { if (cpIdx[n] == null) { cpIdx[n] = o.length; o.push(['CP_Tong', 'CP tổng (không chia outlet)', 'Company / Office', 'CP', nppArea[n] || '']); } return cpIdx[n]; };

    // 1) TIP: xác định NPP + cơ cấu SKU cho từng outlet TIP
    const tipList = []; const tipNpp = {}; // npp -> [{oi, T, mix:{sku:w}}]
    Object.keys(tip || {}).forEach((oid) => {
      const T = Math.round(tip[oid] || 0); if (!(T > 0)) return;
      let oi = oIdx.get(oid); const area = (tipArea && tipArea[oid]) || (oi != null ? o[oi][4] : '');
      if (vos[oid]) { if (area && !areaNpps[area]) return; tipList.push({ oi: -1, oid, area, T, npps: [], how: 'Outlet con SubD', vos: vos[oid], got: 0, name: vos[oid].name }); return; }
      if (oi == null) { oi = o.length; o.push([oid, '', '', 'GT', area]); oIdx.set(oid, oi); }
      // NPP: theo Sale Out L3M của outlet (kênh bất kỳ); không có → NPP mua gần nhất; không có → NPP lớn nhất của Area
      const byN = {}; Object.keys(B).forEach((n) => { const x = B[n].byO[oi]; if (x) byN[n] = sum(Object.values(x)); });
      let npps = Object.keys(byN).filter((n) => byN[n] > 0 && nppArea[n]); let how = 'L3M';
      if (!npps.length) {
        const h = base.hist && base.hist[oid];
        if (h && nppArea[h]) { npps = [h]; how = 'Lịch sử mua hàng'; }
        else { const cand = areaNpps[area] || {}; const best = Object.keys(cand).sort((x, y) => cand[y] - cand[x])[0]; if (best) { npps = [best]; how = 'NPP lớn nhất của Area'; } }
      }
      if (!npps.length && area && !areaNpps[area]) return; // outlet thuộc Area ngoài phạm vi đang chia
      const rec = { oi, oid, area, T, npps: [], how }; tipList.push(rec);
      if (!npps.length) { rec.miss = 'Không xác định được NPP'; return; }
      const shares = npps.length > 1 ? lrSplit(T, npps.map((n) => byN[n])) : [T];
      npps.forEach((n, i) => {
        if (!shares[i]) return; const own = (B[n] && B[n].byO[oi]) || {};
        let mix = {}; Object.keys(own).forEach((s) => { if (own[s] > 0 && tg[K(n, s)]) mix[s] = own[s]; });
        let mixHow = 'Cơ cấu SKU L3M của outlet';
        if (!Object.keys(mix).length) { mix = {}; hot.forEach((s) => { const t = tg[K(n, s)]; if (t && t.gt > 0) mix[s] = t.gt; }); mixHow = 'Cơ cấu hot SKU của NPP'; }
        rec.npps.push({ npp: n, T: shares[i], mixHow });
        (tipNpp[n] = tipNpp[n] || []).push({ oi, T: shares[i], mix, rec });
      });
    });

    // 2) theo từng NPP: GT = TIP trước, phần còn lại theo L3M
    const npps = [...new Set(targets.map((t) => t.npp))];
    npps.forEach((n) => {
      const g = B[n] || { bySku: {}, byO: {}, lyOf: {} };
      const skus = targets.filter((t) => t.npp === n).map((t) => t.sku);
      const cap = {}; skus.forEach((s) => { cap[s] = Math.max(0, Math.round(tg[K(n, s)].gt || 0)); if ((tg[K(n, s)].gt || 0) < 0) unassigned.push({ npp: n, sku: s, ch: 'GT', v: Math.round(tg[K(n, s)].gt), why: 'Target GT âm' }); });
      const tl = tipNpp[n] || []; const given = tl.map(() => ({}));
      let need = tl.map((t) => { const ks = Object.keys(t.mix); const sp = lrSplit(t.T, ks.map((s) => t.mix[s])); const x = {}; ks.forEach((s, i) => { if (sp[i]) x[s] = sp[i]; }); return x; });
      for (let round = 0; round < 8 && need.some((x) => Object.keys(x).length); round++) {
        const def = tl.map(() => 0);
        const skuSet = new Set(); need.forEach((x) => Object.keys(x).forEach((s) => skuSet.add(s)));
        skuSet.forEach((s) => {
          const ids = []; const w = []; need.forEach((x, i) => { if (x[s]) { ids.push(i); w.push(x[s]); } });
          const want = sum(w); const c = cap[s] || 0; const giv = want <= c ? w : lrSplit(c, w);
          ids.forEach((i, j) => { given[i][s] = (given[i][s] || 0) + giv[j]; def[i] += w[j] - giv[j]; });
          cap[s] = c - sum(giv);
        });
        need = tl.map((t, i) => {
          if (!(def[i] > 0)) return {};
          const ks = Object.keys(t.mix).filter((s) => (cap[s] || 0) > 0); if (!ks.length) return {};
          const sp = lrSplit(def[i], ks.map((s) => t.mix[s])); const x = {}; ks.forEach((s, j) => { if (sp[j]) x[s] = sp[j]; }); return x;
        });
      }
      const tipOi = new Set(tl.map((t) => t.oi));
      tl.forEach((t, i) => { Object.keys(given[i]).forEach((s) => put(t.oi, n, s, given[i][s], 'GT')); const got = sum(Object.values(given[i])); t.rec.npps.find((x) => x.npp === n).got = got; });
      // phần GT còn lại → outlet GT không có TIP theo L3M SKU; dự phòng: outlet TIP theo L3M; tổng L3M outlet GT
      skus.forEach((s) => {
        const R = cap[s] || 0; if (!(R > 0)) return;
        const isCh = (oi, ch) => o[oi][3] === ch;
        const pick = (filter) => { const ids = (g.bySku[s] || []).filter((oi) => filter(oi) && (g.byO[oi][s] || 0) > 0); return [ids, ids.map((oi) => g.byO[oi][s])]; };
        // outlet TIP nhận đúng số TIP: phần còn lại chỉ chia cho outlet không có TIP
        let [ids, w] = pick((oi) => isCh(oi, 'GT') && !tipOi.has(oi));
        if (!ids.length) { ids = Object.keys(g.byO).map(Number).filter((oi) => isCh(oi, 'GT') && !tipOi.has(oi)); w = ids.map((oi) => sum(Object.values(g.byO[oi]))); }
        if (!(sum(w) > 0)) { unassigned.push({ npp: n, sku: s, ch: 'GT', v: R, why: 'NPP không có outlet GT (ngoài outlet TIP) có Sale Out L3M' }); return; }
        const sp = lrSplit(R, w); ids.forEach((oi, i) => put(oi, n, s, sp[i], 'GT'));
      });
      // MONT / Ecom / CP
      [['mont', 'MONT'], ['ecom', 'Ecom'], ['cp', 'CP']].forEach(([f, ch]) => skus.forEach((s) => {
        const R = Math.round(tg[K(n, s)][f] || 0); if (!R) return;
        if (ch === 'CP') { put(cpOi(n), n, s, R, 'CP'); return; } // CP không chia xuống outlet: để tổng vào mã CP_Tong
        if (R < 0) { unassigned.push({ npp: n, sku: s, ch, v: R, why: 'Số âm' }); return; }
        let ids = [], w = [];
        if (ch === 'MONT') { const m = MW[K(n, s)] || []; ids = m.map((x) => x[0]); w = m.map((x) => x[1]); }
        if (!(sum(w) > 0)) { ids = (g.bySku[s] || []).filter((oi) => o[oi][3] === ch && (g.byO[oi][s] || 0) > 0); w = ids.map((oi) => g.byO[oi][s]); }
        if (!(sum(w) > 0) && ch === 'MONT') { const acc = {}; base.mw.forEach(([oi, ni, , v]) => { if (base.npps[ni] === n) acc[oi] = (acc[oi] || 0) + v; }); ids = Object.keys(acc).map(Number); w = ids.map((oi) => acc[oi]); }
        if (!(sum(w) > 0)) { ids = Object.keys(g.byO).map(Number).filter((oi) => o[oi][3] === ch); w = ids.map((oi) => sum(Object.values(g.byO[oi]))); }
        if (!(sum(w) > 0)) { unassigned.push({ npp: n, sku: s, ch, v: R, why: `NPP không có outlet ${ch}` }); return; }
        const sp = lrSplit(R, w); ids.forEach((oi, i) => put(oi, n, s, sp[i], ch));
      }));
      // dòng có Sale Out L3M nhưng chưa được chia (để vẫn Adjust được)
      Object.keys(g.byO).forEach((oi) => { oi = +oi; Object.keys(g.byO[oi]).forEach((s) => { if (tg[K(n, s)] && g.byO[oi][s] > 0 && o[oi][3] !== 'CP') { const k = oi + '\t' + n + '\t' + s; if (!res.has(k)) res.set(k, { oi, npp: n, sku: s, split: 0, ch: o[oi][3] }); } }); });
    });

    const rows = [];
    res.forEach((r) => {
      const g = B[r.npp]; const l3 = g && g.byO[r.oi] ? (g.byO[r.oi][r.sku] || 0) / nL3 : 0; const ly = g ? g.lyOf[r.oi + '\t' + r.sku] || 0 : 0;
      const ox = o[r.oi];
      rows.push({ area: nppArea[r.npp] || ox[4], npp: r.npp, outlet: ox[0], name: ox[1], seg: ox[2], ch: r.ch || ox[3], sku: r.sku, split: r.split, l3m: l3, ly, tip: tip && tip[ox[0]] ? tip[ox[0]] : 0 });
    });
    tipList.forEach((t) => { if (t.vos) return; t.got = sum(t.npps.map((x) => x.got || 0)); t.name = o[t.oi][1]; t.seg = o[t.oi][2]; });
    return { rows, tips: tipList, unassigned };
  }

  E.parseTIP = parseTIP; E.parseMDM = parseMDM; E.buildOutBase = buildOutBase; E.splitOutlet = splitOutlet; E.idOf = idOf;
})(typeof window !== 'undefined' ? window : globalThis);
