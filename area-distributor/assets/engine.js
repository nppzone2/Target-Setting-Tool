/* Target Setting Tool – calculation engine (no DOM, no SheetJS).
 * Inputs are "array of arrays" (first sheet, header:1) as produced by SheetJS.
 * Developed by Ta Thi Thu Minh
 */
(function (root) {
  'use strict';

  const norm = (s) => String(s == null ? '' : s).replace(/\s+/g, ' ').trim().toLowerCase();
  const num = (v) => {
    if (v == null || v === '') return 0;
    if (typeof v === 'number') return isFinite(v) ? v : 0;
    const n = parseFloat(String(v).replace(/,/g, ''));
    return isFinite(n) ? n : 0;
  };
  const nppCode = (name) => String(name == null ? '' : name).split('-')[0].trim();
  const nextMonth = (m) => { const y = Math.floor(m / 100), mm = m % 100; return mm === 12 ? (y + 1) * 100 + 1 : m + 1; };
  const prevMonth = (m) => { const y = Math.floor(m / 100), mm = m % 100; return mm === 1 ? (y - 1) * 100 + 12 : m - 1; };
  const K = (...a) => a.join('\t');

  /* Find header row: first row (within 30) that contains all `need` names. */
  function findHeader(aoa, need) {
    for (let i = 0; i < Math.min(aoa.length, 30); i++) {
      const row = (aoa[i] || []).map(norm);
      if (need.every((n) => row.includes(norm(n)))) {
        const idx = {};
        row.forEach((h, j) => { if (h && !(h in idx)) idx[h] = j; });
        return { row: i, idx };
      }
    }
    return null;
  }
  const col = (h, ...names) => { for (const n of names) { const j = h.idx[norm(n)]; if (j != null) return j; } return -1; };

  /* ---------- Target M-1 (Target Distributor export) ---------- */
  function parseM1(aoa) {
    const h = findHeader(aoa, ['Area', 'Distributor_Name', 'ShortCode']);
    if (!h) throw new Error('Không tìm thấy dòng tiêu đề (Area, Distributor_Name, ShortCode) trong file Target M-1.');
    const cA = col(h, 'Area'), cD = col(h, 'Distributor_Name'), cS = col(h, 'ShortCode'),
      cM = col(h, 'calendar_month', 'Calendar_Month'), cC = col(h, 'Target (Case)', 'Target_Case'),
      cH = col(h, 'Target (Htls)', 'Target_Htls'), cR = col(h, 'Region');
    if (cC < 0) throw new Error('File Target M-1 thiếu cột "Target (Case)".');
    const rows = []; const months = new Set(); const hlNum = {}, hlDen = {}; let region = '';
    for (let i = h.row + 1; i < aoa.length; i++) {
      const r = aoa[i]; if (!r) continue;
      const area = String(r[cA] == null ? '' : r[cA]).trim(); const sku = String(r[cS] == null ? '' : r[cS]).trim();
      if (!area || !sku) continue;
      const tc = num(r[cC]), th = cH >= 0 ? num(r[cH]) : 0;
      const m = cM >= 0 ? Math.round(num(r[cM])) : 0; if (m) months.add(m);
      if (cR >= 0 && !region) region = String(r[cR] || '');
      rows.push({ area, npp: nppCode(r[cD]), name: String(r[cD] || '').trim(), sku, tcase: tc });
      if (tc > 0 && th > 0) { hlNum[sku] = (hlNum[sku] || 0) + th; hlDen[sku] = (hlDen[sku] || 0) + tc; }
    }
    const hl = {}; Object.keys(hlNum).forEach((s) => { hl[s] = Math.round((hlNum[s] / hlDen[s]) * 1e4) / 1e4; });
    const month = months.size ? Math.max(...months) : 0;
    return { rows, month, hl, region };
  }

  /* ---------- Area-format target file (Item_Code × "<Area>\nSystem_Target/Final_Target") ---------- */
  function parseAreaTarget(aoa, kind) {
    // kind: 'System_Target' | 'Final_Target'
    // 1) wide area format
    for (let i = 0; i < Math.min(aoa.length, 30); i++) {
      const row = aoa[i] || []; const hs = row.map((x) => String(x == null ? '' : x));
      const jSku = hs.findIndex((x) => ['item_code', 'shortcode'].includes(norm(x)));
      const areaCols = [];
      hs.forEach((x, j) => {
        const m = x.replace(/\r/g, '').match(/^(.*?)[\n ]+(System_Target|Final_Target)\s*$/i);
        if (m) areaCols.push({ j, area: m[1].trim(), kind: m[2] });
      });
      if (jSku >= 0 && areaCols.length) {
        const kinds = new Set(areaCols.map((a) => norm(a.kind)));
        const use = kinds.has(norm(kind)) ? norm(kind) : [...kinds][0];
        const cols = areaCols.filter((a) => norm(a.kind) === use);
        const byArea = {}; const skus = [];
        for (let r = i + 1; r < aoa.length; r++) {
          const rr = aoa[r]; if (!rr) continue; const sku = String(rr[jSku] == null ? '' : rr[jSku]).trim(); if (!sku) continue;
          skus.push(sku);
          cols.forEach((c) => { byArea[K(c.area, sku)] = (byArea[K(c.area, sku)] || 0) + num(rr[c.j]); });
        }
        return { format: 'area', kindUsed: cols[0].kind, areas: [...new Set(cols.map((c) => c.area))], skus: [...new Set(skus)], byArea };
      }
    }
    // 2) long format: (Area,) ShortCode, Target (Case)
    const h = findHeader(aoa, ['ShortCode']) || findHeader(aoa, ['Item_Code']);
    if (h) {
      const cS = col(h, 'ShortCode', 'Item_Code'), cA = col(h, 'Area', 'Area_Name'),
        cC = col(h, 'Target (Case)', 'Target_Case', 'Target', kind);
      if (cC >= 0) {
        const byArea = {}, region = {}; const areas = new Set(), skus = new Set();
        for (let r = h.row + 1; r < aoa.length; r++) {
          const rr = aoa[r]; if (!rr) continue; const sku = String(rr[cS] == null ? '' : rr[cS]).trim(); if (!sku) continue;
          skus.add(sku); const v = num(rr[cC]);
          if (cA >= 0 && rr[cA]) { const a = String(rr[cA]).trim(); areas.add(a); byArea[K(a, sku)] = (byArea[K(a, sku)] || 0) + v; }
          region[sku] = (region[sku] || 0) + v;
        }
        return cA >= 0 ? { format: 'area', kindUsed: 'Target (Case)', areas: [...areas], skus: [...skus], byArea }
          : { format: 'region', kindUsed: 'Target (Case)', areas: [], skus: [...skus], region };
      }
    }
    throw new Error('Không nhận diện được định dạng file Target (cần Item_Code × "<Area> System_Target/Final_Target", hoặc ShortCode + Target (Case)).');
  }

  /* ---------- Sale Out by Segment: keep compact rows, aggregate on demand ---------- */
  function compactSO(aoa) {
    const h = findHeader(aoa, ['Area_Name', 'Seller_Name', 'ShortCode', 'Quantity']);
    if (!h) throw new Error('Không tìm thấy các cột Area_Name, Seller_Name, ShortCode, Quantity trong file Sale Out.');
    const cA = col(h, 'Area_Name'), cS = col(h, 'Seller_Name'), cN = col(h, 'Outlet_Name'), cG = col(h, 'Outlet_Segment'),
      cM = col(h, 'OrderMonth', 'Order_Month', 'Calendar_Month'), cK = col(h, 'ShortCode'), cQ = col(h, 'Quantity');
    if (cM < 0) throw new Error('File Sale Out thiếu cột OrderMonth.');
    const cO = col(h, 'Outlet_ID', 'Outlet_Code', 'Outlet ID');
    // lưu dạng cột (typed array) để giữ được mã outlet mà vẫn gọn
    const dict = { a: [], n: [], k: [], s: [], nm: [], o: [], on: [] }; const idx = { a: new Map(), n: new Map(), k: new Map(), s: new Map(), nm: new Map(), o: new Map(), on: new Map() };
    const id = (d, v) => { let i = idx[d].get(v); if (i == null) { i = dict[d].length; dict[d].push(v); idx[d].set(v, i); } return i; };
    const cap = aoa.length; const A = new Int32Array(cap), N = new Int32Array(cap), Kk = new Int32Array(cap), Mo = new Int32Array(cap), Sg = new Int32Array(cap), Nm = new Int32Array(cap), O = new Int32Array(cap), ON = new Int32Array(cap), Q = new Float64Array(cap);
    let len = 0; const names = {}; const months = new Set();
    for (let i = h.row + 1; i < aoa.length; i++) {
      const r = aoa[i]; if (!r) continue; const q = num(r[cQ]); if (!q) continue;
      const m = Math.round(num(r[cM])); if (!m) continue; months.add(m);
      const npp = nppCode(r[cS]); if (!names[npp]) names[npp] = String(r[cS] || '').trim();
      const seg = cG >= 0 ? String(r[cG] || '') : '';
      A[len] = id('a', String(r[cA] || '').trim()); N[len] = id('n', npp); Kk[len] = id('k', String(r[cK] || '').trim()); Mo[len] = m;
      Sg[len] = id('s', seg); Nm[len] = id('nm', /company|office/i.test(seg) && cN >= 0 ? String(r[cN] || '') : '');
      O[len] = id('o', cO >= 0 ? String(r[cO] == null ? '' : r[cO]).trim() : ''); ON[len] = id('on', cN >= 0 ? String(r[cN] || '').trim() : ''); Q[len] = q; len++;
    }
    return { v: 2, dict, A: A.slice(0, len), N: N.slice(0, len), K: Kk.slice(0, len), M: Mo.slice(0, len), S: Sg.slice(0, len), NM: Nm.slice(0, len), O: O.slice(0, len), ON: ON.slice(0, len), Q: Q.slice(0, len), len, names, months: [...months].sort((x, y) => x - y) };
  }

  /* opts: {segment:'Company / Office', ecomKeywords:['shopee','lazada'], mapping:{P468:'P449'}, months:[...]}
   * all  = toàn bộ Sale Out
   * base = Sale Out trừ toàn bộ segment Company/Office (dùng tính tỷ trọng chia)
   * cp   = Company/Office không phải Ecom; ecom = Company/Office có tên chứa từ khoá Ecom (tham khảo khi nhập) */
  /* all = toàn bộ Sale Out; base = trừ segment Company/Office và outlet MONT (dùng tính tỷ trọng chia)
   * cp / ecom = Company/Office (tham khảo khi nhập); mont = outlet MONT */
  function aggregateSO(so, opts) {
    const seg = norm(opts.segment || '').replace(/\s/g, ''); const kws = (opts.ecomKeywords || []).map(norm).filter(Boolean);
    const want = new Set(opts.months); const map = opts.mapping || {}; const mont = opts.montOutlets || null;
    const all = {}, base = {}, cp = {}, ecom = {}, mo = {};
    const put = (o, k, q) => (o[k] = (o[k] || 0) + q);
    const one = (area, npp0, sku, m, q, sg, nm, oid) => {
      const npp = map[npp0] || npp0; const key = K(area, npp, sku, m);
      put(all, key, q);
      const isMont = !!(mont && oid && mont.has(oid));
      if (isMont) { put(mo, key, q); if (opts.excludeMontBase) return; }
      const isCO = seg && norm(sg).replace(/\s/g, '') === seg;
      if (!isCO) put(base, key, q);
      else if (isMont) return; // outlet Company/Office thuộc MONT (vd Icool DC): tính vào MONT, không vào CP/Ecom
      else if (kws.some((k) => norm(nm).includes(k))) put(ecom, key, q);
      else put(cp, key, q);
    };
    if (so.v === 2) {
      const d = so.dict; const segN = d.s.map((x) => x); const nmN = d.nm;
      for (let i = 0; i < so.len; i++) { const m = so.M[i]; if (!want.has(m)) continue; one(d.a[so.A[i]], d.n[so.N[i]], d.k[so.K[i]], m, so.Q[i], segN[so.S[i]], nmN[so.NM[i]], d.o[so.O[i]]); }
    } else {
      for (const r of so.rows) { if (want.has(r[3])) one(r[0], r[1], r[2], r[3], r[4], r[5], r[6], ''); }
    }
    return { all, base, cp, ecom, mont: mo };
  }

  /* File MONT: sheet outlet có cột Code (outlet), "Mã NPP ...", các cột SKU (hl) và "Tổng (hl)" */
  function parseMONT(aoa) {
    for (let i = 0; i < Math.min(aoa.length, 40); i++) {
      const row = (aoa[i] || []).map((x) => String(x == null ? '' : x).trim());
      const jT = row.findIndex((x) => /^tổng\s*\(hl\)$/i.test(x)); const jN = row.findIndex((x) => /^mã npp/i.test(x));
      if (jT < 0 || jN < 0) continue;
      const jC = row.findIndex((x) => /^(code|outlet[_ ]?(id|code))$/i.test(x));
      const meta = ['code', 'outlet name', 'channelname (segment)', 'tier', 'distributor name', 'distributor id', 'subd name', 'subd id'];
      let j0 = 0; row.forEach((x, j) => { if (j < jT && meta.includes(norm(x))) j0 = j + 1; });
      const skuCols = []; for (let j = j0; j < jT; j++) if (row[j]) skuCols.push({ j, sku: row[j] });
      if (jC < 0 || skuCols.length < 2) continue; // bỏ qua sheet tổng hợp, tìm sheet theo outlet
      const byNppSku = {}; const outlets = []; const npps = new Set(); const rows = []; const jName = row.findIndex((x) => norm(x) === 'outlet name');
      for (let r = i + 1; r < aoa.length; r++) {
        const rr = aoa[r]; if (!rr) continue; const npp = nppCode(rr[jN]); if (!npp) continue;
        npps.add(npp); if (jC >= 0 && rr[jC] != null && rr[jC] !== '') outlets.push(String(rr[jC]).trim());
        const oc = jC >= 0 && rr[jC] != null ? String(rr[jC]).trim() : ''; const on = jName >= 0 ? String(rr[jName] || '').trim() : '';
        skuCols.forEach((c) => { const v = num(rr[c.j]); if (v) { byNppSku[K(npp, c.sku)] = (byNppSku[K(npp, c.sku)] || 0) + v; if (oc) rows.push({ outlet: oc, npp, sku: c.sku, v, name: on }); } });
      }
      return { byNppSku, outlets, rows, skus: skuCols.map((c) => c.sku), npps: [...npps] };
    }
    throw new Error('File MONT cần sheet theo outlet có cột "Mã NPP", các cột SKU (hl) và cột "Tổng (hl)".');
  }

  /* Largest-remainder integer split of total R by weights w (array). */
  function lrSplit(R, w) {
    const tot = w.reduce((a, b) => a + b, 0); if (!(tot > 0) || !(R > 0)) return w.map(() => 0);
    const raw = w.map((x) => (R * x) / tot); const fl = raw.map(Math.floor);
    let rem = Math.round(R - fl.reduce((a, b) => a + b, 0));
    const ord = raw.map((x, i) => [x - fl[i], i]).sort((a, b) => b[0] - a[0] || a[1] - b[1]);
    for (let k = 0; k < ord.length && rem > 0; k++, rem--) fl[ord[k][1]] += 1;
    return fl;
  }

  function buildContext(m1, so, opts) {
    const M = opts.M || nextMonth(m1.month); const M1 = prevMonth(M);
    const cand = so.months.filter((m) => m < M1);
    const L3M = cand.slice(-3);
    const LY = M - 100;
    const areas = [...new Set(m1.rows.map((r) => r.area))];
    const nppTot = {}; const nppName = {};
    m1.rows.forEach((r) => { nppTot[K(r.area, r.npp)] = (nppTot[K(r.area, r.npp)] || 0) + r.tcase; nppName[r.npp] = r.name; });
    const active = {}; areas.forEach((a) => { active[a] = []; });
    Object.keys(nppTot).forEach((k) => { const [a, n] = k.split('\t'); if (nppTot[k] > 0) active[a].push(n); });
    Object.keys(active).forEach((a) => active[a].sort());
    const t1 = {}; m1.rows.forEach((r) => { const k = K(r.area, r.npp, r.sku); t1[k] = (t1[k] || 0) + r.tcase; });
    const agg = aggregateSO(so, { ...opts, months: [...L3M, LY] });
    const hl = { ...m1.hl };
    return { M1, M, fileM1: m1.month, L3M, LY, hasLY: so.months.includes(LY), areas, active, nppName: { ...so.names, ...nppName }, t1, agg, hl };
  }
  const HL_DEFAULT = { HA12: 0.0396 };
  const hlOf = (ctx, sku) => (ctx.hl && ctx.hl[sku] != null ? ctx.hl[sku] : HL_DEFAULT[sku] != null ? HL_DEFAULT[sku] : (/^S/.test(sku) ? 0.0768 : 0.0792));

  /* sums helpers over area or area+npp */
  function soSum(ctx, which, area, npp, sku, months) {
    const src = ctx.agg[which]; let s = 0;
    const npps = npp ? [npp] : null;
    for (const m of months) {
      if (npps) s += src[K(area, npp, sku, m)] || 0;
      else for (const n of ctx._sellers(area)) s += src[K(area, n, sku, m)] || 0;
    }
    return s;
  }
  function attachSellers(ctx) {
    const sel = {};
    for (const src of [ctx.agg.all, ctx.agg.base, ctx.agg.cp, ctx.agg.ecom, ctx.agg.mont]) for (const k of Object.keys(src)) { const [a, n] = k.split('\t'); (sel[a] = sel[a] || new Set()).add(n); }
    ctx._sellers = (a) => sel[a] || new Set();
    ctx._skuSet = new Set(); for (const k of Object.keys(ctx.agg.all)) ctx._skuSet.add(k.split('\t')[2]);
    return ctx;
  }

  /* ---------- Region → Area ---------- */
  function splitArea(ctx, regionT, coBySku) {
    coBySku = coBySku || {};
    const areas = ctx.areas.slice(); (regionT.areas || []).forEach((a) => { if (!areas.includes(a)) areas.push(a); });
    const regionBySku = {};
    if (regionT.format === 'area') {
      Object.keys(regionT.byArea).forEach((k) => { const [a, s] = k.split('\t'); regionBySku[s] = (regionBySku[s] || 0) + regionT.byArea[k]; });
    } else Object.assign(regionBySku, regionT.region);
    let areaTotBase = null;
    const t1Area = {}; Object.keys(ctx.t1).forEach((k) => { const [a, , s] = k.split('\t'); t1Area[K(a, s)] = (t1Area[K(a, s)] || 0) + ctx.t1[k]; });
    const out = [];
    const skus = [...new Set([...Object.keys(regionBySku), ...Object.keys(t1Area).map((k) => k.split('\t')[1])])];
    out.regionBySku = regionBySku;
    for (const sku of skus) {
      const RT = Math.round(regionBySku[sku] || 0); const co = Math.round(coBySku[sku] || 0);
      const R = Math.max(0, RT - co);
      const elig = areas.map((a) => (regionT.format === 'area' ? (regionT.byArea[K(a, sku)] || 0) > 0 : true));
      let w = areas.map((a, i) => (elig[i] ? Math.max(0, soSum(ctx, 'base', a, null, sku, ctx.L3M)) : 0));
      let rule = 'SO BQ 3 tháng';
      if (!(w.reduce((x, y) => x + y, 0) > 0)) { w = areas.map((a, i) => (elig[i] ? t1Area[K(a, sku)] || 0 : 0)); rule = 'Fallback: tỷ trọng Target M-1'; }
      if (!(w.reduce((x, y) => x + y, 0) > 0) && regionT.format === 'area') { w = areas.map((a) => regionT.byArea[K(a, sku)] || 0); rule = 'Fallback: giữ số Target input'; }
      if (!(w.reduce((x, y) => x + y, 0) > 0)) {
        if (!areaTotBase) { areaTotBase = {}; for (const k of Object.keys(ctx.agg.base)) { const p = k.split('\t'); if (ctx.L3M.includes(+p[3])) areaTotBase[p[0]] = (areaTotBase[p[0]] || 0) + ctx.agg.base[k]; } }
        w = areas.map((a, i) => (elig[i] ? Math.max(0, areaTotBase[a] || 0) : 0)); rule = 'Fallback: tỷ trọng tổng SO BQ 3 tháng của Area';
      }
      const sp = R > 0 ? lrSplit(R, w) : areas.map(() => 0);
      areas.forEach((a, i) => {
        const sys = regionT.format === 'area' ? regionT.byArea[K(a, sku)] || 0 : null;
        const t1 = t1Area[K(a, sku)] || 0;
        if (!sp[i] && !t1 && !sys) return;
        out.push({ area: a, sku, input: sys, split: sp[i], t1, rule: R > 0 ? rule : RT > 0 ? 'Toàn bộ là Company/Office' : 'Target Region = 0' });
      });
    }
    return out;
  }

  /* ---------- Area → Distributor ----------
   * nppPlan: với mỗi Area × SKU, danh sách NPP + trọng số chia (không phụ thuộc số target) – dùng được cho bản phát hành
   * applyPlan: chia Target Area (đã trừ CP + Ecom) theo plan */
  function nppPlan(ctx, areaSkus, coKeys) {
    const plan = []; const t1Keys = Object.keys(ctx.t1); const co = new Set(coKeys || []);
    for (const as of areaSkus) {
      const [area, sku] = as.split('\t');
      let npps = (ctx.active[area] || []).slice();
      if (!npps.length) npps = [...ctx._sellers(area)].sort();
      const extra = new Set(); t1Keys.forEach((k) => { const [a, n, s] = k.split('\t'); if (a === area && s === sku && ctx.t1[k] > 0 && !npps.includes(n)) extra.add(n); });
      co.forEach((k) => { const [a, n, s] = k.split('\t'); if (a === area && s === sku && !npps.includes(n)) extra.add(n); });
      let w = npps.map((n) => Math.max(0, soSum(ctx, 'base', area, n, sku, ctx.L3M))); let rule = 'SO BQ 3 tháng';
      if (!(w.reduce((x, y) => x + y, 0) > 0)) { w = npps.map((n) => ctx.t1[K(area, n, sku)] || 0); rule = 'Fallback: tỷ trọng Target M-1'; }
      if (!(w.reduce((x, y) => x + y, 0) > 0)) {
        w = npps.map((n) => { let t = 0; for (const k of Object.keys(ctx.agg.base)) { const p = k.split('\t'); if (p[0] === area && p[1] === n && ctx.L3M.includes(+p[3])) t += ctx.agg.base[k]; } return Math.max(0, t); });
        rule = 'Fallback: tỷ trọng tổng SO BQ 3 tháng của NPP';
      }
      const list = npps.concat([...extra]).map((n) => {
        const m = metrics(ctx, area, n, sku);
        return { npp: n, name: ctx.nppName[n] || n, t1: ctx.t1[K(area, n, sku)] || 0, l3m: m.l3m, ly: m.ly, co: co.has(K(area, n, sku)) };
      });
      plan.push({ area, sku, w, rule, npps: list });
    }
    return plan;
  }
  function applyPlan(plan, areaTargets) {
    const out = [];
    for (const p of plan) {
      const R = Math.round(areaTargets[K(p.area, p.sku)] || 0);
      // R âm (Adjust Area làm Target Final < 0): chia phần âm theo cùng tỷ trọng để tổng NPP vẫn khớp Area
      const sp = R > 0 ? lrSplit(R, p.w) : R < 0 ? lrSplit(-R, p.w).map((x) => -x) : p.w.map(() => 0);
      p.npps.forEach((n, i) => {
        const v = i < sp.length ? sp[i] : 0;
        if (!v && !n.t1 && !n.l3m && !n.co) return;
        out.push({ area: p.area, npp: n.npp, name: n.name, sku: p.sku, areaTarget: R, split: v, t1: n.t1, l3m: n.l3m, ly: n.ly, rule: R !== 0 ? p.rule : 'Target Area = 0' });
      });
    }
    return out;
  }
  function areaSkuSet(ctx, areaTargets, coKeys) {
    const set = new Set(Object.keys(areaTargets));
    (coKeys || []).forEach((k) => { const [a, , s] = k.split('\t'); set.add(K(a, s)); });
    Object.keys(ctx.t1).forEach((k) => { const [a, , s] = k.split('\t'); set.add(K(a, s)); });
    return set;
  }
  function splitNpp(ctx, areaTargets, coKeys) {
    return applyPlan(nppPlan(ctx, areaSkuSet(ctx, areaTargets, coKeys), coKeys), areaTargets);
  }

  /* comparison metrics for an Area (npp=null) or NPP row */
  function metrics(ctx, area, npp, sku) {
    const l3 = soSum(ctx, 'all', area, npp, sku, ctx.L3M) / (ctx.L3M.length || 1);
    const ly = ctx.hasLY ? soSum(ctx, 'all', area, npp, sku, [ctx.LY]) : null;
    return { l3m: l3, ly };
  }
  function coRef(ctx, area, npp, sku) {
    const d = ctx.L3M.length || 1;
    return { cp: soSum(ctx, 'cp', area, npp, sku, ctx.L3M) / d, ecom: soSum(ctx, 'ecom', area, npp, sku, ctx.L3M) / d, mont: soSum(ctx, 'mont', area, npp, sku, ctx.L3M) / d };
  }
  /* CP/Ecom input file: (Area), NPP or Distributor_Name, ShortCode, CP, Ecom */
  function parseCO(aoa) {
    const h = findHeader(aoa, ['ShortCode', 'CP']) || findHeader(aoa, ['ShortCode', 'Ecom']);
    if (!h) throw new Error('File Company/Office cần các cột NPP (hoặc Distributor_Name), ShortCode, CP, Ecom.');
    const cN = col(h, 'NPP', 'Distributor_Name', 'Distributor'), cS = col(h, 'ShortCode'), cC = col(h, 'CP'), cE = col(h, 'Ecom', 'E-com');
    if (cN < 0) throw new Error('File Company/Office thiếu cột NPP hoặc Distributor_Name.');
    const out = {};
    for (let i = h.row + 1; i < aoa.length; i++) {
      const r = aoa[i]; if (!r || !r[cN] || !r[cS]) continue;
      const k = K(nppCode(r[cN]), String(r[cS]).trim()); const o = out[k] || (out[k] = { cp: 0, ecom: 0 });
      o.cp += cC >= 0 ? num(r[cC]) : 0; o.ecom += cE >= 0 ? num(r[cE]) : 0;
    }
    return out;
  }
  const growth = (a, b) => (b != null && b > 0 ? a / b - 1 : null);

  root.Engine = { parseM1, parseAreaTarget, compactSO, aggregateSO, buildContext, attachSellers, splitArea, splitNpp, nppPlan, applyPlan, areaSkuSet, metrics, coRef, parseCO, parseMONT, growth, hlOf, lrSplit, nppCode, nextMonth, prevMonth, K };
})(typeof window !== 'undefined' ? window : globalThis);
