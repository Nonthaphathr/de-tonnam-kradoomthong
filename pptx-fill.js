/* pptx-fill.js — เติมข้อมูล DE ต้นน้ำลงไฟล์ต้นแบบ .pptx (ทำงานได้ทั้งเบราว์เซอร์และ Node)
 * ใช้: DEPPTX.build(arrayBuffer, results, {JSZip, DOMParser, XMLSerializer, hideExamples:true})
 */
(function (root) {
  const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
  const FONT = 'Kanit';
  const EMU = 12700; // ต่อ 1 pt

  // ---------- คำสำคัญ: **เน้น**, ร้อยละ/ตัวเลข, รหัส KPI/KRA, ผู้เกี่ยวข้อง (ใน Vision) ----------
  const KCOL = { mark: 'B91C1C', num: '1D4ED8', code: '7C3AED', who: '0F766E' };
  function tokens(text, o = {}) {
    const src = String(text == null ? '' : text);
    const parts = [];
    const re = o.who
      ? /\{#([0-9A-Fa-f]{6})\}(.+?)\{\/\}|==([^=]+)==|\*\*([^*]+)\*\*|((?:KPI|KRA)\s*\d+(?:\.\d+)*)|(ร้อยละ\s*\d+(?:\.\d+)?|\d+(?:\.\d+)?\s*%)|((?<=^|\s)(?:นักเรียน|ครู|ผู้บริหาร|ผู้อำนวยการ|ชุมชนและผู้ปกครอง|ผู้ปกครองและชุมชน))/g
      : /\{#([0-9A-Fa-f]{6})\}(.+?)\{\/\}|==([^=]+)==|\*\*([^*]+)\*\*|((?:KPI|KRA)\s*\d+(?:\.\d+)*)|(ร้อยละ\s*\d+(?:\.\d+)?|\d+(?:\.\d+)?\s*%)/g;
    let last = 0, m;
    while ((m = re.exec(src))) {
      if (m.index > last) parts.push({ t: src.slice(last, m.index) });
      if (m[1] != null) parts.push({ t: m[2].replace(/\*\*|==/g, ''), k: 'col', color: m[1].toUpperCase(), b: /\*\*/.test(m[2]), hl: /==/.test(m[2]) });
      else if (m[3] != null) parts.push({ t: m[3].replace(/\*\*/g, ''), k: 'hl', b: /\*\*/.test(m[3]) });
      else if (m[4] != null) parts.push({ t: m[4], k: 'mark' });
      else if (m[5] != null) parts.push({ t: m[5], k: 'code' });
      else if (m[6] != null) parts.push({ t: m[6], k: 'num' });
      else parts.push({ t: m[7], k: 'who' });
      last = re.lastIndex;
    }
    if (last < src.length) parts.push({ t: src.slice(last) });
    return parts.length ? parts : [{ t: '' }];
  }
  const plain = s => String(s == null ? '' : s).replace(/\*\*|==|\{#[0-9A-Fa-f]{6}\}|\{\/\}/g, '');
  // ตำแหน่งกล่องข้อมูล (EMU) — ใช้ร่วมกันทั้งไฟล์ PPT และหน้าเว็บ
  const LAYOUT = {
    dream: { slide: 21, bg: 's21', knowledge: [650000, 1200000, 11300000, 1290000], attribute: [2750000, 3010000, 9200000, 1500000], ability: [300000, 5040000, 11650000, 1720000] },
    iceberg: { slide: 23, bg: 's23',
      left: { phenomenon: [1350000, 1430000, 4200000, 930000], pattern: [1950000, 2420000, 3600000, 1720000], structure: [1300000, 4220000, 4250000, 1300000], values: [800000, 5590000, 4750000, 1200000] },
      right: { phenomenon: [5660000, 1430000, 4150000, 930000], pattern: [5660000, 2420000, 3590000, 1720000], structure: [5660000, 4220000, 4240000, 1300000], values: [5660000, 5590000, 4440000, 1200000] } },
    vision: { slide: 26, bg: 's26', box: [252217, 855332, 5082719, 5801312],
      right: { phenomenon: [5560000, 1450000, 4190000, 1000000], pattern: [5560000, 2550000, 3890000, 1600000], structure: [5560000, 4240000, 4190000, 1320000], values: [5560000, 5650000, 4190000, 1150000] } },
    rzold: { slide: 29, bg: 's29', box: [520000, 1420000, 11150000, 4700000], colW: [3, 8] },
    review: { slide: 30, bg: 's30', box: [520000, 1560000, 11150000, 4600000], colW: [2.2, 3.2, 3.6, 3], colW3: [3.5, 4.2, 3.3] },
    rzlist: { slide: 32, bg: 's32', box: [6200000, 1950000, 5750000, 4150000] },
    rztable: { slide: 33, bg: 's33', frame: [5301602, 2122428, 6308889, 3969596], body: [5301602, 2662428, 6308889, 3429596], colW: [2576306, 3732583], hdrH: 540000 },
    plan: { slide: 36, bg: 's36', kra: [177606, 941129, 11814048, 523220], hdr0: [185928, 1572366, 2164984, 1000000], body: [185928, 2572366, 11814048, 3837253], hdrH: 1000000, colW: [2164984, 3826867, 4154458, 1667739] },
    roles: { slide: 39, bg: 's39', hdr0: [245362, 1244002, 1888284, 1369658], body: [245362, 2613660, 11701274, 4120346], colW: [1888284, 2331654, 2229428, 1420124, 1915892, 1915892] },
    timeline: { slide: 43, bg: 's43', frame: [261763, 1208797, 11603300], hdrH: [363405, 500825], rowH: 500825, perSlide: 8, colW: [1022995, 2517499, 839413, 847039, 910272, 946241, 992029, 963686, 878654, 878655, 806817] },
    summary: { slide: 44, bg: 's44', body: [185928, 1752600, 11814048, 5046692], colW: [3986719, 4153702, 3673627] },
    align: { slide: 49, bg: 's49', body: [691954, 3939166, 11084408, 1600000], hdrH: 1250000, colW: [847845, 2772557, 4580184, 2883822], colW2: [640000, 2250000, 2900000, 5294408], bodyH2: 2380000 },
    reflect: { slide: 50, bg: 's50', learned: [900000, 2850000, 5150000, 3400000], apply: [6200000, 2850000, 5150000, 3400000] }
  };
  const esc = s => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const arr = v => Array.isArray(v) ? v.filter(x => x != null && (typeof x === 'object' ? !('text' in x) || String(x.text || '').trim() !== '' : String(x).trim() !== '')) : (v ? [v] : []);
  const txt = v => typeof v === 'object' && v ? (v.text || '') : String(v || '');

  // ---------- ประมาณขนาดตัวอักษรให้พอดีกล่อง ----------
  const visLen = s => String(s).replace(/[ัิ-ฺ็-๎]/g, '').length;
  function needH(paras, wEmu, sz) {
    const wpt = wEmu / EMU - 14;
    const cpl = Math.max(4, Math.floor(wpt / (sz * 0.54)));
    let lines = 0;
    for (const p of paras) {
      const t = (p.bullet ? '•  ' : '') + plain(p.text);
      lines += Math.max(1, Math.ceil(visLen(t) / cpl));
    }
    return (lines * sz * 1.3 + paras.length * sz * 0.15 + 10) * EMU;
  }
  function fit(paras, w, h, max = 18, min = 9) {
    for (let sz = max; sz >= min; sz -= 0.5) if (needH(paras, w, sz) <= h) return sz;
    return min;
  }

  // ---------- XML builders ----------
  function rPr(o, sz) {
    let x = `<a:rPr lang="th-TH" sz="${Math.round(sz * 100)}"${o.b ? ' b="1"' : ' b="0"'} dirty="0">`;
    x += `<a:solidFill><a:srgbClr val="${o.color || '1F2937'}"/></a:solidFill>`;
    if (o.hl) x += `<a:highlight><a:srgbClr val="${o.hl}"/></a:highlight>`;
    x += `<a:latin typeface="${FONT}" pitchFamily="2" charset="-34"/><a:cs typeface="${FONT}" pitchFamily="2" charset="-34"/></a:rPr>`;
    return x;
  }
  function paraXml(p, sz) {
    let ppr = '';
    const algn = p.align ? ` algn="${p.align}"` : '';
    if (p.bullet) ppr = `<a:pPr marL="228600" indent="-228600"${algn}><a:spcBef><a:spcPts val="200"/></a:spcBef><a:buFont typeface="Arial"/><a:buChar char="${p.bullet === true ? '•' : esc(p.bullet)}"/></a:pPr>`;
    else ppr = `<a:pPr marL="0" indent="0"${algn}><a:spcBef><a:spcPts val="200"/></a:spcBef><a:buNone/></a:pPr>`;
    const runs = (p.runs || tokens(p.text, { who: p.who }).map(g => g.k === 'col' ? { text: g.t, b: p.b || !!g.b, color: g.color, hl: g.hl ? 'FFF176' : p.hl } : ({ text: g.t, b: p.b || (g.k === 'hl' ? !!g.b : !!g.k), color: g.k && g.k !== 'hl' ? KCOL[g.k] : (g.k === 'hl' && g.b ? KCOL.mark : p.color), hl: g.k === 'hl' ? 'FFF176' : p.hl })))
      .map(r => `<a:r>${rPr(r, p.sz || sz)}<a:t>${esc(r.text)}</a:t></a:r>`).join('');
    return `<a:p>${ppr}${runs}<a:endParaRPr lang="th-TH" sz="${Math.round((p.sz || sz) * 100)}" dirty="0"/></a:p>`;
  }
  const parasXml = (paras, sz) => paras.length ? paras.map(p => paraXml(p, sz)).join('') : `<a:p><a:endParaRPr lang="th-TH" dirty="0"/></a:p>`;

  // รายการ -> paragraphs
  const bullets = (list, o = {}) => arr(list).map(t => ({ text: txt(t), bullet: o.bullet === undefined ? true : o.bullet, b: o.b, color: o.color, hl: (typeof t === 'object' && t && t.existing && o.hlExisting) ? '92D050' : undefined }));
  const head = (t, o = {}) => ({ text: t, b: true, color: o.color || 'B91C1C', sz: o.sz });

  // ---------- DOM helpers ----------
  const elsNS = (node, ns, tag) => Array.from(node.getElementsByTagNameNS(ns, tag));
  function shapeById(doc, id) {
    const c = elsNS(doc, P, 'cNvPr').find(e => e.getAttribute('id') === String(id));
    if (!c) return null;
    let n = c.parentNode;
    while (n && !['sp', 'graphicFrame', 'pic', 'grpSp', 'cxnSp'].includes(n.localName)) n = n.parentNode;
    return n;
  }
  function nextId(doc) {
    return Math.max(1, ...elsNS(doc, P, 'cNvPr').map(e => +e.getAttribute('id') || 0)) + 1;
  }
  function spTree(doc) { return elsNS(doc, P, 'spTree')[0]; }
  function frag(ctx, xml) {
    const d = ctx.parser.parseFromString(`<root xmlns:a="${A}" xmlns:p="${P}" xmlns:r="${R}">${xml}</root>`, 'application/xml');
    return Array.from(d.documentElement.childNodes).filter(n => n.nodeType === 1);
  }
  function append(ctx, doc, parent, xml) {
    for (const n of frag(ctx, xml)) parent.appendChild(doc.importNode(n, true));
  }
  function removeNode(n) { if (n && n.parentNode) n.parentNode.removeChild(n); }
  function setXfrm(sh, x, y, w, h) {
    const xf = elsNS(sh, A, 'xfrm')[0] || elsNS(sh, P, 'xfrm')[0]; if (!xf) return;
    const off = elsNS(xf, A, 'off')[0], ext = elsNS(xf, A, 'ext')[0];
    off.setAttribute('x', Math.round(x)); off.setAttribute('y', Math.round(y));
    ext.setAttribute('cx', Math.round(w)); ext.setAttribute('cy', Math.round(h));
  }
  function getXfrm(sh) {
    const xf = elsNS(sh, A, 'xfrm')[0] || elsNS(sh, P, 'xfrm')[0];
    const off = elsNS(xf, A, 'off')[0], ext = elsNS(xf, A, 'ext')[0];
    return { x: +off.getAttribute('x'), y: +off.getAttribute('y'), w: +ext.getAttribute('cx'), h: +ext.getAttribute('cy') };
  }
  function setShapeText(ctx, doc, sh, paras, o = {}) {
    if (!sh) return;
    const tb = elsNS(sh, P, 'txBody')[0]; if (!tb) return;
    const g = getXfrm(sh);
    const sz = o.sz || fit(paras, g.w - 180000, g.h - 90000, o.max || 18, o.min || 9);
    Array.from(tb.childNodes).filter(n => n.localName === 'p').forEach(removeNode);
    const bp = elsNS(tb, A, 'bodyPr')[0];
    if (bp) {
      Array.from(bp.childNodes).filter(n => ['spAutoFit', 'normAutofit', 'noAutofit'].includes(n.localName)).forEach(removeNode);
      bp.setAttribute('wrap', 'square');
      if (o.anchor) bp.setAttribute('anchor', o.anchor);
    }
    append(ctx, doc, tb, parasXml(paras, sz));
  }
  function replaceText(doc, from, to) {
    for (const t of elsNS(doc, A, 't')) if (t.textContent.includes(from)) t.textContent = t.textContent.split(from).join(to);
  }
  function replacePara(doc, contains, newText) {
    for (const p of elsNS(doc, A, 'p')) {
      const ts = elsNS(p, A, 't');
      if (!ts.map(t => t.textContent).join('').includes(contains)) continue;
      ts[0].textContent = newText;
      ts.slice(1).forEach(t => removeNode(t.parentNode));
      return true;
    }
    return false;
  }
  // จัดกล่องรองข้อความ (ภูเขาน้ำแข็ง): หาขนาดอักษร/จำนวนคอลัมน์ที่ไม่ล้นโซน
  // คืน { sz, cols, hs:[ความสูงแต่ละกล่อง EMU], gap }
  function boxFit(texts, w, h, max = 13, min = 7) {
    const items = texts.map(t => ({ text: t }));
    const boxH = (p, cw, sz) => needH([p], cw - 120000, sz) - 10 * EMU + sz * 0.55 * EMU;
    const tryC = (cols, sz) => {
      const gap = sz * 0.3 * EMU, cw = (w - gap * (cols - 1)) / cols;
      const hs = items.map(p => boxH(p, cw, sz));
      let tot = 0; for (let i = 0; i < hs.length; i += cols) tot += Math.max(...hs.slice(i, i + cols));
      tot += gap * (Math.ceil(hs.length / cols) - 1);
      return { ok: tot <= h, sz, cols, hs, gap, cw };
    };
    const best = cols => { for (let sz = max; sz >= min; sz -= 0.5) { const r = tryC(cols, sz); if (r.ok) return r; } return null; };
    const b1 = best(1), b2 = items.length > 1 ? best(2) : null;
    if (b1 && (!b2 || b1.sz >= Math.min(9.5, b2.sz))) return b1;
    if (b2) return b2;
    // ความเห็นเยอะ: ลอง 3 คอลัมน์ และลดขนาดได้ถึง 6 pt ให้อยู่หน้าเดียว
    for (const c of [3, 2]) { if (items.length < c) continue; for (let sz = min; sz >= 6; sz -= 0.5) { const r = tryC(c, sz); if (r.ok) return r; } }
    return tryC(items.length > 2 ? 3 : items.length > 1 ? 2 : 1, 6);
  }
  // รายการแบบมีกล่องรองข้อความทีละข้อ (ภูเขาน้ำแข็ง)
  function addBoxList(ctx, doc, r, list, o = {}) {
    const items = arr(list).map(t => ({ text: txt(t), color: o.color })).filter(p => p.text.trim()); if (!items.length) return;
    const F = boxFit(items.map(p => p.text), r.w, r.h, o.max || 13, o.min || 7);
    let y = r.y;
    for (let i = 0; i < items.length; i += F.cols) {
      const rowH = Math.max(...F.hs.slice(i, i + F.cols));
      items.slice(i, i + F.cols).forEach((p, j) => addTextBox(ctx, doc, { x: r.x + j * (F.cw + F.gap), y, w: F.cw, h: rowH, paras: [p], sz: F.sz, fill: 'FFFFFF', line: o.line || '93C5FD', anchor: 'ctr', prst: 'roundRect' }));
      y += rowH + F.gap;
    }
  }
  const ZCOL = { phenomenon: '1D4ED8', pattern: '15803D', structure: '7C3AED', values: 'B45309' };
  // ล้างข้อความตัวอย่างในตาราง (ข้อมูลยังไม่มีจากระบบ ให้เว้นว่าง)
  function clearTable(ctx, doc, frame, fromRow = 1, cols = null, hdrCol0 = false) {
    if (!frame) return; const tbl = tblOf(frame); if (!tbl) return;
    rowsOf(tbl).forEach((tr, ri) => cellsOf(tr).forEach((tc, ci) => { if ((ri >= fromRow && (!cols || cols.includes(ci))) || (hdrCol0 && ri === 0 && ci === 0)) setCell(ctx, doc, tc, [{ text: '' }], 12); }));
  }
  function addTextBox(ctx, doc, { x, y, w, h, paras, max = 18, min = 9, fill, line, anchor = 't', sz, prst = 'rect' }) {
    if (!paras.length) return;
    const id = nextId(doc);
    const s = sz || fit(paras, w - 180000, h - 90000, max, min);
    const fillX = fill ? `<a:solidFill><a:srgbClr val="${fill}"/></a:solidFill>` : '<a:noFill/>';
    const lnX = line ? `<a:ln w="12700"><a:solidFill><a:srgbClr val="${line}"/></a:solidFill></a:ln>` : '<a:ln><a:noFill/></a:ln>';
    append(ctx, doc, spTree(doc), `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="DE Fill ${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
      `<p:spPr><a:xfrm><a:off x="${Math.round(x)}" y="${Math.round(y)}"/><a:ext cx="${Math.round(w)}" cy="${Math.round(h)}"/></a:xfrm><a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>${fillX}${lnX}</p:spPr>` +
      `<p:txBody><a:bodyPr wrap="square" lIns="72000" tIns="36000" rIns="72000" bIns="36000" anchor="${anchor}"><a:noAutofit/></a:bodyPr><a:lstStyle/>${parasXml(paras, s)}</p:txBody></p:sp>`);
  }

  // ---------- ตาราง ----------
  function tblOf(frame) { return elsNS(frame, A, 'tbl')[0]; }
  function rowsOf(tbl) { return Array.from(tbl.childNodes).filter(n => n.localName === 'tr'); }
  function cellsOf(tr) { return Array.from(tr.childNodes).filter(n => n.localName === 'tc'); }
  function colWidths(tbl) { return elsNS(tbl, A, 'gridCol').map(g => +g.getAttribute('w')); }
  function setCell(ctx, doc, tc, paras, sz) {
    const old = Array.from(tc.childNodes).find(n => n.localName === 'txBody');
    const nodes = frag(ctx, `<a:txBody><a:bodyPr/><a:lstStyle/>${parasXml(paras, sz)}</a:txBody>`);
    const nn = doc.importNode(nodes[0], true);
    if (old) tc.replaceChild(nn, old); else tc.insertBefore(nn, tc.firstChild);
  }
  function setCellFill(ctx, doc, tc, color) {
    let pr = Array.from(tc.childNodes).find(n => n.localName === 'tcPr');
    if (!pr) { pr = doc.createElementNS(A, 'a:tcPr'); tc.appendChild(pr); }
    Array.from(pr.childNodes).filter(n => ['solidFill', 'noFill', 'gradFill', 'pattFill', 'blipFill', 'grpFill'].includes(n.localName)).forEach(removeNode);
    const f = doc.importNode(frag(ctx, `<a:solidFill><a:srgbClr val="${color}"/></a:solidFill>`)[0], true);
    const before = Array.from(pr.childNodes).find(n => ['cell3D', 'headers', 'extLst'].includes(n.localName));
    if (before) pr.insertBefore(f, before); else pr.appendChild(f);
  }
  function cleanRow(tr) {
    for (const tc of cellsOf(tr)) ['rowSpan', 'vMerge', 'gridSpan', 'hMerge'].forEach(a => tc.removeAttribute(a));
  }
  // ตารางใหม่ทั้งตาราง
  function tableXml(id, { x, y, w, colW, rows, hdrFill = 'C00000', hdrColor = 'FFFFFF', border = 'A6A6A6' }) {
    const tot = colW.reduce((a, b) => a + b, 0);
    const cw = colW.map(c => Math.round(c / tot * w));
    const ln = t => `<a:${t} w="9525"><a:solidFill><a:srgbClr val="${border}"/></a:solidFill></a:${t}>`;
    const rowsX = rows.map((r, ri) => `<a:tr h="${Math.round(r.h || 370840)}">` + r.cells.map(c => {
      const fill = c.fill || (ri === 0 && r.header !== false && rows[0].header ? hdrFill : (c.fill || 'FFFFFF'));
      return `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${parasXml(c.paras, c.sz)}</a:txBody><a:tcPr marL="72000" marR="72000" marT="36000" marB="36000">${ln('lnL')}${ln('lnR')}${ln('lnT')}${ln('lnB')}<a:solidFill><a:srgbClr val="${fill}"/></a:solidFill></a:tcPr></a:tc>`;
    }).join('') + '</a:tr>').join('');
    return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="DE Table ${id}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>` +
      `<p:xfrm><a:off x="${Math.round(x)}" y="${Math.round(y)}"/><a:ext cx="${Math.round(w)}" cy="${Math.round(rows.reduce((a, r) => a + (r.h || 370840), 0))}"/></p:xfrm>` +
      `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="0"/><a:tblGrid>${cw.map(c => `<a:gridCol w="${c}"/>`).join('')}</a:tblGrid>${rowsX}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
  }
  // จัดขนาดตาราง: rows = [{header?, cells:[paras...]}], คืน rows พร้อม sz/h
  function layoutTable(rows, colW, w, availH, max = 14, min = 8.5) {
    const tot = colW.reduce((a, b) => a + b, 0);
    const cw = colW.map(c => c / tot * w - 144000);
    for (let sz = max; sz >= min; sz -= 0.5) {
      const hs = rows.map(r => Math.max(...r.cells.map((ps, i) => needH(ps, cw[i], r.header ? Math.min(sz + 1, 16) : sz))) + 72000);
      if (hs.reduce((a, b) => a + b, 0) <= availH || sz <= min) return { sz, hs, ok: hs.reduce((a, b) => a + b, 0) <= availH };
    }
  }
  function addTable(ctx, doc, { x, y, w, h, colW, header, body, max, min, hdrFill }) {
    const rows = [{ header: true, cells: header.map(t => [{ text: t, b: true, color: 'FFFFFF', align: 'ctr' }]) }, ...body.map(r => ({ cells: r.cells || r, fills: r.fills }))];
    const L = layoutTable(rows, colW, w, h, max, min);
    const id = nextId(doc);
    const xr = rows.map((r, ri) => ({ h: L.hs[ri], header: r.header, cells: r.cells.map((ps, ci) => ({ paras: ps, sz: r.header ? Math.min(L.sz + 1, 16) : L.sz, fill: r.header ? (hdrFill || 'C00000') : (r.fills && r.fills[ci]) || 'FFFFFF' })) }));
    append(ctx, doc, spTree(doc), tableXml(id, { x, y, w, colW, rows: xr, hdrFill }));
    return L;
  }
  // ข้อมูลมาก: ยืดตารางออกทางซ้าย (และลงล่างจนสุดพื้นที่) ให้อยู่ในสไลด์เดียว
  // frame = [x, y, w, h] รวมหัวตาราง; คืนค่ากรอบใหม่ + ความกว้างคอลัมน์ + ขนาดอักษร
  function widenTable(bodyRows, colW, frame, hdrH, o = {}) {
    const [x0, y0, w0, h0] = frame; const right = x0 + w0;
    const leftMin = o.leftMin ?? 250000, bottom = o.bottom ?? 6650000, want = o.want ?? 11, min = o.min ?? 7;
    const tot = colW.reduce((a, b) => a + b, 0);
    const share = o.share || colW.map((c, i) => i === colW.length - 1 ? 0.7 : 0.3 / Math.max(1, colW.length - 1));
    const mk = w => { const ex = w - tot; return colW.map((c, i) => c + ex * share[i]); };
    const rows = bodyRows.map(r => ({ cells: r.cells || r }));
    const tryW = (w, h, m) => { const cw = mk(w); const L = layoutTable(rows, cw, w, h - hdrH, o.max || 14, m); return { cw, L }; };
    // 1) พื้นที่เดิมพอ
    let r = tryW(w0, h0, want); if (r.L.ok) return { x: x0, y: y0, w: w0, h: h0, colW: r.cw, L: r.L, widened: false };
    // 2) ยืดลงล่าง แล้วค่อยยืดซ้ายทีละขั้น
    const hMax = bottom - y0;
    for (let w = w0; w <= right - leftMin + 1; w += 300000) {
      r = tryW(w, hMax, want);
      if (r.L.ok) return { x: right - w, y: y0, w, h: hMax, colW: r.cw, L: r.L, widened: w > w0 };
    }
    // 3) กว้างสุดแล้วยังไม่พอ ลดขนาดอักษรลงจนพอดี
    const w = right - leftMin; r = tryW(w, hMax, min);
    return { x: leftMin, y: y0, w, h: hMax, colW: r.cw, L: r.L, widened: true };
  }
  // Step 9: แบ่งตารางความสอดคล้องเป็นหลายสไลด์ (ฟอร์แมตเดิม) เมื่อข้อความยาว
  function alignPages(rows, o = {}) {
    const a = LAYOUT.align, cw = a.colW2, W = a.body[2], H = o.h || a.bodyH2, min = o.min || 6, max = o.max || 14;
    const cellsOf = r => [[{ text: String(r.no) }], [{ text: r.label, b: true }], [{ text: r.score ? r.score + ' คะแนน' : '' }], String(r.reason || '').split('\n').filter(Boolean).map(t => ({ text: t }))];
    // 1 ประเด็น = 1 หน้า (ไม่เกิน 3 หน้า) — ข้อความยาวให้ย่อขนาดตัวอักษรจนพอดีหน้า
    const pages = rows.map(r => [r]);
    return pages.map(pg => ({ rows: pg, L: layoutTable(pg.map(r => ({ cells: cellsOf(r) })), cw, W, H, max, min) }));
  }
  // แบ่งข้อมูลเป็นหลายสไลด์ตามความสูงที่ประมาณได้
  function chunkRows(body, colW, w, h, headerCells, max, min) {
    const out = []; let cur = [];
    for (const r of body) {
      const test = [...cur, r];
      const L = layoutTable([{ header: true, cells: headerCells.map(t => [{ text: t }]) }, ...test.map(x => ({ cells: x.cells || x }))], colW, w, h, max, min);
      if (!L.ok && cur.length) { out.push(cur); cur = [r]; } else cur = test;
    }
    if (cur.length) out.push(cur);
    return out.length ? out : [[]];
  }

  // ---------- โครงไฟล์ ----------
  async function openPkg(ctx, buf) {
    const zip = await ctx.JSZip.loadAsync(buf);
    const read = async p => ctx.parser.parseFromString(await zip.file(p).async('string'), 'application/xml');
    const pres = await read('ppt/presentation.xml');
    const presRels = await read('ppt/_rels/presentation.xml.rels');
    const types = await read('[Content_Types].xml');
    const relMap = {};
    for (const r of elsNS(presRels, PR, 'Relationship')) relMap[r.getAttribute('Id')] = r.getAttribute('Target');
    const sldIds = elsNS(pres, P, 'sldId');
    const order = sldIds.map(s => ({ el: s, path: 'ppt/' + relMap[s.getAttributeNS(R, 'id') || s.getAttribute('r:id')].replace(/^\/?ppt\//, '') }));
    return { zip, pres, presRels, types, order, docs: {}, read };
  }
  async function slideDoc(pkg, path) {
    if (!pkg.docs[path]) pkg.docs[path] = await pkg.read(path);
    return pkg.docs[path];
  }
  // ทำสำเนาสไลด์ ต่อท้ายหลัง afterEl คืน {path, el}
  async function dupSlide(ctx, pkg, srcPath, afterEl, srcXml) {
    const files = Object.keys(pkg.zip.files).filter(f => /^ppt\/slides\/slide\d+\.xml$/.test(f));
    const n = Math.max(...files.map(f => +f.match(/slide(\d+)\.xml/)[1])) + 1;
    const path = `ppt/slides/slide${n}.xml`;
    pkg.zip.file(path, srcXml);
    const relSrc = srcPath.replace('slides/', 'slides/_rels/') + '.rels';
    if (pkg.zip.file(relSrc)) {
      const rd = ctx.parser.parseFromString(await pkg.zip.file(relSrc).async('string'), 'application/xml');
      elsNS(rd, PR, 'Relationship').filter(r => /notesSlide/.test(r.getAttribute('Type'))).forEach(removeNode);
      pkg.zip.file(path.replace('slides/', 'slides/_rels/') + '.rels', ctx.ser.serializeToString(rd));
    }
    const ov = pkg.types.createElementNS(CT, 'Override');
    ov.setAttribute('PartName', '/' + path);
    ov.setAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml');
    pkg.types.documentElement.appendChild(ov);
    const rels = elsNS(pkg.presRels, PR, 'Relationship');
    const rid = 'rId' + (Math.max(...rels.map(r => +(r.getAttribute('Id').replace(/\D/g, '')) || 0)) + 1);
    const rel = pkg.presRels.createElementNS(PR, 'Relationship');
    rel.setAttribute('Id', rid);
    rel.setAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide');
    rel.setAttribute('Target', `slides/slide${n}.xml`);
    pkg.presRels.documentElement.appendChild(rel);
    const ids = elsNS(pkg.pres, P, 'sldId').map(s => +s.getAttribute('id'));
    const el = pkg.pres.createElementNS(P, 'p:sldId');
    el.setAttribute('id', Math.max(...ids) + 1);
    el.setAttributeNS(R, 'r:id', rid);
    afterEl.parentNode.insertBefore(el, afterEl.nextSibling);
    pkg.docs[path] = ctx.parser.parseFromString(srcXml, 'application/xml');
    return { path, el };
  }
  // ทำสไลด์ต่อชุดข้อมูล: fn(doc, item, index)
  async function perItem(ctx, pkg, num, items, fn) {
    const base = pkg.order[num - 1];
    const srcXml = ctx.ser.serializeToString(await slideDoc(pkg, base.path));
    let after = base.el;
    const targets = [base.path];
    for (let i = 1; i < items.length; i++) {
      const d = await dupSlide(ctx, pkg, base.path, after, srcXml);
      targets.push(d.path); after = d.el;
    }
    for (let i = 0; i < items.length; i++) await fn(pkg.docs[targets[i]], items[i], i);
  }
  function hide(doc) { doc.documentElement.setAttribute('show', '0'); }

  // ---------- ข้อมูล ----------
  // Timeline แผนกิจกรรมหลักปีที่ 1 (จากไฟล์ DE ต้นน้ำ ปี 2568 · ดัชนีเดือน 0=ต.ค. … 9=ก.ค.)
  const Y1_TL = [["แบบบันทึกการเข้าเรียนรายคาบแบบออนไลน์", [1, 2, 3, 4, 5, 6, 7, 8, 9]], ["แบบบันทึกการเข้าแถวแบบออนไลน์", [1, 2, 3, 4, 5, 6, 7, 8, 9]], ["คลินิกติดตามงานค้างของนักเรียน", [1, 2, 3, 4, 5, 6, 7, 8, 9]], ["กิจกรรมการแสดงผลงานรายบุคคล (Thinking Day)", [9]], ["การประเมินพฤติกรรมการทำงานในชั้นเรียน วิชาภาษาไทยและวิชาศิลปะ", [8]], ["ส่งแผนตามกำหนด", [1, 7]], ["สร้างสื่อเทคโนโลยี", [1, 2, 3, 4, 5, 6, 7, 8, 9]], ["กำหนดหลักเกณฑ์การนิเทศให้ละเอียดและเหมาะสมมากขึ้น", [4]], ["ระบบดูแลช่วยเหลือนักเรียน", [2, 9]], ["ประชุมผู้ปกครองทั้ง 2 ภาคเรียน", [2, 3, 4, 5, 6, 7, 8]], ["ประชาสัมพันธ์ผ่านรูปแบบออนไลน์", [1, 2, 3, 4, 5, 6, 7, 8, 9]], ["เพิ่มโครงการ เน้นพัฒนาแหล่งเรียนรู้", [1, 2, 3, 4, 5, 6, 7, 8, 9]], ["เพิ่มช่องทางเยี่ยมบ้านออนไลน์ (Zoom, Google Meet)", [2, 3, 4, 5, 6, 7, 8, 9]], ["เพิ่มเครือข่ายสังคมออนไลน์ให้ผู้ปกครองมีส่วนร่วมติดตามพฤติกรรมผู้เรียน", [2, 3, 4, 5, 6, 7, 8, 9]]];
  const Y1_GROUPS = [{ group: 'นักเรียน', acts: Y1_TL.slice(0, 5).map(x => x[0]) }, { group: 'ครูและผู้บริหาร', acts: Y1_TL.slice(5, 12).map(x => x[0]) }, { group: 'ผู้ปกครองและชุมชน', acts: Y1_TL.slice(12).map(x => x[0]) }];
  const LAYERS = [['phenomenon', 'ปรากฏการณ์ (ของนักเรียน)'], ['pattern', 'แบบแผนพฤติกรรม (ครู ผอ. ผู้ปกครอง)'], ['structure', 'โครงสร้าง (เชิงระบบ)'], ['values', 'ค่านิยมและคุณค่า (ครู ผอ. ผู้ปกครอง)']];
  const TH_M = ['ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.', 'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.'];
  // ช่วงเดือนของ Timeline: {start: เดือนเริ่ม (1-12), year: พ.ศ.ของเดือนเริ่ม, count: 1-12}
  function monthsOf(range) {
    const r = Object.assign({ start: 11, year: 2569, count: 9 }, range || {});
    const n = Math.max(1, Math.min(12, +r.count || 9));
    const out = [];
    for (let i = 0; i < n; i++) { const m = ((+r.start - 1 + i) % 12) + 1; const y = +r.year + Math.floor((+r.start - 1 + i) / 12); out.push({ m, y, label: TH_M[m - 1] }); }
    return out;
  }
  const yearsLabel = ms => { const a = ms[0].y, b = ms[ms.length - 1].y; return a === b ? `${a}` : `${a} - ${b}`; };

  const B = a => ({ x: a[0], y: a[1], w: a[2], h: a[3] });
  async function build(buf, res, deps) {
    const ctx = { JSZip: deps.JSZip, parser: new deps.DOMParser(), ser: new deps.XMLSerializer() };
    const hideEx = deps.hideExamples !== false;
    const pkg = await openPkg(ctx, buf);
    const S = async n => slideDoc(pkg, pkg.order[n - 1].path);
    const y1 = res.y1 || {};
    const school = (res._settings && res._settings.school) || 'โรงเรียนกระดุมทองวิทยา';
    const log = [];

    // หน้าแรก
    replacePara(await S(1), 'กลุ่ม 40', school);

    // ----- 13-17 ข้อมูลปีที่ 1 (ใช้ layout แบบสไลด์ปีที่ 2 · ตัดภาพตัวอย่างออก) -----
    const box = { x: 600000, y: 1560000, w: 10990000, h: 4950000 };
    const dropPics = d => Array.from(d.getElementsByTagNameNS(P, 'pic')).forEach(p => { const nm = (p.getElementsByTagNameNS(P, 'cNvPr')[0] || { getAttribute: () => '' }).getAttribute('name'); const b = p.getElementsByTagNameNS(A, 'blip')[0]; const ext = p.getElementsByTagNameNS(A, 'ext')[0]; if (ext && +ext.getAttribute('cx') > 6000000) removeNode(p); });
    // แทนสไลด์ตัวอย่าง n ด้วยสำเนาสไลด์ src (layout ปีที่ 2) แล้วเติมข้อมูลปีที่ 1
    const swap = async (n, src, fill) => {
      const base = pkg.order[n - 1]; const sx = ctx.ser.serializeToString(await S(src));
      const nd = await dupSlide(ctx, pkg, pkg.order[src - 1].path, base.el, sx);
      removeNode(base.el); await fill(pkg.docs[nd.path]);
    };
    const y1ice = y1.iceberg || {};
    const retitle = (d, id, t) => { const sp = shapeById(d, id); if (!sp) return; const ts = Array.from(sp.getElementsByTagNameNS(A, 't')); if (!ts.length) return; ts[0].textContent = t; ts.slice(1).forEach(x => x.textContent = ''); };
    // 13 ภาพเด็กที่อยากเห็น: layout ภาพเด็ก รู้ / เป็น / ทำได้
    await swap(13, 21, d => {
      [33, 34, 40, 41, 42, 43, 44].forEach(id => removeNode(shapeById(d, id)));
      let K = [], At = [], Ab = [];
      if (y1.dream && !Array.isArray(y1.dream)) { K = arr(y1.dream.knowledge); At = arr(y1.dream.attribute); Ab = arr(y1.dream.ability); }
      else { const list = arr(y1.dream).length ? arr(y1.dream) : arr((y1ice.phenomenon || {}).tobe);
        list.forEach(t => (/รู้|เข้าใจ|ความรู้/.test(txt(t)) ? K : /ทำ|สามารถ|ทักษะ|กล้า|แสดง|ใช้|สื่อสาร|อ่าน|เขียน/.test(txt(t)) ? Ab : At).push(t)); }
      const two = (list, r) => { const Ls = arr(list), h = Math.ceil(Ls.length / 2); if (!Ls.length) return; if (Ls.length <= 3) return addTextBox(ctx, d, { ...r, paras: bullets(Ls), max: 16 });
        addTextBox(ctx, d, { ...r, w: r.w / 2, paras: bullets(Ls.slice(0, h)), max: 16 }); addTextBox(ctx, d, { ...r, x: r.x + r.w / 2, w: r.w / 2, paras: bullets(Ls.slice(h)), max: 16 }); };
      two(K, B(LAYOUT.dream.knowledge)); two(At, B(LAYOUT.dream.attribute)); two(Ab, B(LAYOUT.dream.ability));
      retitle(d, 3, 'ทบทวนปีที่ 1 : ภาพเด็กที่อยากเห็น');
    });
    // 14 ภูเขาน้ำแข็ง: layout ภูเขาน้ำแข็ง (กล่องข้อความ)
    await swap(14, 23, d => {
      for (const [k] of LAYERS) { addBoxList(ctx, d, B(LAYOUT.iceberg.left[k]), (y1ice[k] || {}).asis, { line: 'FCA5A5', color: ZCOL[k] }); addBoxList(ctx, d, B(LAYOUT.iceberg.right[k]), (y1ice[k] || {}).tobe, { color: ZCOL[k] }); }
      retitle(d, 24, 'ทบทวนปีที่ 1 : การวิเคราะห์ภูเขาน้ำแข็ง');
    });
    // ผัง สำคัญ × เร่งด่วน (ใช้ร่วม สไลด์ 15 ปีที่ 1 และ Step 4 ปีที่ 2)
    const rzChart = (d, items, title) => {
      const X0 = 4950000, Y0 = 1950000, W = 6700000, H = 4350000, mx = X0 + W * 0.5, my = Y0 + H * 0.5;
      const ln = (x1, y1_, x2, y2, w = 25400, head) => { const id = nextId(d); append(ctx, d, spTree(d), `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="Axis ${id}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm${y2 < y1_ ? ' flipV="1"' : ''}><a:off x="${Math.min(x1, x2)}" y="${Math.min(y1_, y2)}"/><a:ext cx="${Math.abs(x2 - x1)}" cy="${Math.abs(y2 - y1_)}"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="${w}"><a:solidFill><a:srgbClr val="111827"/></a:solidFill>${head ? '<a:tailEnd type="triangle"/>' : ''}</a:ln></p:spPr></p:cxnSp>`); };
      ln(X0, Y0 + H, X0, Y0, 28575, true); ln(X0, Y0 + H, X0 + W, Y0 + H, 28575, true); ln(mx, Y0 + 150000, mx, Y0 + H - 100000); ln(X0 + 100000, my, X0 + W - 100000, my);
      const lab = (x, y, w, t, o = {}) => addTextBox(ctx, d, { x, y, w, h: 300000, paras: [{ text: t, b: !!o.b, color: o.color || '7C3AED', align: o.align || 'l' }], sz: o.sz || 11 });
      lab(X0 - 1000000, Y0 - 120000, 980000, "สำคัญมาก", { align: "r" }); lab(X0 - 1000000, Y0 + H - 280000, 980000, "สำคัญน้อย", { align: "r" });
      lab(X0, Y0 + H + 20000, 1600000, 'เร่งด่วนน้อย'); lab(X0 + W - 1600000, Y0 + H + 20000, 1600000, 'เร่งด่วนมาก', { align: 'r' });
      addTextBox(ctx, d, { x: mx + 120000, y: Y0 + 100000, w: W * 0.5 - 220000, h: H * 0.5 - 220000, paras: [{ text: title || 'สำคัญมาก · เร่งด่วนมาก', b: true, color: 'BE123C', sz: 12 }, ...items], max: 18, min: 10, fill: 'FFF1F2', line: 'E11D48' });
      addTextBox(ctx, d, { x: 450000, y: 1950000, w: 3300000, h: 1350000, paras: [{ text: 'โจทย์ :', b: true }, { text: 'ใช้เครื่องมือวิเคราะห์ Red Zone วิเคราะห์ปรากฏการณ์ของนักเรียนที่อยากพัฒนาให้สำเร็จภายใน 1 ปี' }], max: 15, fill: 'DBEAFE', line: 'DBEAFE' });
      addTextBox(ctx, d, { x: 450000, y: 3450000, w: 3300000, h: 2850000, paras: [{ text: '1. Quadrant ขวา-บน = สำคัญมาก-เร่งด่วนมาก', b: true, color: '7C3AED' }, { text: '2. Quadrant ซ้าย-บน = สำคัญมาก-เร่งด่วนน้อย', b: true, color: '7C3AED' }, { text: '3. Quadrant ซ้าย-ล่าง = สำคัญน้อย-เร่งด่วนน้อย', b: true, color: '7C3AED' }, { text: '4. Quadrant ขวา-ล่าง = สำคัญน้อย-เร่งด่วนมาก', b: true, color: '7C3AED' }], max: 14, fill: 'FDF4FF', line: 'FDF4FF' });
    };
    // 15 Red Zone: ผัง สำคัญ × เร่งด่วน (Red Zone ปีที่ 1 อยู่กรอบขวาบน)
    {
      const d = await S(15); replaceText(d, 'ตัวอย่าง', 'ทบทวนปีที่ 1'); dropPics(d);
      const rz = arr(y1.redzones), rv = arr(y1.redzones_revised);
      const rvn = n => (rv.find(v => v.from === n) || {}).name;
      const items = (rz.length ? rz : rv).flatMap((r, i) => [{ text: `${i + 1}. ${r.name}`, b: true, color: '111827' }, ...(rvn(r.name) && rvn(r.name) !== r.name ? [{ text: `(หลัง DE ปลายน้ำเปลี่ยนเป็น : ${rvn(r.name)})`, color: '1D4ED8' }] : [])]);
      rzChart(d, items, 'Red Zone ปีที่ 1 (สำคัญมาก · เร่งด่วนมาก)');
    }
    // 16 Vision: layout Vision + ภูเขาน้ำแข็งด้านสิ่งที่อยากให้เกิด
    await swap(16, 26, d => {
      setShapeText(ctx, d, shapeById(d, 14), [{ text: 'Vision ปีที่ 1', b: true, align: 'ctr', sz: 22, color: '1F2937' }, { text: `(ปรับปรุงหลัง DE ปลายน้ำ)`, b: true, align: 'ctr', sz: 16 }, { text: y1.vision_revised || y1.vision || '', who: true }], { max: 17, anchor: 't' });
      for (const [k] of LAYERS) addBoxList(ctx, d, B(LAYOUT.vision.right[k]), (y1ice[k] || {}).tobe, { color: ZCOL[k] });
      retitle(d, 23, 'ทบทวนปีที่ 1 : Vision และเป้าหมาย');
    });
    // 17 แผนกิจกรรมหลักปีที่ 1: ตาราง Timeline + ลูกศร Gantt (เดือนตามไฟล์ DE ต้นน้ำ ปี 2568)
    {
      const d = await S(17); replaceText(d, 'ตัวอย่าง', 'ทบทวนปีที่ 1'); dropPics(d);
      const MS = ['ต.ค.', 'พ.ย.', 'ธ.ค.', 'ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.', 'ก.ค.'];
      const nk = t => txt(t).replace(/[\s\-()（）,]/g, '').slice(0, 14);
      const monOf = a => { if (a && typeof a === 'object' && Array.isArray(a.months)) return a.months; const k = nk(a); const hit = Y1_TL.find(([n]) => nk(n) === k || nk(n).includes(k.slice(0, 10)) || k.includes(nk(n).slice(0, 10))); return hit ? hit[1] : []; };
      const groups = arr(y1.plan).length ? arr(y1.plan).map(g => ({ group: g.group, acts: arr(g.activities) })) : Y1_GROUPS;
      const rows = []; groups.forEach(g => g.acts.forEach((a, k) => rows.push({ g: k ? null : g.group, n: g.acts.length, a: txt(a), m: arr(a && a.months || monOf(a)) })));
      const X = 330000, Y = 1420000, Wt = 11530000, H0 = 330000, H1 = 300000, W0 = 1350000, W1 = 3900000, N = MS.length, WM = (Wt - W0 - W1) / N;
      const RH = Math.min(420000, Math.floor((6600000 - Y - H0 - H1) / Math.max(1, rows.length))); const LN = 'A6A6A6';
      const bx = (x, y, w, h, paras, o = {}) => addTextBox(ctx, d, { x, y, w, h, paras, fill: o.fill || 'FFFFFF', line: LN, anchor: o.anchor || 'ctr', max: o.max || 12, min: o.min || 6, sz: o.sz });
      bx(X, Y, W0, H0 + H1, [{ text: 'ประเด็น', b: true, align: 'ctr', color: 'FFFFFF' }], { fill: '1F2A6B', sz: 13 });
      bx(X + W0, Y, W1, H0 + H1, [{ text: 'กิจกรรม', b: true, align: 'ctr', color: 'FFFFFF' }], { fill: '1F2A6B', sz: 13 });
      bx(X + W0 + W1, Y, WM * N, H0, [{ text: 'ช่วงเดือนในปีที่ 1', b: true, align: 'ctr' }], { fill: 'A9D08E', sz: 12 });
      MS.forEach((m, i) => bx(X + W0 + W1 + i * WM, Y + H0, WM, H1, [{ text: m, b: true, align: 'ctr' }], { fill: 'E2EFDA', sz: 10.5 }));
      let y = Y + H0 + H1; const arrows = [];
      rows.forEach(r => {
        if (r.g != null) bx(X, y, W0, RH * r.n, [{ text: r.g, b: true, align: 'ctr' }], { fill: 'FFFF00', max: 12 });
        bx(X + W0, y, W1, RH, [{ text: '- ' + r.a }], { anchor: 'ctr', max: 10.5, min: 6 });
        MS.forEach((m, i) => bx(X + W0 + W1 + i * WM, y, WM, RH, [{ text: ' ' }], { sz: 6 }));
        let s0 = -1; for (let i = 0; i <= N; i++) { const on = r.m.map(Number).includes(i); if (on && s0 < 0) s0 = i; if (!on && s0 >= 0) { arrows.push({ a: s0, b: i - 1, y }); s0 = -1; } }
        y += RH;
      });
      const ah = Math.min(150000, RH * 0.45);
      arrows.forEach(({ a, b, y }) => { const xs = X + W0 + W1 + a * WM, xe = X + W0 + W1 + (b + 1) * WM, id = nextId(d);
        append(ctx, d, spTree(d), `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Gantt ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${Math.round(xs + 40000)}" y="${Math.round(y + (RH - ah) / 2)}"/><a:ext cx="${Math.round(xe - xs - 80000)}" cy="${Math.round(ah)}"/></a:xfrm><a:prstGeom prst="rightArrow"><a:avLst><a:gd name="adj1" fmla="val 44000"/><a:gd name="adj2" fmla="val 85000"/></a:avLst></a:prstGeom><a:solidFill><a:srgbClr val="22A34A"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="th-TH"/></a:p></p:txBody></p:sp>`); });
    }

    // ----- Step 2 ภาพเด็ก -----
    const dream = res.dream_y2 || {};
    // สไลด์ 19–22 เป็นสไลด์ตัวอย่าง/โจทย์ คงตามต้นฉบับ (ภาพเด็กปีที่ 2 ใส่ในสำเนาของสไลด์ 21 ต่อท้าย)
    if (arr(dream.knowledge).length + arr(dream.attribute).length + arr(dream.ability).length) {
      const b21 = pkg.order[20]; const nd = await dupSlide(ctx, pkg, b21.path, b21.el, ctx.ser.serializeToString(await S(21))); const d = pkg.docs[nd.path];
      {
        [33, 34, 40, 41, 42, 43, 44].forEach(id => removeNode(shapeById(d, id)));
        const two = (list, r) => {
          const L = arr(list), h = Math.ceil(L.length / 2);
          if (L.length <= 3) return addTextBox(ctx, d, { ...r, paras: bullets(L), max: 16 });
          addTextBox(ctx, d, { ...r, w: r.w / 2, paras: bullets(L.slice(0, h)), max: 16 });
          addTextBox(ctx, d, { ...r, x: r.x + r.w / 2, w: r.w / 2, paras: bullets(L.slice(h)), max: 16 });
        };
        two(dream.knowledge, B(LAYOUT.dream.knowledge));
        two(dream.attribute, B(LAYOUT.dream.attribute));
        two(dream.ability, B(LAYOUT.dream.ability));
        replaceText(d, 'Step 2 : ปรับภาพฝันการพัฒนานักเรียน', 'Step 2 : ภาพเด็กที่อยากเห็น ปีที่ 2');
      }
    }
    // ----- ภูเขาน้ำแข็ง -----
    const ice = res.iceberg_y2 || {};
    const L = k => ice[k] || {};
    {
      const d = await S(23);
      for (const [k] of LAYERS) {
        addBoxList(ctx, d, B(LAYOUT.iceberg.left[k]), L(k).asis, { line: 'FCA5A5', color: ZCOL[k] });
        addBoxList(ctx, d, B(LAYOUT.iceberg.right[k]), L(k).tobe, { color: ZCOL[k] });
      }
    }
    if (hideEx) hide(await S(25));
    // ----- Vision -----
    {
      const d = await S(26);
      const v = (res.vision_y2 && res.vision_y2.text) || '';
      const vi = res._vision_ice || ice;
      setShapeText(ctx, d, shapeById(d, 14), [{ text: 'Vision 1 ปี', b: true, align: 'ctr', sz: 22, color: '1F2937' }, { text: `(เป้าหมาย${school})`, b: true, align: 'ctr', sz: 16 }, { text: v, who: true }], { max: 17, anchor: 't' });
      for (const [k] of LAYERS) addBoxList(ctx, d, B(LAYOUT.vision.right[k]), (vi[k] || {}).tobe, { color: ZCOL[k] });
    }
    if (hideEx) hide(await S(27));

    // ----- Step 3.1: 2 สไลด์ (ผัง สำคัญ×เร่งด่วน / KRA นักเรียน + ตาราง KPI เดิม) -----
    {
      const rz = arr(y1.redzones).length ? arr(y1.redzones) : arr(y1.redzones_revised);
      const rv = n => (arr(y1.redzones_revised).find(x => x.from === n) || {}).name;
      const b29 = pkg.order[28];
      const nd = await dupSlide(ctx, pkg, pkg.order[32].path, b29.el, ctx.ser.serializeToString(await S(33))); const d2 = pkg.docs[nd.path];
      const d = await S(29);
      [2, 3].forEach(id => removeNode(shapeById(d, id)));
      rzChart(d, rz.flatMap((r, i) => [{ text: `${i + 1}. ${r.name}`, b: true, color: '111827' }, ...(rv(r.name) && rv(r.name) !== r.name ? [{ text: `(หลัง DE ปลายน้ำเปลี่ยนเป็น : ${rv(r.name)})`, color: '1D4ED8' }] : [])]), 'Red Zone ปีที่ 1 (สำคัญมาก · เร่งด่วนมาก)');
      replaceText(d2, 'ภาพเป้าหมายใหม่ในปีที่ 2', 'ทบทวน Red Zone และ KPI'); replaceText(d2, 'Step 4', 'Step 3');
      setShapeText(ctx, d2, shapeById(d2, 5), [{ runs: [{ text: 'โจทย์ 3.1 : ', b: true, color: 'FF6600' }, { text: 'ทบทวน Red Zone และ KPI เดิม', b: true, color: 'FF6600' }], text: 'โจทย์ 3.1 : ทบทวน Red Zone และ KPI เดิม' }], { sz: 24 });
      removeNode(shapeById(d2, 10));
      addTextBox(ctx, d2, { x: 4700000, y: 1500000, w: 7000000, h: 420000, paras: [{ text: 'KRA : นักเรียน', b: true, color: 'FFFFFF', align: 'ctr' }], sz: 18, fill: '00A651', anchor: 'ctr' });
      const body = rz.map((r, i) => [[head(`${i + 1}. ${r.name}`, { color: '111827' }), ...(rv(r.name) ? [{ text: `(ปลายน้ำปรับเป็น: ${rv(r.name)})`, color: '6B7280' }] : [])], bullets(r.kpis, { bullet: false })]);
      addTable(ctx, d2, { x: 4700000, y: 2000000, w: 7000000, h: 4350000, colW: [2.6, 4.4], header: ['Red Zone ปีที่ 1 (ปัญหาที่อยากแก้)', 'KPI นักเรียน (ที่อยากให้เป็น)'], body, max: 14, min: 7, hdrFill: 'E36C0A' });
    }
    {
      const d = await S(30);
      const rv = res.redzone_review && arr(res.redzone_review.items).length ? res.redzone_review.items : arr(y1.changes);
      if (!rv.length) removeNode(shapeById(d, 2));
    }
    {
      const rv = res.redzone_review && arr(res.redzone_review.items).length ? res.redzone_review.items : arr(y1.changes);
      const ln = t => String(t || '').split(/\n/).map(x => x.trim()).filter(Boolean).map(x => ({ text: x, bullet: true }));
      const revOf = n => (arr(y1.redzones_revised).find(x => x.from === n) || {}).name;
      const a = LAYOUT.review.box;
      if (rv.length) await perItem(ctx, pkg, 30, rv, async (d, r, ri) => {
        removeNode(shapeById(d, 2)); removeNode(shapeById(d, 8));
        const rvn = revOf(r.redzone);
        addTextBox(ctx, d, { x: a[0], y: a[1], w: a[2], h: 600000, paras: [{ text: `Red Zone ${ri + 1}: ${r.redzone || ''}`, b: true, color: 'B91C1C', sz: 20 }, ...(r.status || rvn ? [{ text: [r.status ? `สถานะ: ${r.status}` : '', rvn ? `(ปลายน้ำปรับเป็น: ${rvn})` : ''].filter(Boolean).join('   '), color: '475569', sz: 13 }] : [])], max: 20, fill: 'FFFFFF', line: 'C00000' });
        addTable(ctx, d, { x: a[0], y: a[1] + 680000, w: a[2], h: a[3] - 680000, colW: LAYOUT.review.colW3, header: ['การเปลี่ยนแปลงเชิงปริมาณ', 'การเปลี่ยนแปลงเชิงคุณภาพ', 'สิ่งที่ยังไปไม่ถึง (Gap)'], body: [[ln(r.quant), ln(r.qual), ln(r.gap)]], max: 15, min: 8 });
      });
    }
    // ----- Step 4 -----
    const rz2 = arr(res.redzones_y2 && res.redzones_y2.items);
    {
      const d = await S(32);
      if (rz2.length) {
        // ลบภาพตัวอย่าง (ผัง XY ในรูป) แล้ววาดผังใหม่ ไม่ให้ข้อความซ้อนภาพ
        [25, 26, 29, 30, 31, 32, 33, 34, 35, 36].forEach(id => removeNode(shapeById(d, id)));
        rzChart(d, rz2.map((r, i) => ({ runs: [{ text: `${i + 1}. ${r.name}`, b: true, color: '111827' }, { text: r.type ? `  (${r.type})` : '', color: '1D4ED8' }], text: `${i + 1}. ${r.name}${r.type ? `  (${r.type})` : ''}` })), 'Red Zone ปีที่ 2');
      }
    }
    const kraO = arr(res.redzones_y2 && res.redzones_y2.kra_other);
    if (rz2.length || kraO.length) {
      const base = await S(33);
      const fr = shapeById(base, 10); const g = getXfrm(fr);
      const cw = colWidths(tblOf(fr));
      const body = rz2.map(r => ({ cells: [[head(r.name), ...(r.type ? [{ text: `(${r.type})`, color: '1D4ED8' }] : [])], bullets(r.kpis, { bullet: false })] }));
      const chunks = body.length ? [{ rows: body }] : [];
      if (kraO.length) {
        const kb = kraO.map(k => ({ cells: [[head('KRA ' + (k.kra || ''), { color: '7C3AED' })], bullets(k.kpis, { bullet: false })] }));
        chunks.push({ rows: kb, kra: true });
      }
      await perItem(ctx, pkg, 33, chunks, async (d, ch) => {
        const f = shapeById(d, 10), tbl = tblOf(f), rows = rowsOf(tbl);
        const tpl = rows[1];
        rows[0].setAttribute('h', LAYOUT.rztable.hdrH);
        const W = widenTable(ch.rows, cw, [g.x, g.y, g.w, g.h], LAYOUT.rztable.hdrH);
        setXfrm(f, W.x, W.y, W.w, W.h);
        elsNS(tbl, A, 'gridCol').forEach((gc, i) => gc.setAttribute('w', Math.round(W.colW[i])));
        if (ch.kra) {
          const hc = cellsOf(rows[0]);
          setCell(ctx, d, hc[0], [{ text: 'KRA (ผู้เกี่ยวข้อง)', b: true, align: 'ctr' }], 13);
          setCell(ctx, d, hc[1], [{ text: 'KPI ครู / ผู้บริหาร / ผู้ปกครองและชุมชน', b: true, align: 'ctr' }], 13);
        }
        const Lh = W.L;
        ch.rows.forEach((c, i) => {
          const tr = tpl.cloneNode(true); cleanRow(tr); tr.setAttribute('h', Math.round(Lh.hs[i]));
          cellsOf(tr).forEach((tc, ci) => setCell(ctx, d, tc, c.cells[ci], Lh.sz));
          tbl.appendChild(tr);
        });
        removeNode(tpl);
      });
    }
    else { const d = await S(33); clearTable(ctx, d, shapeById(d, 10), 1); }
    // ----- Step 5 แผนกิจกรรม -----
    const plan = arr(res.plan_y2 && res.plan_y2.items);
    if (plan.length) {
      await perItem(ctx, pkg, 36, plan, async (d, it) => {
        setShapeText(ctx, d, shapeById(d, 27), [{ text: 'KRA นักเรียน : ' + (it.redzone || ''), b: true, color: 'B91C1C' }], { sz: 20 });
        const tbl = tblOf(shapeById(d, 23)); const rows = rowsOf(tbl); const g = getXfrm(shapeById(d, 23));
        rows[0].setAttribute('h', LAYOUT.plan.hdrH);
        const cw = colWidths(tbl);
        setCell(ctx, d, cellsOf(rows[0])[0], [{ text: 'KPI นักเรียน', b: true, align: 'ctr' }, { text: 'ด้าน' + (it.redzone || ''), b: true, align: 'ctr' }], 13);
        const cells = [bullets(it.kpis, { bullet: false }), bullets(it.activities, { hlExisting: true }), bullets(it.quality), bullets(it.measure)];
        if (!arr(it.quality).length) cells[2] = null;
        const Ly = layoutTable([{ cells: cells.map(c => c || [{ text: 'x' }]) }], cw, g.w, 6750000 - g.y - rowsOf(tbl)[0].getAttribute('h') * 1, 14, 8);
        cells.forEach((c, ci) => { if (c) setCell(ctx, d, cellsOf(rows[1])[ci], c, Ly.sz); });
        if (arr(it.activities).some(a => a && a.existing)) addTextBox(ctx, d, { x: 185928, y: 6440000, w: 6000000, h: 330000, paras: [{ runs: [{ text: 'ไฮไลต์สีเขียว', hl: '92D050', b: true }, { text: ' = กิจกรรมที่ทำอยู่แล้ว/ทำต่อ' }], text: '' }], sz: 11 });
      });
    }
    else { const d = await S(36); clearTable(ctx, d, shapeById(d, 23), 1, null, true); setCell(ctx, d, cellsOf(rowsOf(tblOf(shapeById(d, 23)))[0])[0], [{ text: 'KPI นักเรียน', b: true, align: 'ctr' }], 13); }
    if (hideEx) hide(await S(37));
    // ----- Step 6 บทบาท -----
    const roles = res.roles_y2 || {};
    const ri = arr(roles.items);
    if (ri.length) {
      await perItem(ctx, pkg, 39, ri, async (d, it) => {
        const tbl = tblOf(shapeById(d, 2)); const rows = rowsOf(tbl); const g = getXfrm(shapeById(d, 2));
        const cw = colWidths(tbl);
        setCell(ctx, d, cellsOf(rows[0])[0], [{ text: 'KPI นักเรียน', b: true, align: 'ctr' }, { text: 'ด้าน' + (it.redzone || ''), b: true, align: 'ctr' }], 12);
        const pl = plan.find(p => p.redzone === it.redzone) || {};
        const rz = rz2.find(r => r.name === it.redzone) || {};
        const cells = [bullets(arr(it.kpis).length ? it.kpis : (arr(pl.kpis).length ? pl.kpis : rz.kpis), { bullet: false }), bullets(arr(it.activities).length ? it.activities : pl.activities), bullets(it.teacher_ability), bullets(it.teacher_gap), bullets(it.admin), bullets(it.parent)];
        const Ly = layoutTable([{ cells }], cw, g.w, 6800000 - g.y - (+rows[0].getAttribute('h')), 12, 7.5);
        cells.forEach((c, ci) => setCell(ctx, d, cellsOf(rows[1])[ci], c, Ly.sz));
      });
    }
    else { const d = await S(39); clearTable(ctx, d, shapeById(d, 2), 1, null, true); setCell(ctx, d, cellsOf(rowsOf(tblOf(shapeById(d, 2)))[0])[0], [{ text: 'KPI นักเรียน', b: true, align: 'ctr' }], 13); }
    // บทบาทผู้ปกครองต่อ KPI (หน้าตาตามสไลด์ตัวอย่าง 41) — 1 สไลด์ต่อ Red Zone ต่อท้ายตัวอย่าง
    { const pr = ri.filter(it => arr(it.parent).length);
      if (pr.length) { const b41 = pkg.order[40]; const sx = ctx.ser.serializeToString(await S(41)); let after = b41.el;
        for (const it of pr) { const nd = await dupSlide(ctx, pkg, b41.path, after, sx); after = nd.el; const d = pkg.docs[nd.path];
          removeNode(shapeById(d, 11));
          const fr = shapeById(d, 2), tbl = tblOf(fr), rows = rowsOf(tbl), g = getXfrm(fr), cw = colWidths(tbl);
          const pl = plan.find(p => p.redzone === it.redzone) || {}, rz = rz2.find(r => r.name === it.redzone) || {};
          setCell(ctx, d, cellsOf(rows[0])[0], [{ text: 'KPI นักเรียน', b: true, align: 'ctr' }, { text: 'ด้าน' + (it.redzone || ''), b: true, align: 'ctr', color: 'C00000' }], 16);
          const cells = [bullets(arr(it.kpis).length ? it.kpis : (arr(pl.kpis).length ? pl.kpis : rz.kpis), { bullet: false }), arr(it.parent).map((t, k) => ({ text: `${k + 1}. ${txt(t)}` }))];
          const Ly = layoutTable([{ cells }], cw, g.w, 6650000 - g.y - (+rows[0].getAttribute('h')), 16, 8);
          cells.forEach((c, ci) => setCell(ctx, d, cellsOf(rows[1])[ci], c, Ly.sz));
        } } }
    if (hideEx) { hide(await S(40)); hide(await S(41)); }
    // ----- Step 7 Timeline (จำนวนเดือนปรับได้ 1–12 คอลัมน์ ย่อความกว้างให้พอดีตาราง) -----
    const tl = arr(res.timeline_y2 && res.timeline_y2.rows);
    if (tl.length) {
      const per = LAYOUT.timeline.perSlide;
      const ms = monthsOf(res.timeline_y2.range);
      const N = ms.length;
      // ความสูงแถว: ประเมินจากข้อความ (ให้ลูกศร Gantt วางตรงแถวเสมอ) แล้วแบ่งหน้าตามความสูงรวม
      const CW = LAYOUT.timeline.colW, RH = LAYOUT.timeline.rowH, BUDGET = per * RH;
      const actSz = () => 10.5; /* ฟอนต์เท่ากันทุกแถว — ยาวเกินให้ขึ้นหน้าใหม่ */
      const rowHOf = (r, show) => Math.ceil(Math.max(RH, needH([{ text: String(r.activity || '').replace(/^\s*\*(?!\*)\s*/, '') }], CW[1], actSz(r)) * 1.08, show ? needH([{ text: r.redzone || '' }], CW[0], 11) * 1.12 : 0) / 1000) * 1000;
      const chunks = []; { let cur = [], used = 0, prev = null;
        tl.forEach(r => { const h0 = rowHOf(r, r.redzone !== prev || !cur.length); if (cur.length && used + h0 > BUDGET) { chunks.push(cur); cur = []; used = 0; } const h = rowHOf(r, !cur.length || r.redzone !== prev); cur.push(Object.assign({}, r, { _h: h })); used += h; prev = r.redzone; });
        if (cur.length) chunks.push(cur); }
      const fitCells = (tr, n) => {
        let cs = cellsOf(tr);
        while (cs.length > n) { removeNode(cs[cs.length - 1]); cs = cellsOf(tr); }
        while (cs.length < n) { tr.appendChild(cs[cs.length - 1].cloneNode(true)); cs = cellsOf(tr); }
        return cs;
      };
      await perItem(ctx, pkg, 43, chunks, async (d, chunk) => {
        // วาดตาราง Timeline เป็นรูปทรง (ตำแหน่งแน่นอนทุกโปรแกรม) + ลูกศร Gantt สีเขียว
        const fr = shapeById(d, 25); const tbl = tblOf(fr); const rows = rowsOf(tbl); const g = getXfrm(fr);
        const fillOf = tc => { const tp = tc && elsNS(tc, A, 'tcPr')[0]; const sf = tp && Array.from(tp.childNodes).find(n => n.localName === 'solidFill'); const c = sf && elsNS(sf, A, 'srgbClr')[0]; return c ? c.getAttribute('val') : null; };
        const c0 = cellsOf(rows[0]), c1 = cellsOf(rows[1]), cb = cellsOf(rows[rows.length - 1]);
        const F = { hg: fillOf(c0[0]) || '00B050', hl: fillOf(c0.find(c => c.getAttribute('gridSpan')) || c0[2]) || 'A9D08E', hm: fillOf(c1[2]) || 'FFFFFF', rz: fillOf(cb[0]) || 'FBF0FA', act: fillOf(cb[1]) || 'FFFFFF' };
        const [h0, h1] = LAYOUT.timeline.hdrH; const W0 = CW[0], W1 = CW[1], WM = (g.w - W0 - W1) / N; const LN = 'A6A6A6';
        const box = (x, y, w, h, paras, o = {}) => addTextBox(ctx, d, { x, y, w, h, paras, fill: o.fill, line: LN, anchor: o.anchor || 'ctr', max: o.max || 12, min: o.min || 7, sz: o.sz });
        let y = g.y;
        box(g.x, y, W0, h0 + h1, [{ text: 'ประเด็น Red Zone', b: true, align: 'ctr' }], { fill: F.hg, sz: 14 });
        box(g.x + W0, y, W1, h0 + h1, [{ text: 'กิจกรรม', b: true, align: 'ctr' }], { fill: F.hg, sz: 14 });
        box(g.x + W0 + W1, y, WM * N, h0, [{ text: 'ช่วงเดือนในปี พ.ศ. ' + yearsLabel(ms), b: true, align: 'ctr' }], { fill: F.hl, sz: 16 });
        ms.forEach((m, i) => box(g.x + W0 + W1 + i * WM, y + h0, WM, h1, [{ text: m.label, b: true, align: 'ctr' }], { fill: F.hm, sz: N > 9 ? 11 : 12 }));
        y += h0 + h1; let prev = null; const arrows = [];
        chunk.forEach(r => {
          const show = r.redzone !== prev; prev = r.redzone; const h = r._h;
          box(g.x, y, W0, h, show ? [{ text: r.redzone || '', b: true, color: 'B91C1C' }] : [], { fill: F.rz, anchor: 't', max: 11, min: 8 });
          if (!show) addTextBox(ctx, d, { x: g.x, y, w: W0, h, paras: [{ text: ' ' }], fill: F.rz, line: LN, sz: 8 });
          box(g.x + W0, y, W1, h, [{ text: String(r.activity || '').replace(/^\s*\*(?!\*)\s*/, '') }], { fill: F.act, anchor: 'ctr', max: actSz(r), min: actSz(r) });
          ms.forEach((m, i) => addTextBox(ctx, d, { x: g.x + W0 + W1 + i * WM, y, w: WM, h, paras: [{ text: ' ' }], fill: 'FFFFFF', line: LN, sz: 8 }));
          const on = (r.months || []).map(Number);
          let a = -1; ms.forEach((m, mi) => { const isOn = on.includes(m.m); if (isOn && a < 0) a = mi; if (a >= 0 && (!isOn || mi === N - 1)) { arrows.push({ a, b: isOn ? mi : mi - 1, y, h }); a = -1; } });
          y += h;
        });
        removeNode(fr);
        const x0 = g.x + W0 + W1;
        arrows.forEach(({ a, b, y, h }) => {
          const xs = x0 + a * WM, xe = x0 + (b + 1) * WM, ah = 160000, id = nextId(d);
          append(ctx, d, spTree(d), `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Gantt ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${Math.round(xs + 50000)}" y="${Math.round(y + (h - ah) / 2)}"/><a:ext cx="${Math.round(xe - xs - 100000)}" cy="${Math.round(ah)}"/></a:xfrm><a:prstGeom prst="rightArrow"><a:avLst><a:gd name="adj1" fmla="val 44000"/><a:gd name="adj2" fmla="val 85000"/></a:avLst></a:prstGeom><a:solidFill><a:srgbClr val="22A34A"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="th-TH"/></a:p></p:txBody></p:sp>`);
        });
      });
    }
    // ----- สรุปบทบาท (44) -----
    {
      const d = await S(44);
      const sm = roles.summary || {};
      const uniq = l => Array.from(new Set(l.map(txt)));
      const teacher = arr(sm.teacher).length ? sm.teacher : uniq(ri.flatMap(r => arr(r.teacher_ability)));
      const admin = arr(sm.admin).length ? sm.admin : uniq(ri.flatMap(r => arr(r.admin)));
      const parent = arr(sm.parent).length ? sm.parent : uniq(ri.flatMap(r => arr(r.parent)));
      if (teacher.length + admin.length + parent.length) {
        const fr = shapeById(d, 8); const tbl = tblOf(fr); const rows = rowsOf(tbl); const g = getXfrm(fr);
        const cells = [bullets(teacher), bullets(admin), bullets(parent)];
        const Ly = layoutTable([{ cells }], colWidths(tbl), g.w, 6800000 - g.y - (+rows[0].getAttribute('h')), 13, 8);
        cells.forEach((c, ci) => setCell(ctx, d, cellsOf(rows[1])[ci], c, Ly.sz));
      } else clearTable(ctx, d, shapeById(d, 8), 1);
    }
    if (hideEx) hide(await S(45));
    // ----- Step 9 (ข้อความยาว → แบ่งหลายสไลด์ ฟอร์แมตเดิม) -----
    {
      const al = arr(res.alignment && res.alignment.rows);
      const ALBL = ['เป้าหมายการพัฒนานักเรียน', 'จุดเน้นการพัฒนานักเรียน (Red Zone)', 'ความเชื่อมโยงของแผนกิจกรรมใน DE และกิจกรรมในแผนปฏิบัติการ'];
      if (!al.length) { const d = await S(49); clearTable(ctx, d, shapeById(d, 14), 1, [2, 3]); }
      else {
        const pages = alignPages(al.slice(0, 3).map((a, i) => ({ no: i + 1, label: ALBL[i], score: a.score, reason: a.reason || '' })));
        await perItem(ctx, pkg, 49, pages, async (d, pg) => {
          const tbl = tblOf(shapeById(d, 14)); const rows = rowsOf(tbl);
          rows[0].setAttribute('h', LAYOUT.align.hdrH);
          elsNS(tbl, A, 'gridCol').forEach((g, k) => g.setAttribute('w', LAYOUT.align.colW2[k]));
          const fr = shapeById(d, 14), g0 = getXfrm(fr); setXfrm(fr, g0.x, g0.y, LAYOUT.align.colW2.reduce((x, y) => x + y, 0), g0.h);
          const hc = cellsOf(rows[0]);
          setCell(ctx, d, hc[0], [{ text: 'ลำดับ', b: true, align: 'ctr' }], 13);
          setCell(ctx, d, hc[1], [{ text: 'ประเด็น', b: true, align: 'ctr' }], 13);
          setCell(ctx, d, hc[2], [{ text: 'ระดับความสอดคล้อง (1–3 คะแนน)', b: true, align: 'ctr' }, { text: '1 คะแนน สอดคล้องน้อย', bullet: true }, { text: '2 คะแนน สอดคล้องปานกลาง', bullet: true }, { text: '3 คะแนน สอดคล้องมากที่สุด', bullet: true }], 12);
          setCell(ctx, d, hc[3], [{ text: 'เหตุผลประกอบการให้คะแนน', b: true, align: 'ctr' }, { text: '(สิ่งที่สอดคล้องกันคืออะไร / สิ่งที่แตกต่างกันคืออะไร)', b: true, align: 'ctr' }], 13);
          // ข้อความ "แนบไฟล์แผนเพิ่มเติมได้" ทับตารางที่ยาวขึ้น → ลบออก
          elsNS(d, P, 'sp').forEach(sp => { if (/แนบไฟล์แผน/.test(Array.from(sp.getElementsByTagNameNS(A, 't')).map(t => t.textContent).join(''))) removeNode(sp); });
          const body = rows.slice(1);
          pg.rows.forEach((r, k) => {
            const tr = body[k]; tr.setAttribute('h', Math.round(pg.L.hs[k]));
            const cs = cellsOf(tr);
            setCell(ctx, d, cs[0], [{ text: String(r.no), b: true }], pg.L.sz);
            setCell(ctx, d, cs[1], [{ text: r.label + (r.cont ? ' (ต่อ)' : ''), b: true }], pg.L.sz);
            setCell(ctx, d, cs[2], [{ text: r.cont ? '' : (r.score ? `${r.score} คะแนน` : ''), b: true, align: 'ctr', color: 'B91C1C' }], pg.L.sz + 1);
            setCell(ctx, d, cs[3], String(r.reason).split('\n').filter(Boolean).map(t => ({ text: t })), pg.L.sz);
            cs.forEach(tc => { let pr = Array.from(tc.childNodes).find(n => n.localName === 'tcPr'); if (!pr) { pr = d.createElementNS(A, 'a:tcPr'); tc.appendChild(pr); } pr.setAttribute('anchor', 't'); });
          });
          body.slice(pg.rows.length).forEach(removeNode);
        });
      }
    }
    {
      const d = await S(50);
      const rf = res.reflection || {};
      if (arr(rf.learned).length + arr(rf.apply).length) {
        addTextBox(ctx, d, { ...B(LAYOUT.reflect.learned), paras: [head('สิ่งสำคัญที่ได้เรียนรู้', { color: '1D4ED8' }), ...bullets(rf.learned)], max: 15, fill: 'EFF6FF', line: '93C5FD' });
        addTextBox(ctx, d, { ...B(LAYOUT.reflect.apply), paras: [head('สิ่งที่จะนำไปปรับใช้', { color: '15803D' }), ...bullets(rf.apply)], max: 15, fill: 'F0FDF4', line: '86EFAC' });
      }
    }

    // ----- เขียนกลับ -----
    for (const [p, d] of Object.entries(pkg.docs)) if (!p.startsWith('__')) pkg.zip.file(p, ctx.ser.serializeToString(d));
    pkg.zip.file('ppt/presentation.xml', ctx.ser.serializeToString(pkg.pres));
    pkg.zip.file('ppt/_rels/presentation.xml.rels', ctx.ser.serializeToString(pkg.presRels));
    pkg.zip.file('[Content_Types].xml', ctx.ser.serializeToString(pkg.types));
    return pkg.zip.generateAsync({ type: deps.outType || 'blob', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' });
  }

  const api = { build, fit, needH, layoutTable, widenTable, boxFit, ZCOL, alignPages, LAYOUT, tokens, plain, KCOL, monthsOf, yearsLabel, TH_M };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.DEPPTX = api;
})(typeof window !== 'undefined' ? window : globalThis);
