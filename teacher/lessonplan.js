// Lesson plans: the teacher gives the scheme of work (a Word file, a PDF, a photo or pasted text) and the lesson,
// the server's AI writes the plan in the school's form, the teacher checks it and saves it as Word or PDF.
'use strict';
const { teach, clsSel, opts, subs, at, M, esc, api, APP, $, $$ } = window.SLHS;
const LP_KEY = 'slhs-lp-3', LP = { plan: null, file: null, text: '', name: '' };
const lpStore = () => { try { return JSON.parse(localStorage.getItem(LP_KEY)) || { schemes: {}, plans: [] } } catch { return { schemes: {}, plans: [] } } };
const lpSave = o => { try { localStorage.setItem(LP_KEY, JSON.stringify(o)); return true } catch { return false } };

// --- Reading a Word file (.docx is a zip; the words are in word/document.xml) ---
async function zipEntry(buf, want) {
  const v = new DataView(buf), u8 = new Uint8Array(buf); let e = buf.byteLength - 22;
  while (e >= 0 && v.getUint32(e, true) !== 0x06054b50) e--;
  if (e < 0) throw Error('This is not a Word file.');
  let p = v.getUint32(e + 16, true); const n = v.getUint16(e + 10, true);
  for (let i = 0; i < n; i++) {
    const method = v.getUint16(p + 10, true), size = v.getUint32(p + 20, true), nl = v.getUint16(p + 28, true), xl = v.getUint16(p + 30, true), cl = v.getUint16(p + 32, true), off = v.getUint32(p + 42, true);
    const name = new TextDecoder().decode(u8.subarray(p + 46, p + 46 + nl));
    if (name === want) {
      const start = off + 30 + v.getUint16(off + 26, true) + v.getUint16(off + 28, true), data = u8.subarray(start, start + size);
      if (method === 0) return new TextDecoder().decode(data);
      if (method !== 8 || !window.DecompressionStream) throw Error('This phone cannot open this Word file. Save it as PDF, or paste the words.');
      return await new Response(new Blob([data]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).text();
    }
    p += 46 + nl + xl + cl;
  }
  throw Error('This is not a Word file.');
}
async function docxText(file) {
  const x = new DOMParser().parseFromString(await zipEntry(await file.arrayBuffer(), 'word/document.xml'), 'application/xml'), W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main', out = [];
  const para = p => [...p.getElementsByTagNameNS(W, 't')].map(t => t.textContent).join('');
  const walk = n => { for (const c of n.children) { if (c.localName === 'p') { const t = para(c).trim(); if (t) out.push(t) } else if (c.localName === 'tbl') { for (const r of [...c.children].filter(x => x.localName === 'tr')) out.push([...r.children].filter(x => x.localName === 'tc').map(td => [...td.getElementsByTagNameNS(W, 'p')].map(para).join(' ').trim()).join(' | ')) } else walk(c) } };
  walk(x.documentElement);
  const t = out.join('\n').trim(); if (!t) throw Error('No words were found in this Word file.'); return t;
}
// A photo is made smaller before it is sent, so it goes quickly on a slow connection.
function photoData(file) {
  return new Promise((ok, no) => { const i = new Image(), u = URL.createObjectURL(file); i.onload = () => { const k = Math.min(1, 1800 / Math.max(i.width, i.height)), c = document.createElement('canvas'); c.width = Math.round(i.width * k); c.height = Math.round(i.height * k); c.getContext('2d').drawImage(i, 0, 0, c.width, c.height); URL.revokeObjectURL(u); ok(c.toDataURL('image/jpeg', .85).split(',')[1]) }; i.onerror = () => { URL.revokeObjectURL(u); no(Error('This photo cannot be opened. Take it again, or use a JPG.')) }; i.src = u });
}
const b64 = buf => { const u = new Uint8Array(buf); let s = ''; for (let i = 0; i < u.length; i += 32768) s += String.fromCharCode.apply(null, u.subarray(i, i + 32768)); return btoa(s) };

// --- Writing a Word file: a small .docx with a heading, the details and the lesson steps in a table ---
const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0 } return t })();
const crc32 = u => { let c = 0xffffffff; for (let i = 0; i < u.length; i++) c = CRC[(c ^ u[i]) & 255] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0 };
function zip(files) {
  const enc = new TextEncoder(), parts = [], dir = []; let off = 0;
  for (const [name, text] of files) {
    const n = enc.encode(name), d = enc.encode(text), c = crc32(d), h = new DataView(new ArrayBuffer(30));
    h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x800, true); h.setUint32(14, c, true); h.setUint32(18, d.length, true); h.setUint32(22, d.length, true); h.setUint16(26, n.length, true);
    parts.push(new Uint8Array(h.buffer), n, d);
    const g = new DataView(new ArrayBuffer(46)); g.setUint32(0, 0x02014b50, true); g.setUint16(4, 20, true); g.setUint16(6, 20, true); g.setUint16(8, 0x800, true); g.setUint32(16, c, true); g.setUint32(20, d.length, true); g.setUint32(24, d.length, true); g.setUint16(28, n.length, true); g.setUint32(42, off, true);
    dir.push(new Uint8Array(g.buffer), n); off += 30 + n.length + d.length;
  }
  const size = dir.reduce((z, x) => z + x.length, 0), e = new DataView(new ArrayBuffer(22));
  e.setUint32(0, 0x06054b50, true); e.setUint16(8, files.length, true); e.setUint16(10, files.length, true); e.setUint32(12, size, true); e.setUint32(16, off, true);
  return new Blob([...parts, ...dir, new Uint8Array(e.buffer)], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
}
const xe = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '');
// The look of the school's form: Times New Roman, dark blue bars with white words, light blue table heads, grey labels.
const NAVY = '1F3864', HEAD = 'DCE6F1', LAB = 'F2F2F2', NONE = 'D9D9D9';
const TPL = { start: 'START lesson plan (school form)', '3p': '3 Ps lesson plan (Presentation, Practice, Production)', idac: 'IDAC lesson plan (Introduction, Development, Application, Conclusion)' };
const TPL_SHORT = { start: 'START', '3p': '3 Ps', idac: 'IDAC' };
const LEVELS = [['Level 0', 'Prestructural'], ['Level 1', 'Unistructural'], ['Level 2', 'Multi-structural'], ['Level 3', 'Relational'], ['Level 4', 'Extended Abstract']];
const KINDS = [['diagnostic', 'Diagnostic Assessment'], ['formative', 'Formative Assessment'], ['peer', 'Peer Assessment'], ['self', 'Self-Assessment'], ['practical', 'Practical / Performance Assessment']];
const REFLECT = ['What worked well in this lesson?', 'What challenges did students experience?', 'What did the assessment evidence reveal about student learning?', 'What changes or improvements will you make next time?'];
const total = L => (L.steps || []).reduce((z, s) => z + (+s.minutes || 0), 0) + (+L.exit.minutes || 0);
const lessonLabel = (d, L) => `Lesson ${L.no} of ${d.per}${L.title ? ': ' + L.title : ''} (${d.minutes} minutes)`;
const stepName = (d, i) => `STEP ${i + 1}: ${(d.steps || [])[i] || ''}`;

const wr = (t, o = {}) => `<w:r><w:rPr>${o.b ? '<w:b/>' : ''}${o.c ? `<w:color w:val="${o.c}"/>` : ''}${o.sz ? `<w:sz w:val="${o.sz}"/>` : ''}</w:rPr>${String(t ?? '').split('\n').map((l, i) => (i ? '<w:br/>' : '') + `<w:t xml:space="preserve">${xe(l)}</w:t>`).join('')}</w:r>`;
const wp = (runs, o = {}) => `<w:p><w:pPr>${o.brk ? '<w:pageBreakBefore/>' : ''}${o.fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${o.fill}"/>` : ''}<w:spacing w:before="${o.before ?? 0}" w:after="${o.after ?? 40}"/>${o.c ? '<w:jc w:val="center"/>' : ''}</w:pPr>${runs}</w:p>`;
const band = t => wp(wr(t, { b: 1, c: 'FFFFFF' }), { fill: NAVY, before: 200, after: 80 });
const pts = l => (l && l.length ? l : ['']).map(x => wp(wr(x ? '\u2022  ' + x : ''))).join('');
const cell = (inner, w, fill, span) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ''}${fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>` : ''}<w:vAlign w:val="center"/></w:tcPr>${inner || wp('')}</w:tc>`;
const tbl = (rows, grid) => `<w:tbl><w:tblPr><w:tblW w:w="${grid.reduce((a, b) => a + b, 0)}" w:type="dxa"/><w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(b => `<w:${b} w:val="single" w:sz="4" w:color="7F7F7F"/>`).join('')}</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="40" w:type="dxa"/><w:left w:w="100" w:type="dxa"/><w:bottom w:w="40" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${grid.map(w => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>${rows.map(r => `<w:tr>${r.map(c => cell(c.x || wp(wr(c.t, { b: c.b, c: c.col })), c.w, c.fill, c.span)).join('')}</w:tr>`).join('')}</w:tbl>` + wp('', { after: 60 });
function planDocx(d) {
  const p = d.plan, W = 9360, b = [], hd = (t, w, o = {}) => ({ t, w, fill: HEAD, b: 1, ...o }), lb = (t, w) => ({ t, w, fill: LAB, b: 1 }), week = d.kind === 'week';
  b.push(wp(wr(d.subject + (week ? ' Weekly Lesson Plan' : ' Lesson Plan'), { b: 1, sz: 28, c: NAVY }), { c: 1, after: 40 }), wp(wr(TPL[d.tpl] || TPL.start, { sz: 20, c: '595959' }), { c: 1, after: 140 }));
  b.push(tbl([[hd('Term: ' + (d.term || '____'), 2340), hd('Week: ' + (d.week || '____'), 2340), hd(week ? `Lessons: ${d.per} × ${d.minutes} min` : 'Date: ' + (d.date || '____ / ____ / 2027'), 2340), hd('Form: ' + d.cls, 2340)]], [2340, 2340, 2340, 2340]));
  b.push(tbl([[lb('Strand', 2600), { t: p.strand, w: 6760, b: 1 }], [lb('Sub-strand', 2600), { t: p.substrand + (p.timeframe ? `  (Timeframe: ${p.timeframe})` : ''), w: 6760, b: 1 }]], [2600, 6760]));
  b.push(tbl([[{ t: 'Lesson Overview', w: W, span: 2, fill: NAVY, b: 1, col: 'FFFFFF' }], [lb('Major Learning outcome', 2600), { t: p.major, w: 6760 }], [lb('Key Learning outcome', 2600), { t: p.key, w: 6760 }]], [2600, 6760]));
  if (week) b.push(tbl([[hd('Lesson', 1100), hd('Title', 4060), hd('Specific learning outcomes', 4200)], ...p.lessons.map(L => [{ t: String(L.no), w: 1100, b: 1 }, { t: L.title, w: 4060 }, { x: pts(L.slos), w: 4200 }])], [1100, 4060, 4200]));
  p.lessons.forEach((L, k) => {
    b.push(wp(wr(lessonLabel(d, L), { b: 1, sz: 26, c: NAVY }), { brk: week && k > 0, before: 160, after: 100 }));
    b.push(tbl([[lb('Specific learning outcomes', 3400), { x: pts(L.slos), w: 5960 }], [lb('Action verbs in the SLO', 3400), { t: L.verbs, w: 5960 }], [lb('SOLO level of the SLO / Competency level', 3400), { t: L.solo, w: 5960 }]], [3400, 5960]));
    b.push(band('Success Criteria & Marking Rubric'));
    const rw = [2160, 1440, 1440, 1440, 1440, 1440];
    b.push(tbl([[{ t: 'Success Criteria\n(What students will do)', w: rw[0], fill: NAVY, b: 1, col: 'FFFFFF' }, ...LEVELS.map((l, i) => ({ x: wp(wr(l[0] + '\n' + l[1].replace('-', '-\u200b'), { b: 1, c: 'FFFFFF', sz: 20 }), { c: 1 }), w: rw[i + 1], fill: NAVY }))],
      ...(L.rubric || []).map(r => [{ t: r.criterion, w: rw[0], b: 1 }, ...['l0', 'l1', 'l2', 'l3', 'l4'].map((q, i) => r[q] ? { x: wp(wr(r[q], { sz: 20 })), w: rw[i + 1] } : { t: '', w: rw[i + 1], fill: NONE })])], rw));
    b.push(band('Teaching Approach \u2013 Student Learning Activity'));
    (L.steps || []).forEach((s, i) => { b.push(wp(wr(stepName(d, i) + (s.strategy ? ' \u2014 ' + s.strategy : '') + (i === 1 && L.activity ? ` (${L.activity})` : ''), { b: 1, sz: 24 }), { before: 160, after: 60 }));
      b.push(tbl([[hd('Teacher Activities', 4680), hd('Student Activities', 4680)], [{ x: pts(s.teacher), w: 4680 }, { x: pts(s.students), w: 4680 }]], [4680, 4680]));
      b.push(wp(wr('Time Allocation: ', { b: 1 }) + wr(s.minutes + ' minutes'), { after: 100 })); });
    b.push(wp(wr('Total Lesson Time: ', { b: 1 }) + wr(total(L) + ' minutes (steps and exit ticket)'), { before: 60 }));
    b.push(band('Assessment Method'));
    b.push(tbl([[{ x: KINDS.map(([q, t]) => wp(wr((L.assessment[q] ? '\u2611 ' : '\u2610 ') + t))).join(''), w: W }], [{ t: L.assessment.note, w: W }]], [W]));
    b.push(band('Conclusion and Feedback'));
    b.push(tbl([[hd(`Exit Ticket (${L.exit.minutes} minutes)`, W)], [{ x: (L.exit.questions.length ? L.exit.questions : ['']).map((q, i) => wp(wr(q ? (i + 1) + '. ' + q : ''))).join(''), w: W }], [hd('Expected Responses', W)], [{ x: pts(L.exit.answers), w: W }]], [W]));
    b.push(band('Targeted and Differentiated Intervention'));
    b.push(tbl([[hd('Student / Group', 2600), hd('Current SOLO Level', 2200), hd('Targeted Intervention / Next Step', 4560)], ...(L.groups || []).map(g => [{ t: g.group, w: 2600, b: 1 }, { t: g.solo, w: 2200 }, { x: pts(g.steps), w: 4560 }])], [2600, 2200, 4560]));
    b.push(tbl([[{ t: 'Reflection (After the lesson)', w: W, fill: NAVY, b: 1, col: 'FFFFFF' }], ...REFLECT.map(q => [{ x: wp(wr(q, { b: 1 })) + wp(''), w: W }])], [W]));
  });
  b.push(wp(wr('TEACHER SIGNATURE', { b: 1, sz: 24 }), { before: 200, after: 80 }), tbl([[{ x: wp(wr('Teacher Signature')) + wp('') + wp(''), w: 4680 }, { x: wp(wr('Date')) + wp('') + wp(''), w: 4680 }]], [4680, 4680]));
  const doc = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${b.join('')}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`;
  const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman" w:eastAsia="Times New Roman"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="40" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults></w:styles>`;
  return zip([['[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>'],
    ['_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'],
    ['word/_rels/document.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'],
    ['word/document.xml', doc], ['word/styles.xml', styles]]);
}
const planName = d => `${d.kind === 'week' ? 'Weekly plan' : 'Lesson plan'} ${d.cls} ${d.subject}${d.term ? ' T' + d.term : ''}${d.week ? ' W' + d.week : ''}${d.kind === 'week' ? '' : ' L' + d.plan.lessons[0].no} ${TPL_SHORT[d.tpl] || ''} ${(d.plan.lessons[0].title || d.plan.substrand || '').slice(0, 30)}`.replace(/[^A-Za-z0-9 _-]+/g, '').replace(/\s+/g, ' ').trim();
async function saveFile(blob, name) {
  if (APP && APP.save) { const ok = APP.save(name, b64(await blob.arrayBuffer()), blob.type); toast(ok ? `Saved in Downloads: ${name}` : 'Could not save the file. Check the phone has space.'); return }
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 60000); toast('Saved: ' + name);
}

// --- The screen ---
function vPlan(back) {
  const tl = teach('Lesson plans'); if (!tl) return; bar();
  if (back && LP.plan) return showPlan();
  const st = lpStore(), C = tl.find(c => c.cls === at.cls) || tl[0], sl = subs(C), s = sl.includes(at.sub) ? at.sub : sl[0], key = C.cls + '|' + s, old = st.schemes[key];
  if (!LP.file && !LP.text && old) { LP.text = old.text; LP.name = old.name }
  const kind = at.lpk || 'day', per = +(at.lpper || 4), no = Math.min(+(at.lpno || 1), per);
  M.innerHTML = `<h1>Lesson plans</h1><p class="soft" style="margin-top:6px">Give the scheme of work and choose the lesson. The app writes the plan in the template you choose. Always read it and change what is wrong before you use it.</p>
<div class="f">${clsSel(tl)}<label class="full">Subject<select id="lps">${opts(sl, s)}</select></label>
<label class="full">Plan<select id="lpk">${opts([['day', 'Daily lesson plan (one lesson)'], ['week', 'Weekly lesson plan (every lesson of the week)']], kind)}</select></label>
<label class="full">Template<select id="lptp">${opts(Object.entries(TPL), at.lptp || 'start')}</select></label>
<label>Contact times a week<select id="lpper">${opts(['1', '2', '3', '4', '5', '6', '7'].map(n => [n, n + (n === '1' ? ' lesson' : ' lessons')]), String(per))}</select></label>
<label>Minutes a lesson<select id="lpm">${opts([30, 35, 40, 45, 50, 60, 70, 80, 90, 120].map(m => [String(m), m + ' minutes']), String(at.lpm || 50))}</select></label>
<label>Term<select id="lpt2">${opts([['', '–'], '1', '2', '3'], String(at.lpt || ''))}</select></label><label>Week<select id="lpwk">${opts([['', '–'], ...Array.from({ length: 15 }, (_, i) => String(i + 1))], String(at.lpwk || ''))}</select></label>
${kind === 'day' ? `<label>Lesson of the week<select id="lpno">${opts(Array.from({ length: per }, (_, i) => [String(i + 1), `Lesson ${i + 1} of ${per}`]), String(no))}</select></label><label>Date<input id="lpd" type="date" value="${esc(at.lpd || '')}"></label>` : ''}
<label class="full">Topic (optional)<input id="lpf" maxlength="300" placeholder="For example: Characteristics of a wave" value="${esc(at.lpf || '')}"></label></div>
<p class="soft" id="lpsum" style="margin-top:10px"></p>
<section style="margin-top:18px"><h2>Scheme of work</h2><p class="soft" id="lpn" style="margin-top:6px">${LP.name ? 'Using: <b>' + esc(LP.name) + '</b>' : 'Upload a Word file, a PDF or a photo, or paste the words.'}</p>
<label class="tile" style="display:flex;align-items:center;justify-content:center;gap:10px;min-height:58px;margin-top:10px;cursor:pointer;border:2px dashed var(--k10);border-radius:12px">Choose a file or take a photo<input id="lpu" type="file" accept=".docx,.pdf,image/*,application/pdf,application/vnd.openxmlformats-officedocument.wordprocessingml.document" style="position:absolute;width:1px;height:1px;opacity:0"></label>
<details style="margin-top:12px"${LP.text && !LP.file ? ' open' : ''}><summary>Or paste the scheme of work</summary><textarea id="lpt" style="margin-top:8px;min-height:150px" placeholder="Paste the weeks, topics and learning outcomes here">${esc(LP.file ? '' : LP.text)}</textarea></details></section>
<button class="p" id="lpgo" style="width:100%;margin-top:22px;min-height:56px">Make the lesson plan</button><p class="soft" id="lpw" style="margin-top:8px"></p>
${st.plans.length ? `<section style="margin-top:30px"><h2>My last plans</h2>${st.plans.map((d, i) => `<div class="li"><span><b>${esc(d.kind === 'week' ? 'Week ' + (d.week || '') + ': ' + (d.plan.substrand || d.plan.strand) : 'Lesson ' + d.plan.lessons[0].no + ': ' + (d.plan.lessons[0].title || d.plan.substrand))}</b><small>${esc(d.cls)} · ${esc(d.subject)} · ${esc(TPL_SHORT[d.tpl] || '')}${d.date ? ' · ' + esc(d.date) : ''}</small></span><button data-op="${i}">Open</button></div>`).join('')}</section>` : ''}`;
  const keep = () => { at.lpm = $('#lpm').value; at.lpf = $('#lpf').value; at.lpt = $('#lpt2').value; at.lpwk = $('#lpwk').value; at.lpk = $('#lpk').value; at.lptp = $('#lptp').value; at.lpper = $('#lpper').value; if ($('#lpno')) at.lpno = $('#lpno').value; if ($('#lpd')) at.lpd = $('#lpd').value };
  const sum = () => { keep(); const n = +at.lpper, m = +at.lpm; $('#lpsum').innerHTML = at.lpk === 'week' ? `The app writes <b>${n} lesson${n > 1 ? 's' : ''}</b> of ${m} minutes (${n * m} minutes in the week), each with the steps of the ${TPL_SHORT[at.lptp]} template.` : `The app writes <b>lesson ${at.lpno || 1} of ${n}</b>, ${m} minutes, with the steps of the ${TPL_SHORT[at.lptp]} template.` };
  ['#lpm', '#lptp', '#lpno'].forEach(k => $(k) && ($(k).onchange = sum)); sum();
  $('#lpk').onchange = () => { keep(); vPlan() }; $('#lpper').onchange = () => { keep(); vPlan() };
  $('#c').onchange = e => { keep(); at.cls = e.target.value; LP.file = null; LP.text = ''; LP.name = ''; vPlan() };
  $('#lps').onchange = e => { keep(); at.sub = e.target.value; LP.file = null; LP.text = ''; LP.name = ''; vPlan() };
  $$('[data-op]').forEach(b => b.onclick = () => { LP.plan = lpStore().plans[+b.dataset.op]; showPlan() });
  $('#lpt').oninput = e => { LP.file = null; LP.text = e.target.value; LP.name = 'the words you pasted'; $('#lpn').innerHTML = 'Using: <b>the words you pasted</b>' };
  $('#lpu').onchange = async e => {
    const f = e.target.files[0]; if (!f) return; $('#lpn').textContent = 'Reading ' + f.name + '…';
    try {
      if (/\.docx$/i.test(f.name)) { LP.text = await docxText(f); LP.file = null }
      else if (f.type === 'application/pdf' || /\.pdf$/i.test(f.name)) { if (f.size > 6e6) throw Error('This PDF is too big. Use a PDF under 6 MB, or only the pages for this term.'); LP.file = { mime: 'application/pdf', data: b64(await f.arrayBuffer()) }; LP.text = '' }
      else if (/^image\//.test(f.type)) { LP.file = { mime: 'image/jpeg', data: await photoData(f) }; LP.text = '' }
      else if (/\.doc$/i.test(f.name)) throw Error('This is an old Word file (.doc). Open it in Word and save it as .docx or PDF.');
      else throw Error('Use a Word file (.docx), a PDF or a photo.');
      LP.name = f.name; $('#lpn').innerHTML = 'Using: <b>' + esc(f.name) + '</b>'; $('#lpt').value = LP.text;
    } catch (x) { $('#lpn').innerHTML = '<b style="color:var(--red,#b3261e)">' + esc(x.message) + '</b>'; LP.file = null }
  };
  $('#lpgo').onclick = async () => {
    keep(); const sub = $('#lps').value, cl = $('#c').value; if (!LP.file && !LP.text.trim()) return toast('Upload the scheme of work first, or paste it.');
    if (!navigator.onLine) return toast('You need internet to make a lesson plan.');
    const wk = at.lpk === 'week', b = $('#lpgo'); b.disabled = true; b.textContent = wk ? `Writing ${at.lpper} lessons… (up to 3 minutes)` : 'Writing the plan… (up to a minute)'; $('#lpw').textContent = '';
    try {
      const r = await api('lessonPlan', { cls: cl, subject: sub, minutes: +at.lpm, kind: at.lpk, tpl: at.lptp, per: +at.lpper, lesson: +(at.lpno || 1), focus: at.lpf, term: at.lpt, week: at.lpwk, text: LP.file ? '' : LP.text, file: LP.file || undefined, _wait: wk ? 330000 : 150000 });
      LP.plan = { ...r, date: wk ? '' : at.lpd, at: new Date().toISOString() };
      const s2 = lpStore(); if (LP.text && !LP.file) s2.schemes[cl + '|' + sub] = { text: LP.text.slice(0, 60000), name: LP.name };
      s2.plans = [LP.plan, ...s2.plans].slice(0, 15); while (!lpSave(s2) && s2.plans.length > 1) s2.plans.pop();
      showPlan();
    } catch (x) { b.disabled = false; b.textContent = 'Make the lesson plan'; $('#lpw').innerHTML = '<b>' + esc(x.message) + '</b>' }
  };
}
// The plan on screen, in the school form. Tap any part to change it; the change goes into the Word file and the PDF.
// A list is one point on each line.
function showPlan() {
  const d = LP.plan, p = d.plan, week = d.kind === 'week', ed = (k, v, tag = 'div') => `<${tag} contenteditable="true" data-k="${k}" class="lpe">${esc(v)}</${tag}>`, edl = (k, l) => `<div contenteditable="true" data-k="${k}" data-l="1" class="lpe lpl">${(l || []).map(x => `<div>${esc(x)}</div>`).join('') || '<div><br></div>'}</div>`;
  const band = t => `<div class="lpb">${t}</div>`;
  const lesson = (L, k) => { const P = 'lessons.' + k + '.';
    return `<h2 class="lph${week && k ? ' brk' : ''}">Lesson ${L.no} of ${d.per}: ${ed(P + 'title', L.title, 'span')} <span style="font-weight:400">(${d.minutes} minutes)</span></h2>
<table><tr><td class="lab">Specific learning outcomes</td><td>${edl(P + 'slos', L.slos)}</td></tr><tr><td class="lab">Action verbs in the SLO</td><td>${ed(P + 'verbs', L.verbs)}</td></tr><tr><td class="lab">SOLO level of the SLO / Competency level</td><td>${ed(P + 'solo', L.solo)}</td></tr></table>
${band('Success Criteria &amp; Marking Rubric')}<div style="overflow-x:auto"><table style="min-width:560px"><tr><th class="nv">Success Criteria (What students will do)</th>${LEVELS.map(l => `<th class="nv">${l[0]}<br>${l[1]}</th>`).join('')}</tr>${(L.rubric || []).map((r, i) => `<tr><td><b>${ed(P + 'rubric.' + i + '.criterion', r.criterion)}</b></td>${['l0', 'l1', 'l2', 'l3', 'l4'].map(q => `<td class="${r[q] ? '' : 'no'}">${ed(P + 'rubric.' + i + '.' + q, r[q])}</td>`).join('')}</tr>`).join('')}</table></div>
${band('Teaching Approach – Student Learning Activity')}${(L.steps || []).map((s, i) => `<h3>${esc(stepName(d, i))} — ${ed(P + 'steps.' + i + '.strategy', s.strategy, 'span')}</h3><table><tr><th>Teacher Activities</th><th>Student Activities</th></tr><tr><td>${edl(P + 'steps.' + i + '.teacher', s.teacher)}</td><td>${edl(P + 'steps.' + i + '.students', s.students)}</td></tr></table><p class="tm"><b>Time Allocation:</b> ${ed(P + 'steps.' + i + '.minutes', s.minutes, 'span')} minutes</p>`).join('')}
<p><b>Total Lesson Time:</b> <span data-tot="${k}">${total(L)}</span> minutes (steps and exit ticket)</p>
${band('Assessment Method')}<table><tr><td>${KINDS.map(([q, t]) => `<label style="display:block;font-weight:400"><input type="checkbox" data-a="${k}.${q}" ${L.assessment[q] ? 'checked' : ''} style="width:auto;min-height:0;margin-right:6px">${t}</label>`).join('')}</td></tr><tr><td>${ed(P + 'assessment.note', L.assessment.note)}</td></tr></table>
${band('Conclusion and Feedback')}<table><tr><th>Exit Ticket (${ed(P + 'exit.minutes', L.exit.minutes, 'span')} minutes)</th></tr><tr><td><ol style="margin:0;padding-left:22px" contenteditable="true" data-k="${P}exit.questions" data-l="1" class="lpe">${L.exit.questions.map(q => `<li>${esc(q)}</li>`).join('')}</ol></td></tr><tr><th>Expected Responses</th></tr><tr><td>${edl(P + 'exit.answers', L.exit.answers)}</td></tr></table>
${band('Targeted and Differentiated Intervention')}<table><tr><th>Student / Group</th><th>Current SOLO Level</th><th>Targeted Intervention / Next Step</th></tr>${(L.groups || []).map((g, i) => `<tr><td><b>${ed(P + 'groups.' + i + '.group', g.group)}</b></td><td>${ed(P + 'groups.' + i + '.solo', g.solo)}</td><td>${edl(P + 'groups.' + i + '.steps', g.steps)}</td></tr>`).join('')}</table>
<table><tr><th class="nv">Reflection (After the lesson)</th></tr>${REFLECT.map(q => `<tr><td><b>${q}</b><br><br></td></tr>`).join('')}</table>` };
  M.innerHTML = `<div class="noprint"><button id="lpb">Back</button><p class="soft" style="margin-top:10px">Tap any part to change it. In a list, each line is one point. Then save it.${d.left != null ? ` You can make ${d.left} more today.` : ''}</p>${p.notes ? `<p class="msg">${esc(p.notes)}</p>` : ''}
${week && p.lessons.length > 1 ? `<p style="margin:10px 0 0">Go to: ${p.lessons.map(L => `<a href="#lpl${L.no}" class="lk" style="margin-right:12px">Lesson ${L.no}</a>`).join('')}</p>` : ''}
<div class="row" style="display:flex;gap:10px;flex-wrap:wrap;margin:12px 0 18px"><button class="p" id="lpw2">Save as Word</button><button class="p" id="lpp">Save as PDF</button><button id="lpa">Make it again</button></div></div>
<style>.lpd{font-family:'Times New Roman',Times,serif;font-size:15px;color:#000}.lpd h1{font-size:22px;color:#1f3864;text-align:center;margin:0}.lpd .tp{text-align:center;color:#595959;margin:2px 0 10px;font-size:13px}.lpd table{width:100%;border-collapse:collapse;margin:0 0 10px}.lpd td,.lpd th{border:1px solid #7f7f7f;padding:4px 6px;vertical-align:top;text-align:left}.lpd th{background:#dce6f1}.lpd .lab{background:#f2f2f2;font-weight:700;width:28%}.lpd .nv{background:#1f3864;color:#fff}.lpd .no{background:#d9d9d9}.lpb{background:#1f3864;color:#fff;font-weight:700;padding:3px 6px;margin:14px 0 8px}.lpd h3{font-size:16px;margin:12px 0 4px}.lpd .lph{font-size:19px;color:#1f3864;margin:22px 0 8px;padding-top:8px;border-top:3px solid #1f3864}.lpl>div::before{content:'\\2022  '}.lpe{outline:none;min-height:1em}.lpe:focus{background:#fff7d6}.lpd .tm{margin:4px 0 10px}@media print{.lpd table{min-width:0!important}.lpd{font-size:11pt}.lpd tr,.lpd h3{break-inside:avoid}.lpd .brk{break-before:page}}</style>
<div class="lpd"><h1>${esc(d.subject)} ${week ? 'Weekly Lesson Plan' : 'Lesson Plan'}</h1><p class="tp">${esc(TPL[d.tpl] || TPL.start)}</p>
<table><tr><th>Term: ${esc(d.term || '____')}</th><th>Week: ${esc(d.week || '____')}</th><th>${week ? `Lessons: ${d.per} × ${d.minutes} min` : `Date: ${ed('date', d.date || '____ / ____ / 2027', 'span')}`}</th><th>Form: ${esc(d.cls)}</th></tr></table>
<table><tr><td class="lab">Strand</td><td><b>${ed('strand', p.strand, 'span')}</b></td></tr><tr><td class="lab">Sub-strand</td><td><b>${ed('substrand', p.substrand, 'span')}</b> (Timeframe: ${ed('timeframe', p.timeframe, 'span')})</td></tr></table>
<table><tr><th colspan="2" class="nv">Lesson Overview</th></tr><tr><td class="lab">Major Learning outcome</td><td>${ed('major', p.major)}</td></tr><tr><td class="lab">Key Learning outcome</td><td>${ed('key', p.key)}</td></tr></table>
${p.lessons.map((L, k) => `<div id="lpl${L.no}">${lesson(L, k)}</div>`).join('')}
<h3>TEACHER SIGNATURE</h3><table><tr><td style="width:50%;height:60px">Teacher Signature</td><td>Date</td></tr></table></div>`;
  const store = () => { const s = lpStore(), j = s.plans.findIndex(x => x.at === d.at); if (j >= 0) { s.plans[j] = d; lpSave(s) } };
  $$('.lpe').forEach(e => e.oninput = () => {
    const k = e.dataset.k.split('.'); if (k[0] === 'date') { d.date = e.innerText.trim(); return store() }
    const v = e.dataset.l ? [...e.children].map(x => x.innerText.trim()).filter(Boolean) : e.innerText.trim();
    let o = p; for (let i = 0; i < k.length - 1; i++) o = o[k[i]]; const last = k[k.length - 1]; o[last] = last === 'minutes' ? (+v || 0) : v;
    if (last === 'minutes' && k[0] === 'lessons') { const t = $(`[data-tot="${k[1]}"]`); if (t) t.textContent = total(p.lessons[+k[1]]) } store();
  });
  $$('[data-a]').forEach(c => c.onchange = () => { const [k, q] = c.dataset.a.split('.'); p.lessons[+k].assessment[q] = c.checked; store() });
  $('#lpb').onclick = () => { LP.plan = null; vPlan() };
  $('#lpa').onclick = () => { LP.plan = null; vPlan() };
  $('#lpw2').onclick = () => saveFile(planDocx(d), planName(d) + '.docx');
  $('#lpp').onclick = () => { const t = document.title; document.title = planName(d); if (APP && APP.print) APP.print(planName(d)); else window.print(); setTimeout(() => document.title = t, 1500) };
}
window.vPlan = vPlan;
