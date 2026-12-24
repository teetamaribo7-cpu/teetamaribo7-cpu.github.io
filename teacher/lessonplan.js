// Lesson plans: the teacher gives the scheme of work (a Word file, a PDF, a photo or pasted text) and the lesson,
// the server's AI writes the plan in the school's form, the teacher checks it and saves it as Word or PDF.
'use strict';
const { teach, clsSel, opts, subs, at, M, esc, api, APP, $, $$ } = window.SLHS;
const LP_KEY = 'slhs-lp-1', LP = { plan: null, file: null, text: '', name: '' };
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
const wr = (t, o = {}) => `<w:r>${o.b || o.sz || o.c ? `<w:rPr>${o.b ? '<w:b/>' : ''}${o.c ? `<w:color w:val="${o.c}"/>` : ''}${o.sz ? `<w:sz w:val="${o.sz}"/>` : ''}</w:rPr>` : ''}${String(t ?? '').split('\n').map((l, i) => (i ? '<w:br/>' : '') + `<w:t xml:space="preserve">${xe(l)}</w:t>`).join('')}</w:r>`;
const wp = (runs, o = {}) => `<w:p><w:pPr>${o.c ? '<w:jc w:val="center"/>' : ''}<w:spacing w:before="${o.before ?? 0}" w:after="${o.after ?? 80}"/>${o.num ? '<w:ind w:left="360" w:hanging="360"/>' : ''}</w:pPr>${runs}</w:p>`;
const wh = t => wp(wr(t, { b: 1, sz: 24, c: '1C2FAE' }), { before: 200, after: 60 });
const cell = (inner, w, fill) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>` : ''}</w:tcPr>${inner || wp('')}</w:tc>`;
const table = (rows, widths) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(b => `<w:${b} w:val="single" w:sz="4" w:color="8C96B4"/>`).join('')}</w:tblBorders><w:tblCellMar><w:left w:w="90" w:type="dxa"/><w:right w:w="90" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${widths.map(w => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>${rows.map((r, i) => `<w:tr>${r.map((c, j) => cell(c, widths[j], i === 0 && r.head ? 'E8EBFA' : '')).join('')}</w:tr>`).join('')}</w:tbl>`;
function planDocx(d) {
  const p = d.plan, list = l => (l || []).map((x, i) => wp(wr((i + 1) + '. ') + wr(x), { num: 1, after: 40 })).join('') || wp(''), body = [];
  body.push(wp(wr('ST LOUIS HIGH SCHOOL', { b: 1, sz: 28, c: '1C2FAE' }), { c: 1, after: 0 }), wp(wr('LESSON PLAN', { b: 1, sz: 26 }), { c: 1, after: 160 }));
  const det = [['Teacher', d.teacher], ['Subject', d.subject], ['Class', d.cls], ['Date', d.date || ''], ['Time', d.minutes + ' minutes'], ['Strand', p.strand], ['Topic', p.topic], ['Sub-topic', p.subtopic]];
  body.push(table([0, 2, 4, 6].map(i => [wp(wr(det[i][0], { b: 1 })), wp(wr(det[i][1])), wp(wr(det[i + 1][0], { b: 1 })), wp(wr(det[i + 1][1]))]), [1500, 3200, 1500, 3200]));
  body.push(wh('Learning outcomes'), wp(wr('By the end of the lesson, students will be able to:')), list(p.outcomes));
  if (p.prior) body.push(wh('Prior knowledge'), wp(wr(p.prior)));
  body.push(wh('Teaching and learning materials'), list(p.materials), wh('Lesson steps'));
  const head = [wp(wr('Stage', { b: 1 })), wp(wr('Time', { b: 1 })), wp(wr('Teacher activity', { b: 1 })), wp(wr('Student activity', { b: 1 }))]; head.head = 1;
  const rows = [head]; [['Introduction', p.introduction], ['Development', p.development], ['Conclusion', p.conclusion]].forEach(([n, l]) => (l || []).forEach((s, i) => rows.push([wp(i ? '' : wr(n, { b: 1 })), wp(wr(s.minutes + ' min')), wp(wr(s.teacher)), wp(wr(s.students))])));
  body.push(table(rows, [1500, 900, 3600, 3400]));
  body.push(wh('Assessment'), list(p.assessment), wh('Homework'), wp(wr(p.homework || 'None.')), wh('Teacher reflection (after the lesson)'), wp(wr('What went well:')), wp(''), wp(wr('What to change next time:')), wp(''));
  const doc = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body.join('')}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1000" w:right="1000" w:bottom="1000" w:left="1000" w:header="500" w:footer="500" w:gutter="0"/></w:sectPr></w:body></w:document>`;
  const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>`;
  return zip([['[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>'],
    ['_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'],
    ['word/_rels/document.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'],
    ['word/document.xml', doc], ['word/styles.xml', styles]]);
}
const planName = d => `Lesson plan ${d.cls} ${d.subject} ${(d.plan.topic || '').slice(0, 40)}`.replace(/[^A-Za-z0-9 _-]+/g, '').replace(/\s+/g, ' ').trim();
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
  M.innerHTML = `<h1>Lesson plans</h1><p class="soft" style="margin-top:6px">Give the scheme of work and choose the lesson. The app writes the plan in the school form. Always read it and change what is wrong before you use it.</p>
<div class="f">${clsSel(tl)}<label class="full">Subject<select id="lps">${opts(sl, s)}</select></label>
<label>Lesson length<select id="lpm">${opts([30, 35, 40, 45, 50, 60, 70, 80, 90, 120].map(m => [String(m), m + ' minutes']), String(at.lpm || 40))}</select></label>
<label>Date of the lesson<input id="lpd" type="date" value="${esc(at.lpd || '')}"></label>
<label class="full">Topic, week or lesson number (optional)<input id="lpf" maxlength="300" placeholder="For example: Week 3, Lesson 2, or Friction" value="${esc(at.lpf || '')}"></label></div>
<section style="margin-top:22px"><h2>Scheme of work</h2><p class="soft" id="lpn" style="margin-top:6px">${LP.name ? 'Using: <b>' + esc(LP.name) + '</b>' : 'Upload a Word file, a PDF or a photo, or paste the words.'}</p>
<label class="tile" style="display:flex;align-items:center;justify-content:center;gap:10px;min-height:58px;margin-top:10px;cursor:pointer;border:2px dashed var(--k10);border-radius:12px">Choose a file or take a photo<input id="lpu" type="file" accept=".docx,.pdf,image/*,application/pdf,application/vnd.openxmlformats-officedocument.wordprocessingml.document" style="position:absolute;width:1px;height:1px;opacity:0"></label>
<details style="margin-top:12px"${LP.text && !LP.file ? ' open' : ''}><summary>Or paste the scheme of work</summary><textarea id="lpt" style="margin-top:8px;min-height:150px" placeholder="Paste the weeks, topics and learning outcomes here">${esc(LP.file ? '' : LP.text)}</textarea></details></section>
<button class="p" id="lpgo" style="width:100%;margin-top:22px;min-height:56px">Make the lesson plan</button><p class="soft" id="lpw" style="margin-top:8px"></p>
${st.plans.length ? `<section style="margin-top:30px"><h2>My last plans</h2>${st.plans.map((d, i) => `<div class="li"><span><b>${esc(d.plan.topic)}</b><small>${esc(d.cls)} · ${esc(d.subject)}${d.date ? ' · ' + esc(d.date) : ''}</small></span><button data-op="${i}">Open</button></div>`).join('')}</section>` : ''}`;
  const keep = () => { at.lpm = $('#lpm').value; at.lpd = $('#lpd').value; at.lpf = $('#lpf').value };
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
    const b = $('#lpgo'); b.disabled = true; b.textContent = 'Writing the plan… (up to a minute)'; $('#lpw').textContent = '';
    try {
      const r = await api('lessonPlan', { cls: cl, subject: sub, minutes: +at.lpm, focus: at.lpf, text: LP.file ? '' : LP.text, file: LP.file || undefined, _wait: 150000 });
      LP.plan = { ...r, date: at.lpd, at: new Date().toISOString() };
      const s2 = lpStore(); if (LP.text && !LP.file) s2.schemes[cl + '|' + sub] = { text: LP.text.slice(0, 60000), name: LP.name };
      s2.plans = [LP.plan, ...s2.plans].slice(0, 15); if (!lpSave(s2)) { s2.plans = s2.plans.slice(0, 5); lpSave(s2) }
      showPlan();
    } catch (x) { b.disabled = false; b.textContent = 'Make the lesson plan'; $('#lpw').innerHTML = '<b>' + esc(x.message) + '</b>' }
  };
}
// The plan on screen. Every part can be changed by tapping it; the change goes into the Word file and the PDF.
function showPlan() {
  const d = LP.plan, p = d.plan, ed = (k, v, tag = 'div') => `<${tag} contenteditable="true" data-k="${k}" class="lpe">${esc(v)}</${tag}>`;
  const lst = (k, l) => `<ol style="margin:6px 0 0;padding-left:22px">${(l || []).map((x, i) => `<li>${ed(k + '.' + i, x, 'span')}</li>`).join('')}</ol>`;
  const steps = (n, k, l) => (l || []).map((s, i) => `<tr><td>${i ? '' : '<b>' + n + '</b>'}</td><td>${ed(k + '.' + i + '.minutes', s.minutes, 'span')} min</td><td>${ed(k + '.' + i + '.teacher', s.teacher)}</td><td>${ed(k + '.' + i + '.students', s.students)}</td></tr>`).join('');
  M.innerHTML = `<div class="noprint"><button id="lpb">Back</button><p class="soft" style="margin-top:10px">Tap any part to change it. Then save it.${d.left != null ? ` You can make ${d.left} more today.` : ''}</p>${p.notes ? `<p class="msg">${esc(p.notes)}</p>` : ''}
<div class="row" style="display:flex;gap:10px;flex-wrap:wrap;margin:12px 0 18px"><button class="p" id="lpw2">Save as Word</button><button class="p" id="lpp">Save as PDF</button><button id="lpa">Make it again</button></div></div>
<style>.lpd h2{font-size:18px;margin:18px 0 4px;color:var(--blue)}.lpd table{width:100%;border-collapse:collapse;margin-top:8px;font-size:15px}.lpd td,.lpd th{border:1px solid var(--k10);padding:6px;vertical-align:top;text-align:left}.lpd th{background:var(--tint)}.lpe{outline:none;border-radius:4px}.lpe:focus{background:#fff7d6}@media print{.lpd{font-size:12px}.lpd h2{font-size:14px}}</style>
<div class="lpd"><h1 style="text-align:center;font-size:22px">St Louis High School<br><span style="font-size:18px">Lesson plan</span></h1>
<table><tr><th>Teacher</th><td>${esc(d.teacher)}</td><th>Subject</th><td>${esc(d.subject)}</td></tr><tr><th>Class</th><td>${esc(d.cls)}</td><th>Date</th><td>${ed('date', d.date || '', 'span')}</td></tr><tr><th>Time</th><td>${esc(d.minutes)} minutes</td><th>Strand</th><td>${ed('strand', p.strand, 'span')}</td></tr><tr><th>Topic</th><td>${ed('topic', p.topic, 'span')}</td><th>Sub-topic</th><td>${ed('subtopic', p.subtopic, 'span')}</td></tr></table>
<h2>Learning outcomes</h2><p>By the end of the lesson, students will be able to:</p>${lst('outcomes', p.outcomes)}
${p.prior ? `<h2>Prior knowledge</h2>${ed('prior', p.prior)}` : ''}<h2>Teaching and learning materials</h2>${lst('materials', p.materials)}
<h2>Lesson steps</h2><table><tr><th style="width:16%">Stage</th><th style="width:11%">Time</th><th>Teacher activity</th><th>Student activity</th></tr>${steps('Introduction', 'introduction', p.introduction)}${steps('Development', 'development', p.development)}${steps('Conclusion', 'conclusion', p.conclusion)}</table>
<h2>Assessment</h2>${lst('assessment', p.assessment)}<h2>Homework</h2>${ed('homework', p.homework || 'None.')}
<h2>Teacher reflection (after the lesson)</h2><p>What went well:</p><p style="min-height:40px"></p><p>What to change next time:</p></div>`;
  $$('.lpe').forEach(e => e.oninput = () => { const k = e.dataset.k.split('.'), v = e.innerText.trim(); if (k[0] === 'date') { d.date = v; return } let o = p; for (let i = 0; i < k.length - 1; i++) o = o[k[i]]; const last = k[k.length - 1]; o[last] = last === 'minutes' ? (+v || 0) : v; const s = lpStore(); const j = s.plans.findIndex(x => x.at === d.at); if (j >= 0) { s.plans[j] = d; lpSave(s) } });
  $('#lpb').onclick = () => { LP.plan = null; vPlan() };
  $('#lpa').onclick = () => { LP.plan = null; vPlan() };
  $('#lpw2').onclick = () => saveFile(planDocx(d), planName(d) + '.docx');
  $('#lpp').onclick = () => { const t = document.title; document.title = planName(d); if (APP && APP.print) APP.print(planName(d)); else window.print(); setTimeout(() => document.title = t, 1500) };
}
window.vPlan = vPlan;
