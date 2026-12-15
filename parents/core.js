// Shared logic: runs in Google Apps Script (live), Node (tests) and the sample page.
// E = environment: rows/add/set/del (tables), hmac, uuid, cache, lock, now.
var TABLES = {
  Users: ['username','name','role','salt','hash','must','active','links','ver'],
  Students: ['id','first','last','cls','active'],
  StudentIds: ['id','first','last','cls'],
  Attendance: ['date','cls','marks','by','at'],
  Assessments: ['id','cls','subject','term','type','title','max','date','marks','by','at'],
  Comments: ['sid','subject','term','text','by','at'],
  Notices: ['id','title','text','until','who','by','at'],
  Settings: ['key','value'],
  Log: ['at','user','action','detail']
};
var CODES = ['P','S','A','E'];
var TYPES = ['Test','Assignment','Exam'];
var GRADES = [['A',80],['B',65],['C',50],['D',35],['E',0]];

function fail(m){ var e = new Error(m); e.user = true; throw e; }
function str(v, max, name){ v = String(v == null ? '' : v).trim(); if (!v) fail('Enter ' + name + '.'); if (v.length > max) fail('That ' + name + ' is too long.'); return v; }
function isDate(d){ return /^\d{4}-\d\d-\d\d$/.test(d) && !isNaN(Date.parse(d)) && new Date(d).toISOString().slice(0,10) === d; }
function parse(s){ try { return JSON.parse(s) || {}; } catch (e) { return {}; } }
function normClass(c){ return String(c || '').toUpperCase().replace(/[;:]/g,' ').replace(/\s+/g,' ').trim().slice(0,24).replace(/^([A-Z]{2,})(\d)/,'$1 $2').replace(/(\d) ([A-Z])$/,'$1$2').replace(/^([A-Z])([A-Z]+)(?= )/, function(m,a,b){ return a + b.toLowerCase(); }); }
function isClass(c){ return /^(Form|Year) \S/.test(c); }
function dist(a, b){ var p = [], i, j; for (j = 0; j <= b.length; j++) p[j] = j; for (i = 1; i <= a.length; i++) { var q = [i]; for (j = 1; j <= b.length; j++) q[j] = Math.min(p[j] + 1, q[j-1] + 1, p[j-1] + (a[i-1] === b[j-1] ? 0 : 1)); p = q; } return p[b.length]; }
// Keeps each student's ID with the right name when the form tabs are edited, sorted or pasted over.
// rows come from the form tabs; reg is what each ID was last known as. Returns true if anything changed.
function matchIds(rows, reg, nextId){
  var low = function(v){ return String(v || '').trim().toLowerCase().replace(/\s+/g,' '); }, by = {}, used = {}, changed = false, left = [];
  var near = function(a, b){ return a === b || (a && b && dist(a, b) <= 2 && dist(a, b) * 2 < Math.max(a.length, b.length)); };
  reg.forEach(function(g){ by[g.id] = g; });
  var same = function(r, g){ return low(r.first) === low(g.first) && low(r.last) === low(g.last); };
  rows.forEach(function(r){ var g = by[r.id]; if (r.id && g && !used[r.id] && same(r, g)) used[r.id] = 1; else left.push(r); });
  // a name that moved away from its own ID (for example after sorting) gets its ID back
  left = left.filter(function(r){ var g = reg.filter(function(x){ return !used[x.id] && x.cls === r.cls && same(r, x); })[0]; if (!g) return true; used[g.id] = 1; if (r.id !== g.id) { r.id = g.id; r._new = true; changed = true; } return false; });
  left.forEach(function(r){ var g = by[r.id];
    if (g && !used[r.id] && near(low(r.first), low(g.first)) && (near(low(r.last), low(g.last)) || !low(g.last))) { used[r.id] = 1; return; } // spelling fix
    r.id = nextId(); r._new = true; changed = true; used[r.id] = 1; });
  return changed;
}
function gradeOf(p){ for (var i = 0; i < GRADES.length; i++) if (p >= GRADES[i][1]) return GRADES[i][0]; return 'E'; }

function makeApi(E){
  function find(t, f){ return E.rows(t).filter(f); }
  function hashPw(p, salt){ var h = salt + ':' + p; for (var i = 0; i < 200; i++) h = E.hmac(h + salt); return h; }
  function same(a, b){ if (a.length !== b.length) return false; var d = 0; for (var i = 0; i < a.length; i++) d |= a.charCodeAt(i) ^ b.charCodeAt(i); return d === 0; }
  function checkPw(p){ p = String(p || ''); if (p.length < 8) fail('Use a password with at least 8 characters.'); if (p.length > 100) fail('That password is too long.'); if (/^(password|12345678|123456789|qwertyui|11111111)/i.test(p)) fail('That password is too easy to guess. Choose another.'); return p; }
  function tempPw(){ var a = 'abcdefghjkmnpqrstuvwxyz23456789', h = E.hmac('t' + E.uuid() + E.uuid()), s = ''; for (var i = 0; i < 10; i++) s += a[parseInt(h.substr(i * 4, 4), 16) % a.length]; return s.slice(0,5) + '-' + s.slice(5); }
  function user(u){ u = String(u || '').trim().toLowerCase(); return find('Users', function(r){ return r.username === u; })[0]; }
  function setPw(r, p, must){ r.salt = E.uuid(); r.hash = hashPw(p, r.salt); r.must = must ? '1' : ''; r.ver = String((+r.ver || 0) + 1); }
  function log(me, a, d){ E.add('Log', [{ at: E.now(), user: me ? me.username : '', action: a, detail: d || '' }]); }
  function session(r){ var t = E.uuid().replace(/-/g,'') + E.uuid().replace(/-/g,''); E.cacheSet('s' + E.hmac('s' + t), r.username + '|' + r.ver, r.role === 'parent' ? 3600 : 21600); return t; }
  function pub(r){ return { username: r.username, name: r.name, role: r.role, must: r.must === '1' }; }
  function links(r){ return String(r.links || '').split(';').map(function(x){ return x.trim(); }).filter(Boolean); }
  function duties(r){ return links(r).map(function(x){ var i = x.indexOf(':'); return { cls: x.slice(0, i), subject: x.slice(i + 1) }; }); }
  function setting(k){ var r = find('Settings', function(x){ return x.key === k; })[0]; return r; }
  function canClass(me, c){ if (me.role === 'admin') return; if (!duties(me).some(function(d){ return d.cls === c; })) fail('You do not teach that class.'); }
  function canSubject(me, c, s){ if (me.role === 'admin') return; if (!duties(me).some(function(d){ return d.cls === c && d.subject === s; })) fail('You do not teach that subject in that class.'); }
  function roll(c){ return find('Students', function(r){ return r.cls === c && r.active !== '0'; }).map(function(r){ return { id: r.id, first: r.first, last: r.last }; }).sort(function(a, b){ return (a.last + a.first).localeCompare(b.last + b.first); }); }
  function parseDuties(list){ return (list || []).map(function(d){ var c = normClass(d.cls), s = String(d.subject || '').replace(/[;:]/g,' ').trim().slice(0,40); if (!c || !s) fail('Give each teacher a class and a subject.'); return c + ':' + s; }); }
  function parseKids(list){ var all = E.rows('Students'); if (!list || !list.length) fail('Choose at least one child for this parent.'); return list.map(function(id){ if (!all.some(function(s){ return s.id === id; })) fail('That student was not found.'); return id; }); }

  var open = {
    status: function(){ return { ready: E.rows('Users').some(function(r){ return r.role === 'admin'; }) }; },
    setup: function(q){
      return E.lock(function(){
        if (open.status().ready) fail('Setup is already finished. Please sign in.');
        if ((+E.cacheGet('setup') || 0) >= 8) fail('Too many tries. Wait 15 minutes.');
        var c = setting('Setup code');
        if (!c || !c.value || !same(String(c.value), String(q.code || '').trim())) { E.cacheSet('setup', String((+E.cacheGet('setup') || 0) + 1), 900); fail('That setup code is not correct.'); }
        var r = { username: uname(q.username), name: str(q.name, 60, 'your name'), role: 'admin', active: '1', links: '', ver: '0' };
        setPw(r, checkPw(q.password), false); E.add('Users', [r]); c.value = ''; E.set('Settings', c); log(r, 'setup');
        return { token: session(r), user: pub(r) };
      });
    },
    // notices for everyone, read by the public home page
    notices: function(){ var c = E.cacheGet('notices'); if (c) return { list: JSON.parse(c) }; var l = live('all'); E.cacheSet('notices', JSON.stringify(l), 600); return { list: l }; },
    login: function(q){
      var n = String(q.username || '').trim().toLowerCase().slice(0, 60), k = 'f' + E.hmac('f' + n), f = +E.cacheGet(k) || 0;
      if (f >= 8) fail('Too many wrong tries. Wait 15 minutes, or ask the school to reset your password.');
      var r = user(n), p = String(q.password || '').slice(0, 100), ok = same(hashPw(p, r ? r.salt : 'none'), r ? r.hash : 'none');
      if (!r || !ok || r.active === '0') { E.cacheSet(k, String(f + 1), 900); fail('The username or password is not correct.'); }
      E.cacheDel(k); log(r, 'login');
      return { token: session(r), user: pub(r) };
    }
  };
  function uname(u){ u = String(u || '').trim().toLowerCase(); if (!/^[a-z0-9][a-z0-9._-]{2,29}$/.test(u)) fail('Use 3 to 30 letters or numbers for the username, with no spaces.'); return u; }

  function live(who){ var t = new Date(Date.parse(E.now()) + 12 * 36e5).toISOString().slice(0, 10); // Kiribati date
    return find('Notices', function(n){ return n.until >= t && (who === 'any' || n.who === who); }).map(function(n){ return { title: n.title, text: n.text, at: n.at }; }).sort(function(a, b){ return a.at < b.at ? 1 : -1; }).slice(0, 6); }
  var any = {
    myNotices: function(){ return { list: live('any') }; },
    logout: function(q, me){ E.cacheDel('s' + E.hmac('s' + q.token)); return {}; },
    me: function(q, me){ return { user: pub(me) }; },
    changePw: function(q, me){
      return E.lock(function(){ var r = user(me.username);
        if (!same(hashPw(String(q.old || ''), r.salt), r.hash)) fail('Your current password is not correct.');
        if (q.old === q.password) fail('Choose a password that is different from the old one.');
        setPw(r, checkPw(q.password), false); E.set('Users', r); if (E.slipDone) E.slipDone(r.username, 'Has chosen their own password'); log(me, 'changePw'); return { token: session(r), user: pub(r) }; });
    }
  };

  var parent = {
    children: function(q, me){ var l = links(me); return { children: find('Students', function(s){ return l.indexOf(s.id) >= 0; }).map(function(s){ return { id: s.id, first: s.first, last: s.last, cls: s.cls }; }) }; },
    child: function(q, me){ if (links(me).indexOf(q.sid) < 0) fail('You can only see your own child.'); return report(q.sid); }
  };
  function report(sid){
    var s = find('Students', function(r){ return r.id === sid; })[0]; if (!s) fail('That student was not found.');
    var names = {}; E.rows('Users').forEach(function(u){ if (u.role !== 'parent') names[u.username] = u.name; });
    var att = []; E.rows('Attendance').forEach(function(r){ var m = parse(r.marks)[sid]; if (m) att.push([r.date, m]); }); att.sort();
    var marks = []; E.rows('Assessments').forEach(function(a){ var v = parse(a.marks)[sid]; if (v != null && v !== '') marks.push({ subject: a.subject, term: a.term, type: a.type, title: a.title, max: +a.max, date: a.date, score: +v }); });
    return { student: { id: s.id, first: s.first, last: s.last, cls: s.cls }, attendance: att, marks: marks, grades: GRADES,
      comments: find('Comments', function(c){ return c.sid === sid && c.text; }).map(function(c){ return { subject: c.subject, term: c.term, text: c.text, by: names[c.by] || 'Teacher', at: c.at }; }) };
  }

  var staff = {
    boot: function(q, me){ if (E.backup) E.backup(false);
      if (me.role === 'teacher') return { duties: duties(me) };
      var cl = {}, su = {}; E.rows('Students').forEach(function(s){ if (s.active !== '0') cl[s.cls] = 1; });
      E.rows('Users').forEach(function(u){ if (u.role === 'teacher') duties(u).forEach(function(d){ su[d.subject] = 1; }); });
      E.rows('Assessments').forEach(function(a){ su[a.subject] = 1; });
      return { classes: Object.keys(cl).sort(), subjects: Object.keys(su).sort() };
    },
    getAtt: function(q, me){ var c = normClass(q.cls); canClass(me, c); if (!isDate(q.date)) fail('Choose a date.');
      var r = find('Attendance', function(x){ return x.cls === c && x.date === q.date; })[0], sum = {};
      find('Attendance', function(x){ return x.cls === c && x.date.slice(0,4) === q.date.slice(0,4); }).forEach(function(x){ var m = parse(x.marks); for (var id in m) { sum[id] = sum[id] || { P:0, S:0, A:0, E:0 }; sum[id][m[id]]++; } });
      return { students: roll(c), marks: r ? parse(r.marks) : {}, saved: r ? r.at : '', by: r ? r.by : '', totals: sum }; },
    saveAtt: function(q, me){ var c = normClass(q.cls); canClass(me, c); if (!isDate(q.date)) fail('Choose a date.');
      if (Date.parse(q.date) > Date.parse(E.now()) + 864e5) fail('You cannot record attendance for a future day.');
      return E.lock(function(){ var ids = roll(c).map(function(s){ return s.id; }), r = find('Attendance', function(x){ return x.cls === c && x.date === q.date; })[0], m = r ? parse(r.marks) : {};
        for (var id in q.marks) { if (ids.indexOf(id) < 0) fail('A student in this list is not in the class any more. Open the class again.'); if (CODES.indexOf(q.marks[id]) < 0) fail('Use Present, Sick, Absent or Excused.'); m[id] = q.marks[id]; }
        if (r) { r.marks = JSON.stringify(m); r.by = me.username; r.at = E.now(); E.set('Attendance', r); } else E.add('Attendance', [{ date: q.date, cls: c, marks: JSON.stringify(m), by: me.username, at: E.now() }]);
        log(me, 'saveAtt', c + ' ' + q.date); return { count: Object.keys(q.marks || {}).length }; }); },
    getMarks: function(q, me){ var c = normClass(q.cls); canSubject(me, c, q.subject); var st = roll(c), ids = st.map(function(s){ return s.id; }), com = {};
      find('Comments', function(x){ return x.subject === q.subject && x.term === q.term && ids.indexOf(x.sid) >= 0; }).forEach(function(x){ com[x.sid] = x.text; });
      return { students: st, comments: com, grades: GRADES, list: find('Assessments', function(a){ return a.cls === c && a.subject === q.subject && a.term === q.term; }).map(function(a){ return { id: a.id, type: a.type, title: a.title, max: +a.max, date: a.date, marks: parse(a.marks) }; }) }; },
    saveMarks: function(q, me){ var c = normClass(q.cls), s = str(q.subject, 40, 'subject'); canSubject(me, c, s);
      var max = +q.max; if (!(max > 0 && max <= 1000)) fail('Enter the total marks, for example 50.'); if (TYPES.indexOf(q.type) < 0) fail('Choose Test, Assignment or Exam.'); if (!isDate(q.date)) fail('Choose a date.'); if (!/^\d{4} Term [123]$/.test(q.term)) fail('Choose a term.');
      var title = str(q.title, 80, 'name for this work');
      return E.lock(function(){ var ids = roll(c).map(function(x){ return x.id; }), old = q.id ? find('Assessments', function(a){ return a.id === q.id; })[0] : null;
        if (q.id && (!old || old.cls !== c || old.subject !== s)) fail('That work was not found. Open the class again.');
        var m = old ? parse(old.marks) : {};
        for (var id in q.marks) { if (ids.indexOf(id) < 0) fail('A student in this list is not in the class any more. Open the class again.'); var v = q.marks[id]; if (v === '' || v == null) { delete m[id]; continue; } v = +v; if (!(v >= 0 && v <= max)) fail('Every mark must be between 0 and ' + max + '.'); m[id] = v; }
        for (var k in m) if (m[k] > max) fail('A saved mark is higher than ' + max + '.');
        var r = old || { id: 'W' + E.uuid().slice(0, 12), cls: c, subject: s }; r.term = q.term; r.type = q.type; r.title = title; r.max = String(max); r.date = q.date; r.marks = JSON.stringify(m); r.by = me.username; r.at = E.now();
        if (old) E.set('Assessments', r); else E.add('Assessments', [r]); log(me, 'saveMarks', c + ' ' + s + ' ' + title); return { id: r.id }; }); },
    delMarks: function(q, me){ return E.lock(function(){ var a = find('Assessments', function(x){ return x.id === q.id; })[0]; if (!a) fail('That work was not found.'); canSubject(me, a.cls, a.subject); E.del('Assessments', a); log(me, 'delMarks', a.cls + ' ' + a.subject + ' ' + a.title + ' ' + a.marks); return {}; }); },
    saveComments: function(q, me){ var c = normClass(q.cls); canSubject(me, c, q.subject); if (!/^\d{4} Term [123]$/.test(q.term)) fail('Choose a term.');
      return E.lock(function(){ var ids = roll(c).map(function(x){ return x.id; }), add = [];
        for (var id in q.comments) { if (ids.indexOf(id) < 0) fail('That student is not in this class.'); var t = String(q.comments[id] || '').trim().slice(0, 600), o = find('Comments', function(x){ return x.sid === id && x.subject === q.subject && x.term === q.term; })[0];
          if (o) { o.text = t; o.by = me.username; o.at = E.now(); E.set('Comments', o); } else if (t) add.push({ sid: id, subject: q.subject, term: q.term, text: t, by: me.username, at: E.now() }); }
        if (add.length) E.add('Comments', add); log(me, 'saveComments', c + ' ' + q.subject); return {}; }); },
    preview: function(q, me){ var s = find('Students', function(r){ return r.id === q.sid; })[0]; if (!s) fail('That student was not found.'); if (me.role !== 'admin') fail('Only the administrator can open this.'); return report(q.sid); }
  };

  var admin = {
    allNotices: function(){ return { list: E.rows('Notices').map(function(n){ return { id: n.id, title: n.title, text: n.text, until: n.until, who: n.who }; }).reverse() }; },
    saveNotice: function(q, me){ var t = str(q.title, 80, 'title'), x = str(q.text, 600, 'message'); if (!isDate(q.until)) fail('Choose the last day to show this notice.'); if (['all','parents'].indexOf(q.who) < 0) fail('Choose who can see this notice.');
      return E.lock(function(){ var o = q.id ? find('Notices', function(n){ return n.id === q.id; })[0] : null; if (q.id && !o) fail('That notice was not found.'); var r = o || { id: 'N' + E.uuid().slice(0, 12), at: E.now() }; r.title = t; r.text = x; r.until = q.until; r.who = q.who; r.by = me.username;
        if (o) E.set('Notices', r); else E.add('Notices', [r]); E.cacheDel('notices'); log(me, 'saveNotice', t); return {}; }); },
    delNotice: function(q, me){ return E.lock(function(){ var o = find('Notices', function(n){ return n.id === q.id; })[0]; if (!o) fail('That notice was not found.'); E.del('Notices', o); E.cacheDel('notices'); log(me, 'delNotice', o.title); return {}; }); },
    backup: function(q, me){ if (!E.backup) fail('Backups work only with the real Google Sheet.'); var d = E.backup(true); log(me, 'backup', d); return { last: d }; },
    lastBackup: function(){ return { last: E.lastBackup ? E.lastBackup() : '' }; },
    people: function(){ if (E.slipTabs) E.slipTabs(); return { students: E.rows('Students').map(function(s){ return { id: s.id, first: s.first, last: s.last, cls: s.cls, active: s.active !== '0' }; }),
      users: E.rows('Users').map(function(u){ return { username: u.username, name: u.name, role: u.role, active: u.active !== '0', must: u.must === '1', links: u.role === 'teacher' ? duties(u) : links(u) }; }) }; },
    addStudents: function(q, me){ return E.lock(function(){ var all = E.rows('Students'), n = all.reduce(function(m, s){ return Math.max(m, +s.id.slice(1) || 0); }, 0), seen = {}, out = [], skip = 0;
      all.forEach(function(s){ seen[(s.first + '|' + s.last + '|' + s.cls).toLowerCase()] = 1; });
      if (!q.list || !q.list.length) fail('Add at least one student.'); if (q.list.length > 300) fail('Add at most 300 students at a time.');
      q.list.forEach(function(x){ var r = { first: str(x.first, 40, 'first name'), last: String(x.last || '').trim().slice(0, 40), cls: normClass(x.cls), active: '1' }; if (!isClass(r.cls)) fail('Write the class for ' + r.first + ' like this: Form 5A.'); var k = (r.first + '|' + r.last + '|' + r.cls).toLowerCase(); if (seen[k]) { skip++; return; } seen[k] = 1; n++; r.id = E.nextId ? E.nextId() : 'S' + ('000' + n).slice(-4); out.push(r); });
      if (out.length) E.add('Students', out); log(me, 'addStudents', String(out.length)); return { added: out.length, skipped: skip }; }); },
    saveStudent: function(q, me){ return E.lock(function(){ var s = find('Students', function(r){ return r.id === q.id; })[0]; if (!s) fail('That student was not found.'); s.first = str(q.first, 40, 'first name'); s.last = String(q.last || '').trim().slice(0, 40); s.cls = normClass(q.cls); if (!isClass(s.cls)) fail('Write the class like this: Form 5A.'); s.active = q.active === false ? '0' : '1'; E.set('Students', s); log(me, 'saveStudent', s.id); return {}; }); },
    addUser: function(q, me){ return E.lock(function(){ if (['teacher','parent'].indexOf(q.role) < 0) fail('Choose teacher or parent.'); var u = uname(q.username); if (user(u)) fail('That username is already used. Choose another.');
      var l = q.role === 'teacher' ? parseDuties(q.links) : parseKids(q.links); if (!l.length) fail('Give this teacher at least one class and subject.');
      var p = tempPw(), r = { username: u, name: str(q.name, 60, 'name'), role: q.role, active: '1', links: l.join(';'), ver: '0' }; setPw(r, p, true); E.add('Users', [r]); log(me, 'addUser', u); return { username: u, password: p }; }); },
    saveUser: function(q, me){ return E.lock(function(){ var r = user(q.username); if (!r || r.role === 'admin') fail('That account was not found.'); r.name = str(q.name, 60, 'name'); r.links = (r.role === 'teacher' ? parseDuties(q.links) : parseKids(q.links)).join(';'); r.active = q.active === false ? '0' : '1'; if (r.active === '0') r.ver = String(+r.ver + 1); E.set('Users', r); log(me, 'saveUser', r.username); return {}; }); },
    // Makes accounts from the 'Add parents' and 'Add teachers' tabs. One row is always one account, so two parents with the same name are never joined.
    importUsers: function(q, me){ if (!E.slips) fail('This works only with the real Google Sheet.'); return E.lock(function(){
      var todo = E.slips().filter(function(r){ return !r.username && (r.name || r.kids.length || r.duties); }), taken = {}, studs = E.rows('Students').filter(function(s){ return s.active !== '0'; }), made = [], bad = [], more = false, cls = E.classList();
      var low = function(v){ return String(v || '').trim().toLowerCase().replace(/\s+/g, ' '); };
      E.rows('Users').forEach(function(u){ taken[u.username] = 1; });
      todo.forEach(function(r){ var l;
        try {
          if (!r.name) fail('Type the full name.'); str(r.name, 60, 'name');
          if (r.role === 'parent') {
            if (!r.kids.length) fail('Type at least one child.');
            l = r.kids.map(function(k){ if (!k.name) fail('Type the name of the child in ' + k.cls + '.'); var c = normClass(k.cls), m = studs.filter(function(s){ return low(s.first + ' ' + s.last) === low(k.name) && (!c || s.cls === c); });
              if (!m.length) fail('No student called ' + k.name + (c ? ' in ' + c : '') + '. Check the spelling and the form.'); if (m.length > 1) fail('More than one student is called ' + k.name + (c ? ' in ' + c : '. Type the form too') + '. ' + (c ? 'Add this parent on the website.' : '')); return m[0].id; });
            l = l.filter(function(x, i){ return l.indexOf(x) === i; });
          } else {
            var parts = String(r.duties || '').split(/[,;\n]+/).map(function(x){ return x.trim(); }).filter(Boolean); if (!parts.length) fail('Type the classes and subjects, for example: Form 5A Biology, Form 6 Physics');
            l = parseDuties(parts.map(function(x){ var m = /^((?:form|year)\s*\d+(?:\s?[a-z]\b)?)\s*[:\-]?\s*(\S.*)$/i.exec(x); if (!m) fail('Cannot read "' + x.slice(0, 40) + '". Write it like this: Form 5A Biology'); var c = normClass(m[1]); if (cls.indexOf(c) < 0) fail('There is no tab called ' + c + ' in the Sheet.'); return { cls: c, subject: m[2].charAt(0).toUpperCase() + m[2].slice(1) }; }));
          }
        } catch (e) { if (!e.user) throw e; bad.push({ name: r.name || 'Row ' + r._r, why: e.message }); E.slipSet(r, '', '', 'Please fix: ' + e.message); return; }
        if (made.length >= 15) { more = true; return; }
        var w = low(r.name).normalize('NFD').replace(/[^a-z0-9 ]/g, '').split(' ').filter(Boolean), base = (w.length > 1 ? w[0] + '.' + w[w.length - 1] : w[0] || 'user').slice(0, 24), u = base, i = 2; if (u.length < 3) u = base = base + '.slhs'; while (taken[u]) u = base + (i++); taken[u] = 1;
        var p = tempPw(), x = { username: u, name: String(r.name).trim(), role: r.role, active: '1', links: l.join(';'), ver: '0' }; setPw(x, p, true); made.push([r, x, p]);
      });
      if (made.length) { E.add('Users', made.map(function(m){ return m[1]; })); made.forEach(function(m){ E.slipSet(m[0], m[1].username, m[2], 'Account made'); }); log(me, 'importUsers', made.map(function(m){ return m[1].username; }).join(' ')); }
      return { made: made.length, bad: bad, more: more }; }); },
    resetPw: function(q, me){ return E.lock(function(){ var r = user(q.username); if (!r || r.role === 'admin') fail('That account was not found.'); var p = tempPw(); setPw(r, p, true); E.set('Users', r); E.cacheDel('f' + E.hmac('f' + r.username)); if (E.slipDone) E.slipDone(r.username, 'New password was made on the website'); log(me, 'resetPw', r.username); return { username: r.username, password: p }; }); }
  };

  function own(o, k){ return Object.prototype.hasOwnProperty.call(o, k) ? o[k] : null; }
  return function(q){
    try {
      var a = String(q && q.action || ''), f = own(open, a); if (f) return f(q);
      var v = q.token && E.cacheGet('s' + E.hmac('s' + String(q.token))); v = v ? v.split('|') : null;
      var me = v && user(v[0]);
      if (!me || me.ver !== v[1] || me.active === '0') return { error: 'Please sign in again.', signin: true };
      if ((f = own(any, a))) return f(q, me);
      if (me.must === '1') return { error: 'Choose a new password first.', must: true };
      f = me.role === 'parent' ? own(parent, a) : own(staff, a) || (me.role === 'admin' ? own(admin, a) : null);
      if (!f) return { error: 'You do not have access to that.' };
      return f(q, me);
    } catch (e) { if (e.user) return { error: e.message }; if (E.oops) E.oops(e); return { error: 'Something went wrong on the server. Nothing was changed by this try. Please try again.' }; }
  };
}
