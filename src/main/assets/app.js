var scheme = [];
var DAYS = ['Monday','Tuesday','Wednesday','Thursday','Friday','Saturday'];

function autoScreen(keep) {
  if (!keep) scheme = [];
  var options = choices().map(function (x, i) {
    return '<option value="' + i + '">' + esc(x.c.key + ' - ' + x.subject) + '</option>';
  }).join('');
  var ticks = DAYS.map(function (d, i) {
    return '<label class="tick"><input type="checkbox" class="day" value="' + i + '">' + d + '</label>';
  }).join('');
  show('auto', '<h2>Auto lesson plans</h2><label>1. Scheme of work' + (keep ? '' : ' (Word .docx)') + '</label>' +
    (keep ? '<p>Using the scheme you just created (' + scheme.length + ' rows).</p>' : '<input type="file" id="file" onchange="readScheme(this.files[0])"><p id="status">No file chosen.</p>') +
    '<label>2. Class and subject</label><select id="who">' + options + '</select>' +
    field('aterm', '3. Term', keep && window.lastScheme ? window.lastScheme.term : '') + field('start', '4. Monday of week 1', keep && window.lastScheme ? window.lastScheme.start : '', 'date') +
    '<label>5. Lesson days</label>' + ticks + field('time', '6. Start time', '07:20', 'time') +
    btn('Generate all plans', 'generate()', true));
}

async function documentXml(file) {
  var data = new Uint8Array(await file.arrayBuffer());
  var v = new DataView(data.buffer);
  var end = data.length - 22;
  while (end >= 0 && v.getUint32(end, true) !== 0x06054b50) end--;
  if (end < 0) throw new Error('This is not a .docx file.');
  var pos = v.getUint32(end + 16, true);
  for (var n = v.getUint16(end + 10, true); n > 0; n--) {
    var method = v.getUint16(pos + 10, true), size = v.getUint32(pos + 20, true);
    var nameLen = v.getUint16(pos + 28, true), local = v.getUint32(pos + 42, true);
    var name = new TextDecoder().decode(data.subarray(pos + 46, pos + 46 + nameLen));
    if (name === 'word/document.xml') {
      var from = local + 30 + v.getUint16(local + 26, true) + v.getUint16(local + 28, true);
      var body = data.subarray(from, from + size);
      if (method === 0) return new TextDecoder().decode(body);
      var stream = new Blob([body]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
      return await new Response(stream).text();
    }
    pos += 46 + nameLen + v.getUint16(pos + 30, true) + v.getUint16(pos + 32, true);
  }
  throw new Error('This is not a Word document.');
}

function kids(node, name) {
  return Array.prototype.filter.call(node.children, function (c) { return c.localName === name; });
}
function paraText(p) {
  var out = '';
  Array.prototype.forEach.call(p.getElementsByTagName('*'), function (e) {
    if (e.localName === 't') out += e.textContent;
    if (e.localName === 'tab' && e.parentNode.localName === 'r') out += ' ';
    if (e.localName === 'br') out += '\n';
  });
  return out.trim();
}
function cellText(c) {
  return Array.prototype.filter.call(c.getElementsByTagName('*'), function (e) { return e.localName === 'p'; })
    .map(paraText).filter(Boolean).join('\n');
}
function readLabels(line, head) {
  var re = /(SUBJECT|NAME OF TEACHER|TEACHER.?S NAME|CLASS|TERM|YEAR|THEME\s*\/\s*TOPIC|THEME|TOPIC(?:\s*[\d.]+)?|COMPETENCY|COMPETENCE)\s*:/gi;
  var found = [], m;
  while ((m = re.exec(line))) found.push({key: m[1].toUpperCase(), at: m.index, end: re.lastIndex});
  found.forEach(function (f, i) {
    var value = line.slice(f.end, i + 1 < found.length ? found[i + 1].at : line.length).trim();
    if (!value) return;
    if (f.key.indexOf('/') > 0) head.topic = value;
    else if (f.key === 'THEME') head.theme = value;
    else if (f.key.indexOf('TOPIC') === 0) head.topic = value;
    else if (f.key.indexOf('COMPETEN') === 0) head.competency = value;
  });
}
function columnName(title) {
  var t = title.toLowerCase();
  if (t.indexOf('week') >= 0) return 'week';
  if (t.indexOf('period') >= 0) return 'periods';
  if (t.indexOf('focus') >= 0) return 'focus';
  if (t.indexOf('evidence') >= 0) return 'evidence';
  if (t.indexOf('outcome') >= 0) return 'outcome';
  if (t.indexOf('method') >= 0) return 'method';
  if (t.indexOf('resource') >= 0) return 'resources';
  if (t.indexOf('reference') >= 0) return 'refs';
  return '';
}
function parseScheme(xml) {
  var doc = new DOMParser().parseFromString(xml, 'application/xml');
  var body = doc.getElementsByTagName('w:body')[0];
  var head = {theme:'', topic:'', competency:''}, rows = [], week = 0;
  Array.prototype.forEach.call(body.children, function (node) {
    if (node.localName === 'p') { readLabels(paraText(node), head); return; }
    if (node.localName !== 'tbl') return;
    var columns = null;
    kids(node, 'tr').forEach(function (tr) {
      var cells = [], at = 0;
      kids(tr, 'tc').forEach(function (tc) {
        var span = tc.getElementsByTagName('w:gridSpan')[0];
        cells.push({at: at, text: cellText(tc)});
        at += span ? Number(span.getAttribute('w:val')) : 1;
      });
      var all = cells.map(function (c) { return c.text; }).join(' ');
      if (/week/i.test(all) && /outcome/i.test(all)) {
        columns = {};
        cells.forEach(function (c) { var k = columnName(c.text); if (k) columns[c.at] = k; });
        return;
      }
      if (!columns) { all.split('\n').forEach(function (l) { readLabels(l, head); }); return; }
      if (!all.trim()) return;
      var r = {theme: head.theme, topic: head.topic, competency: head.competency};
      cells.forEach(function (c) { if (columns[c.at]) r[columns[c.at]] = c.text; });
      week = parseInt(r.week, 10) || week;
      r.week = week || 1;
      if (/activity of integration/i.test(all)) {
        r.focus = 'Activity of Integration';
        r.outcome = 'Apply the competency in a real-life situation';
      }
      if (r.outcome || r.focus || r.method) rows.push(r);
    });
  });
  return rows;
}
async function readScheme(file) {
  var status = document.getElementById('status');
  if (!file) return;
  if (!window.DecompressionStream) { status.textContent = 'Please update "Android System WebView" in Play Store, then try again.'; return; }
  status.textContent = 'Reading...';
  try {
    scheme = parseScheme(await documentXml(file));
    var weeks = new Set(scheme.map(function (r) { return r.week; })).size;
    status.textContent = scheme.length ? 'Found ' + scheme.length + ' rows in ' + weeks + ' weeks.' : 'No scheme table with Week and Learning Outcomes was found.';
  } catch (e) { scheme = []; status.textContent = 'Could not read: ' + e.message; }
}

function share(text, i, count) {
  var lines = String(text || '').split('\n').filter(Boolean);
  if (lines.length >= count) return lines.slice(Math.floor(i * lines.length / count), Math.floor((i + 1) * lines.length / count)).join('\n');
  return lines[Math.min(i, lines.length - 1)] || '';
}
function makeDate(start, week, day) {
  var p = start.split('-');
  var d = new Date(p[0], p[1] - 1, Number(p[2]) + (week - 1) * 7 + day);
  return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2);
}
function generate() {
  var days = Array.prototype.map.call(app.querySelectorAll('.day:checked'), function (i) { return Number(i.value); });
  var start = val('start');
  if (!scheme.length) { alert('Choose your scheme of work first.'); return; }
  if (!start || !days.length) { alert('Choose the week 1 date and your lesson days.'); return; }
  if (new Date(start + 'T12:00').getDay() !== 1) { alert('Week 1 date must be a Monday.'); return; }
  var x = choices()[val('who')], term = val('aterm'), time = val('time'), label = x.c.key + ' - ' + x.subject;
  var made = [], slot = {};
  scheme.forEach(function (r) {
    var left = parseInt(r.periods, 10) || 2, sizes = [];
    while (left > 0) { sizes.push(Math.min(2, left)); left -= 2; }
    sizes.forEach(function (size, i) {
      var k = slot[r.week] || 0; slot[r.week] = k + 1;
      var minutes = size * 40;
      var outs = (r.outcome || '').split('\n').filter(Boolean), part = share(r.outcome, i, sizes.length).split('\n').filter(Boolean);
      if (!part.length) part = outs.slice(0, 1);
      var c = planContent({topic: (r.topic || '').replace(/^[\d.]+\s*/, ''), comp: r.competency, outs: part, acts: share(r.method, i, sizes.length).split('\n'), asss: share(r.evidence, i, sizes.length).split('\n'), minutes: minutes, prev: i > 0 ? outs[0] : '', resources: r.resources, noteTitle: r.noteTitle});
      var pl = {
        auto: true, label: label, cls: x.c.key, subject: x.subject, teacher: profile.name, school: profile.school,
        year: start.slice(0, 4), term: term, date: makeDate(start, r.week, days[k % days.length]),
        boys: x.c.boys, girls: x.c.girls, sen: x.c.sen,
        period: 'Week ' + r.week + ', lesson ' + (k + 1) + ', from ' + time, duration: minutes + ' minutes',
        theme: r.theme, topic: (r.topic || '').replace(/^[\d.]+\s*/, ''), learner: '', self: ''
      };
      Object.keys(c).forEach(function (key) { pl[key] = c[key]; });
      made.push(pl);
    });
  });
  var old = plans.filter(function (p) { return !(p.auto && p.label === label && p.term === term && p.year === start.slice(0, 4)); });
  plans = made.concat(old);
  store('plans', plans);
  ready(made.length);
}
function ready(count) {
  var html = '<h2>' + count + ' plans ready</h2>' + btn('Download all as one PDF', 'viewAll(' + count + ')', true);
  plans.slice(0, count).forEach(function (p, i) { html += btn(esc(p.date + ': ' + p.focus), 'viewPlan(' + i + ')'); });
  show('ready', html + btn('Home', 'home()'));
}
function viewAll(count) {
  var pages = '';
  for (var i = 0; i < count; i++) {
    viewPlan(i);
    pages += '<div style="page-break-after:always">' + app.querySelector('.sheet').outerHTML + '</div>';
  }
  show('all', btn('Save as PDF or print', "Android.print('Lesson plans')", true) + btn('Home', 'home()') + pages);
}

/* ---------- built-in syllabus (NCDC Lower Secondary Biology, S.1) ---------- */
function levelOf(x) { return x.c.key.split(' ')[0]; }
function subjectOf(x) { var s = x.subject.toLowerCase(); return /bio/.test(s) ? 'Biology' : /chem/.test(s) ? 'Chemistry' : ''; }
function termName(t) { t = String(t).toLowerCase(); return /(^|\b)(1|one|i)\b/.test(t) ? 'One' : /(^|\b)(2|two|ii)\b/.test(t) ? 'Two' : /(^|\b)(3|three|iii)\b/.test(t) ? 'Three' : ''; }


/* ---------- lesson plan content in the style of the school's filled template ---------- */
function plain(s) { return String(s || '').replace(/\s*\((?:[kusav]\s*,?\s*)+\)\s*\.?/gi, '').replace(/\s+/g, ' ').trim(); }
function topicWords(outs) {
  var seen = {}, list = [];
  outs.join(' ').split(/[^A-Za-z-]+/).forEach(function (w) {
    var l = w.toLowerCase();
    if (l.length > 6 && !seen[l] && !/^(understand|appreciate|identify|describe|explain|learners|should|between|different|examples|characteristics|organisms)$/.test(l)) { seen[l] = 1; list.push(w.charAt(0).toUpperCase() + w.slice(1).toLowerCase()); }
  });
  return list.slice(0, 5).join(', ');
}
function core(t) { t = plain(t).replace(/^(know and understand|know and appreciate|understand and appreciate|appreciate|understand|know)( that)?:?\s+/i, ''); return t.charAt(0).toUpperCase() + t.slice(1); }
function planContent(o) {
  var m = o.minutes, intro = Math.round(m * 0.125), reflect = Math.round(m * 0.15), end = Math.round(m * 0.1);
  var outs = o.outs.map(plain).filter(Boolean), first = core(outs[0] || o.topic), letters = 'abcdefgh';
  var acts = o.acts.filter(Boolean), asss = o.asss.filter(Boolean);
  var dev = (acts.length ? acts : ['Learners discuss and present what they have found out about: ' + first]).map(function (t, i) {
    return 'Teacher: ' + (i === 0 ? 'Organises learners into groups and gives the task.' : 'Guides learners to the next task.') + '\nLearners: ' + plain(t).replace(/^(In (groups|pairs)(,| or [a-z ]+,)?\s*)?/i, function (x) { return x; });
  }).join('\n\n');
  var asd = asss.length ? asss.map(plain).join('\n') : 'Teacher observes and converses with the learners.\n' + outs.map(function (t) { return 'Ask: what did you find out about ' + core(t).toLowerCase() + '?'; }).join('\n');
  return {
    competency: o.comp,
    outcome: 'The learner should be able to;\n' + outs.map(function (t, i) { return letters[i % 8] + ') ' + t.charAt(0).toLowerCase() + t.slice(1); }).join('\n'),
    focus: outs.map(function (t) { return '-' + core(t); }).join('\n'),
    prior: o.prev ? '-Learners already know: ' + core(o.prev).charAt(0).toLowerCase() + core(o.prev).slice(1) : '-Learners already have everyday ideas about ' + o.topic.toLowerCase() + '.',
    rationale: 'Understanding ' + first.charAt(0).toLowerCase() + first.slice(1) + ' helps learners to relate ' + o.topic.toLowerCase() + ' to daily life.',
    diff: 'Mixed-ability groups; extra guidance for learners who need support; challenge questions for fast learners. SEN: explained as identified.',
    words: topicWords(outs),
    resources: o.resources || 'Objects in the environment, charts, chalkboard, textbook',
    refs: 'Syllabus book, ' + o.topic + ' pg ----' + (o.noteTitle ? '; my notes: ' + o.noteTitle : ''),
    introMin: intro, introAct: 'Teacher: Asks learners questions on the previous lesson.\nLearners: Respond orally.\nTeacher: Introduces the lesson on ' + first.charAt(0).toLowerCase() + first.slice(1) + '.', introAss: 'Oral questions on the previous lesson\nConversation',
    devMin: m - intro - reflect - end, devAct: dev, devAss: asd,
    reflectMin: reflect, reflectAct: 'Teacher: Asks learners to share what they have learnt.\nLearners: Present their findings to the class.\nTeacher: Harmonises the learners’ presentations.', reflectAss: 'Conversation\nShare reflection on: ' + outs.map(core).join('; '),
    endMin: end, endAct: 'Teacher: Harmonises the learners’ presentations and asks them to write the harmonised positions in their notebooks.\nTeacher: Closes and ensures that the learners have written down the key learning points.', endAss: 'Product:\nTeacher moves round to check the write-ups of learners.',
    sheet: outs.map(function (t, i) { return (i + 1) + '. Explain, in your own words: ' + core(t).charAt(0).toLowerCase() + core(t).slice(1) + '\n\n'; }).join('') + (outs.length + 1) + '. Give one example from daily life.\n'
  };
}
function topicsFor(i) {
  var x = choices()[i];
  if (!window.SYL || !x) return [];
  return (SYL[subjectOf(x)] || {})[levelOf(x)] || [];
}
var ORDINAL = ['First','Second','Third','Fourth','Fifth','Sixth','Seventh','Eighth','Ninth','Tenth','Eleventh','Twelfth','Thirteenth','Fourteenth','Fifteenth','Sixteenth','Seventeenth','Eighteenth','Nineteenth','Twentieth'];
function autoTopics() {
  var box = document.getElementById('autoTopic');
  if (!box) return;
  var list = topicsFor(val('pick'));
  box.innerHTML = list.length ? list.map(function (t, i) { return '<option value="' + i + '">' + esc(t.t + ' (Term ' + t.term + ')') + '</option>'; }).join('') : '<option value="-1">No built-in syllabus for this class and subject</option>';
  autoInfo();
}
function autoInfo() {
  var list = topicsFor(val('pick')), t = list[Number(val('autoTopic'))], info = document.getElementById('autoInfo');
  if (!t) { info.innerHTML = '<p>Type your own plan below. Only Biology and Chemistry (S.1 to S.4) are built in.</p>'; document.getElementById('autoLesson').innerHTML = ''; document.getElementById('autoOuts').innerHTML = ''; return; }
  info.innerHTML = '<p><b>Theme:</b> ' + esc(t.theme) + '</p><p><b>Competency:</b> ' + esc(t.comp) + '</p>';
  var n = Math.ceil(t.p / 2), h = '';
  for (var i = 0; i < n; i++) h += '<option value="' + i + '">' + (ORDINAL[i] || 'Lesson ' + (i + 1)) + ' lesson</option>';
  document.getElementById('autoLesson').innerHTML = h;
  document.getElementById('autoOuts').innerHTML = t.out.map(function (o, i) {
    return '<label class="tick"><input type="checkbox" class="ao" value="' + i + '">' + esc(String.fromCharCode(97 + i) + ') ' + plain(o)) + '</label>';
  }).join('');
}
function fillAuto() {
  var list = topicsFor(val('pick')), t = list[Number(val('autoTopic'))];
  if (!t) { alert('There is no built-in syllabus for this class and subject.'); return; }
  var idx = Array.prototype.map.call(app.querySelectorAll('.ao:checked'), function (c) { return Number(c.value); });
  if (!idx.length) { alert('Tick the learning outcome(s) for this lesson.'); return; }
  var k = Number(val('autoLesson')), m = parseInt(val('duration'), 10) || 80, acts = [], asss = [];
  idx.forEach(function (i) {
    pick(t.act, i, 1, t.out.length).forEach(function (x) { if (acts.indexOf(x) < 0) acts.push(x); });
    pick(t.ass, i, 1, t.out.length).forEach(function (x) { if (asss.indexOf(x) < 0) asss.push(x); });
  });
  var outs = idx.map(function (i) { return t.out[i]; }), prev = idx[0] > 0 ? t.out[idx[0] - 1] : '';
  var name = t.t.replace(/^[\d.]+\s*/, '');
  var f = planContent({topic: name, comp: t.comp, outs: outs, acts: acts, asss: asss, minutes: m, prev: prev});
  f.theme = t.theme; f.topic = name; f.term = termName(t.term) === 'One' ? '1' : termName(t.term) === 'Two' ? '2' : '3';
  f.period = ('0' + (k + 1)).slice(-2);
  Object.keys(f).forEach(function (key) { var e = document.getElementById(key); if (e) e.value = f[key]; });
  var d = document.getElementById('date'); if (d) d.scrollIntoView();
}
var oldPlanForm = planForm;
planForm = function (p) {
  oldPlanForm(p);
  var h = app.querySelector('h2');
  if (!h) return;
  h.insertAdjacentHTML('afterend', '<div class="card"><b>Fill automatically from the syllabus</b>' +
    '<label>1. Topic</label><select id="autoTopic" onchange="autoInfo()"></select><div id="autoInfo"></div>' +
    '<label>2. Which lesson?</label><select id="autoLesson"></select>' +
    '<label>3. Tick the learning outcome(s) for this lesson</label><div id="autoOuts"></div>' +
    btn('Fill the lesson plan', 'fillAuto()', true) + '</div>');
  var pk = document.getElementById('pick');
  if (pk) pk.onchange = function () { fillNumbers(); autoTopics(); };
  autoTopics();
};

/* ---------- subjects chosen from a list ---------- */
var SUBJECTS = ['Biology', 'Chemistry', 'Physics', 'Mathematics', 'English', 'Geography', 'History', 'Christian Religious Education', 'Islamic Religious Education', 'Agriculture', 'Entrepreneurship', 'ICT', 'Kiswahili', 'Luganda', 'Literature in English', 'Physical Education', 'Art and Design', 'Music', 'Nutrition and Food Technology'];
details = function () {
  var html = '<h2>Subjects and learners</h2>';
  draft.classes.forEach(function (c, i) {
    var have = (c.subjects || '').split(',').map(function (s) { return s.trim(); }).filter(Boolean);
    var other = have.filter(function (s) { return SUBJECTS.indexOf(s) < 0; }).join(', ');
    html += '<div class="card"><b>' + esc(c.key) + '</b><label>Tick the subjects you teach in this class</label>' +
      SUBJECTS.map(function (s) {
        return '<label class="tick"><input type="checkbox" class="sb' + i + '" value="' + esc(s) + '"' + (have.indexOf(s) >= 0 ? ' checked' : '') + '>' + esc(s) + (/^(Biology|Chemistry)$/.test(s) ? ' (syllabus built in)' : '') + '</label>';
      }).join('') +
      field('other' + i, 'Another subject (type it, separate with commas)', other) +
      field('boys' + i, 'Boys', c.boys, 'number') + field('girls' + i, 'Girls', c.girls, 'number') + field('sen' + i, 'SEN', c.sen, 'number') + '</div>';
  });
  show('details', html + btn('Save profile', 'saveDetails()', true));
};
saveDetails = function () {
  draft.classes.forEach(function (c, i) {
    var list = Array.prototype.map.call(app.querySelectorAll('.sb' + i + ':checked'), function (e) { return e.value; });
    val('other' + i).split(',').forEach(function (s) { if (s.trim()) list.push(s.trim()); });
    c.subjects = list.join(', '); c.boys = val('boys' + i); c.girls = val('girls' + i); c.sen = val('sen' + i);
  });
  if (draft.classes.some(function (c) { return !c.subjects; })) { alert('Choose at least one subject for every class.'); return; }
  profile = draft;
  store('profile', profile);
  home();
};

var notes = load('notes', []);

func