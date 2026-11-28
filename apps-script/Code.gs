/**
 * Portfolio RDBMS on Google Sheets  ·  Rizwan Ali (KhanRiyazi)
 * Tables = sheets. Primary key = id. Foreign key = project_id -> Projects.id
 * Features: setup, GitHub sync, CRUD (editor sidebar + secured web API), dashboard, daily trigger.
 */
const GITHUB_USER = 'KhanRiyazi';

const SCHEMA = {
  Projects: ['id','name','display_name','category','repo_url','live_url','screenshot_url','screenshot_preview','description','language','tags','created','updated','stars','commits','ci_status','status','notes'],
  Learning: ['id','date','topic','official_url','source','hours','status','takeaway','project_id'],
  Blogs:    ['id','title','url','platform','published','project_id','tags','summary'],
  Videos:   ['id','title','youtube_url','published','project_id','tags'],
  Kaggle:   ['id','title','dataset_url','notebook_url','topic','date','project_id','notes']
};
const COMPUTED = { Projects: ['screenshot_preview'] };
const ENUMS = {
  Projects: { category: ['Project','STEM','Kaggle','Blog'], status: ['Active','Learning','Done','Hidden'], ci_status: ['none','passing','failing'] },
  Learning: { status: ['Planned','Learning','Practiced','Mastered'] }
};
const URL_FIELDS = { Projects:['repo_url','live_url','screenshot_url'], Learning:['official_url'], Blogs:['url'], Videos:['youtube_url'], Kaggle:['dataset_url','notebook_url'] };
const REQUIRED = { Projects:['name'], Learning:['topic'], Blogs:['title'], Videos:['title'], Kaggle:['title'] };
const DATE_FIELDS = { Projects:['created','updated'], Learning:['date'], Blogs:['published'], Videos:['published'], Kaggle:['date'] };
const NUM_FIELDS = { Projects:['stars','commits'], Learning:['hours'] };
const CHILDREN = ['Learning','Blogs','Videos','Kaggle'];

/* ---------- menu ---------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Portfolio')
    .addItem('Open editor (CRUD)', 'openEditor')
    .addItem('Sync from GitHub', 'syncGitHub')
    .addItem('Refresh dashboard', 'buildDashboard')
    .addSeparator()
    .addItem('First-time setup', 'setup')
    .addItem('Install daily sync', 'installDailySync')
    .addToUi();
}
function openEditor() {
  SpreadsheetApp.getUi().showSidebar(HtmlService.createHtmlOutputFromFile('Editor').setTitle('Portfolio editor'));
}

/* ---------- helpers ---------- */
function sheet_(n) { const ss = SpreadsheetApp.getActive(); return ss.getSheetByName(n) || ss.insertSheet(n); }
function col_(t, h) { return SCHEMA[t].indexOf(h) + 1; }
function letter_(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
function L_(t, h) { return letter_(col_(t, h)); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function withLock_(fn) { const l = LockService.getScriptLock(); l.waitLock(20000); try { return fn(); } finally { l.releaseLock(); } }
function direct_(u) {
  const m = String(u || '').match(/drive\.google\.com\/(?:file\/d\/|open\?id=|uc\?id=)([\w-]+)/);
  return m ? 'https://lh3.googleusercontent.com/d/' + m[1] : u;
}

/* ---------- setup: tables, dropdowns, dashboard ---------- */
function setup() {
  Object.keys(SCHEMA).forEach(t => {
    const sh = sheet_(t), h = SCHEMA[t];
    sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#e8f0fe');
    sh.setFrozenRows(1);
    const en = ENUMS[t] || {};
    Object.keys(en).forEach(f => sh.getRange(2, col_(t, f), 998, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(en[f], true).setAllowInvalid(false).build()));
    if (CHILDREN.includes(t)) sh.getRange(2, col_(t, 'project_id'), 998, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInRange(sheet_('Projects').getRange('A2:A'), true).setAllowInvalid(true).build());
  });
  sheet_('Projects').setColumnWidth(col_('Projects', 'screenshot_preview'), 170);
  buildDashboard();
  SpreadsheetApp.getActive().toast('Setup complete. Now run Portfolio > Sync from GitHub.');
}

/* ---------- table IO ---------- */
function readTable_(t) {
  const sh = sheet_(t), last = sh.getLastRow(); if (last < 2) return [];
  const h = SCHEMA[t], tz = Session.getScriptTimeZone();
  const vals = sh.getRange(2, 1, last - 1, h.length).getValues(), out = [];
  vals.forEach((row, i) => {
    if (!row[0]) return;
    const o = { _row: i + 2 };
    h.forEach((k, j) => { let v = row[j]; if (v instanceof Date) v = Utilities.formatDate(v, tz, 'yyyy-MM-dd'); o[k] = v; });
    out.push(o);
  });
  return out;
}
function findRow_(t, id) { return readTable_(t).find(o => String(o.id) === String(id)); }
function clean_(t, d) {
  const allowed = SCHEMA[t].filter(k => k !== 'id' && !(COMPUTED[t] || []).includes(k)), o = {};
  allowed.forEach(k => {
    if (d[k] === undefined) return;
    let v = d[k];
    if (typeof v === 'string') { v = v.trim(); if (v.charAt(0) === '=') throw new Error(k + ' cannot start with "="'); }
    if ((DATE_FIELDS[t] || []).includes(k) && /^\d{4}-\d{2}-\d{2}$/.test(v)) v = new Date(v + 'T00:00:00');
    if ((NUM_FIELDS[t] || []).includes(k) && v !== '') v = Number(v);
    o[k] = v;
  });
  return o;
}
function validate_(t, d, isNew) {
  (REQUIRED[t] || []).forEach(f => { if ((isNew || d[f] !== undefined) && !String(d[f] || '').trim()) throw new Error(f + ' is required'); });
  (URL_FIELDS[t] || []).forEach(f => { if (d[f] && !/^https?:\/\//i.test(d[f])) throw new Error(f + ' must start with http:// or https://'); });
  Object.keys(ENUMS[t] || {}).forEach(f => { if (d[f] && !ENUMS[t][f].includes(d[f])) throw new Error(f + ' must be one of: ' + ENUMS[t][f].join(', ')); });
  (NUM_FIELDS[t] || []).forEach(f => { if (d[f] !== undefined && d[f] !== '' && isNaN(d[f])) throw new Error(f + ' must be a number'); });
  if (d.project_id && !readTable_('Projects').some(p => p.id === d.project_id)) throw new Error('project_id does not exist in Projects');
}
function writeRow_(t, row, obj) {
  const sh = sheet_(t), h = SCHEMA[t], comp = COMPUTED[t] || [];
  const range = sh.getRange(row, 1, 1, h.length), cur = range.getValues()[0];
  range.setValues([h.map((k, j) => comp.includes(k) ? cur[j] : (obj[k] !== undefined ? obj[k] : cur[j]))]);
  comp.forEach(k => {
    const g = L_('Projects', 'screenshot_url') + row;
    sh.getRange(row, col_(t, k)).setFormula('=IF(' + g + '="","",IMAGE(REGEXREPLACE(' + g + ',"https://drive\\.google\\.com/file/d/([^/]+)/.*","https://lh3.googleusercontent.com/d/$1")))');
  });
  if (t === 'Projects') sh.setRowHeight(row, 90);
}

/* ---------- CRUD ---------- */
function createRow_(t, data) {
  const d = clean_(t, data); validate_(t, d, true);
  d.id = Utilities.getUuid().slice(0, 8);
  writeRow_(t, Math.max(2, sheet_(t).getLastRow() + 1), Object.assign({ id: d.id }, d));
  return findRow_(t, d.id);
}
function updateRow_(t, id, data) {
  const cur = findRow_(t, id); if (!cur) throw new Error('Record not found: ' + id);
  const d = clean_(t, data); validate_(t, d, false);
  writeRow_(t, cur._row, d);
  return findRow_(t, id);
}
function deleteRow_(t, id) {
  const cur = findRow_(t, id); if (!cur) throw new Error('Record not found: ' + id);
  if (t === 'Projects') CHILDREN.forEach(c => readTable_(c).filter(r => r.project_id === id)
    .forEach(r => sheet_(c).getRange(r._row, col_(c, 'project_id')).clearContent())); // ON DELETE SET NULL
  sheet_(t).deleteRow(cur._row);
  return { deleted: id };
}

/* ---------- editor sidebar API ---------- */
function ui_schema() { return { schema: SCHEMA, enums: ENUMS, computed: COMPUTED }; }
function ui_list(t) {
  return readTable_(t).map(o => { delete o._row; delete o.screenshot_preview;
    return { id: o.id, label: o.display_name || o.name || o.title || o.topic || o.id, row: o }; });
}
function ui_save(t, d) { return withLock_(() => ({ id: (d.id ? updateRow_(t, d.id, d) : createRow_(t, d)).id })); }
function ui_delete(t, id) { return withLock_(() => deleteRow_(t, id)); }

/* ---------- web app: public read, secured write ---------- */
function pub_(t) {
  let rows = readTable_(t).map(o => { delete o._row; delete o.screenshot_preview; return o; });
  if (t === 'Projects') rows = rows.filter(r => r.status !== 'Hidden').map(r => { delete r.notes; r.screenshot_url = direct_(r.screenshot_url); return r; });
  return rows;
}
function doGet(e) {
  const t = (e && e.parameter && e.parameter.table) || 'all';
  if (t === 'all') { const o = {}; Object.keys(SCHEMA).forEach(k => o[k] = pub_(k)); return json_(o); }
  return json_(SCHEMA[t] ? pub_(t) : { error: 'Unknown table' });
}
function doPost(e) {
  try {
    const b = JSON.parse(e.postData.contents);
    const key = PropertiesService.getScriptProperties().getProperty('API_KEY');
    if (!key || b.key !== key) return json_({ ok: false, error: 'Unauthorized' });
    if (!SCHEMA[b.table]) throw new Error('Unknown table');
    const r = withLock_(() => {
      if (b.action === 'create') return createRow_(b.table, b.data || {});
      if (b.action === 'update') return updateRow_(b.table, b.id, b.data || {});
      if (b.action === 'delete') return deleteRow_(b.table, b.id);
      throw new Error('Unknown action');
    });
    return json_({ ok: true, result: r });
  } catch (err) { return json_({ ok: false, error: String(err.message || err) }); }
}

/* ---------- GitHub sync (keeps what you edited) ---------- */
function syncGitHub() {
  const token = PropertiesService.getScriptProperties().getProperty('GH_TOKEN');
  const hd = { Accept: 'application/vnd.github+json' }; if (token) hd.Authorization = 'Bearer ' + token;
  const gh = p => UrlFetchApp.fetch('https://api.github.com' + p, { headers: hd, muteHttpExceptions: true });
  let repos = [], page = 1;
  for (;;) {
    const r = gh('/users/' + GITHUB_USER + '/repos?per_page=100&type=owner&page=' + page);
    if (r.getResponseCode() !== 200) throw new Error('GitHub ' + r.getResponseCode() + ': ' + r.getContentText().slice(0, 200));
    const b = JSON.parse(r.getContentText()); repos = repos.concat(b); if (b.length < 100) break; page++;
  }
  const have = readTable_('Projects'); let added = 0, updated = 0;
  repos.filter(r => !r.fork).forEach(r => {
    const user = GITHUB_USER.toLowerCase();
    const pagesUrl = r.name.toLowerCase() === user + '.github.io' ? 'https://' + user + '.github.io/' : 'https://' + user + '.github.io/' + r.name + '/';
    const live = r.homepage || (r.has_pages ? pagesUrl : '');
    const base = Object.assign({ name: r.name, repo_url: r.html_url, language: r.language || '',
      created: new Date(r.created_at), updated: new Date(r.pushed_at), stars: r.stargazers_count }, token ? extras_(r.name, gh) : {});
    const cur = have.find(p => p.repo_url === r.html_url);
    if (cur) {
      if (!cur.live_url && live) base.live_url = live;
      if (!cur.description && r.description) base.description = r.description;
      if (!cur.tags && (r.topics || []).length) base.tags = r.topics.join(', ');
      updateRow_('Projects', cur.id, base); updated++;
    } else {
      Object.assign(base, { live_url: live, description: r.description || '', tags: (r.topics || []).join(', '),
        category: 'Project', status: 'Active', ci_status: base.ci_status || 'none' });
      createRow_('Projects', base); added++;
    }
  });
  SpreadsheetApp.getActive().toast('GitHub sync: ' + added + ' added, ' + updated + ' updated');
  return { added: added, updated: updated };
}
function extras_(name, gh) {
  const o = {};
  try {
    const r = gh('/repos/' + GITHUB_USER + '/' + name + '/commits?per_page=1');
    const h = r.getHeaders(), link = h['Link'] || h['link'] || '', m = link.match(/[?&]page=(\d+)>; rel="last"/);
    o.commits = m ? Number(m[1]) : (JSON.parse(r.getContentText()).length || 0);
  } catch (e) {}
  try {
    const run = (JSON.parse(gh('/repos/' + GITHUB_USER + '/' + name + '/actions/runs?per_page=1').getContentText()).workflow_runs || [])[0];
    o.ci_status = !run ? 'none' : run.conclusion === 'success' ? 'passing' : run.conclusion === 'failure' ? 'failing' : 'none';
  } catch (e) {}
  return o;
}
function installDailySync() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'syncGitHub').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('syncGitHub').timeBased().everyDays(1).atHour(6).create();
  SpreadsheetApp.getActive().toast('Daily GitHub sync installed (about 6 AM).');
}

/* ---------- dashboard (formulas + charts) ---------- */
function buildDashboard() {
  const sh = sheet_('Dashboard'); sh.clear(); sh.getCharts().forEach(c => sh.removeChart(c));
  const P = h => 'Projects!' + L_('Projects', h) + '2:' + L_('Projects', h);
  const Lr = h => 'Learning!' + L_('Learning', h) + '2:' + L_('Learning', h);
  const pass = 'COUNTIF(' + P('ci_status') + ',"passing")', fail = 'COUNTIF(' + P('ci_status') + ',"failing")';
  sh.getRange('A1').setValue('Portfolio dashboard').setFontSize(20).setFontWeight('bold');
  sh.getRange('A3:B3').setValues([['KPI', 'Value']]).setFontWeight('bold').setBackground('#e8f0fe');
  const k = [
    ['Repositories', '=COUNTA(' + P('id') + ')'],
    ['With live URL', '=COUNTIF(' + P('live_url') + ',"?*")'],
    ['Missing live URL', '=B4-B5'],
    ['Missing screenshot', '=B4-COUNTIF(' + P('screenshot_url') + ',"?*")'],
    ['CI pass rate', '=IFERROR(' + pass + '/(' + pass + '+' + fail + '),0)'],
    ['Learning hours', '=SUM(' + Lr('hours') + ')'],
    ['Blogs', '=COUNTA(Blogs!A2:A)'], ['Videos', '=COUNTA(Videos!A2:A)'], ['Kaggle items', '=COUNTA(Kaggle!A2:A)']
  ];
  sh.getRange(4, 1, k.length, 2).setFormulas(k);
  sh.getRange('B8').setNumberFormat('0%');
  sh.getRange('A32').setValue('Repositories by year').setFontWeight('bold');
  sh.getRange('A33').setFormula('=IFERROR(QUERY(Projects!A2:R,"select year(' + L_('Projects', 'created') + '), count(A) where A is not null and ' + L_('Projects', 'created') + ' is not null group by year(' + L_('Projects', 'created') + ') label year(' + L_('Projects', 'created') + ') \'Year\', count(A) \'Repos\'",0),"")');
  sh.getRange('D32').setValue('Learning hours by topic').setFontWeight('bold');
  sh.getRange('D33').setFormula('=IFERROR(QUERY(Learning!A2:I,"select ' + L_('Learning', 'topic') + ', sum(' + L_('Learning', 'hours') + ') where ' + L_('Learning', 'topic') + ' is not null and ' + L_('Learning', 'hours') + ' is not null group by ' + L_('Learning', 'topic') + ' label sum(' + L_('Learning', 'hours') + ') \'Hours\'",0),"")');
  sh.getRange('G32').setValue('Needs a live URL').setFontWeight('bold');
  sh.getRange('G33').setFormula('=IFERROR(FILTER(Projects!B2:B,Projects!' + L_('Projects', 'live_url') + '2:' + L_('Projects', 'live_url') + '="",Projects!A2:A<>""),"All repositories have a live URL")');
  sh.getRange('I32').setValue('Needs a screenshot').setFontWeight('bold');
  sh.getRange('I33').setFormula('=IFERROR(FILTER(Projects!B2:B,Projects!' + L_('Projects', 'screenshot_url') + '2:' + L_('Projects', 'screenshot_url') + '="",Projects!A2:A<>""),"All repositories have a screenshot")');
  sh.insertChart(sh.newChart().setChartType(Charts.ChartType.COLUMN).addRange(sh.getRange('A33:B50'))
    .setPosition(2, 4, 0, 0).setOption('title', 'Repositories by year').setOption('width', 520).setOption('height', 300).build());
  sh.insertChart(sh.newChart().setChartType(Charts.ChartType.BAR).addRange(sh.getRange('D33:E60'))
    .setPosition(2, 10, 0, 0).setOption('title', 'Learning hours by topic').setOption('width', 520).setOption('height', 300).build());
  sh.autoResizeColumns(1, 2);
}
