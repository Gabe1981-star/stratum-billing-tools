// ══════════════════════════════════════════════════════════════════
//  TEAM LAYER (Dec 2026): notes per group, changes since last load,
//  Query / Recon / OWLS Issue trackers. Everything is saved in this
//  browser (localStorage) on this PC. Use "Backup" to copy it elsewhere.
// ══════════════════════════════════════════════════════════════════
const STORE_KEY = 'bocc.team.v1';
const SNAP_KEEP = 14;          // days of history kept for "changes since last load"
const QUERY_SLA_DAYS = 2;      // prototype setting
const BAL_MOVE_MIN = 1000;     // rand change that counts as a balance move

function loadStore() {
  try { return Object.assign({ notes:{}, snapshots:{}, queries:[], recons:[], owlsLog:[] },
                              JSON.parse(localStorage.getItem(STORE_KEY) || '{}')); }
  catch (e) { return { notes:{}, snapshots:{}, queries:[], recons:[], owlsLog:[] }; }
}
let TEAM = loadStore();
function saveStore() {
  try { localStorage.setItem(STORE_KEY, JSON.stringify(TEAM)); }
  catch (e) {
    // Storage full: drop the oldest snapshots and retry once
    const days = Object.keys(TEAM.snapshots).sort();
    while (days.length > 3) delete TEAM.snapshots[days.shift()];
    try { localStorage.setItem(STORE_KEY, JSON.stringify(TEAM)); }
    catch (e2) { alert('Could not save: browser storage is full. Use Backup, then clear old data.'); }
  }
}
const isoDay = d => { const x = new Date(d); return x.getFullYear()+'-'+String(x.getMonth()+1).padStart(2,'0')+'-'+String(x.getDate()).padStart(2,'0'); };
const TODAY_ISO = isoDay(TODAY);
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 6);

// ── Group lookup helpers ─────────────────────────────────────────────
function allGroups() {
  const m = new Map();
  for (const g of (ST.joined || [])) m.set(g.id, { id: g.id, name: g.name, owner: g.accountManager || g.specialist || '' });
  return [...m.values()].sort((a, b) => String(a.name).localeCompare(String(b.name)));
}
function groupName(id) { return (ST.joined || []).find(g => g.id === id)?.name || id; }
function teamNote(id) { return TEAM.notes[id]?.note || ''; }
function refreshDatalists() {
  const groups = allGroups();
  const gl = document.getElementById('dl-groups');
  if (gl) gl.innerHTML = groups.map(g => `<option value="${esc(g.name)} (${esc(g.id)})"></option>`).join('');
  const owners = [...new Set(groups.map(g => g.owner).filter(Boolean))].sort();
  const ol = document.getElementById('dl-owners');
  if (ol) ol.innerHTML = owners.map(o => `<option value="${esc(o)}"></option>`).join('');
}
// "Group name (PG123)" -> PG123 ; free text stays as typed
function parseGroupInput(v) { const m = String(v || '').match(/\(([^()]+)\)\s*$/); return m ? m[1] : String(v || '').trim(); }

// ── 1. Notes per group ──────────────────────────────────────────────
function openNote(id, name) {
  const n = TEAM.notes[id] || {};
  document.getElementById('note-title').textContent = (name || groupName(id)) + ' · ' + id;
  document.getElementById('note-owner').value = n.owner || ((ST.joined || []).find(g => g.id === id)?.accountManager || '');
  document.getElementById('note-text').value = n.note || '';
  document.getElementById('note-follow').value = n.follow || '';
  document.getElementById('note-meta').textContent = n.updated ? 'Last saved ' + new Date(n.updated).toLocaleString('en-ZA') : 'No note yet';
  document.getElementById('note-modal').dataset.gid = id;
  document.getElementById('note-modal').classList.add('on');
  document.getElementById('note-text').focus();
}
function closeNote() { document.getElementById('note-modal').classList.remove('on'); }
function saveNote() {
  const id = document.getElementById('note-modal').dataset.gid;
  const note = document.getElementById('note-text').value.trim();
  const owner = document.getElementById('note-owner').value.trim();
  const follow = document.getElementById('note-follow').value;
  if (!note && !owner && !follow) delete TEAM.notes[id];
  else TEAM.notes[id] = { note, owner, follow, updated: new Date().toISOString() };
  saveStore(); closeNote(); decorateNotes(); renderNotesPanel();
}
function clearNote() { document.getElementById('note-text').value = ''; document.getElementById('note-owner').value = ''; document.getElementById('note-follow').value = ''; saveNote(); }

function decorateNotes() {
  document.querySelectorAll?.('tr[data-gid]').forEach(tr => {
    const id = tr.dataset.gid, n = TEAM.notes[id];
    const cell = tr.querySelector('td'); if (!cell) return;
    cell.querySelector('.note-dot')?.remove();
    const dot = document.createElement('span');
    dot.className = 'note-dot' + (n ? ' has' : '');
    dot.textContent = n ? '📝' : '＋';
    dot.title = n ? (n.owner ? n.owner + ': ' : '') + n.note + (n.follow ? ' (follow up ' + n.follow + ')' : '') : 'Add a team note';
    cell.prepend(dot);
  });
}
document.addEventListener?.('click', e => {
  const dot = e.target.closest?.('.note-dot'); if (!dot) return;
  const tr = dot.closest('tr[data-gid]'); if (tr) openNote(tr.dataset.gid, tr.dataset.gname);
});

function renderNotesPanel() {
  const box = document.getElementById('notes-tbl'); if (!box) return;
  const rows = Object.entries(TEAM.notes).sort((a, b) => String(a[1].follow || '9999').localeCompare(String(b[1].follow || '9999')));
  setText('notes-sub', rows.length + ' notes');
  if (!rows.length) { box.innerHTML = emptyHtml('📝', 'No team notes yet', 'Click ＋ next to any group to add one'); return; }
  box.innerHTML = `<table><thead><tr><th>Group</th><th>Owner</th><th>Follow up</th><th>Note</th><th>Saved</th></tr></thead><tbody>
    ${rows.map(([id, n]) => {
      const due = n.follow && n.follow <= TODAY_ISO;
      return `<tr class="${due ? 'row-a' : ''}" data-gid="${esc(id)}" data-gname="${esc(groupName(id))}"><td><strong>${esc(groupName(id))}</strong><br><small>${esc(id)}</small></td>
      <td>${esc(n.owner || '')}</td><td>${due ? '<span class="badge b-a">' + esc(n.follow) + '</span>' : esc(n.follow || '')}</td>
      <td style="white-space:normal;min-width:260px">${esc(n.note)}</td><td>${esc(isoDay(n.updated))}</td></tr>`;
    }).join('')}</tbody></table>`;
}

// ── 2. Changes since last load ──────────────────────────────────────
function takeSnapshot() {
  const snap = {};
  for (const g of (ST.joined || [])) {
    if (!g.id) continue;
    snap[g.id] = [g.provStatus || '', g.finalStatus || '', g.provOverdue ? 1 : 0, g.finalOverdue ? 1 : 0,
                  Math.round(g.outstanding || 0), riskLevel(g), g.name || ''];
  }
  return snap;
}
function previousSnapshotDay() {
  return Object.keys(TEAM.snapshots).filter(d => d < TODAY_ISO).sort().pop() || null;
}
function computeChanges() {
  const prevDay = previousSnapshotDay(); if (!prevDay || !ST.tracker || !ST.owls) return null;
  const prev = TEAM.snapshots[prevDay], now = takeSnapshot();
  const out = { prevDay, released: [], overdue: [], balance: [], risk: [], added: [], removed: [] };
  const sent = s => ['Released', 'Manual'].includes(s);
  const RANK = { Low: 0, Review: 1, Medium: 2, High: 3, Critical: 4 };
  for (const [id, n] of Object.entries(now)) {
    const p = prev[id];
    if (!p) { out.added.push({ id, name: n[6], what: 'New group since ' + prevDay }); continue; }
    if (!sent(p[0]) && sent(n[0])) out.released.push({ id, name: n[6], what: 'Provisional ' + n[0].toLowerCase() });
    if (!sent(p[1]) && sent(n[1])) out.released.push({ id, name: n[6], what: 'Final ' + n[1].toLowerCase() });
    if (!p[2] && n[2]) out.overdue.push({ id, name: n[6], what: 'Provisional became overdue' });
    if (!p[3] && n[3]) out.overdue.push({ id, name: n[6], what: 'Final became overdue' });
    const d = n[4] - p[4];
    if (Math.abs(d) >= BAL_MOVE_MIN) out.balance.push({ id, name: n[6], what: (d > 0 ? 'Balance up ' : 'Balance down ') + currFull(Math.abs(d)), delta: d });
    if ((RANK[n[5]] ?? 0) > (RANK[p[5]] ?? 0) && (RANK[n[5]] ?? 0) >= 2) out.risk.push({ id, name: n[6], what: `Risk ${p[5]} → ${n[5]}` });
  }
  for (const [id, p] of Object.entries(prev)) if (!now[id]) out.removed.push({ id, name: p[6], what: 'No longer in the files' });
  out.balance.sort((a, b) => Math.abs(b.delta) - Math.abs(a.delta));
  return out;
}
function renderChanges() {
  const box = document.getElementById('changes-body'); if (!box) return;
  if (!ST.tracker || !ST.owls) { box.innerHTML = emptyHtml('🕑', 'Upload both files to compare with the last load'); return; }
  const c = computeChanges(); ST.exp_changes = c;
  if (!c) { box.innerHTML = emptyHtml('🕑', 'First load saved', 'Tomorrow this panel will show what changed since today'); setText('changes-sub', ''); return; }
  setText('changes-sub', 'compared with ' + c.prevDay);
  const col = (title, arr, cls) => `<div class="chg"><div class="chg-h ${cls}">${title} <b>${fmt(arr.length)}</b></div>
    <div class="chg-list">${arr.slice(0, 60).map(x => `<div title="${esc(x.id)}"><strong>${esc(x.name)}</strong> · ${esc(x.what)}</div>`).join('') || '<div class="muted">None</div>'}
    ${arr.length > 60 ? `<div class="muted">… ${arr.length - 60} more in the export</div>` : ''}</div></div>`;
  box.innerHTML = `<div class="chg-grid">${col('Newly released', c.released, 'g')}${col('Newly overdue', c.overdue, 'r')}
    ${col('Balance moves ≥ R' + fmt(BAL_MOVE_MIN), c.balance, 'a')}${col('Risk got worse', c.risk, 'r')}
    ${col('New / removed groups', [...c.added, ...c.removed], '')}</div>`;
}
function changesReport() {
  const c = ST.exp_changes;
  const rows = c ? [['Newly released', c.released], ['Newly overdue', c.overdue], ['Balance move', c.balance], ['Risk worse', c.risk], ['New group', c.added], ['Removed group', c.removed]]
    .flatMap(([t, arr]) => arr.map(x => [t, x.name, x.id, x.what, teamNote(x.id)])) : [];
  return makeReport('Changes', 'Changes since ' + (c ? c.prevDay : 'last load'), ['Change', 'Group', 'Group ID', 'Detail', 'Notes'], rows);
}

// ── 3. Trackers ─────────────────────────────────────────────────────
const TRACKERS = {
  queries: { title: 'Query Tracker', sheet: 'Query Tracker', fields: [
    { k: 'received', l: 'Received', t: 'date' }, { k: 'group', l: 'Group', t: 'group' }, { k: 'contact', l: 'From / contact', t: 'text' },
    { k: 'type', l: 'Type', t: 'select', o: ['Billing query', 'Payment / allocation', 'Member changes', 'Statement request', 'Rate query', 'Other'] },
    { k: 'owner', l: 'Assigned to', t: 'owner' },
    { k: 'status', l: 'Status', t: 'select', o: ['New', 'Assigned', 'Awaiting Internal Feedback', 'Awaiting Client Feedback', 'Resolved', 'Escalated'] },
    { k: 'due', l: 'Due', t: 'date' }, { k: 'notes', l: 'Notes', t: 'text', wide: true } ],
    closed: r => r.status === 'Resolved',
    defaults: () => ({ received: TODAY_ISO, status: 'New', due: isoDay(new Date(TODAY.getTime() + QUERY_SLA_DAYS * 864e5)) }),
    extra: r => { const open = r.received ? Math.max(0, Math.round((TODAY - new Date(r.received)) / 864e5)) : '';
      return { 'Days open': r.status === 'Resolved' ? '' : open, late: r.status !== 'Resolved' && r.due && r.due < TODAY_ISO }; } },
  recons: { title: 'Recon Tracker', sheet: 'Recon Tracker', fields: [
    { k: 'opened', l: 'Opened', t: 'date' }, { k: 'group', l: 'Group', t: 'group' },
    { k: 'reason', l: 'Reason', t: 'select', o: ['Missing deductions', 'Overpaid / credit', 'Wrong amount', 'Members not on billing', 'Payment allocation', 'Other'] },
    { k: 'amount', l: 'Amount (R)', t: 'number' }, { k: 'members', l: 'Members', t: 'number' },
    { k: 'priority', l: 'Priority', t: 'select', o: ['Normal', 'Medium', 'High'] }, { k: 'owner', l: 'Owner', t: 'owner' },
    { k: 'target', l: 'Target date', t: 'date' },
    { k: 'status', l: 'Status', t: 'select', o: ['Required', 'In Progress', 'Completed', 'Escalated'] }, { k: 'notes', l: 'Notes', t: 'text', wide: true } ],
    closed: r => r.status === 'Completed',
    defaults: () => ({ opened: TODAY_ISO, priority: 'Normal', status: 'Required' }),
    extra: r => ({ late: r.status !== 'Completed' && r.target && r.target < TODAY_ISO }) },
  owlsLog: { title: 'OWLS Issue Log', sheet: 'OWLS Issue Log', fields: [
    { k: 'date', l: 'Date', t: 'date' }, { k: 'group', l: 'Group', t: 'group' },
    { k: 'issue', l: 'Issue type', t: 'select', o: ['Billing not generating', 'Members not pulling through', 'Wrong amount', 'Generated on wrong PG / PGH', 'Payment method set-up', 'Cancellation bug', 'Other'] },
    { k: 'impact', l: 'Impact', t: 'text', wide: true },
    { k: 'manual', l: 'Sent manually', t: 'select', o: ['Yes', 'No'] }, { k: 'reported', l: 'Reported to developer', t: 'select', o: ['No', 'Yes'] },
    { k: 'status', l: 'Status', t: 'select', o: ['Open', 'Reported', 'Fixed', 'Closed'] }, { k: 'resolved', l: 'Resolved', t: 'date' } ],
    closed: r => r.status === 'Fixed' || r.status === 'Closed',
    defaults: () => ({ date: TODAY_ISO, manual: 'Yes', reported: 'No', status: 'Open' }),
    extra: () => ({}) },
};
const TRK_SHOW_CLOSED = {};
function fieldInput(name, f, v) {
  const val = esc(v ?? '');
  const on = `onchange="trkEdit('${name}',this)"`;
  if (f.t === 'select') return `<select data-k="${f.k}" ${on}>${['', ...f.o].map(o => `<option ${o === v ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select>`;
  if (f.t === 'date') return `<input type="date" data-k="${f.k}" value="${val}" ${on}>`;
  if (f.t === 'number') return `<input type="number" data-k="${f.k}" value="${val}" style="width:90px" ${on}>`;
  const list = f.t === 'group' ? 'list="dl-groups"' : f.t === 'owner' ? 'list="dl-owners"' : '';
  return `<input type="text" data-k="${f.k}" value="${val}" ${list} ${on} style="${f.wide ? 'min-width:220px' : f.t === 'group' ? 'min-width:230px' : 'min-width:120px'}">`;
}
function renderTracker(name) {
  const cfg = TRACKERS[name], box = document.getElementById('trk-' + name); if (!box) return;
  const all = TEAM[name], rows = all.filter(r => TRK_SHOW_CLOSED[name] || !cfg.closed(r));
  const open = all.filter(r => !cfg.closed(r)).length;
  const late = all.filter(r => cfg.extra(r).late).length;
  setText('trk-sub-' + name, `${open} open${late ? ' · ' + late + ' late' : ''}${all.length - open ? ' · ' + (all.length - open) + ' closed' : ''}`);
  const extraCols = name === 'queries' ? ['Days open'] : [];
  box.innerHTML = `<table class="trk"><thead><tr>${cfg.fields.map(f => `<th>${f.l}</th>`).join('')}${extraCols.map(c => `<th>${c}</th>`).join('')}<th></th></tr></thead><tbody>
    ${rows.map(r => { const x = cfg.extra(r);
      return `<tr data-rid="${r.id}" class="${x.late ? 'row-a' : ''}">${cfg.fields.map(f => `<td>${fieldInput(name, f, r[f.k])}</td>`).join('')}
      ${extraCols.map(c => `<td class="num">${x[c] ?? ''}</td>`).join('')}<td><button class="btn-del" title="Delete" onclick="trkDelete('${name}','${r.id}')">✕</button></td></tr>`; }).join('')
      || `<tr><td colspan="${cfg.fields.length + 2}" class="muted" style="padding:14px">Nothing open. Use “＋ Add” to log one.</td></tr>`}
  </tbody></table>`;
}
function trkAdd(name, preset) {
  const r = Object.assign({ id: uid(), created: new Date().toISOString() }, TRACKERS[name].defaults(), preset || {});
  TEAM[name].unshift(r); saveStore(); renderTracker(name);
}
function trkEdit(name, el) {
  const id = el.closest('tr').dataset.rid, r = TEAM[name].find(x => x.id === id); if (!r) return;
  r[el.dataset.k] = el.type === 'number' ? (el.value === '' ? '' : Number(el.value)) : el.value;
  if (name === 'owlsLog' && el.dataset.k === 'status' && (r.status === 'Fixed' || r.status === 'Closed') && !r.resolved) r.resolved = TODAY_ISO;
  r.updated = new Date().toISOString(); saveStore(); renderTracker(name);
}
function trkDelete(name, id) {
  if (!confirm('Delete this entry?')) return;
  TEAM[name] = TEAM[name].filter(r => r.id !== id); saveStore(); renderTracker(name);
}
function trkToggleClosed(name) { TRK_SHOW_CLOSED[name] = !TRK_SHOW_CLOSED[name]; renderTracker(name); }
// One click: log every OWLS-flagged group from the tracker that has no open OWLS log entry
function addOwlsFromTracker() {
  if (!ST.tracker) return alert('Upload the Billing Tracker first.');
  const openIds = new Set(TEAM.owlsLog.filter(r => !TRACKERS.owlsLog.closed(r)).map(r => parseGroupInput(r.group)));
  let n = 0;
  for (const g of ST.tracker.values()) {
    if (!g.hasOwls || openIds.has(g.id)) continue;
    trkAdd('owlsLog', { group: `${g.name} (${g.id})`, impact: (g.prov?.notes || g.final?.notes || '').slice(0, 200), manual: g.isManual ? 'Yes' : 'No' });
    n++;
  }
  alert(n ? `${n} OWLS-flagged group(s) added to the log.` : 'All OWLS-flagged groups already have an open log entry.');
}
function trackerReport(name) {
  const cfg = TRACKERS[name];
  const headers = [...cfg.fields.filter(f => f.k !== 'notes').map(f => f.l), ...(name === 'queries' ? ['Days open'] : []), 'Late', 'Notes'];
  const rows = TEAM[name].map(r => { const x = cfg.extra(r);
    return [...cfg.fields.filter(f => f.k !== 'notes').map(f => r[f.k] ?? ''), ...(name === 'queries' ? [x['Days open'] ?? ''] : []), x.late ? 'Yes' : '', r.notes || ''];
  });
  return makeReport(cfg.sheet, cfg.title, headers, rows);
}
function notesReport() {
  return makeReport('Team Notes', 'Team notes per group', ['Group', 'Group ID', 'Owner', 'Follow up', 'Saved', 'Notes'],
    Object.entries(TEAM.notes).map(([id, n]) => [groupName(id), id, n.owner || '', n.follow || '', isoDay(n.updated), n.note]));
}
function teamReports() { return [changesReport(), notesReport(), trackerReport('queries'), trackerReport('recons'), trackerReport('owlsLog')]; }

// ── Backup / restore ────────────────────────────────────────────────
function backupTeam() {
  const blob = new Blob([JSON.stringify(TEAM, null, 1)], { type: 'application/json' });
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = 'BOCC team data ' + TODAY_ISO + '.json';
  document.body.appendChild(a); a.click(); setTimeout(() => { document.body.removeChild(a); URL.revokeObjectURL(a.href); }, 1500);
}
function restoreTeam(file) {
  if (!file) return;
  const r = new FileReader();
  r.onload = e => {
    try {
      const data = JSON.parse(e.target.result);
      if (!data || typeof data !== 'object' || !('notes' in data)) throw new Error('This is not a BOCC backup file.');
      if (!confirm('Replace the notes, trackers and history in this browser with the backup?')) return;
      TEAM = Object.assign({ notes:{}, snapshots:{}, queries:[], recons:[], owlsLog:[] }, data); saveStore(); renderTeam();
    } catch (err) { alert('Restore failed: ' + err.message); }
  };
  r.readAsText(file);
}

// ── Wiring into the existing dashboard ──────────────────────────────
function renderTeam() {
  refreshDatalists(); renderNotesPanel(); renderChanges();
  for (const n of Object.keys(TRACKERS)) renderTracker(n);
  decorateNotes();
}
const _renderAll = renderAll;
renderAll = function () {
  _renderAll();
  if (ST.tracker && ST.owls) {
    // Compare first, then store today's snapshot (one per day; a later load the same day replaces it)
    renderTeam();
    TEAM.snapshots[TODAY_ISO] = takeSnapshot();
    const days = Object.keys(TEAM.snapshots).sort();
    while (days.length > SNAP_KEEP) delete TEAM.snapshots[days.shift()];
    saveStore();
  } else renderTeam();
};
for (const fnName of ['renderGBStable', 'renderGBSLiveTable']) {
  const orig = globalThis[fnName];
  if (typeof orig === 'function') globalThis[fnName] = function (...a) { orig(...a); decorateNotes(); };
}
renderTeam();

// ── 5. Daily summary for email / Teams ────────────────────────────────
const SUMMARY_TOP = 15;   // overdue groups listed by name
function rand(n) { return 'R' + Math.round(n).toLocaleString('en-ZA'); }
function buildSummary() {
  const t = ST.tracker, o = ST.owls, j = ST.joined || [];
  if (!t && !o) return '';
  const tArr = t ? [...t.values()] : [];
  const L = [];
  const p = ST.period;
  const month = p ? MONTHS[p.month].replace(/^./, c => c.toUpperCase()) + ' ' + p.year : '';
  L.push(`BOCC daily summary – ${TODAY.toLocaleDateString('en-ZA', { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' })}`);
  if (month) L.push(`Tracker month: ${month}`);
  L.push('');
  if (t) {
    const cnt = f => tArr.filter(f).length;
    const provT = cnt(g => g.prov), provS = cnt(g => g.provSent), finT = cnt(g => g.final), finS = cnt(g => g.finalSent);
    const pct = (a, b) => b ? ` (${Math.round(100 * a / b)}%)` : '';
    L.push(`Groups on the tracker: ${fmt(tArr.length)}`);
    L.push(`Provisionals released: ${fmt(provS)} of ${fmt(provT)}${pct(provS, provT)} · overdue ${fmt(cnt(g => g.provOverdue))} · critical ${fmt(cnt(g => g.criticalProvisional))}`);
    L.push(`Finals released: ${fmt(finS)} of ${fmt(finT)}${pct(finS, finT)} · overdue ${fmt(cnt(g => g.finalOverdue))}`);
    L.push(`Released manually: ${fmt(cnt(g => g.isManual))} · OWLS issues: ${fmt(cnt(g => g.hasOwls))}`);
  }
  if (o) {
    const hi = j.filter(g => riskScore(g) >= 2).length;
    L.push(`Balances at Medium risk or higher: ${fmt(hi)} · net outstanding ${rand(j.reduce((s, g) => s + g.outstanding, 0))}`);
  }
  const c = ST.exp_changes;
  if (c) {
    L.push('');
    L.push(`Since ${c.prevDay}: ${c.released.length} newly released · ${c.overdue.length} newly overdue · ${c.risk.length} moved to a higher risk band · ${c.balance.length} balance moves`);
  }
  if (t) {
    const od = tArr.filter(g => g.provOverdue || g.finalOverdue)
      .map(g => ({ g, due: Math.min(...[g.provOverdue && g.prov.dueDate, g.finalOverdue && g.final.dueDate].filter(Boolean).map(Number)) }))
      .sort((a, b) => a.due - b.due);
    if (od.length) {
      const bySpec = {};
      for (const { g } of od) { const s = g.specialist || '(unassigned)'; bySpec[s] = (bySpec[s] || 0) + 1; }
      L.push('');
      L.push('Overdue by specialist: ' + Object.entries(bySpec).sort((a, b) => b[1] - a[1]).map(([s, n]) => `${s} ${n}`).join(', '));
      L.push('');
      L.push(`Oldest overdue${od.length > SUMMARY_TOP ? ` (first ${SUMMARY_TOP} of ${od.length})` : ''}:`);
      for (const { g, due } of od.slice(0, SUMMARY_TOP)) {
        const what = [g.provOverdue && 'provisional', g.finalOverdue && 'final'].filter(Boolean).join(' + ');
        const note = teamNote(g.id);
        L.push(`- ${g.name} (${g.specialist || 'unassigned'}): ${what}, due ${isoDay(due)}${note ? ' – ' + note.replace(/\s+/g, ' ').slice(0, 80) : ''}`);
      }
    }
  }
  const follow = Object.entries(TEAM.notes).filter(([, n]) => n.follow && n.follow <= TODAY_ISO).sort((a, b) => a[1].follow.localeCompare(b[1].follow));
  if (follow.length) {
    L.push('');
    L.push('Follow-ups due:');
    for (const [id, n] of follow.slice(0, SUMMARY_TOP)) L.push(`- ${groupName(id)}${n.owner ? ' (' + n.owner + ')' : ''}: ${n.follow}${n.note ? ' – ' + n.note.replace(/\s+/g, ' ').slice(0, 80) : ''}`);
  }
  const openCount = name => (TEAM[name] || []).filter(r => !TRACKERS[name].closed(r)).length;
  const q = openCount('queries'), r = openCount('recons'), w = openCount('owlsLog');
  if (q || r || w) { L.push(''); L.push(`Open items: ${q} queries · ${r} recons · ${w} OWLS issues`); }
  return L.join('\n');
}
function openSummary() {
  document.getElementById('summary-text').value = buildSummary();
  document.getElementById('summary-copied').textContent = '';
  document.getElementById('summary-modal').classList.add('on');
}
function closeSummary() { document.getElementById('summary-modal').classList.remove('on'); }
async function copySummary() {
  const ta = document.getElementById('summary-text'), msg = document.getElementById('summary-copied');
  try { await navigator.clipboard.writeText(ta.value); }
  catch (e) { ta.select(); document.execCommand('copy'); }
  msg.textContent = 'Copied – paste it into Outlook or Teams.';
}
(function addSummaryButton() {
  const exp = document.getElementById('export-all'); if (!exp || !exp.parentNode || document.querySelector('#copy-summary')) return;
  const b = document.createElement('button');
  b.className = 'btn btn-o'; b.id = 'copy-summary'; b.textContent = '📋 Copy summary'; b.disabled = true;
  b.onclick = openSummary; b.title = 'Daily summary text to paste into an email or Teams message';
  exp.parentNode.insertBefore(b, exp); exp.style.marginLeft = '8px'; b.style.marginLeft = 'auto';
})();
const _renderAll2 = renderAll;
renderAll = function () { _renderAll2(); const b = document.getElementById('copy-summary'); if (b) b.disabled = !(ST.tracker || ST.owls); };
