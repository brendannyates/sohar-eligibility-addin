/* dashboard.js — full screen. Runs in an Office dialog that floats over the Excel page (displayInIframe: true).
   Data comes from the pane via messageChild; uploads and Done ticks go back via messageParent. */
(function () {
  'use strict';
  const C = window.SoharCore;
  const $ = (id) => document.getElementById(id);
  let rows = [], tasks = [], irRows = [], exportsData = null, discVerify = [], verFailed = [], scope = 'upcoming', asOf = null, list = [], tab = 'prep';
  let planByMrn = new Map(); // v0.32: MRN -> the pane's priced booked visits (record.visitPlan)
  let inOffice = false, web = false;
  // v0.12: clinic lists, the skipped list and the Payer learning views (from the pane).
  let clinic = null, skipped = [], skipCols = [], learning = null, guarantor = { count: 0, noDob: 0 };
  const R = window.SoharRules;
  // Patient key (core.keyOf): the MRN, else PER-<Per Nbr>. Rows, tasks and the detail card join on it.
  const keyOf = (r) => C.keyOf(r);
  const idText = (r) => C.idLabel(r) || '?';
  // Fee estimates (v0.11, a test): null unless the pane sends them (Config "Fee estimates" On). estOver: the open
  // estimate panel's codes and toggles.
  const F = window.SoharFees;
  let fees = null, estOver = null;
  // v0.20 patient record: Sohar Flow results, Payer Outcomes ledger rows (timeline) and report profiles (Per Nbr ->
  // pronouns, gender, guarantor LASFIR and checks), all from the pane.
  const REC = window.SoharRecord;
  let flow = [], outcomes = [], profiles = {};
  // Per Nbr -> upcoming visits with the report's Pre-Check Complete and the checklist; when each source last came in.
  let visits = {}, lastUpdated = null, admins = []; // admins: Config "Admin names"
  let notes = {}; // patient key (MRN) -> the patient's notes, newest first (record.patientNotes)
  // v0.30: patient key -> {mrn, tickets (record.openTicketsOf), balance (record.balanceOf), notes (record.financialNotesOf)};
  // dataSt: the Power Query refresh ({at, errors, count}), for the "Data" pill.
  let billing = {}, dataSt = null, ticketRows = [];
  let ivn = { visits: [], secondary: [] }; // v0.27 IVN export: [Per Nbr, {clinic: events}] and [Per Nbr, secondary payer] from the pane
  let savedAudits = { summary: [], lines: [] }; // v0.23.1: the last saved account audit per patient (audit.AUDIT_COLS rows)
  const take = C.messageAssembler();
  // v0.33: one record per patient (record.byPatient), worked out once per set of rows instead of on every tile and keystroke.
  let groupCache = { rows: null, groups: [] };
  const patientGroups = () => (groupCache.rows === rows ? groupCache.groups : (groupCache = { rows, groups: REC.byPatient(rows) }).groups);
  // Flag pills come from the pane as a Pills column ("Medi-Cal; Re-verify"). Colors from rules.js.
  const PILL_COLOR = new Map(((window.SoharRules && window.SoharRules.PILLS) || []).map((p) => [p.label, p.color]));
  const pillsOf = (r) => String(r.Pills || '').split(';').map((s) => s.trim()).filter(Boolean);
  // "Kaiser/VA MM" is a filter category; next to "Kaiser/VA MM no auth" it only repeats it, so rows hide it.
  const shownPills = (r) => { const p = pillsOf(r); return p.includes('Kaiser/VA MM no auth') ? p.filter((l) => l !== 'Kaiser/VA MM') : p; };
  const pillsHtml = (r) => shownPills(r).map((l) => `<span class="pill p-${PILL_COLOR.get(l) || 'grey'}">${esc(l)}</span>`).join(' ');

  const BEN = {
    dedMet: (r) => r['Deductible Status'] === 'Met',
    dedAppr: (r) => r['Deductible Status'] === 'Approaching',
    oopMet: (r) => r['OOP Status'] === 'Met',
    oopAppr: (r) => r['OOP Status'] === 'Approaching',
    anyFlag: (r) => /met|approaching/i.test(r['Benefit Flag'] || ''),
    noDed: (r) => r['Deductible Status'] === 'None',
    unknown: (r) => !r['Deductible Status'] && !r['OOP Status'],
  };

  // ---------- messages from the pane ----------
  function onParent(arg) {
    const m = take(arg.message);
    if (!m) return;
    if (window.DevUpdates && DevUpdates.receive(m)) return; // a Dev Update dismissed in the pane
    if (m.type === 'who') { setWhoFrom(m); return; }
    if (m.type === 'theme') { if (window.SoharTheme) SoharTheme.set(m.theme); return; } // switched in the pane
    if (m.type === 'data') {
      $('boot').hidden = true; refreshing(false);
      load(m);
      if (m.notice) notice(m.notice.text, m.notice.ok);
      if (m.focus && m.focus.startsWith('lookup:')) startLookup(m.focus.slice(7), true); // v0.33: "Open in full screen" from the pane's lookup
      else if (m.focus) showTab(m.focus === 'exports' ? 'upload' : m.focus);
    } else if (m.type === 'lookup-result') { gotLookup(m); } else if (m.type === 'notice') { notice(m.text, m.ok); $('upState').textContent = ''; $('impState').textContent = ''; $('cfgState').textContent = ''; refreshing(false); }
    else if (m.type === 'audits') {
      savedAudits = m.audits || { summary: [], lines: [] };
      if (m.notice) notice(m.notice.text, m.notice.ok);
      if (!$('detail').hidden && sec === 'audit') renderDetail('[data-au-save]');
    }
    else if (m.type === 'config') { cfgData = m.config || cfgData; renderConfigFs(); if (m.notice) { notice(m.notice.text, m.notice.ok); SoharConfigUI.say($('cfgFs'), m.notice.text, m.notice.ok); } $('cfgState').textContent = ''; } // v0.31
    else if (m.type === 'fee-update') { fees = m.fees || null; renderFeeBar(); renderBenefits(); if (!$('detail').hidden && detailKey) renderDetail(); }
  }
  function refreshing(on) {
    const b = $('btnDRefresh'); if (!b) return;
    b.disabled = !!on; b.classList.toggle('spin', !!on); b.dataset.tip = on ? 'Getting the pane’s latest…' : 'Show the pane’s latest';
  }
  function toPane(obj) {
    if (!inOffice) { notice('Demo mode: nothing is sent to Excel.', false); return; }
    for (const piece of C.chunkMessage(obj, 12000)) Office.context.ui.messageParent(piece);
  }

  function load(m) {
    ivn = { visits: (m.ivn && m.ivn.visits) || [], secondary: (m.ivn && m.ivn.secondary) || [] }; fillIvnClinicsFs();
    clinic = m.clinic || null; skipped = m.skipped || []; skipCols = m.skipCols || []; learning = m.learning || null; guarantor = m.guarantor || { count: 0, noDob: 0 };
    rows = m.results || []; tasks = m.tasks || []; irRows = m.ir || []; exportsData = m.exports || null; discVerify = m.discoveryVerify || []; verFailed = m.verifyFailed || []; scope = m.scope || 'upcoming'; web = !!m.web;
    fillHtmlClinics(m.htmlClinics); // v0.32
    asOf = m.asOf ? new Date(m.asOf) : null;
    flow = m.flow || []; outcomes = m.outcomes || []; profiles = m.profiles || {};
    visits = m.visits || {}; lastUpdated = m.lastUpdated || null; admins = m.admins || []; notes = m.notes || {};
    billing = m.billing || {}; dataSt = m.data || null; ticketRows = m.ticketRows || []; // v0.30
    // v0.32: every booked visit priced by the pane (record.visitPlan), per MRN, for the Benefits projection.
    planByMrn = new Map();
    for (const x of m.visitPlan || []) { const k = String(x.MRN || '').replace(/^0+/, ''); if (!planByMrn.has(k)) planByMrn.set(k, []); planByMrn.get(k).push(x); }
    savedAudits = m.audits || savedAudits;
    cfgData = m.config || cfgData; daily = m.daily || null; // v0.31 Config and Import tabs
    checks = m.checks || { history: [], patient: [] };
    renderConfigFs(); renderImportFs();
    if (m.who) setWhoFrom(m.who);
    fees = F && m.fees && m.fees.on ? m.fees : null;
    renderFeeBar(); renderUpdated();
    const people = patientGroups().length;
    const gFlags = Object.values(profiles).filter((p) => (p.checks || []).some((c) => /^(high|medium)$/.test(c.severity))).length;
    $('dStatus').textContent = rows.length
      ? `${people} patient${people === 1 ? '' : 's'} (${rows.length} Sohar results), ${tasks.filter(open).length} open NextGen tasks${asOf ? `, appointments from ${C.fmtDate(asOf)}` : ''}${flow.length ? `, ${flow.length} Sohar Flow visit${flow.length === 1 ? '' : 's'}` : ''}${gFlags ? `, ${gFlags} guarantor / subscriber check${gFlags === 1 ? '' : 's'}` : ''}.`
      : 'No Sohar results yet. Upload the verification and discovery outputs on the Upload & save tab.';
    $('dStatus').className = `status ${rows.length ? 'ok' : 'bad'}`;
    // Tiles count patients (v0.20: one record per MRN): a patient counts in each queue any of their results is in.
    const q = (name) => patientGroups().filter((g) => g.queues.includes(name)).length;
    $('tAct').textContent = q('Action needed'); // v0.33: no Unmatched tile (Sohar Results holds list patients only)
    $('tPen').textContent = q('Pending'); $('tClr').textContent = q('Clear');
    const leads = patientGroups().map((g) => g.row); // benefit tiles: each patient's most recent result
    $('tDedMet').textContent = leads.filter(BEN.dedMet).length; $('tDedAppr').textContent = leads.filter(BEN.dedAppr).length;
    $('tOopMet').textContent = leads.filter(BEN.oopMet).length; $('tOopAppr').textContent = leads.filter(BEN.oopAppr).length;
    $('benNote').hidden = !rows.length || rows.some((x) => x['Deductible Status'] || x['OOP Status']);
    const locs = [...new Set([...rows, ...tasks].map((x) => x['Next Location']).filter(Boolean))].sort();
    const keepLoc = $('fLoc').value;
    $('fLoc').innerHTML = '<option value="">All</option>' + locs.map((l) => `<option>${esc(l)}</option>`).join('');
    $('fLoc').value = locs.includes(keepLoc) ? keepLoc : '';
    const pillSet = new Set(rows.flatMap(pillsOf));
    const order = [...PILL_COLOR.keys()];
    const pl = [...pillSet].sort((a, b) => (order.indexOf(a) + 1 || 99) - (order.indexOf(b) + 1 || 99));
    const keepPill = $('fPill').value;
    $('fPill').innerHTML = '<option value="">Any</option>' + pl.map((l) => `<option>${esc(l)}</option>`).join('');
    $('fPill').value = pl.includes(keepPill) ? keepPill : '';
    const types = [...new Set(tasks.map((t) => t.Task))].sort((a, b) => C.TASK_TYPES.indexOf(a) - C.TASK_TYPES.indexOf(b));
    $('fTask').innerHTML = '<option value="">All tasks</option>' + types.map((t) => `<option>${esc(t)}</option>`).join('');
    if (!rows.length && tab === 'prep') showTab('upload');
    render();
  }

  const open = (t) => !String(t.Done || '').trim();

  /** "Last updated" pill: the newest source time, colored by freshness; the title lists each source. */
  function renderUpdated() {
    const el = $('dUpdated');
    const f = REC.freshness(lastUpdated || {}, new Date());
    if (f.level === 'none') { el.hidden = true; return; }
    const when = (t) => new Date(t).toLocaleString('en-US', { month: 'numeric', day: 'numeric', year: 'numeric', hour: 'numeric', minute: '2-digit', hour12: true });
    // Not fresh: name the oldest of the report and the Sohar results, and how old it is.
    const old = f.parts.filter((p) => p.key !== 'flow').sort((a, b) => (a.time ?? -Infinity) - (b.time ?? -Infinity))[0];
    const days = old && old.time != null ? Math.floor((Date.now() - old.time) / 864e5) : null;
    const word = f.level === 'fresh' ? '' : ` · ${old.label} ${days == null ? 'never uploaded' : `${days} day${days === 1 ? '' : 's'} old`}${f.level === 'stale' ? ', upload again' : ''}`;
    el.className = `pill upd ${{ fresh: 'p-blue', aging: 'p-amber', stale: 'p-red' }[f.level]}`;
    el.textContent = `Last updated ${when(f.newest)}${word}`;
    const detail = f.parts.map((p) => `${p.label}: ${p.time == null ? 'never' : when(p.time)}`).join('\n');
    el.title = detail;
    el.setAttribute('aria-label', `Last updated ${when(f.newest)}${word}. ${detail.replace(/\n/g, '. ')}`);
    el.hidden = false;
  }
  /** The next visit's pre-check state for the lists: 'done', 'open' or '' (no report visit). */
  function precheckOf(r) {
    const v = (visits[String(r['Per Nbr'] || '')] || [])[0];
    if (!v) return '';
    const pc = v.items.find((i) => i.id === 'precheck');
    if (pc && pc.done) return 'done';
    // A report without the Pre-Check column says nothing: no pill until someone ticks it.
    return v.hasPrecheck || (pc && pc.source) ? 'open' : '';
  }
  const precheckPill = (r) => ({ done: ' <span class="pill p-blue">Pre-check done</span>', open: ' <span class="pill p-amber">Pre-check open</span>' }[precheckOf(r)] || '');
  /** A red pill when the NextGen guarantor and a Sohar subscriber are different people (record.guarantorCheck, high). */
  // Amber when the patient is the guarantor but Sohar's subscriber is someone else (check the policy's insured).
  const guarFlag = (r) => {
    const cs = (profiles[String(r['Per Nbr'] || '')] || {}).checks || [];
    if (cs.some((c) => c.severity === 'high')) return ' <span class="pill p-red">Guarantor: Different people</span>';
    return cs.some((c) => c.severity === 'medium') ? ' <span class="pill p-amber">Guarantor: Check insured</span>' : '';
  };

  // ---------- filters ----------
  function shared(r) {
    const sv = $('fSent').value, lv = $('fLoc').value, tv = $('fText').value.trim().toLowerCase();
    const from = $('fFrom').value ? C.parseDate($('fFrom').value) : null;
    const to = $('fTo').value ? C.parseDate($('fTo').value) : null;
    if (sv && (r['Sent As'] || r['Result Type']) !== sv) return false;
    if (lv && r['Next Location'] !== lv) return false;
    const pv = $('fPill').value;
    // Results rows carry Pills; tasks and benefits rows borrow them from the patient's results by patient key (MRN).
    if (pv && (r.Pills != null ? !pillsOf(r).includes(pv) : !rows.some((x) => keyOf(x) && keyOf(x) === keyOf(r) && pillsOf(x).includes(pv)))) return false;
    if (from || to) {
      const d = C.parseDate(r['Next Appt']);
      if (!d || (from && d < from) || (to && d > to)) return false;
    }
    if (tv && !['LASFIR', 'MRN', 'Per Nbr', 'NextGen Payer', 'Sohar Payer', 'Plan', 'Choose in NextGen', 'Task', 'Details'].some((k) => String(C.cellOf(r, k) || '').toLowerCase().includes(tv))) return false;
    return true;
  }
  function filteredRows() {
    const qv = $('fQueue').value, bv = $('fBen').value;
    return rows.filter((r) => shared(r) && (!qv || r['Work Queue'] === qv) && (!bv || BEN[bv](r)));
  }
  /** One entry per patient (record.byPatient) when any of the patient's results passes `pass`. */
  const patientsWhere = (pass) => patientGroups().filter((g) => g.rows.some(pass));
  const moreText = (g) => (g.resultCount > 1 ? ` · ${g.resultCount} results` : '');
  function filteredTasks() {
    const dv = $('fDone').value, kv = $('fTask').value;
    return tasks.filter((t) => shared(t) && (!kv || t.Task === kv) && (dv === '' || (dv === 'open' ? open(t) : !open(t))));
  }

  // ---------- render ----------
  function render() {
    $('taskCount').textContent = tasks.filter(open).length || '';
    renderPrep(); renderBenefits(); renderWorklist(); renderTasks(); renderMessage(); renderClinicLists(); renderLearning(); renderGuarantorCall(); renderTickets();
    renderLookupBar();
  }
  /** v0.30 Billing tickets tab: open tickets (Power Query from BillingMaster) by clinic, status and age, and the list. */
  function renderTickets() {
    const box = $('ticketBox');
    if (!box) return;
    const tab = document.querySelector('[data-tab="tickets"]');
    if (!ticketRows.length) {
      box.innerHTML = `<p class="hint">${dataSt && dataSt.count ? 'No open billing tickets.' : 'The open-tickets query is not set up in this workbook yet (docs/powerquery/qOpenTickets.pq).'}</p>`;
      if (tab) tab.querySelector('.badge') && (tab.querySelector('.badge').textContent = '');
      return;
    }
    const n = REC.ticketCounts(ticketRows, new Date());
    if (tab && tab.querySelector('.badge')) tab.querySelector('.badge').textContent = n.total;
    const bars = (title, obj) => {
      const ent = Object.entries(obj).filter(([, v]) => v).sort((a, b) => b[1] - a[1]);
      const max = Math.max(1, ...ent.map(([, v]) => v));
      return `<div class="tk-group"><h4>${esc(title)}</h4><table class="watch"><tbody>${ent.map(([k, v]) => `<tr><td>${esc(k)}</td><td class="tk-bar"><span class="meter" data-pct="${v / max}"><span></span></span></td><td>${v}</td></tr>`).join('')}</tbody></table></div>`;
    };
    const list = REC.ticketList(ticketRows, new Date());
    const byId = new Map(ticketRows.map((r) => [String(r['Ticket Id'] ?? ''), r]));
    box.innerHTML = `<div class="tk-kpis"><span><b>${n.total}</b> open</span><span class="${n.pastDue ? 'bad' : ''}"><b>${n.pastDue}</b> past resolution due</span><span><b>${n.noMrn}</b> with no MRN</span>${dataSt && dataSt.at ? `<span class="hint">Refreshed ${esc(new Date(dataSt.at).toLocaleString('en-US', { month: 'numeric', day: 'numeric', hour: 'numeric', minute: '2-digit' }))}</span>` : ''}</div>
      <div class="tk-groups">${bars('By clinic', n.byClinic)}${bars('By status', n.byStatus)}${bars('Age (business days)', n.byAge)}</div>
      <table class="watch"><thead><tr><th>Ticket</th><th>Clinic</th><th>Patient</th><th>Status</th><th>Age</th><th>Resolution due</th><th>SLA</th></tr></thead><tbody>${list.map((t) => { const r = byId.get(t.id) || {};
        return `<tr><td>${esc(t.id)}</td><td>${esc(t.clinic)}</td><td>${esc([r.LASFIR, r.MRN].filter(Boolean).join(' · '))}</td><td>${esc(t.status)}</td><td>${t.age == null ? '' : t.age}</td><td>${esc(t.resolutionDue)}</td><td>${esc(t.sla)}</td></tr>`; }).join('')}</tbody></table>`;
    box.querySelectorAll('.meter').forEach((m) => { m.firstElementChild.style.width = `${Math.round(Math.min(1, +m.dataset.pct) * 100)}%`; });
  }

  const usd = (v) => { const n = parseFloat(String(v ?? '').replace(/[$,]/g, '')); return isNaN(n) ? '' : `$${n.toLocaleString('en-US', { maximumFractionDigits: 0 })}`; };
  /** "$2,700 of $3,000" with a bar, or "Met" / "None". */
  function progressCell(met, total, pct, status) {
    if (status === 'None') return '<td class="hint">None</td>';
    if (pct === '' || pct == null) return `<td>${esc(status || '')}</td>`;
    const cls = status === 'Met' ? 'met' : status === 'Approaching' ? 'appr' : '';
    return `<td class="${cls}"><span class="meter" data-pct="${pct}"><span></span></span> ${Math.round(pct * 100)}%<br><span class="hint">${esc(usd(met))} of ${esc(usd(total))}</span></td>`;
  }
  function renderBenefits() {
    const all = C.benefitsView(rows).rows;
    const v = $('fBenView').value;
    const bs = all.filter((r) => shared(r)
      && (!v || (v === 'oop' ? /^(Met|Approaching)$/.test(r['OOP Status']) : /^(Met|Approaching)$/.test(r['Deductible Status']))));
    $('benShown').textContent = `Showing ${bs.length} of ${all.length} verified`;
    const tb = $('benTbl').querySelector('tbody');
    tb.innerHTML = bs.map((r) => `<tr data-key="${esc(keyOf(r) + '|' + ((rows.find((x) => keyOf(x) === keyOf(r) && x['Sent As'] === 'Verification') || {})['Sohar Ref'] || ''))}" tabindex="0">
      <td><b>${esc(name(r))}</b></td>${cell(idText(r))}${cell([r['Next Appt'], r['Next Time']].filter(Boolean).join(' '))}${cell(r['Next Location'])}${cell(r.Service)}
      ${cell([r['Sohar Payer'], r.Plan].filter(Boolean).join(' · '), 'mid')}${cell(r.Copay === '' ? '' : usd(r.Copay))}${cell(r.Coinsurance)}
      ${progressCell(r['OOP Met'], r['OOP Max'], r['OOP % Met'], r['OOP Status'])}${cell(r['OOP Remaining'] === '' ? '' : usd(r['OOP Remaining']))}
      ${progressCell(r['Deductible Met'], r.Deductible, r['Deductible % Met'], r['Deductible Status'])}${cell(r['Deductible Remaining'] === '' ? '' : usd(r['Deductible Remaining']))}
      ${r.Flag ? cell(r.Flag, r.Flag === 'OOP max met' ? 'flag met' : r.Flag.startsWith('OOP') ? 'flag' : '') : r['OOP Max'] === '' && r.Deductible === '' ? '<td class="hint">No amounts from Sohar</td>' : cell('')}${fees ? estCells(r['Per Nbr']) : ''}</tr>`).join('') || `<tr><td colspan="${fees ? 15 : 13}" class="hint">${all.length ? 'No one matches these filters.' : 'No verified benefits yet. Benefits come from Sohar\'s verification output; discovery alone has none.'}</td></tr>`;
    tb.querySelectorAll('.meter').forEach((m) => { m.firstElementChild.style.width = `${Math.round(Math.min(1, +m.dataset.pct) * 100)}%`; });
  }

  const cell = (v, cls) => `<td${cls ? ` class="${cls}"` : ''}>${esc(v)}</td>`;
  const left = (rem, total) => (rem === '' || rem == null ? '' : total !== '' && total != null ? `${rem} of ${total}` : String(rem));
  const name = (r) => C.tagOf(r) || '(not matched)'; // LASFIR: names are not shown (v0.19)
  function link(u) { return /^https:\/\//.test(u || '') ? `<a href="${esc(u)}" target="_blank" rel="noopener">Sohar</a>` : ''; }

  function renderPrep() {
    // One row per patient: the most recent result stands for them (v0.20).
    const groups = patientsWhere(shared), gOf = new Map(groups.map((g) => [g.row, g]));
    const rs = groups.map((g) => g.row);
    const byPer = new Map();
    for (const t of tasks) if (open(t)) { const k = keyOf(t) || `ref:${t['Sohar Ref']}`; byPer.set(k, (byPer.get(k) || 0) + 1); }
    // v0.25 (design handoff, screen 1): one row per patient, soonest visit first; the date is on each row.
    const at = (r) => { const d = C.parseDate(r['Next Appt']); return d ? d.getTime() + minsOf(r['Next Time']) * 6e4 : 8.64e15; };
    rs.sort((a, b) => at(a) - at(b) || name(a).localeCompare(name(b)));
    const wd = (d) => d.toLocaleDateString('en-US', { weekday: 'short', timeZone: 'UTC' });
    const guarOf = (r) => guarState((profiles[String(r['Per Nbr'] || '')] || {}).checks || []);
    $('prepList').innerHTML = rs.length ? rs.map((r) => {
      const n = byPer.get(keyOf(r) || `ref:${r['Sohar Ref']}`) || 0;
      const d = C.parseDate(r['Next Appt']);
      const [gt, gl] = guarOf(r);
      const more = moreText(gOf.get(r)) + (r['Searched As'] && r['Searched As'] !== 'Patient' ? ` · searched as ${r['Searched As'].toLowerCase()}` : '');
      return `<button type="button" class="prow q-${queueClass(r['Work Queue'])}" data-key="${esc(keyOf(r) + '|' + r['Sohar Ref'])}">
        <span class="prow-when"><b>${d ? esc(`${wd(d)} ${sd(r['Next Appt'])}`) : 'No visit'}</b><span class="hint">${esc(r['Next Time'] || '')}</span></span>
        <span class="prow-who"><b>${esc(name(r))}</b><span class="hint">${esc(idText(r) + more)}</span></span>
        <span class="prow-plan"><span>${esc(planTitle(r) || 'No plan from Sohar')}</span>${r['Work Queue'] !== 'Clear' && r.Action ? `<span class="act">${esc(r.Action)}</span>` : ''}</span>
        <span class="prow-pills">${gl === 'Not checked' ? '' : `<span class="pill p-${gt}">Guarantor: ${esc(gl)}</span>`}${precheckPill(r)}${pillsHtml(r)}${r['Sent As'] === 'Discovery' ? '<span class="pill d">Discovery</span>' : ''}${n ? `<span class="pill t">${n} NextGen task${n > 1 ? 's' : ''}</span>` : ''}</span>
      </button>`;
    }).join('') : '<p class="hint">No patients match these filters.</p>';
    // The title's line counts what matters: visits in range, guarantors to fix, pre-checks still open.
    const dated = rs.map((r) => C.parseDate(r['Next Appt'])).filter(Boolean);
    const fix = rs.filter((r) => guarOf(r)[0] === 'red').length, pre = rs.filter((r) => precheckOf(r) === 'open').length;
    const span = dated.length ? dayRange(dated[0], dated[dated.length - 1]) : '';
    const bits = [dated.length ? `${dated.length} with visits ${span}` : `${rs.length} patient${rs.length === 1 ? '' : 's'}, no upcoming visits`,
      fix ? `<b class="sev">${fix} guarantor${fix === 1 ? '' : 's'} to fix</b>` : '', pre ? `${pre} pre-check${pre === 1 ? '' : 's'} open` : ''].filter(Boolean);
    $('vSub').innerHTML = rs.length ? bits.join(', ') : '';
  }
  /** "Oct 20–23", or "Oct 30–Nov 2" across months (dates parsed as UTC days). */
  function dayRange(a, b) {
    const m = (d) => d.toLocaleDateString('en-US', { month: 'short', timeZone: 'UTC' });
    if (a.getTime() === b.getTime()) return `${m(a)} ${a.getUTCDate()}`;
    return m(a) === m(b) ? `${m(a)} ${a.getUTCDate()}–${b.getUTCDate()}` : `${m(a)} ${a.getUTCDate()}–${m(b)} ${b.getUTCDate()}`;
  }

  function renderWorklist() {
    const qv = $('fQueue').value, bv = $('fBen').value;
    const groups = patientsWhere((r) => shared(r) && (!qv || r['Work Queue'] === qv) && (!bv || BEN[bv](r))), gOf = new Map(groups.map((g) => [g.row, g]));
    list = groups.map((g) => g.row);
    $('shown').textContent = `Showing ${list.length} of ${patientGroups().length} patients (${rows.length} Sohar results; the most recent result stands for each patient)`;
    const st = (s) => ({ Met: 'met', Approaching: 'appr' }[s] || '');
    $('tbl').querySelector('tbody').innerHTML = list.map((r) => `<tr class="q-${queueClass(r['Work Queue'])}" data-key="${esc(keyOf(r) + '|' + r['Sohar Ref'])}" tabindex="0">
      ${cell([r['Next Appt'], r['Next Time']].filter(Boolean).join(' '))}${cell(r['Next Location'])}${cell(name(r))}${cell(idText(r))}<td class="pillc">${pillsHtml(r)}${guarFlag(r)}${precheckPill(r)}</td>${cell(r['Sent As'] + moreText(gOf.get(r)))}
      ${cell(r['Sohar Status'])}${cell(r['Work Queue'])}${cell(r.Action, 'wide')}${cell(r['Choose in NextGen'], 'mid')}
      ${cell(r['Benefit Flag'])}${cell(r.Copay)}${cell(r.Coinsurance)}
      ${cell(left(r['Deductible Remaining'], r.Deductible), st(r['Deductible Status']))}${cell(left(r['OOP Remaining'], r['OOP Max']), st(r['OOP Status']))}
      ${cell(r.Plan, 'mid')}<td>${link(r['Sohar Link'])}</td></tr>`).join('');
  }

  function renderTasks() {
    const ts = filteredTasks();
    $('taskShown').textContent = `Showing ${ts.length} of ${tasks.length} (${tasks.filter(open).length} open)`;
    $('tasksTbl').querySelector('tbody').innerHTML = ts.map((t) => `<tr class="${open(t) ? '' : 'done'}">
      <td><input type="checkbox" data-task="${esc(t['Task Key'])}" ${open(t) ? '' : 'checked'} aria-label="Done: ${esc(t.Task)} for ${esc(name(t))}"></td>
      ${cell([t['Due By'], t['Next Time']].filter(Boolean).join(' '))}${cell(t['Next Location'])}${cell(name(t))}${cell(idText(t))}${cell(t['Result Type'])}
      ${cell(t.Task, 'mid')}${cell(t.Details, 'wide')}${cell(t['Clinic Note'], 'mid cnote')}${cell(t['Choose in NextGen'], 'mid')}<td>${link(t['Sohar Link'])}</td></tr>`).join('');
  }

  function renderMessage() {
    const mode = $('msgMode').value;
    $('msg').value = mode === 'tasks' ? C.taskMessage(filteredTasks().filter(open), { asOf })
      : mode === 'ir' ? (irRows.length ? C.irMessage(irRows) : 'No IR Portal cross-check yet. Upload the IR Portal file in step 6 of the pane.\n')
      : C.adminMessage(rows.filter(shared), { asOf, mode });
  }

  // ---------- patient view (v0.22: one record per MRN, sidebar + one section at a time) ----------
  // A floating window over the dashboard: the sidebar has identity, freshness, the guarantor check, the sections, the
  // admin's name and previous / next patient; the main area shows one section. The derivations are in record.js
  // (plansOf, milestones, sinceLast, projection, actionItems, leadLine); this lays them out.
  const SECTIONS = [['overview', 'Overview'], ['visits', 'Visits and pre-check'], ['benefits', 'Benefits projection'], ['activity', 'Activity and plans'],
    ['guarantor', 'Guarantor'], ['calc', 'Calculator'], ['audit', 'Account audit'], ['billing', 'Billing and balance'], ['tasks', 'NextGen tasks']];
  let detailKey = '', detailDk = '', sec = 'overview', order = [], animKey = '';
  const ui = {}; // patient key -> {open: visit row open on Visits, sel: timeline row open, todoOpen: all action items shown}
  const uiOf = (k) => (ui[k] = ui[k] || { open: 0, sel: '', todoOpen: false });
  const keyOfDetail = (dk) => { const r = rows.find((x) => `${keyOf(x)}|${x['Sohar Ref']}` === dk); return r ? (keyOf(r) || `ref:${r['Sohar Ref']}`) : ''; };
  const num = (v) => { const n = parseFloat(String(v ?? '').replace(/[$,%\s]/g, '')); return isNaN(n) ? null : n; };
  const money = (n) => `$${(Math.round(n * 100) / 100).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
  const money0 = (n) => `$${Math.round(n).toLocaleString('en-US')}`;
  const sd = (v) => REC.shortDate(v);
  const minsOf = (t) => { const m = String(t || '').match(/(\d+):(\d+)\s*(AM|PM)/i); return m ? ((+m[1] % 12) + (/pm/i.test(m[3]) ? 12 : 0)) * 60 + +m[2] : 0; };
  const tag = (tone, label) => `<span class="tag t-${tone}">${esc(label)}</span>`;
  const mark = (tone, label) => `<span class="tag mark t-${tone}"><i aria-hidden="true"></i>${esc(label)}</span>`;
  /** A tick or note stamp ("11/2/2026 1:30 PM") as "Nov 2, 1:30 PM". */
  const niceStamp = (s) => { const m = String(s || '').match(/^(\d{1,2}\/\d{1,2}\/\d{4})\s+(.+)$/); return m ? `${sd(m[1])}, ${m[2]}` : String(s || ''); };
  /** A time in ms as "Oct 29, 4:40 PM" (the year too when it isn't this year). */
  const whenOf = (t) => {
    if (!isFinite(t)) return '';
    const d = new Date(t);
    return d.toLocaleString('en-US', { month: 'short', day: 'numeric', year: d.getFullYear() === new Date().getFullYear() ? undefined : 'numeric', hour: 'numeric', minute: '2-digit', hour12: true });
  };
  const fmtWhen = (e) => (isFinite(e.time) ? whenOf(e.time) : e.date);
  const planTitle = (r) => [r['Sohar Payer'] || r['NextGen Payer'], r.Plan].filter(Boolean).join(' · ');
  const nameOfDk = (dk) => { const r = rows.find((x) => `${keyOf(x)}|${x['Sohar Ref']}` === dk); return r ? name(r) : ''; };

  /** Everything the patient view shows for one patient key. */
  function patientCtx(k) {
    const rec = k.startsWith('ref:') ? null : REC.patientRecord(rows, k, { outcomes, flow, asOf });
    const r = rec ? rec.lead : rows.find((x) => `ref:${x['Sohar Ref']}` === k);
    if (!r) return null;
    const per = String(r['Per Nbr'] || ''), prof = profiles[per] || null, checks = (prof && prof.checks) || [];
    const its = tasks.filter((t) => (rec ? keyOf(t) === k : t['Sohar Ref'] === r['Sohar Ref']));
    const vs = visits[per] || [], fl = rec ? rec.flow : [];
    const fresh = REC.freshness(lastUpdated || {}, new Date());
    const plans = rec ? REC.plansOf(rec.results, r) : [];
    // The fee context (fees.js prepareEstimates) carries the payer's per-code rules; a visit counts toward the
    // deductible per its codes' rules when staff classified them (v0.23).
    const fx = fees && fees.contexts ? fees.contexts[per] || null : null;
    // v0.32: the pane's priced visits (Sohar's quote, then the PR calculator) when it sent them; the Flow rows otherwise.
    const vp = planByMrn.get(String(r.MRN || '').replace(/^0+/, '')) || [];
    const proj = (vp.length ? REC.projectionFromPlan(rec ? rec.financial : r, vp) : null)
      || REC.projection(rec && rec.financial, fl, { dedApplies: (f) => dedAppliesOf(fx, codesOfVisit({ f, event: f.Event })) });
    const items = visitItems(vs, fl);
    const next = items[0] ? items[0].date : r['Next Appt'];
    return { k, rec, r, per, prof, checks, its, vs, fl, fx, fresh, plans, proj, items, next, marks: REC.milestones(rec ? rec.results : [r], plans),
      todo: REC.actionItems({ lead: r, fresh, checks, visits: vs, flow: fl, tasks: its.filter(open), proj }),
      lead: REC.leadLine({ lead: r, checks, fresh, proj, next }) };
  }
  /** A visit's codes: the Flow estimate's codes, else the Estimate Codes row for its event. [{code, units}] */
  function codesOfVisit(x) {
    const fromFlow = x.f && x.f['Est Codes'] ? F.parseCodeList(x.f['Est Codes']).codes : [];
    if (fromFlow.length) return fromFlow;
    const ce = fees && x.event ? F.codesForEvent(x.event, fees.codeRows || []) : null;
    return ce && !ce.none ? ce.codes : [];
  }
  /**
   * Whether the visit counts toward the deductible by its codes' saved rules: true when any ruled code counts, false
   * when every code is ruled and none counts, null (the projection's copay rule decides) otherwise.
   */
  function dedAppliesOf(fx, codes) {
    const rules = (fx && fx.codeRules) || {};
    const ruled = codes.map((c) => rules[c.code]).filter(Boolean);
    if (ruled.some(F.countsTowardDeductible)) return true;
    return ruled.length && ruled.length === codes.length ? false : null;
  }
  /** Where a code rule is saved: the payer and Sohar's plan name (v0.24, payer + plan). */
  const ruleScope = (fx) => [fx.ruleKey, fx.rulePlan].filter(Boolean).join(' · ');
  /** Report visits (with their ticks) and Flow rows joined on date and time, soonest first. */
  function visitItems(vs, fl) {
    const key = (d, t) => { const x = C.parseDate(d); return `${x ? x.getTime() : d}|${minsOf(t)}`; };
    const out = vs.map((v, i) => ({ v, i, f: null, date: v.date, time: v.time, event: v.event, loc: v.loc, prov: v.provider }));
    for (const f of fl) {
      const m = out.find((x) => x.v && !x.f && key(x.date, x.time) === key(f['Appt Date'], f.Time));
      if (m) m.f = f; else out.push({ v: null, i: -1, f, date: f['Appt Date'], time: f.Time, event: f.Event, loc: f.Location, prov: f.Provider });
    }
    const at = (x) => { const d = C.parseDate(x.date); return (d ? d.getTime() : 8.64e15) + minsOf(x.time) * 6e4; };
    return out.sort((a, b) => at(a) - at(b));
  }
  /** The freshness pill: "Up to date", or the oldest source and its age; the title lists every source. */
  function freshPill(f) {
    if (f.level === 'none') return '';
    const old = f.parts.filter((p) => p.key !== 'flow').sort((a, b) => (a.time ?? -Infinity) - (b.time ?? -Infinity))[0];
    const days = old && old.time != null ? Math.floor((Date.now() - old.time) / 864e5) : null;
    const label = f.level === 'fresh' ? 'Up to date' : `${old.label} ${days == null ? 'never uploaded' : `${days} day${days === 1 ? '' : 's'} old`}`;
    const title = f.parts.map((p) => `${p.label}: ${p.time == null ? 'never' : whenOf(p.time)}`).join(' · ');
    return `<span class="tag lg t-${{ fresh: 'blue', aging: 'amber', stale: 'red' }[f.level]}" title="${esc(title)}" aria-label="${esc(`${label}. ${title}`)}"><i class="dot" aria-hidden="true"></i>${esc(label)}</span>`;
  }
  /** v0.30: "Data" pill for the Power Query refresh (tickets, balances, ledger, NextGen list); nothing when there are no queries. */
  function dataPill() {
    const f = REC.dataFreshness(dataSt, new Date());
    if (f.level === 'none') return '';
    const label = f.level === 'fresh' ? 'Data up to date' : f.level === 'aging' ? 'Data aging' : 'Data stale';
    return `<span class="tag lg t-${{ fresh: 'blue', aging: 'amber', stale: 'red' }[f.level]}" title="${esc(f.text)}" aria-label="${esc(`${label}. ${f.text}`)}"><i class="dot" aria-hidden="true"></i>${esc(label)}</span>`;
  }
  /** [tone, label] for the patient's guarantor check: the worst of the per-result checks. */
  function guarState(cs) {
    if (cs.some((x) => x.severity === 'high')) return ['red', 'Different people'];
    if (cs.some((x) => x.severity === 'medium')) return ['amber', 'Check insured'];
    if (cs.some((x) => x.status === 'Match')) return ['green', 'Match'];
    if (cs.some((x) => x.severity === 'low')) return ['grey', 'Other guarantor'];
    return ['grey', 'Not checked'];
  }
  const checkTone = (x) => (x.severity === 'high' ? 'red' : x.severity === 'medium' ? 'amber' : x.status === 'Match' ? 'green' : 'grey');
  const preDone = (v) => { const pc = v && v.items.find((i) => i.id === 'precheck'); return !!(pc && pc.done); };

  function showDetail(dk, from) {
    const k = keyOfDetail(dk);
    if (!k) return;
    // Previous / next follow the list the patient was opened from (one entry per patient).
    if (from) {
      const panel = from.closest('[data-panel]') || document;
      const seen = new Set();
      order = [...panel.querySelectorAll('[data-key]')].map((tr) => tr.dataset.key).filter((x) => { const pk = keyOfDetail(x); if (!pk || seen.has(pk)) return false; seen.add(pk); return true; });
      sec = 'overview';
    }
    detailKey = k; detailDk = dk;
    renderDetail();
    if (!$('detailBackdrop')) { const bd = document.createElement('div'); bd.className = 'backdrop'; bd.id = 'detailBackdrop'; bd.addEventListener('click', hideDetail); document.body.append(bd); }
    $('btnHide').focus();
  }
  // the patient view floats over the dashboard; everything behind it is blurred
  function hideDetail() { $('detail').hidden = true; estOver = null; detailKey = ''; detailDk = ''; const bd = $('detailBackdrop'); if (bd) bd.remove(); }

  /** Draw the open patient's view. focus: a selector to focus afterwards (a tick that was just changed). */
  function renderDetail(focus) {
    const c = detailKey ? patientCtx(detailKey) : null;
    const box = $('detail');
    if (!c) { hideDetail(); return; }
    const r = c.r, p = c.prof || {};
    const ids = [p.pronouns, p.currentGender, p.genderIdentity ? `Identity: ${p.genderIdentity}` : ''].filter(Boolean);
    const [gt, gl] = guarState(c.checks);
    const openPre = c.vs.filter((v) => !preDone(v)).length, openTasks = c.its.filter(open).length;
    const bt = (billing[c.k] && billing[c.k].tickets) || [];
    const badge = { visits: openPre ? tag('amber', String(openPre)) : '', guarantor: gt === 'red' ? tag('red', 'Fix') : gt === 'amber' ? tag('amber', 'Check') : '', tasks: openTasks ? tag('grey', String(openTasks)) : '',
      billing: bt.length ? tag(bt.some((t) => t.sla === 'Past due') ? 'red' : 'amber', String(bt.length)) : '' };
    const at = order.indexOf(detailDk);
    const step = (d) => {
      if (order.length < 2 || at < 0) return '';
      const nm = nameOfDk(order[(at + d + order.length) % order.length]);
      return `<button type="button" class="pv-btn" data-step="${d}" aria-label="${d < 0 ? 'Previous' : 'Next'} patient, ${esc(nm)}">${d < 0 ? '↑' : '↓'} ${esc(nm)}</button>`;
    };
    const anim = sec === 'overview' && animKey !== c.k;
    if (anim) animKey = c.k;
    box.innerHTML = `<div class="pv">
      <aside class="pv-side" aria-label="Patient">
        <button type="button" class="pv-back" id="btnHide">← All patients</button>
        <div class="pv-who">
          <div class="pv-name"><h2 id="pvTitle">${esc(name(r))}</h2><span class="pv-mrn">${esc(idText(r))}</span></div>
          ${ids.length ? `<div class="pv-ids">${ids.map((x) => `<span>${esc(x)}</span>`).join('')}</div>` : ''}
          ${planTitle(r) ? `<div class="pv-plan">${esc(planTitle(r))}</div>` : ''}
          <div class="pv-pills">${freshPill(c.fresh)}${dataPill()}${tag(gt, `Guarantor: ${gl}`)}</div>
        </div>
        <nav class="pv-nav" aria-label="Record sections">${SECTIONS.map(([k, l]) => `<button type="button" data-sec="${k}"${sec === k ? ' aria-current="page"' : ''}><span>${esc(l)}</span>${badge[k] || ''}</button>`).join('')}</nav>
        <div class="pv-foot">${whoHtml()}<div class="pv-steps">${step(-1)}${step(1)}</div></div>
      </aside>
      <div class="pv-main" id="pvMain" role="region" aria-label="${esc(SECTIONS.find(([k]) => k === sec)[1])}">${sectionHtml(c, anim)}</div></div>`;
    box.setAttribute('role', 'dialog'); box.setAttribute('aria-modal', 'true'); box.setAttribute('aria-labelledby', 'pvTitle');
    box.hidden = false;
    if (sec === 'calc' && fees) renderEstimatePanel(r['Per Nbr'], r);
    fitDetail();
    if (focus) { const el = box.querySelector(focus); if (el) el.focus(); }
  }
  // Narrow (under 760px, e.g. the 350px pane): the sidebar stacks on top and the sections become a scrolling row.
  // A ResizeObserver, not a media query, because the window width varies with the pane.
  function fitDetail() { const box = $('detail'); box.classList.toggle('narrow', box.getBoundingClientRect().width < 760); }
  if (window.ResizeObserver) new ResizeObserver(() => { if (!$('detail').hidden) fitDetail(); }).observe($('detail'));

  function sectionHtml(c, anim) {
    switch (sec) {
      case 'visits': return visitsSection(c);
      case 'benefits': return benefitsSection(c);
      case 'activity': return activitySection(c);
      case 'guarantor': return guarantorSection(c);
      case 'calc': return calcSection(c);
      case 'tasks': return tasksSection(c);
      case 'audit': return auditSection(c);
      case 'billing': return billingSection(c);
      default: return overviewSection(c, anim);
    }
  }

  // ----- Overview: one line, four numbers, action items, the next visit's pre-check and the patient's notes -----
  function overviewSection(c, anim) {
    const r = c.r, u = uiOf(c.k);
    const tile = (t, i) => `<div class="pv-tile">
        <div class="pv-tile-top"><span>${esc(t.label)}</span>${tag(t.tag[0], t.tag[1])}</div>
        <div class="pv-num"><span class="${anim ? 'rise' : ''}" style="animation-delay:${i * 90}ms">${esc(t.num)}</span></div>
        <div class="pv-sub">${esc(t.sub)}</div>
        ${t.bar != null ? `<div class="pv-bar" role="img" aria-label="${esc(t.barAria)}"><span class="f-${t.tone}" style="width:${Math.round(Math.min(1, t.bar) * 100)}%"></span></div>` : ''}
        ${(t.lines || []).filter(Boolean).map((l) => `<div class="pv-line">${esc(l)}</div>`).join('')}</div>`;
    const todo = c.todo, more = todo.length > 4;
    const v0 = c.items[0];
    return `<p class="pv-lead tone-${c.lead.tone}">${esc(c.lead.text)}</p>
      <div class="pv-tiles">${[coverageTile(c), nextTile(c), benTile(c, 'ded'), benTile(c, 'oop')].map(tile).join('')}</div>
      <div class="pv-row">
        <section class="pv-card pv-todo" aria-labelledby="todoH">
          <div class="pv-card-h"><h3 id="todoH">Action items · ${todo.length}</h3>${more ? `<button type="button" class="pv-link" data-todo="1" aria-expanded="${u.todoOpen}">${u.todoOpen ? 'Show fewer' : `Show all ${todo.length}`}</button>` : ''}</div>
          ${todo.length ? `<div class="pv-scroll${u.todoOpen ? ' open' : ''}${more && !u.todoOpen ? ' fade' : ''}"><ul tabindex="0" aria-label="Action items, scrollable">${todo.map((t) => `<li>${tag(t.tone, t.tag)}<span class="pv-todo-t">${esc(t.text)}</span><span class="pv-due">${esc(t.due)}</span></li>`).join('')}</ul></div>`
            : '<p class="hint">Nothing to do for this patient.</p>'}
        </section>
        <section class="pv-card pv-next" aria-labelledby="nextH">
          <div class="pv-card-h"><h3 id="nextH">Next visit · pre-check</h3>${c.items.length ? `<button type="button" class="pv-link" data-sec="visits">All ${c.items.length} visit${c.items.length === 1 ? '' : 's'}</button>` : ''}</div>
          ${v0 ? `${visitHead(v0)}${v0.v ? ticksHtml(v0) : '<p class="hint">This visit is not on the NextGen report, so there is no pre-check to tick.</p>'}`
            : `<p class="hint">${esc(r['Next Appt'] ? `${[r['Next Appt'], r['Next Time'], r['Next Event']].filter(Boolean).join(' · ')}. Not on the NextGen report, so there is no pre-check to tick.` : 'No upcoming visit.')}</p>`}
          ${c.rec ? notesHtml(c.k) : ''}
        </section>
      </div>`;
  }
  function coverageTile(c) {
    const r = c.r, st = String(r['Sohar Status'] || '');
    const ver = r['Sent As'] === 'Verification';
    const lastVer = c.rec ? c.rec.results.find((x) => x['Sent As'] === 'Verification') : ver ? r : null;
    const lines = [lastVer ? `Last verification: ${whenOf(C.soharTime(lastVer['Sohar Date'])) || lastVer['Sohar Date'] || 'date unknown'}` : 'No verification yet'];
    const sub = [r['Sohar Payer'] || r['NextGen Payer'], r.Plan, r.Network].filter(Boolean).join(' · ');
    if (ver && /^complete\.eligible/.test(st)) return { label: 'Coverage', tag: ['green', 'Eligible'], num: 'Active', sub, lines };
    if (r['Sent As'] === 'Discovery') return { label: 'Coverage', tag: ['amber', 'Discovery only'], num: /found/i.test(st) ? 'Not verified' : 'Not found', sub: sub || st, lines };
    if (r['Work Queue'] === 'Pending') return { label: 'Coverage', tag: ['grey', 'Pending'], num: 'Waiting', sub: st, lines };
    return { label: 'Coverage', tag: ['red', /ineligible|inactive/.test(st) ? 'Not eligible' : 'Check'], num: /ineligible|inactive/.test(st) ? 'Inactive' : 'Check', sub: st, lines: [r.Action, ...lines] };
  }
  function nextTile(c) {
    const v = c.items[0], f = v && v.f;
    const sub = v ? [sd(v.date), v.time].filter(Boolean).join(', ') : 'No upcoming visit';
    if (!f) return { label: 'Next visit owes', tag: ['grey', 'No estimate'], num: '—', sub, lines: [v ? v.event : '', v ? 'No Sohar Flow run for this visit yet' : ''] };
    const amt = num(f['Sohar Est Patient']);
    if (amt == null) return { label: 'Next visit owes', tag: ['grey', 'No estimate'], num: '—', sub, lines: [v.event, f['Estimate Note'] || 'Verify deductible, OOP max and insurance status'] };
    return { label: 'Next visit owes', tag: REC.isSandbox(f) ? ['purple', 'Sandbox'] : ['grey', 'Estimate'], num: money(amt), sub, lines: [v.event, REC.isSandbox(f) ? 'Sandbox: don\'t quote or collect this' : ''] };
  }
  function benTile(c, key) {
    const label = key === 'ded' ? 'Deductible left' : 'Out-of-pocket max left';
    const fin = c.rec && c.rec.financial;
    const cols = key === 'ded' ? ['Deductible', 'Deductible Remaining', 'Deductible Status'] : ['OOP Max', 'OOP Remaining', 'OOP Status'];
    if (!fin) return { label, tag: ['grey', 'Unknown'], num: '—', sub: 'Not known yet', lines: [c.r['Sent As'] === 'Discovery' ? 'Run verification to get it' : 'Sohar returned no amounts'] };
    const T = num(fin[cols[0]]), R = num(fin[cols[1]]), status = fin[cols[2]];
    if (status === 'None') return { label, tag: ['grey', 'None'], num: '—', sub: key === 'ded' ? 'No deductible on this plan' : 'No OOP max on this plan', lines: [] };
    if (T == null || R == null) return { label, tag: ['grey', 'Unknown'], num: '—', sub: 'Not returned by Sohar', lines: [] };
    const left = Math.max(0, R), met = T - R;
    const st = left <= 0 ? 'Met' : status === 'Approaching' || left <= T * 0.2 ? 'Approaching' : 'Not met';
    const tone = { Met: 'green', Approaching: 'amber', 'Not met': 'grey' }[st];
    const atV = c.proj && c.proj[key] && c.proj[key].at;
    const first = [...c.marks.entries()].find(([, ls]) => ls.includes(key === 'ded' ? 'Deductible met, first seen' : 'OOP max met, first seen'));
    const sub = left <= 0 ? `Met${first ? ` ${sd(first[0]['Sohar Date'])}` : ''} · of ${money0(T)}` : atV ? `of ${money0(T)} · met ${sd(atV['Appt Date'])} as booked` : `of ${money0(T)} · not met by booked visits`;
    return { label, tag: [tone, st], num: money(left), sub, tone, bar: T > 0 ? met / T : 0, barAria: `${label.replace(' left', '')}: ${money(met)} of ${money(T)} met`, lines: [`${money(met)} met so far`] };
  }
  const visitHead = (x) => `<div class="pv-visit"><b>${esc([sd(x.date), x.time].filter(Boolean).join(', '))}${x.event ? ` · ${esc(x.event)}` : ''}</b>
    ${[x.loc, x.prov].some(Boolean) ? `<span class="hint">${esc([x.loc, x.prov].filter(Boolean).join(' · '))}</span>` : ''}</div>`;
  /** The visit's two ticks, each with who and when; data-pc is the visit's index in the report visits. */
  function ticksHtml(x) {
    const v = x.v;
    return `<p class="hint">NextGen "Pre-Check Complete": ${esc(v.precheck || 'blank')}. A tick here wins over the report.</p>
      ${v.items.map((it) => `<label class="pv-tick"><input type="checkbox" data-pc="${x.i}" data-pc-item="${esc(it.id)}"${it.done ? ' checked' : ''}>
        <span><b>${esc(it.label)}</b><span class="hint" data-pc-note="${x.i}|${esc(it.id)}">${esc(pcNote(it, v))}</span></span></label>`).join('')}
      <p class="hint">The add-in doesn't change NextGen. Tick "Updated in NextGen" after you make the change there.</p>`;
  }
  const pcNote = (it, v) => (it.source === 'Marked here' ? `Marked here · ${[it.by, niceStamp(it.when)].filter(Boolean).join(' · ')}` : it.source === 'NextGen report' ? `From NextGen report: ${(v && v.precheck) || (it.done ? 'Yes' : 'No')}` : 'Not ticked yet');
  /** The patient's notes, newest first, with an add box. A note written against a visit before v0.21.1 says which. */
  const noteLine = (n) => `<div class="pv-note"><div class="hint">${esc([n.by, niceStamp(n.when), n.visit ? `visit ${n.visit}` : ''].filter(Boolean).join(' · '))}</div><div>${esc(n.note)}</div></div>`;
  function notesHtml(k) {
    return `<div class="pv-notes"><h4>Patient notes</h4>
      <div class="pv-note-add"><textarea id="pnText" rows="2" maxlength="${REC.NOTE_MAX}" placeholder="Add a note for this patient" aria-label="Note for this patient"></textarea><button type="button" class="pv-btn" id="pnAdd">Add note</button></div>
      <div id="pnList">${(notes[k] || []).map(noteLine).join('') || '<p class="hint" id="pnNone">No notes yet.</p>'}</div></div>`;
  }

  // ----- Visits and pre-check: one row per booked visit, the Flow estimate and the ticks inside -----
  function visitsSection(c) {
    const u = uiOf(c.k);
    if (!c.items.length) return `<h3 class="pv-h">Visits and pre-check</h3><p class="hint">${esc(c.rec && c.rec.upcoming.length ? c.rec.upcoming.join('; ') : 'No upcoming visits.')}</p>`;
    return `<h3 class="pv-h">Visits and pre-check</h3>
      <section class="pv-card pv-list">${c.items.map((x, j) => {
        const f = x.f, amt = f ? num(f['Sohar Est Patient']) : null, opened = u.open === j;
        const owes = amt == null ? 'No estimate' : `${money(amt)}${REC.isSandbox(f) ? ' sandbox' : ''}`;
        const pre = !x.v ? tag('grey', 'Not on report') : preDone(x.v) ? tag('green', 'Pre-check done') : tag('amber', 'Pre-check open');
        const da = dedAppliesOf(c.fx, codesOfVisit(x));
        const dedTag = da === true ? tag('grey', 'Counts toward deductible') : da === false ? tag('grey', 'Deductible waived') : '';
        return `<div class="pv-vrow"><button type="button" class="pv-vhead" data-vopen="${j}" aria-expanded="${opened}">
            <span class="pv-when"><b>${esc(sd(x.date))}</b><span class="hint">${esc(x.time || '')}</span></span>
            <span class="pv-what"><span>${esc(x.event || '')}</span><span class="hint">${esc([x.loc, x.prov].filter(Boolean).join(' · '))}</span></span>
            <span class="pv-owes">${esc(owes)}</span>${dedTag}${pre}</button>
          ${opened ? `<div class="pv-vbody"><div class="pv-est">${estimateHtml(x)}${codeRulesHtml(c, x)}</div><div class="pv-pre">${x.v ? ticksHtml(x) : '<p class="hint">Not on the NextGen report, so there is no pre-check to tick.</p>'}</div></div>` : ''}</div>`;
      }).join('')}</section>`;
  }
  /**
   * How each of the visit's codes counts for the payer (v0.23): the plan's charge mode, or a class staff pick here.
   * A pick is saved for the payer on Estimate Defaults with the admin's name; estimates and the projection follow it.
   */
  function codeRulesHtml(c, x) {
    const codes = codesOfVisit(x);
    if (!codes.length) return '';
    const head = '<div class="pv-est-h pv-codes-h">How the codes count</div>';
    const fx = c.fx;
    if (!fx) return `${head}<p class="hint">${fees ? 'Needs a verification with benefits for this patient.' : 'Turn on fee estimates (Config "Fee estimates") to classify codes.'}</p>`;
    if (!fx.ruleKey) return `${head}<p class="hint">No payer for this patient, so the codes can't be classified.</p>`;
    const mode = (F.CALC_MODES.find(([k]) => k === F.calcModeOf(fx.defaults)) || ['', 'the plan default'])[1];
    return `${head}${codes.map((cd) => {
      const t = (fx.codeRules || {})[cd.code], id = t ? F.codeClassOf(t) : '';
      return `<label class="pv-crule"><b>${esc(cd.code)}</b><select data-crule="${esc(cd.code)}" aria-label="How ${esc(cd.code)} counts for ${esc(ruleScope(fx))}">
        <option value=""${id ? '' : ' selected'}>Plan charge mode: ${esc(mode)}</option>
        ${F.CODE_CLASSES.map((k) => `<option value="${k.id}"${k.id === id ? ' selected' : ''}>${esc(k.label)}</option>`).join('')}
        ${id === 'custom' ? `<option value="custom" selected disabled>As typed on Estimate Defaults: ${esc(F.ruleLabel(t))}</option>` : ''}</select></label>`;
    }).join('')}<p class="hint">Saved for ${esc(ruleScope(fx))} with your name${fx.rulePlan ? '' : ' (every plan of the payer: Sohar returned no plan name)'}. Estimates and the projection follow it.</p>`;
  }
  function estimateHtml(x) {
    const f = x.f;
    if (!f) return '<div class="pv-est-h">Sohar Flow estimate</div><p class="hint">No Sohar Flow run for this visit yet.</p>';
    const amt = num(f['Sohar Est Patient']), plan = num(f['Sohar Est Plan Pays']);
    const done = /^complete/i.test(f['Run Status']);
    return `<div class="pv-est-h">Sohar Flow estimate</div>
      ${REC.isSandbox(f) ? '<div class="pv-sandbox">Sandbox estimate. Don\'t quote or collect this amount.</div>' : ''}
      ${amt != null ? `<div class="pv-est-amt"><span class="pv-big">${esc(money(amt))}</span><span class="hint">patient owes${plan != null ? ` · plan pays ${esc(money(plan))}` : ''}</span></div>
        <div class="hint">${esc([f['Est Codes'], f['Rate Level'] ? `${f['Rate Level']} rate` : '', f['Fee Tab'], f['Estimate Policy'] ? `${f['Estimate Policy']} policy` : ''].filter(Boolean).join(' · '))}</div>
        ${f['Estimate Note'] ? `<div class="hint">${esc(f['Estimate Note'])}</div>` : ''}`
        : `<div><b>No estimate</b></div><div class="hint">${esc(done ? f['Estimate Note'] || 'Verify deductible, OOP max and insurance status.' : `Flow ${String(f['Run Status'] || 'not started').toLowerCase().replace(/_/g, ' ')}.`)}</div>`}
      ${f['Policy vs NextGen'] ? `<div>Policy vs NextGen: ${esc(f['Policy vs NextGen'])}</div>` : ''}
      ${f['Run Error'] ? `<div class="warn-text">${esc(f['Run Error'])}</div>` : ''}`;
  }

  // ----- Benefits projection: the booked visits' estimates applied to the deductible and the OOP max -----
  function benefitsSection(c) {
    const p = c.proj;
    const head = `<div class="pv-hrow"><h3 class="pv-h">Benefits projection</h3><span class="hint">${p && p.plan
      ? 'Every booked visit: Sohar\'s quote on the first visit with a code, then the PR calculator as the deductible is used. A projection, not a quote.'
      : 'From booked visits and their Flow estimates. A projection, not a quote.'}</span></div>`;
    if (!p) return `${head}<p class="hint">No projection yet. It needs the deductible and OOP max from a verification.</p>`;
    const meter = (label, m) => {
      if (!m) return '';
      const already = m.met >= m.total || m.left <= 0, appr = !already && m.left <= m.total * 0.2;
      const tone = already || m.at ? 'green' : appr ? 'amber' : 'grey';
      const metPct = m.total > 0 ? Math.min(100, (m.met / m.total) * 100) : 100, projPct = m.total > 0 ? Math.min(100 - metPct, (m.applied / m.total) * 100) : 0;
      const right = already ? 'Met' : m.at ? `${money(m.left)} left · met ${sd(m.at['Appt Date'])} as booked` : appr ? `${money(m.left)} left · approaching` : `${money(m.left)} left`;
      return `<div class="pv-meter"><div class="pv-meter-h"><b>${esc(label)} ${esc(money0(m.total))}</b><b class="tone-${tone}">${esc(right)}</b></div>
        <div class="pv-mbar" role="img" aria-label="${esc(`${label}: ${money(m.met)} of ${money(m.total)} met; the striped part is projected from booked visits`)}"><span class="met f-${tone}" style="width:${metPct}%"></span><span class="proj f-${tone}" style="left:${metPct}%;width:${projPct}%"></span></div>
        <div class="hint">${esc(`${money(m.met)} met · ${money(m.left)} left`)}</div></div>`;
    };
    // v0.32: with priced visits, only a visit that has a code but no estimate is missing (ESK, TMS sessions are never estimated).
    const missing = p.plan ? p.missing.filter((x) => x['Est Code']) : c.items.filter((x) => !x.f || num(x.f['Sohar Est Patient']) == null || REC.isSandbox(x.f));
    const missText = (x) => (p.plan ? `${sd(x['Appt Date'])} ${x.Event || ''}`.trim() : `${sd(x.date)} ${x.event || ''}${x.f && REC.isSandbox(x.f) && num(x.f['Sohar Est Patient']) != null ? ' (sandbox)' : ''}`.trim());
    const line = (m, what) => (!m ? '' : m.left <= 0 ? `${what} already met.` : m.at ? `${what} projected to be met at the ${sd(m.at['Appt Date'])} visit.` : `${what} not met by booked visits. ${money(Math.max(0, m.left - m.applied))} left after the last estimate.`);
    return `${head}<section class="pv-card pv-proj">
        ${meter('Deductible', p.ded)}${meter('Out-of-pocket max', p.oop)}
        ${p.rows.length ? `<div class="pv-prows">${p.rows.map((x) => `<div class="pv-prow"><b class="pv-pdate">${esc(sd(x.flow['Appt Date']))}</b><span class="pv-pev">${esc(x.flow.Event || '')}</span>
          <b class="pv-pamt">${esc(x.applied == null ? (REC.isSandbox(x.flow) && x.est != null ? 'Sandbox' : 'No estimate') : x.est != null && x.applied < x.est ? `${money(x.applied)} (est. ${money(x.est)})` : money(x.applied))}</b>
          <span class="hint pv-pleft">${x.oopLeft == null ? '' : `OOP left ${x.applied == null ? '—' : x.oopLeft === 0 ? 'Met' : money(x.oopLeft)}`}</span>
          ${x.ruled && x.applied != null ? `<span class="hint">${x.toward ? 'Counts toward deductible' : 'Deductible waived'}</span>` : ''}
          ${x.source ? `<span class="hint">${esc(x.source)}${x.nextYear ? ' · next plan year' : ''}</span>` : ''}${p.plan && x.applied == null && x.note ? `<span class="hint">${esc(x.note)}</span>` : ''}
          ${x.marks.map((l) => mark(/approaching/i.test(l) ? 'amber' : 'green', l)).join('')}</div>`).join('')}</div>` : '<p class="hint">No Sohar Flow estimates for the booked visits yet.</p>'}
        <div class="pv-psum">${[line(p.ded, 'Deductible'), line(p.oop, 'OOP max')].filter(Boolean).map((t) => `<div>${esc(t)}</div>`).join('')}
          ${missing.length ? `<div class="tone-amber"><b>Incomplete: ${esc(missing.map(missText).join(', '))} ${missing.length > 1 ? 'have' : 'has'} no estimate and ${missing.length > 1 ? 'are' : 'is'} left out.</b></div>` : (p.plan ? p.rows.length : c.items.length) ? '<div class="hint">Every booked visit that can be priced has an estimate.</div>' : ''}</div>
      </section>`;
  }

  // ----- Activity and plans: what changed, the current plan's timeline, then earlier plans -----
  function activitySection(c) {
    const u = uiOf(c.k);
    const since = REC.sinceLast(c.plans);
    const cur = c.plans.find((g) => g.current), prev = c.plans.filter((g) => !g.current);
    const ledger = c.rec ? c.rec.timeline.filter((e) => e.source === 'ledger') : [];
    // Ledger rows keep only the payer: one for a payer with no saved result is an earlier plan of its own.
    const same = (a, b) => !!a && !!b && a.toLowerCase() === b.toLowerCase();
    for (const e of ledger) {
      if (!e.payer || same(e.payer, cur && cur.payer) || prev.some((g) => same(g.payer, e.payer))) continue;
      prev.push({ payer: e.payer, memberId: '', results: [], current: false, superseded: false });
    }
    const planOfLedger = (e) => prev.find((g) => same(g.payer, e.payer)) || cur;
    const evs = [...(cur ? cur.results : [c.r]).map((r) => resultEvent(r, c.marks)), ...ledger.filter((e) => planOfLedger(e) === cur).map(ledgerEvent), ...c.fl.map(flowEvent)]
      .sort((a, b) => (isFinite(b.time) ? b.time : -Infinity) - (isFinite(a.time) ? a.time : -Infinity));
    const evHtml = (e) => {
      const opened = u.sel === e.id;
      return `<li><button type="button" class="pv-ev${opened ? ' sel' : ''}" data-tl="${esc(e.id)}" aria-expanded="${opened}" title="${esc(`${e.kind} · ${e.when} · ${e.hover || e.title}`)}">
          <i class="pv-dot${e.solid ? ' solid' : ''}" aria-hidden="true"></i>
          <span class="pv-ev-b"><span class="pv-ev-top"><b>${esc(e.kind)}</b><span class="hint">${esc(e.when)}</span><span class="pv-ev-st tone-${e.tone}">${esc(e.status)}</span></span>
            <span>${esc(e.title)}</span>${e.chips.map((l) => mark(/met/i.test(l) && !/approaching/i.test(l) ? 'green' : /approaching/i.test(l) ? 'amber' : 'grey', l)).join('')}</span></button>
        ${opened ? `<div class="pv-ev-d">${e.rows.filter(([, v]) => v).map(([k, v]) => `<div><span class="hint">${esc(k)}</span><span>${esc(v)}</span></div>`).join('')}
          ${e.ledger ? '<p class="hint">History ledger entry. Only date, kind, status and payer were kept.</p>' : ''}${/^https:\/\//.test(e.link || '') ? `<a href="${esc(e.link)}" target="_blank" rel="noopener">Open in Sohar</a>` : ''}</div>` : ''}</li>`;
    };
    const prevHtml = (g) => {
      const top = g.results[0] || {};
      const amt = (a, b) => (num(top[a]) == null ? '' : `${money0(num(top[a]))}${num(top[b]) == null ? '' : ` · ${money(num(top[a]) - num(top[b]))} met at the last check`}`);
      const facts = [['Deductible', amt('Deductible', 'Deductible Remaining')], ['Out-of-pocket max', amt('OOP Max', 'OOP Remaining')], ['Superseded', g.superseded ? 'A later result replaced this plan' : '']];
      const led = ledger.filter((e) => planOfLedger(e) === g);
      const last = top['Sohar Date'] ? sd(top['Sohar Date']) : led[0] ? sd(led[0].date) : '';
      return `<details open><summary><b>${esc(g.payer || 'Unknown payer')}</b> <span class="hint">${esc([g.memberId, `${g.results.length + led.length} result${g.results.length + led.length === 1 ? '' : 's'}`, last ? `last ${last}` : ''].filter(Boolean).join(' · '))}</span></summary>
        ${facts.filter(([, v]) => v).map(([k, v]) => `<div class="pv-fact"><span class="hint">${esc(k)}</span><span>${esc(v)}</span></div>`).join('')}
        ${[...g.results.map((r) => resultEvent(r, c.marks)), ...led.map(ledgerEvent)].map((e) => `<div class="pv-pitem"><b>${esc(e.kind)}</b> · ${esc(e.when)} · ${esc(e.status)}<div class="hint">${esc(e.title)}</div></div>`).join('')}</details>`;
    };
    return `<h3 class="pv-h">Activity and previous plans</h3>
      <div class="pv-card pv-since"><div class="hint">Since last check</div><b>${esc(since.a)}</b><div class="hint">${esc(since.sub)}</div></div>
      <section class="pv-card pv-tl"><div class="hint pv-tl-h">${esc(cur ? [cur.payer, cur.memberId].filter(Boolean).join(' · ') : planTitle(c.r))} · current · newest first</div>
        <ol>${evs.map(evHtml).join('')}</ol></section>
      <section class="pv-card pv-prev"><h4>Previous plans</h4>${prev.length ? prev.map(prevHtml).join('') : '<p class="hint">No earlier plans for this MRN.</p>'}</section>${checksByPolicyHtml(c.k)}`;
  }
  const statusTone = (s) => (/eligible$|found|active/i.test(s) && !/ineligible|not found/i.test(s) ? 'green' : /error|ineligible|inactive|not found/i.test(s) ? 'red' : 'grey');
  function resultEvent(r, marks) {
    const t = C.soharTime(r['Sohar Date']);
    const ben = [num(r['Deductible Remaining']) != null ? `deductible ${money(num(r['Deductible Remaining']))} left` : '', num(r['OOP Remaining']) != null ? `OOP max ${money(num(r['OOP Remaining']))} left` : ''].filter(Boolean).join(' · ');
    return { id: `r:${r['Sohar Ref']}`, kind: r['Sent As'] || 'Verification', time: t, when: whenOf(t) || r['Sohar Date'] || 'Date unknown', status: r['Sohar Status'] || '—', tone: statusTone(r['Sohar Status'] || ''), solid: true,
      title: [r['Sohar Payer'] || r['NextGen Payer'], r.Plan, ben].filter(Boolean).join(' · ') || r.Action || '', hover: r.Action, chips: marks.get(r) || [], link: r['Sohar Link'], ledger: false,
      rows: [['Status', [r['Sohar Status'], r['Sohar Ref'] ? `ref …${String(r['Sohar Ref']).slice(-4)}` : ''].filter(Boolean).join(' · ')], ['Network', r.Network],
        ['Coverage', [r['Coverage Start'], r['Coverage End']].some(Boolean) ? `${r['Coverage Start'] || '?'} to ${r['Coverage End'] || 'open'}` : ''], ['Member ID', r['Sohar Member ID'] || r['NextGen Member ID']],
        ['Action', r.Action], ['Flags', pillsOf(r).join(', ')], ['Copay', r.Copay !== '' && r.Copay != null ? usd(r.Copay) : ''], ['Coinsurance', r.Coinsurance], ['Searched as', r['Searched As'] && r['Searched As'] !== 'Patient' ? r['Searched As'] : '']] };
  }
  const ledgerEvent = (e) => ({ id: `l:${e.kind}|${e.date}|${e.status}`, kind: `${e.kind} · ledger`, time: e.time, when: fmtWhen(e) || 'Date unknown', status: e.status || '—', tone: statusTone(e.status || ''), solid: true,
    title: e.payer, chips: [], link: '', ledger: true, rows: [] });
  function flowEvent(f) {
    const t = Date.parse(f['Last Updated'] || f.Started), amt = num(f['Sohar Est Patient']), sb = REC.isSandbox(f);
    return { id: `f:${f.Key}`, kind: amt != null ? 'Cost estimate' : 'Flow run', time: t, when: whenOf(t) || 'Date unknown', status: sb ? 'Sandbox' : String(f['Run Status'] || '').toLowerCase().replace(/_/g, ' ') || '—', tone: sb ? 'purple' : 'grey', solid: false,
      title: [sd(f['Appt Date']), f.Event, amt != null ? money(amt) : f['Estimate Note'] || 'no estimate'].filter(Boolean).join(' · '), hover: f['Policy vs NextGen'], chips: [], ledger: false,
      link: [f['Discovered Verification Link'], f['NextGen Verification Link'], f['Discovery Link']].find((l) => /^https:\/\//.test(l || '')) || '',
      rows: [['Visit', [f['Appt Date'], f.Time, f.Event].filter(Boolean).join(' ')], ['Codes', [f['Est Codes'], f['Rate Level'] ? `${f['Rate Level']} rate` : ''].filter(Boolean).join(' · ')], ['Fee tab', f['Fee Tab']],
        ['Policy', f['Estimate Policy']], ['Policy vs NextGen', f['Policy vs NextGen']], ['Plan pays', num(f['Sohar Est Plan Pays']) != null ? money(num(f['Sohar Est Plan Pays'])) : ''], ['Error', f['Run Error']], ['File', f.File]] };
  }

  // ----- Guarantor: NextGen's guarantor against each result's Sohar subscriber -----
  function guarantorSection(c) {
    const p = c.prof || {}, cs = c.checks;
    const worst = cs.find((x) => x.severity === 'high') || cs.find((x) => x.severity === 'medium') || cs[0];
    const g = String(p.guarantor || '').replace(' (the patient)', ', the patient');
    const note = worst ? worst.text : p.guarantor ? `NextGen guarantor is ${g}. Sohar returned no subscriber to compare yet.` : 'Not checked. The NextGen report has no guarantor for this patient.';
    return `<h3 class="pv-h">Guarantor check</h3>
      <p class="pv-gnote${worst && worst.severity === 'high' ? ' tone-red' : ''}">${esc(note)}</p>
      ${cs.length ? `<section class="pv-card pv-grows">${cs.map((x) => `<div class="pv-grow"><span class="hint pv-gres">${esc([x.sentAs, whenOf(C.soharTime(x.date)) || x.date, x.payer].filter(Boolean).join(' · '))}</span>
          <span><span class="hint">NextGen guarantor</span><b>${esc(g || 'Not on the report')}</b></span>
          <span><span class="hint">Sohar subscriber</span><b>${esc(x.subscriber || 'Not returned')}</b></span>${tag(checkTone(x), x.status)}</div>`).join('')}</section>` : ''}
      ${[p.guarantorDob ? 'Guarantor DOB on file' : '', p.prevLastName ? 'Previous last name on file' : ''].filter(Boolean).length ? `<p class="hint">${esc([p.guarantorDob ? 'Guarantor DOB on file' : '', p.prevLastName ? 'Previous last name on file' : ''].filter(Boolean).join(' · '))}.</p>` : ''}`;
  }

  // ----- Calculator: the West Coast calculator panel (renderEstimatePanel) -----
  function calcSection(c) {
    if (!fees) return '<h3 class="pv-h">Calculator</h3><p class="hint">The calculator needs fee estimates turned on: set Config "Fee estimates" to On, then drop the fee schedule or the West Coast Patient Responsibility Calculator on the Benefits tab.</p>';
    return `<div class="pv-hrow"><h3 class="pv-h">Calculator</h3><span class="hint">Pre-filled from Sohar and the payer's saved code rules. Pick a service and a number of visits to price care not yet booked. Edits are for this estimate only, unless you save a code's rule for the payer.</span></div>
      <section class="pv-card dgroup est" id="estPanel" data-per="${esc(c.r['Per Nbr'])}"></section>`;
  }

  // ----- NextGen tasks: Done ticks stay in the workbook -----
  function tasksSection(c) {
    return `<h3 class="pv-h">NextGen tasks</h3>
      <section class="pv-card pv-tasks">${c.its.length ? c.its.map((t) => `<label class="pv-task${open(t) ? '' : ' done'}"><input type="checkbox" data-task="${esc(t['Task Key'])}"${open(t) ? '' : ' checked'} aria-label="Done: ${esc(t.Task)}">
          <span class="pv-task-t"><b>${esc(t.Task)}</b><span>${esc(t.Details || '')}</span>${t['Clinic Note'] ? `<span class="cnote">Clinic: ${esc(t['Clinic Note'])}</span>` : ''}<span class="hint">${esc(open(t) ? (t['Due By'] ? `Due ${sd(t['Due By'])}` : '') : String(t.Done))}</span></span>
          ${open(t) ? tag('amber', 'Open') : tag('green', 'Done')}</label>`).join('') : '<p class="hint">No NextGen tasks for this patient.</p>'}
        <p class="hint">Tasks come from the Sohar results. Done ticks stay in this workbook.</p></section>`;
  }

  // ----- Account audit (v0.23): InstaMed + Arietis + NextGen kept visits, checked against the calculator -----
  // The files carry names, so they are read here and kept in this window's memory only (never sent to the pane or a
  // sheet). Closing full screen forgets them. The checks and the re-quote are audit.js (runAudit).
  const AU = window.SoharAudit, XLR = window.SoharXlsx;
  const audits = {}; // patient key -> {files: {instamed, arietis, appointments}, inputs, confirms, quotes, plan, all, more}
  const auditOf = (k) => (audits[k] = audits[k] || { files: {}, inputs: { cls: {} }, confirms: {}, quotes: {}, plan: null, all: false, more: false });
  const AU_KINDS = [['instamed', 'InstaMed payments', 'Payment Transactions report (.xls)'], ['arietis', 'Arietis account detail', 'Account activity detail (.xlsx)'],
    ['appointments', 'NextGen kept visits', 'Appointments report for the plan year (.xls, .xlsx or .csv)']];
  const whoOf = (c) => ({ lasfir: name(c.r), mrn: /^(PER-|ref:)/.test(c.k) ? '' : c.k });
  /** The patient's audit, or null before any file is in. */
  function auditRun(c) {
    const s = auditOf(c.k), f = s.files;
    const ok = (k) => (f[k] && f[k].id.ok ? f[k].parsed : null);
    if (!ok('instamed') && !ok('arietis') && !ok('appointments')) return null;
    const ctx = fees && fees.contexts ? fees.contexts[c.per] : null, rates = ctx && ctx.rateKey ? (fees.tables.rates[ctx.rateKey] || {}) : null;
    const rateOf = rates ? (code) => { const x = rates[code]; return x ? { rate: x.MD ?? x.NP, alt: x.MD != null ? x.NP : null, basis: `${ctx.tab} · ${ctx.feePayer}` } : null; } : null;
    const fin = c.rec && c.rec.financial ? { ...c.rec.financial, 'Coverage Start': c.rec.financial['Coverage Start'] || c.r['Coverage Start'] } : {};
    const appts = ok('appointments') ? { ...f.appointments.parsed, visits: f.appointments.id.visits } : null;
    return AU.runAudit({ who: whoOf(c), instamed: ok('instamed'), arietis: ok('arietis'), appointments: appts, sohar: fin, flow: c.fl,
      booked: c.items.map((x) => ({ date: x.date, time: x.time, event: x.event })), codeRows: fees && fees.codeRows, rateOf, today: Date.now(),
      plan: s.plan, inputs: s.inputs, confirms: s.confirms, quotes: s.quotes });
  }
  async function auditFiles(files) {
    const c = detailKey ? patientCtx(detailKey) : null;
    if (!c || !files.length) return;
    const s = auditOf(c.k), msgs = [];
    for (const file of files) {
      try {
        let sheets;
        if (/\.csv$/i.test(file.name)) {
          const buf = await file.arrayBuffer();
          let text; try { text = new TextDecoder('utf-8', { fatal: true }).decode(buf); } catch (e) { text = new TextDecoder('windows-1252').decode(buf); }
          sheets = [{ rows: C.parseCSV(text) }];
        } else sheets = (await XLR.readAnyWorkbook(new Uint8Array(await file.arrayBuffer()))).sheets.filter((x) => !x.hidden);
        const sh = sheets.find((x) => AU.detectKind(x.rows));
        const kind = sh ? AU.detectKind(sh.rows) : '';
        if (!kind) { msgs.push(`${file.name}: not an InstaMed, Arietis or NextGen appointments file.`); continue; }
        const parsed = kind === 'instamed' ? AU.parseInstamed(sh.rows) : kind === 'arietis' ? AU.parseArietis(sh.rows) : AU.parseAppointments(sh.rows);
        s.files[kind] = { name: file.name, parsed, id: AU.identify(kind, parsed, whoOf(c)) };
        if (!s.files[kind].id.ok) msgs.push(`${file.name}: ${s.files[kind].id.text}`);
      } catch (e) { msgs.push(`${file.name}: ${e.message}`); }
    }
    if (msgs.length) notice(msgs.join(' '), false);
    renderDetail('#auDrop');
  }
  const auTone = { high: 'red', medium: 'amber', low: 'grey', info: 'grey' };
  const auMoney = (n) => (n == null || n === '' ? '—' : money(n));
  const auCodes = (cs) => cs.map((x) => `${x.code}${x.mods.length ? `-${x.mods.join('-')}` : ''}`).join(', ');
  // ----- v0.30 Billing and balance: open billing tickets, the account balance, financial notes (saved by the pane) -----
  const SLA_TONE = { 'Past due': 'red', 'Due soon': 'amber', 'Waiting on Arietis': 'amber', 'On time': 'green' };
  const fnoteLine = (n) => `<div class="pv-note"><div class="hint">${esc([n.category, n.ticket ? `ticket ${n.ticket}` : '', n.by, niceStamp(n.when)].filter(Boolean).join(' · '))}</div><div>${esc(n.note)}</div></div>`;
  function billingSection(c) {
    const b = billing[c.k] || { tickets: [], balance: null, notes: [] };
    const mrn = b.mrn || String(c.r.MRN ?? '').trim();
    const f = REC.dataFreshness(dataSt, new Date());
    const tickets = b.tickets.length ? `<table class="watch"><thead><tr><th>Ticket</th><th>Status</th><th>Age</th><th>Resolution due</th><th>SLA</th></tr></thead><tbody>${b.tickets.map((t) => `<tr>
        <td><b>${esc(t.id)}</b>${t.task ? `<div class="hint">${esc(t.task)}${t.amount ? ` · ${esc(money(num(t.amount) || 0))}` : ''}</div>` : ''}</td><td>${esc(t.status)}</td>
        <td>${t.age == null ? '—' : `${t.age} business day${t.age === 1 ? '' : 's'}`}</td><td>${esc(t.resolutionDue || '—')}</td><td>${tag(SLA_TONE[t.sla] || 'grey', t.sla)}</td></tr>`).join('')}</tbody></table>`
      : '<p class="hint">No open billing tickets for this patient.</p>';
    const bal = b.balance ? `<p><b>${b.balance.balance == null ? 'Unknown' : esc(money(b.balance.balance))}</b> <span class="hint">as of ${esc(b.balance.asOf || '?')} (NextGen)</span></p>` : '<p class="hint">No balance on the NextGen balances report for this patient.</p>';
    const ticketOpts = b.tickets.map((t) => `<option value="${esc(t.id)}">Ticket ${esc(t.id)}</option>`).join('');
    return `<div class="pv-hrow"><h3 class="pv-h">Billing and balance</h3><span class="hint">${esc(f.level === 'none' ? 'Power Query is not set up in this workbook yet.' : `From the master's Power Query data. ${f.text}`)}</span></div>
      <section class="pv-card"><div class="pv-card-h"><h3>Open billing tickets · ${b.tickets.length}</h3></div>${tickets}</section>
      <section class="pv-card"><div class="pv-card-h"><h3>Account balance</h3></div>${bal}</section>
      <section class="pv-card pv-notes"><h4>Financial notes</h4>
        ${mrn ? `<div class="pv-note-add fn-add"><textarea id="fnText" rows="2" maxlength="${REC.NOTE_MAX}" placeholder="Add a financial note (no card numbers)" aria-label="Financial note"></textarea>
          <select id="fnCat" aria-label="Category">${REC.FINANCIAL_CATEGORIES.map((x) => `<option>${esc(x)}</option>`).join('')}</select>
          ${ticketOpts ? `<select id="fnTicket" aria-label="Ticket"><option value="">No ticket</option>${ticketOpts}</select>` : ''}
          <button type="button" class="pv-btn" id="fnAdd">Add note</button></div>` : '<p class="hint">This patient has no MRN, so financial notes can’t be saved.</p>'}
        <div id="fnList">${b.notes.map(fnoteLine).join('') || '<p class="hint" id="fnNone">No financial notes yet.</p>'}</div></section>`;
  }
  function addFinancialNote() {
    const r = detailRow(), input = $('fnText');
    const k = r && keyOf(r), text = input ? input.value.replace(/\s+/g, ' ').trim() : '';
    if (!k || !text) return;
    const by = byOrAsk();
    if (!by) return;
    const mrn = (billing[k] && billing[k].mrn) || String(r.MRN ?? '').trim();
    const n = { note: REC.scrubCards(text).slice(0, REC.NOTE_MAX), category: $('fnCat') ? $('fnCat').value : 'Other', ticket: $('fnTicket') ? $('fnTicket').value : '', by, when: stamp() };
    billing[k] = billing[k] || { mrn, tickets: [], balance: null, notes: [] };
    billing[k].notes = [n, ...billing[k].notes];
    input.value = '';
    const none = $('fnNone'); if (none) none.remove();
    $('fnList').insertAdjacentHTML('afterbegin', fnoteLine(n));
    toPane({ type: 'financial-note', key: k, mrn, lasfir: name(r), note: n.note, category: n.category, ticket: n.ticket, by });
  }
  function auditSection(c) {
    const s = auditOf(c.k), f = s.files, a = auditRun(c);
    const chip = ([k, label, what]) => {
      const x = f[k];
      const st = !x ? tag('grey', 'Not added') : x.id.ok ? tag('green', 'Read') : tag('red', 'Not used');
      return `<div class="au-src"><div><b>${esc(label)}</b> ${st}</div><div class="hint">${esc(x ? `${x.name} · ${x.id.text}` : what)}</div>${x ? `<button type="button" class="pv-link" data-au-rm="${k}">Remove</button>` : ''}</div>`;
    };
    const head = `<div class="pv-hrow"><h3 class="pv-h">Account audit</h3><span class="hint">The files stay in this window only: nothing goes on a sheet. Closing full screen clears them.</span></div>
      <section class="pv-card au-in">
        <div id="auDrop" class="drop slim" tabindex="0" role="button" aria-label="Add audit files">Drop the InstaMed, Arietis and NextGen files here, or <u>choose files</u><br><span class="hint">Each is recognised by its columns. Use one patient's InstaMed and Arietis exports; the NextGen report can be a whole clinic's.</span></div>
        <input type="file" id="auFile" multiple accept=".xls,.xlsx,.xlsm,.csv" hidden>
        <div class="au-srcs">${AU_KINDS.map(chip).join('')}</div>
        ${a ? `<div class="filters au-plan"><label>Plan year from<input type="date" data-au-plan="start" value="${esc(AU.iso(a.plan.start))}"></label><label>to<input type="date" data-au-plan="end" value="${esc(AU.iso(a.plan.end))}"></label>
          <span class="hint">${s.plan ? 'Set here.' : c.rec && c.rec.financial && c.rec.financial['Coverage Start'] ? 'From the Sohar coverage start.' : 'January to December (no coverage start from Sohar).'}</span></div>` : ''}
      </section>`;
    const sv = AU.savedFor(savedAudits, c.k), nSaved = (savedAudits.summary || []).length;
    const exportBtns = (one) => `${one ? '<button type="button" class="pv-btn" data-au-export="one">Export this patient</button>' : ''}${nSaved ? `<button type="button" class="pv-btn" data-au-export="all">Export all saved audits (${nSaved})</button>` : ''}`;
    if (!a) {
      if (!sv) return `${head}${nSaved ? `<div class="au-acts">${exportBtns(false)}<span class="hint">One workbook: Summary, Findings, Visits, Re-quote and Payments, LASFIR and MRN only.</span></div>` : ''}`;
      const n = (k) => (sv[k] === '' || sv[k] == null ? '—' : money(Number(sv[k])));
      return `${head}<section class="pv-card au-saved"><div class="pv-card-h"><h3>Last saved audit</h3><span class="hint">${esc([niceStamp(sv.Saved), sv.By].filter(Boolean).join(' · '))}</span></div>
        <table class="watch"><tbody>
          <tr><td>True patient balance</td><td class="num"><b>${esc(n('True Balance'))}</b></td></tr><tr><td>Arietis balance${sv['Arietis Through'] ? ` (through ${esc(sv['Arietis Through'])})` : ''}</td><td class="num">${esc(n('Arietis Balance'))}</td></tr>
          <tr><td>Pending claims, re-quoted patient share (${esc(sv['Pending Claims'] || 0)} claims)</td><td class="num">${esc(n('Pending Patient Share'))}</td></tr><tr><td>InstaMed not posted</td><td class="num">${esc(n('InstaMed Not Posted'))}</td></tr>
          <tr><td>Booked visits re-quote</td><td class="num">${esc(n('Booked Re-quote'))}</td></tr></tbody></table>
        <p class="hint">${esc([`Plan year ${sv['Plan Year']}`, `${sv.High || 0} high, ${sv.Medium || 0} medium, ${sv.Low || 0} low`, sv.Sources].filter(Boolean).join(' · '))}. Drop the files again to re-run it; saving replaces it.</p></section>
        <div class="au-acts">${exportBtns(true)}</div>`;
    }
    const b = a.balance, inp = a.inputs;
    const tiles = [
      { label: 'True patient balance', tag: b.true > 0.005 ? ['amber', 'Owes'] : b.true < -0.005 ? ['blue', 'Credit'] : ['green', 'Even'], num: money(b.true),
        sub: f.arietis && f.arietis.id.ok ? 'Processed balance + re-quoted pending claims - unposted payments' : 'Needs the Arietis account detail', lines: [] },
      { label: 'Arietis balance', tag: ['grey', 'As exported'], num: f.arietis && f.arietis.id.ok ? money(b.arietis) : '—', sub: f.arietis && f.arietis.id.ok ? `Through ${AU.us(a.asOf)}` : 'Not added',
        lines: [b.pendingCount ? `${money(b.pendingBilled)} of it is ${b.pendingCount} unprocessed claim${b.pendingCount === 1 ? '' : 's'} at the full charge` : ''] },
      { label: 'Pending claims, patient share', tag: ['grey', 'Re-quote'], num: money(b.pendingPatient), sub: `${b.pendingCount} claim${b.pendingCount === 1 ? '' : 's'} not processed yet`, lines: [b.booked ? `Booked visits: ${money(b.booked)} more` : ''] },
      { label: 'InstaMed not in Arietis', tag: b.unposted ? ['amber', 'Unposted'] : ['green', 'All posted'], num: f.instamed && f.instamed.id.ok ? money(b.unposted) : '—',
        sub: f.instamed && f.instamed.id.ok ? `${a.payments.unposted.length} of ${f.instamed.parsed.txns.filter((t) => t.counted).length} payments · InstaMed total ${money(f.instamed.parsed.total)}` : 'Not added', lines: [] },
    ];
    const tile = (t) => `<div class="pv-tile"><div class="pv-tile-top"><span>${esc(t.label)}</span>${tag(t.tag[0], t.tag[1])}</div><div class="pv-num"><span>${esc(t.num)}</span></div><div class="pv-sub">${esc(t.sub)}</div>${t.lines.filter(Boolean).map((l) => `<div class="pv-line">${esc(l)}</div>`).join('')}</div>`;
    const findings = a.anomalies.filter((x) => x.sev !== 'info' || x.confirmed), shown = s.more ? findings : findings.slice(0, 8);
    const findHtml = `<section class="pv-card pv-todo" aria-labelledby="auFindH"><div class="pv-card-h"><h3 id="auFindH">Anomalies · ${a.counts.high} high, ${a.counts.medium} medium, ${a.counts.low} low</h3>${findings.length > 8 ? `<button type="button" class="pv-link" data-au-more="1" aria-expanded="${s.more}">${s.more ? 'Show fewer' : `Show all ${findings.length}`}</button>` : ''}</div>
      ${findings.length ? `<div class="pv-scroll${s.more ? ' open' : ''}"><ul tabindex="0" aria-label="Anomalies">${shown.map((x) => `<li>${tag(x.confirmed ? 'green' : auTone[x.sev], x.confirmed ? 'Confirmed' : x.sev)}${tag('grey', x.source)}<span class="pv-todo-t">${esc(x.text)}</span><span class="pv-due">${esc(x.day != null ? sd(AU.us(x.day)) : '')}</span></li>`).join('')}</ul></div>` : '<p class="hint">No anomalies across the files added.</p>'}</section>`;
    // Each balance opens to the charges behind it (v0.24): date of service, code, billed, plan paid, the PR amounts
    // (PR-1 deductible, PR-2 coinsurance, PR-3 copay, any other PR code), patient paid and balance.
    const bl = b.lines || { processed: [], earlier: [], pending: [], unposted: [] };
    const prText = (r) => (r.pr.length ? r.pr.map((p) => `${p.code.replace(/^PR/, 'PR-')} ${p.label}: ${money(p.amount)}`).join('\n') : 'None posted');
    const chargeTable = (list, pending) => (!list.length ? '<p class="hint">No charges.</p>' : `<div class="au-scroll"><table class="watch au-lines"><thead><tr>
        <th>Date of service</th><th>Code</th><th class="num">Billed</th><th class="num">Plan paid</th><th>Patient responsibility (PR)</th><th class="num">Patient paid</th><th class="num">Balance</th>${pending ? '<th class="num">Re-quote due</th>' : ''}</tr></thead>
      <tbody>${list.map((r) => `<tr><td>${esc(AU.us(r.dos))}</td><td>${esc([r.code, ...r.mods].join(' '))}${r.desc ? `<br><span class="hint">${esc(r.desc.slice(0, 40))}</span>` : ''}</td>
        <td class="num">${esc(money(r.billed))}</td><td class="num">${esc(money(r.insPaid))}</td><td class="au-pr">${esc(pending && !r.pr.length ? 'Not processed yet' : prText(r))}</td>
        <td class="num">${esc(money(r.patPaid))}</td><td class="num">${esc(money(r.balance))}</td>${pending ? `<td class="num">${esc(r.quote ? money(r.quote.due) : '—')}</td>` : ''}</tr>`).join('')}</tbody></table></div>`);
    const prSum = (list) => { const t = {}; for (const r of list) for (const p of r.pr) t[p.code] = (t[p.code] || 0) + p.amount; return Object.entries(t).map(([k, v]) => `${k.replace(/^PR/, 'PR-')} ${money(v)}`).join(' · '); };
    const bucket = (label, amount, body, n, sub) => `<details class="au-bucket"><summary><span class="au-b-l">${esc(label)}${n ? ` <span class="hint">· ${n} charge${n === 1 ? '' : 's'}</span>` : ''}${sub ? `<br><span class="hint">${esc(sub)}</span>` : ''}</span><span class="num">${esc(amount)}</span></summary>${body}</details>`;
    const balHtml = `<section class="pv-card au-bal"><h3>How the true balance adds up</h3><p class="hint">Open a line to see the charges behind it.</p>
        ${bucket('Processed charges, balance in Arietis', money(b.processed), chargeTable(bl.processed), bl.processed.length, prSum(bl.processed))}
        ${b.earlier ? bucket('of which from earlier plan years', money(b.earlier), chargeTable(bl.earlier), bl.earlier.length) : ''}
        ${bucket(`Pending claims: re-quoted patient share less what was paid on them (Arietis shows ${money(b.pendingBilled)})`, money(b.pendingPatient), chargeTable(bl.pending, true), bl.pending.length)}
        ${bucket('InstaMed payments not posted in Arietis', b.unposted ? `-${money(b.unposted)}` : money(0), bl.unposted.length
          ? `<div class="au-scroll"><table class="watch au-lines"><thead><tr><th>Date</th><th>Type</th><th class="num">Amount</th></tr></thead><tbody>${bl.unposted.map((t) => `<tr><td>${esc(AU.us(t.day))}</td><td>${esc(t.type)}</td><td class="num">${esc(money(t.amount))}</td></tr>`).join('')}</tbody></table></div>`
          : '<p class="hint">Every InstaMed payment is posted.</p>')}
        <div class="au-tot"><b>True patient balance</b><b class="num">${esc(money(b.true))}</b></div>
      <p class="hint">Patient payments posted in Arietis: ${esc(money(b.arietisPatientPaid))}${b.instamedCollected != null ? ` · InstaMed collected in its report: ${esc(money(b.instamedCollected))}` : ''}. A re-quote is not a guarantee.</p></section>`;
    // benefits: learned from claims vs Sohar, editable
    const so = a.sohar;
    const numIn = (k, label, v, hint) => `<label>${esc(label)}<input type="number" min="0" step="any" data-au-in="${k}" value="${esc(v === '' || v == null ? '' : v)}">${hint ? `<span class="hint">${esc(hint)}</span>` : ''}</label>`;
    const clsRow = (k) => {
      const x = inp.cls[k], l = a.learned.classes[k];
      if (!l && !(s.inputs.cls[k])) return '';
      return `<tr><td><b>${esc(k)}</b><br><span class="hint">${esc(l ? `${l.claims} processed claim${l.claims === 1 ? '' : 's'}${l.covered ? ` · ${l.covered} fully covered` : ''}` : 'no processed claims')}</span></td>
        <td><select data-au-cls="${k}" data-au-f="rule" aria-label="${esc(k)} rule">${[['copay', 'Copay per visit'], ['coins', 'Deductible, then coinsurance'], ['covered', 'Covered in full'], ['unknown', 'Unknown: use Sohar']].map(([v, t]) => `<option value="${v}"${x.rule === v ? ' selected' : ''}>${t}</option>`).join('')}</select></td>
        <td><input type="number" min="0" step="any" data-au-cls="${k}" data-au-f="copay" value="${esc(x.copay ?? '')}" aria-label="${esc(k)} copay"></td>
        <td><input type="number" min="0" max="100" step="any" data-au-cls="${k}" data-au-f="coins" value="${esc(x.coins == null ? '' : Math.round(x.coins * 1000) / 10)}" aria-label="${esc(k)} coinsurance %"></td>
        <td class="hint">${esc(x.from === 'claims' ? 'from claims' : x.from)}</td></tr>`;
    };
    const benHtml = `<section class="pv-card au-ben"><div class="pv-card-h"><h3>Benefits to date</h3><span class="hint">From how claims processed this plan year; Sohar for anything claims don't show. Edit with what you know.</span></div>
      <div class="filters calcgrid">${numIn('deductible', 'Deductible ($)', inp.deductible)}${numIn('dedMet', 'Deductible met ($)', inp.dedMet, `claims ${money(a.learned.dedApplied)}${so.dedMet != null ? ` · Sohar ${money(so.dedMet)} on ${AU.us(so.date)}` : ''}`)}
        ${numIn('oopMax', 'OOP max ($, blank = none known)', inp.oopMax)}${numIn('oopMet', 'OOP met ($)', inp.oopMet, `claims ${money(a.learned.oopMet)}${so.oopMet != null ? ` · Sohar ${money(so.oopMet)} on ${AU.us(so.date)} + ${money(so.oopAfter)} posted since` : ''}`)}</div>
      <div class="au-wrap"><table class="watch au-cls"><thead><tr><th>Service</th><th>How the plan charges</th><th>Copay ($)</th><th>Coinsurance (%)</th><th>Source</th></tr></thead><tbody>${['TMS', 'Visit', 'Esketamine'].map(clsRow).join('')}</tbody></table></div>
      <p class="hint">Sohar: ${esc([so.copay != null ? `copay ${money(so.copay)}` : '', so.coins != null ? `coinsurance ${Math.round(so.coins * 1000) / 10}%` : '', so.date ? `checked ${AU.us(so.date)}` : 'no verification with benefits'].filter(Boolean).join(' · '))}. Met amounts default to the larger of our claims and Sohar's figure plus what posted since.</p></section>`;
    // visits by date of service
    const rows = a.days.filter((d) => s.all || d.inPlan);
    const dayRow = (d) => {
      const worst = d.checks.concat(...d.charges.map((x) => x.checks)).filter((x) => x.sev !== 'info');
      const st = !d.charges.length ? tag('amber', 'Not billed') : d.processed ? tag('green', 'Processed') : tag('grey', 'Pending');
      const codeFlag = d.checks.some((x) => x.source === 'Codes');
      return `<tr class="${worst.some((x) => x.sev === 'high') ? 'au-hi' : ''}">
        <td><b>${esc(sd(AU.us(d.day)))}</b>${d.inPlan ? '' : '<br><span class="hint">earlier plan year</span>'}</td>
        <td>${d.visits.length ? d.visits.map((v) => `${esc(v.event)}<br><span class="hint">${esc([v.status, v.time].filter(Boolean).join(' · '))}</span>`).join('<br>') : `<span class="hint">${f.appointments && f.appointments.id.ok ? 'Not on the report' : '—'}</span>`}</td>
        <td>${esc(auCodes(d.charges)) || '<span class="hint">none</span>'}</td>
        <td class="num">${esc(d.charges.length ? auMoney(d.charges.reduce((t, x) => t + (x.allowed ?? x.expected ?? 0), 0)) : '—')}${d.charges.some((x) => x.feeRate != null) ? `<br><span class="hint">fee sched. ${esc(money(d.charges.reduce((t, x) => t + (x.feeRate || 0), 0)))}</span>` : ''}</td>
        <td class="num">${esc(d.processed ? money(d.charges.reduce((t, x) => t + x.insPaid, 0)) : '—')}</td>
        <td class="num">${esc(d.processed ? money(d.resp) : '—')}</td>
        <td class="num">${esc(d.calc != null ? money(d.calc) : '—')}</td>
        <td><input type="number" min="0" step="any" class="au-q" data-au-q="${esc(d.iso)}" value="${esc(s.quotes[d.iso] ?? '')}" placeholder="${esc(d.quote && d.quote.source !== 'typed' ? `${d.quote.amount}` : '')}" aria-label="Quoted amount for ${esc(AU.us(d.day))}"></td>
        <td class="num">${esc(money(d.patPaid))}</td><td class="num">${esc(money(d.balance))}</td>
        <td>${st}${worst.length ? `<ul class="au-ck">${worst.map((x) => `<li class="tone-${auTone[x.sev]}">${esc(x.text)}</li>`).join('')}</ul>` : ''}</td>
        <td>${d.charges.length ? `<label class="au-ok"><input type="checkbox" data-au-ok="${esc(d.iso)}"${d.confirmed ? ' checked' : ''}> <span>${codeFlag || d.confirmed ? 'Codes OK' : 'OK'}</span></label>` : ''}</td></tr>`;
    };
    const visHtml = `<section class="pv-card au-vis"><div class="pv-card-h"><h3>Visits and charges · ${rows.length}</h3><button type="button" class="pv-link" data-au-all="1">${s.all ? 'This plan year only' : 'Show earlier dates too'}</button></div>
      <p class="hint">Calculator: the West Coast calculator's math with Sohar's benefits and <select class="au-inline" data-au-in="calcMode" aria-label="Calculator charge mode">${(F ? F.CALC_MODES : []).map(([k, l]) => `<option value="${k}"${a.calc.mode === k ? ' selected' : ''}>${esc(l.toLowerCase())}</option>`).join('')}</select>${a.calc.days ? `, carried from the plan year start: ${esc(money(a.calc.calcTotal))} vs ${esc(money(a.calc.planTotal))} charged` : ' (needs a Sohar verification with benefits)'}.
        Quoted: type what the patient was told; a Sohar Flow estimate shows greyed. Tick OK once you've checked the codes billed.</p>
      <div class="au-wrap"><table class="watch au-tbl"><thead><tr><th>Date</th><th>NextGen visit</th><th>Billed</th><th>Allowed</th><th>Plan paid</th><th>Patient share</th><th>Calculator</th><th>Quoted</th><th>Paid</th><th>Balance</th><th>Checks</th><th>OK</th></tr></thead>
      <tbody>${rows.map(dayRow).join('') || '<tr><td colspan="12" class="hint">No dates of service yet.</td></tr>'}</tbody></table></div></section>`;
    // payments
    const p = a.payments, im = f.instamed && f.instamed.id.ok;
    const payHtml = `<section class="pv-card au-pay"><h3>Payments: InstaMed against Arietis</h3>
      ${im ? `<div class="au-wrap"><table class="watch"><thead><tr><th>InstaMed</th><th>Amount</th><th>Card</th><th>In Arietis</th></tr></thead><tbody>
        ${f.instamed.parsed.txns.map((t) => { const m = p.matches.find((x) => x.txns.includes(t)); const un = p.unposted.includes(t);
          return `<tr><td>${esc(`${sd(AU.us(t.day))}${t.time ? `, ${t.time}` : ''}`)}<br><span class="hint">${esc(t.outlet)}</span></td><td class="num">${esc(money(t.amount))}</td><td>${esc(t.last4 ? `…${t.last4}` : '')}</td>
          <td>${!t.counted ? tag('grey', t.status || 'Not counted') : m ? `${tag('green', 'Posted')} <span class="hint">${esc([...new Set(m.lines.map((l) => sd(AU.us(l.posted))))].join(', '))} · batch ${esc([...new Set(m.lines.map((l) => l.batch))].join(', '))}${m.lines.length > 1 ? ` · split across ${m.lines.length} charges` : ''}${m.txns.length > 1 ? ` · with ${m.txns.length - 1} other payment${m.txns.length > 2 ? 's' : ''}` : ''}</span>` : un ? tag(t.recent ? 'amber' : 'red', t.recent ? 'Not posted yet' : 'Not posted') : ''}</td></tr>`; }).join('')}</tbody></table></div>` : '<p class="hint">Add the InstaMed payment transactions report to check payments.</p>'}
      ${p.notInInstamed.length ? `<p><b>Posted in Arietis as InstaMed, but not in the InstaMed report:</b> ${esc(p.notInInstamed.map((l) => `${sd(AU.us(l.posted))} ${money(l.pay)} (ref ${l.ref})`).join('; '))}</p>` : ''}
      ${p.other.length ? `<p class="hint">${p.other.length} other patient payment${p.other.length === 1 ? '' : 's'} in Arietis (${esc(money(p.other.reduce((t, l) => t + l.pay, 0)))}): another card system, cash or check, or before the InstaMed report's dates${im ? ` (${esc(AU.us(f.instamed.parsed.start))} to ${esc(AU.us(f.instamed.parsed.end))})` : ''}.</p>` : ''}
      ${p.reversed.length ? `<p class="hint">${p.reversed.length} payment line${p.reversed.length === 1 ? '' : 's'} reversed and re-posted (left out).</p>` : ''}</section>`;
    // re-quote
    const rq = a.requote;
    const rqHtml = `<section class="pv-card au-rq"><div class="pv-card-h"><h3>Re-quote from benefits to date</h3><span class="hint">Pending claims and booked visits in date order, the deductible and OOP max carried forward. Sohar's verification should give the same numbers; its Flow estimate shows when there is one.</span></div>
      ${rq.length ? `<div class="au-wrap"><table class="watch"><thead><tr><th>Date</th><th>What</th><th>Codes and allowed</th><th>Patient</th><th>OOP left</th><th>Sohar Flow</th></tr></thead><tbody>
        ${rq.map((q) => `<tr><td><b>${esc(sd(AU.us(q.day)))}</b></td><td>${esc(q.kind)}<br><span class="hint">${esc(q.event || '')}</span></td>
          <td>${q.lines.length ? q.lines.map((l) => `${esc(l.code)} ${esc(auMoney(l.allowed))} <span class="hint">${esc(l.src)}</span>`).join('<br>') : `<span class="hint">${esc(q.note || 'no codes')}</span>`}</td>
          <td class="num"><b>${esc(money(q.patient))}</b>${q.unknown.length ? `<br><span class="hint">no rate: ${esc(q.unknown.join(', '))}</span>` : ''}${q.capped ? '<br><span class="hint">reaches the OOP max</span>' : ''}${q.paid ? `<br><span class="hint">paid ${esc(money(q.paid))}</span>` : ''}</td>
          <td class="num">${esc(q.oopLeft == null ? '—' : money(q.oopLeft))}</td>
          <td class="num">${q.flow == null ? '<span class="hint">—</span>' : `${esc(money(q.flow))}${q.sandbox ? ' <span class="hint">sandbox</span>' : Math.abs(q.flow - q.patient) > 1 ? ` ${tag('amber', 'Differs')}` : ` ${tag('green', 'Same')}`}`}</td></tr>`).join('')}</tbody></table></div>
        <p><b>Pending claims ${esc(money(b.pendingPatient))}</b> · booked visits ${esc(money(b.booked))}${inp.oopMax === '' ? ' · no OOP max known, so nothing is capped' : ''}.</p>` : '<p class="hint">No pending claims or booked visits in this plan year.</p>'}</section>`;
    return `${head}<div class="pv-tiles">${tiles.map(tile).join('')}</div>${findHtml}
      <div class="pv-row">${balHtml}${benHtml}</div>${visHtml}${payHtml}${rqHtml}
      <div class="au-acts"><button type="button" class="pv-btn" data-au-save="1">Save this audit</button>${exportBtns(true)}<button type="button" class="pv-btn" data-au-copy="1">Copy audit summary</button></div>
      <p class="hint">${sv ? `Last saved ${esc(niceStamp(sv.Saved))}${sv.By ? ` by ${esc(sv.By)}` : ''}. Saving again replaces it.` : 'Not saved yet.'} Saving keeps the results (LASFIR and MRN, no names or card numbers) on a hidden sheet in this workbook, not the files. "Export this patient" uses what is on screen; "Export all" compiles every saved audit.</p>`;
  }
  const auDetailCtx = () => (detailKey ? patientCtx(detailKey) : null);
  // File names can carry a patient's name, so summaries and saved audits name the sources only.
  const auSources = (s) => AU_KINDS.filter(([k]) => s.files[k] && s.files[k].id.ok).map(([, l]) => l);
  /** Download an audit export workbook; on Excel on the web, also offer the save tab. */
  function auExport(spec, file, extra) {
    if (!spec.sheets[0].rows.length) { notice('No audit to export yet. Save one first, or add the files.', false); return; }
    const bytes = XLR.buildWorkbook(spec);
    const url = URL.createObjectURL(new Blob([bytes], { type: XLR.MIME }));
    const el = document.createElement('a');
    el.href = url; el.download = file; document.body.appendChild(el); el.click();
    setTimeout(() => { URL.revokeObjectURL(url); el.remove(); }, 1000);
    notice(`Saved ${file} (${spec.sheets[0].rows.length} patient${spec.sheets[0].rows.length === 1 ? '' : 's'}) to your Downloads folder. ${extra || ''} It has PHI: keep it in MHS OneDrive or Teams.`, true);
    if (inOffice && web) {
      const tab = document.createElement('button'); tab.className = 'link'; tab.textContent = 'Save in a new tab';
      tab.addEventListener('click', () => {
        const w = window.open(new URL('save.html', location.href).href, '_blank');
        if (!w) { notice('The browser blocked the new tab. Allow pop-ups for Excel.', false); return; }
        let got = false, tries = 0;
        const onMsg = (ev) => { if (ev.origin === location.origin && ev.data && ev.data.type === 'sohar-save-got') { got = true; window.removeEventListener('message', onMsg); } };
        window.addEventListener('message', onMsg);
        const b64 = XLR.toBase64(bytes);
        const send = () => { if (got || ++tries > 40 || w.closed) { window.removeEventListener('message', onMsg); return; } try { w.postMessage({ type: 'sohar-save', name: file, base64: b64, mime: XLR.MIME }, location.origin); } catch (err) { /* not loaded yet */ } setTimeout(send, 250); };
        send();
      });
      $('notice').append(' Nothing there? ', tab, '.');
    }
  }
  async function auCopy(text) {
    try { await navigator.clipboard.writeText(text); return true; } catch (e) { /* fall through: Office dialogs may block the clipboard API */ }
    const ta = document.createElement('textarea');
    ta.value = text; ta.setAttribute('readonly', ''); ta.style.position = 'fixed'; ta.style.left = '-9999px';
    document.body.appendChild(ta); ta.select();
    let ok = false; try { ok = document.execCommand('copy'); } catch (e) { ok = false; }
    ta.remove();
    return ok;
  }
  $('detail').addEventListener('click', (e) => {
    const t = e.target.closest('#auDrop,[data-au-rm],[data-au-more],[data-au-all],[data-au-copy],[data-au-save],[data-au-export]');
    if (!t || !detailKey) return;
    const s = auditOf(detailKey);
    if (t.id === 'auDrop') { $('auFile').click(); return; }
    if (t.dataset.auRm) { delete s.files[t.dataset.auRm]; renderDetail('#auDrop'); return; }
    if (t.dataset.auMore) { s.more = !s.more; renderDetail('[data-au-more]'); return; }
    if (t.dataset.auAll) { s.all = !s.all; renderDetail('[data-au-all]'); return; }
    if (t.dataset.auSave) {
      const c = auDetailCtx(), a = c && auditRun(c);
      if (!a) return;
      const by = byOrAsk();
      if (!by) return;
      toPane({ type: 'audit-save', record: AU.auditRecord(a, { ...whoOf(c), key: c.k }, { by, when: stamp(), sources: auSources(s) }) });
      notice('Saving the audit…', true);
      return;
    }
    if (t.dataset.auExport) {
      const c = auDetailCtx(), a = c && auditRun(c);
      if (t.dataset.auExport === 'one') {
        const data = a ? AU.mergeAudits({ summary: [], lines: [] }, AU.auditRecord(a, { ...whoOf(c), key: c.k }, { by: adminName, when: stamp(), sources: auSources(s) })) : savedAudits;
        auExport(AU.exportSpec(data, [c.k]), AU.exportName(whoOf(c).lasfir), a ? 'This export is what is on screen; save it to keep it in the workbook.' : '');
      } else auExport(AU.exportSpec(savedAudits), AU.exportName(''), a && !AU.savedFor(savedAudits, c.k) ? 'The audit on screen is not saved, so it is not in this export.' : '');
      return;
    }
    if (t.dataset.auCopy) {
      const c = auDetailCtx(), a = c && auditRun(c);
      if (!a) return;
      auCopy(AU.summaryText(a, whoOf(c), auSources(s))).then((ok) => notice(ok ? 'Audit summary copied.' : 'Copy was blocked. Select the text and copy it yourself.', ok));
    }
  });
  $('detail').addEventListener('keydown', (e) => { if (e.target.id === 'auDrop' && (e.key === 'Enter' || e.key === ' ')) { e.preventDefault(); $('auFile').click(); } });
  $('detail').addEventListener('change', (e) => {
    const t = e.target;
    if (!detailKey) return;
    if (t.id === 'auFile') { auditFiles([...t.files]); return; }
    const s = auditOf(detailKey);
    if (t.dataset.auIn) { s.inputs[t.dataset.auIn] = t.value; renderDetail(`[data-au-in="${t.dataset.auIn}"]`); return; }
    if (t.dataset.auCls) { const x = (s.inputs.cls[t.dataset.auCls] = s.inputs.cls[t.dataset.auCls] || {}); x[t.dataset.auF] = t.value; renderDetail(`[data-au-cls="${t.dataset.auCls}"][data-au-f="${t.dataset.auF}"]`); return; }
    if (t.dataset.auQ) { if (t.value === '') delete s.quotes[t.dataset.auQ]; else s.quotes[t.dataset.auQ] = t.value; renderDetail(`[data-au-q="${t.dataset.auQ}"]`); return; }
    if (t.dataset.auOk) { s.confirms[t.dataset.auOk] = t.checked; renderDetail(`[data-au-ok="${t.dataset.auOk}"]`); return; }
    if (t.dataset.auPlan) {
      const c = auDetailCtx(), a = c && auditRun(c);
      const v = t.value ? Date.parse(`${t.value}T00:00:00Z`) : null;
      if (a && v != null) { s.plan = { ...a.plan, [t.dataset.auPlan]: v }; renderDetail(`[data-au-plan="${t.dataset.auPlan}"]`); }
    }
  });
  $('detail').addEventListener('dragover', (e) => { const d = e.target.closest('#auDrop'); if (d) { e.preventDefault(); d.classList.add('over'); } });
  $('detail').addEventListener('dragleave', (e) => { const d = e.target.closest('#auDrop'); if (d) d.classList.remove('over'); });
  $('detail').addEventListener('drop', (e) => { const d = e.target.closest('#auDrop'); if (!d) return; e.preventDefault(); d.classList.remove('over'); auditFiles([...e.dataTransfer.files]); });

  // ----- the admin's name, ticks and notes (saved on the hidden Pre-Check sheet by the pane) -----
  // v0.28: the name is the one picked on the pane's "Enter your name" screen (who.js); every tick, note, code rule and
  // saved audit records it. "Switch user" here shows the same screen and the pane saves the pick.
  const W = window.SoharWho;
  const NAME_KEY = 'sohar.precheck.by'; // demo mode only (no pane): remembered on this computer
  let adminName = '';
  let whoUsers = [], whoHere = [];
  if (!inOffice) { try { adminName = localStorage.getItem(NAME_KEY) || ''; } catch (e) { adminName = ''; } }
  /** The pane's pick and list ({name, users, here}). */
  function setWhoFrom(o) {
    adminName = o.name || '';
    whoUsers = o.users || whoUsers; whoHere = o.here || whoHere;
    renderWho();
    if (!$('detail').hidden && detailKey) renderDetail();
  }
  function renderWho() {
    $('dWho').hidden = !adminName; $('dWhoName').textContent = adminName;
    if (adminName && !$('whoScreen').hidden && !whoPicking) $('whoScreen').hidden = true;
  }
  function whoHtml() {
    return adminName
      ? `<div class="pv-as">Working as <b>${esc(adminName)}</b> <button type="button" class="link" data-who-switch>Switch user</button></div>`
      : '<div class="pv-as"><button type="button" class="link" data-who-switch>Enter your name</button></div>';
  }
  let whoPicking = false;
  function showWho() {
    const list = W.listFor(whoUsers, admins), L = W.pickOrder(list.length || !adminName ? list : [{ name: adminName }], whoHere), box = $('whoScreen');
    box.innerHTML = `<div class="bootin"><div class="whohero"><h1>Enter your name</h1>
      <p class="muted">${L.length ? 'Pick yours below, or add it if you’re new. Pre-check ticks, notes, code rules and saved audits say who did what.' : 'Nobody has added their name to this workbook yet. Add yours to start. Pre-check ticks, notes, code rules and saved audits say who did what.'}</p></div>
      ${L.length ? `<div class="wholist" role="group" aria-label="People on this workbook">${L.map((u) => `<button type="button" class="whob" data-who="${esc(u.name)}">${esc(u.name)}${u.here ? '<span class="tag">On this computer</span>' : ''}</button>`).join('')}</div>` : ''}
      <details class="whonew"${L.length ? '' : ' open'}><summary>${L.length ? 'I’m not on the list' : 'Add your name'}</summary>
        <label>Your name<input type="text" id="whoNew" autocomplete="off" spellcheck="false" maxlength="30"></label><p class="hint">Usually your first name and last initial.</p>
        <div class="actions"><button type="button" class="primary" id="btnWhoAdd">Add me and start</button></div></details>
      ${adminName ? `<div class="actions"><button type="button" class="link" id="btnWhoStay">Stay as ${esc(adminName)}</button></div>` : ''}</div>`;
    whoPicking = true; box.hidden = false;
    const f = L.length ? box.querySelector('.whob') : $('whoNew'); if (f) f.focus();
  }
  function pickWho(name, typed) {
    const n = W.cleanName(name); if (!n) return;
    const had = whoUsers.find((u) => W.userKey(u.name) === W.userKey(n));
    adminName = had ? had.name : n; whoPicking = false;
    if (!had) whoUsers = W.addUser(whoUsers, n, '').users;
    whoHere = [adminName].concat(whoHere.filter((x) => W.userKey(x) !== W.userKey(adminName)));
    $('whoScreen').hidden = true; renderWho();
    if (inOffice) toPane({ type: 'who-pick', name: adminName, typed: !!typed });
    else { try { localStorage.setItem(NAME_KEY, adminName); } catch (e) { /* storage blocked */ } }
    if (!$('detail').hidden && detailKey) renderDetail();
  }
  $('whoScreen').addEventListener('click', (e) => {
    const b = e.target.closest('button'); if (!b) return;
    if (b.dataset.who) pickWho(b.dataset.who);
    else if (b.id === 'btnWhoAdd') { const v = W.cleanName($('whoNew').value); if (v) pickWho(v, true); else $('whoNew').focus(); }
    else if (b.id === 'btnWhoStay') { whoPicking = false; $('whoScreen').hidden = true; }
  });
  $('whoScreen').addEventListener('keydown', (e) => { if (e.key === 'Enter' && e.target.id === 'whoNew') { e.preventDefault(); $('btnWhoAdd').click(); } });
  $('btnDSwitch').addEventListener('click', showWho);
  document.addEventListener('click', (e) => { if (e.target.closest('[data-who-switch]')) showWho(); });
  const stamp = () => { const now = new Date(); return `${now.getMonth() + 1}/${now.getDate()}/${now.getFullYear()} ${now.toLocaleTimeString('en-US', { hour: 'numeric', minute: '2-digit' })}`; };
  const detailRow = () => rows.find((x) => keyOf(x) === detailKey) || rows.find((x) => `ref:${x['Sohar Ref']}` === detailKey);
  /** The admin's name, or a notice and null when none is picked. */
  function byOrAsk() {
    if (adminName) return adminName;
    notice('Enter your name first. It is saved with each tick and note.', false);
    showWho();
    return null;
  }
  $('detail').addEventListener('change', (e) => {
    const c = e.target.closest('input[data-pc]');
    if (!c || !detailKey) return;
    const r = detailRow(), v = r && (visits[String(r['Per Nbr'] || '')] || [])[+c.dataset.pc];
    const it = v && v.items.find((x) => x.id === c.dataset.pcItem);
    if (!it) return;
    const by = byOrAsk();
    if (!by) { c.checked = !c.checked; return; }
    Object.assign(it, { done: c.checked, source: 'Marked here', when: stamp(), by });
    toPane({ type: 'precheck', key: v.key, lasfir: v.lasfir || name(r), date: v.date, time: v.time, item: it.id, done: c.checked, by });
    renderDetail(`input[data-pc="${c.dataset.pc}"][data-pc-item="${CSS.escape(it.id)}"]`); // badges and action items follow
    renderPrep(); renderWorklist(); // the list pills follow
  });
  // How a code counts for the payer (Visits section): saved by the pane on Estimate Defaults; the new fee data comes back
  // as a fee-update and the view redraws.
  $('detail').addEventListener('change', (e) => {
    const s = e.target.closest('select[data-crule]');
    if (!s || !detailKey) return;
    const r = detailRow(), fx = r && fees && fees.contexts ? fees.contexts[String(r['Per Nbr'] || '')] : null;
    if (!fx || !fx.ruleKey) return;
    const by = byOrAsk();
    if (!by) { renderDetail(); return; }
    notice(`Saving how ${s.dataset.crule} counts for ${ruleScope(fx)}…`, true);
    toPane({ type: 'fee-code-rule', ruleKey: fx.ruleKey, plan: fx.rulePlan || '', code: s.dataset.crule, cls: s.value, by });
  });
  function addNote() {
    const r = detailRow(), input = $('pnText');
    const k = r && keyOf(r), text = input ? input.value.replace(/\s+/g, ' ').trim() : '';
    if (!k || !text) return;
    const by = byOrAsk();
    if (!by) return;
    const n = { note: text.slice(0, REC.NOTE_MAX), by, when: stamp(), visit: '' };
    notes[k] = [n, ...(notes[k] || [])];
    input.value = '';
    const none = $('pnNone'); if (none) none.remove();
    $('pnList').insertAdjacentHTML('afterbegin', noteLine(n));
    toPane({ type: 'precheck-note', key: k, lasfir: name(r), note: n.note, by });
  }
  $('detail').addEventListener('click', (e) => {
    if (e.target.closest('#pnAdd')) { addNote(); return; }
    if (e.target.closest('#fnAdd')) { addFinancialNote(); return; }
    if (e.target.closest('#btnHide')) { hideDetail(); return; }
    const b = e.target.closest('[data-sec],[data-step],[data-vopen],[data-tl],[data-todo]');
    if (!b || !detailKey) return;
    const u = uiOf(detailKey);
    if (b.dataset.sec) { sec = b.dataset.sec; renderDetail(`.pv-nav [data-sec="${sec}"]`); $('pvMain').scrollTop = 0; return; }
    if (b.dataset.step) {
      const dk = order[(order.indexOf(detailDk) + +b.dataset.step + order.length) % order.length];
      if (dk) { showDetail(dk); const s = $('detail').querySelector(`[data-step="${b.dataset.step}"]`); if (s) s.focus(); }
      return;
    }
    if (b.dataset.vopen != null) { u.open = u.open === +b.dataset.vopen ? -1 : +b.dataset.vopen; renderDetail(`[data-vopen="${b.dataset.vopen}"]`); return; }
    if (b.dataset.tl) { u.sel = u.sel === b.dataset.tl ? '' : b.dataset.tl; renderDetail(`[data-tl="${CSS.escape(b.dataset.tl)}"]`); return; }
    if (b.dataset.todo) { u.todoOpen = !u.todoOpen; renderDetail('[data-todo]'); }
  });
  // Ctrl+Enter adds the note (Enter makes a new line in the box).
  $('detail').addEventListener('keydown', (e) => { if (e.key === 'Enter' && (e.ctrlKey || e.metaKey) && e.target.id === 'pnText') { e.preventDefault(); addNote(); } });

  // ---------- patient responsibility calculator (v0.20; the West Coast calculator's math, pre-filled from Sohar) ----------
  // Shown when the pane sends fee data (Config "Fee estimates" On). estOver: the open panel's inputs and codes.
  const money2 = (n) => (n == null ? '—' : F.usd(n));
  function renderFeeBar() {
    const bar = $('feeBar');
    document.querySelectorAll('.feecol').forEach((th) => { th.hidden = !fees; });
    bar.hidden = !fees;
    if (!fees) return;
    const st = fees.status || {};
    $('feeState').innerHTML = `${esc(st.text || 'No fee schedule uploaded yet.')}${st.warn ? ` <b class="warn-text">${esc(st.warn)}</b>` : ''}`;
  }
  /** Default estimate (codes and toggles as saved) for the Benefits table. */
  function estimateFor(per, over) {
    const ctx = fees && fees.contexts ? fees.contexts[per] : null;
    return ctx ? { ctx, e: F.estimatePatient(ctx, fees.tables, over || null) } : null;
  }
  function estCells(per) {
    const x = estimateFor(per);
    if (!x) return '<td class="hint">—</td><td class="hint">—</td>';
    const { e } = x;
    if (!e.md && !e.np) return `<td class="hint" colspan="2" title="${esc(e.flags.join('; '))}">${esc(e.flags[0] || 'No estimate')}</td>`;
    const cell = (est) => { const p = F.partialNote(est); return `<td${p ? ` title="${esc(p)}"` : ''}>${esc(money2(est && est.patient))}${p ? ` <span class="hint">${esc(p)}</span>` : ''}</td>`; };
    return `${cell(e.md)}${cell(e.np)}`;
  }
  /** The calculator panel in the patient record: plan, benefits and codes pre-filled, all editable; MD and NP results. */
  function renderEstimatePanel(per, row) {
    const box = $('estPanel');
    if (!box) return;
    const ctx = fees && fees.contexts ? fees.contexts[per] : null;
    if (!ctx) {
      box.innerHTML = `<h3>Patient responsibility calculator</h3><p class="hint">${fees.status && fees.status.loaded ? 'No estimate: no verification with benefits for this patient.' : 'Drop the fee schedule or the West Coast Patient Responsibility Calculator on the Benefits tab first.'}</p>`;
      return;
    }
    if (!estOver || estOver.per !== per) estOver = { per, row: row || estOver?.row || {}, inputs: F.calcInputs(ctx, row), codes: (ctx.codes || []).map((c) => ({ ...c, coins: '' })), service: '', visits: 1, start: 'now' };
    const b = estOver.inputs;
    const opt = (list, v) => list.map(([k, l]) => `<option value="${esc(k)}"${k === v ? ' selected' : ''}>${esc(l)}</option>`).join('');
    const numIn = (k, label) => `<label>${label}<input type="number" min="0" step="any" data-cin="${k}" value="${esc(b[k])}"></label>`;
    const med = b.planType === 'medicare';
    box.innerHTML = `<h3>Patient responsibility calculator <span class="hint">next visit${ctx.appt ? ` ${esc(ctx.appt)}` : ''}${ctx.event ? ` · ${esc(ctx.event)}` : ''} · not a guarantee</span></h3>
      <p class="hint">${esc([ctx.telehealth ? `Telehealth: home clinic ${ctx.home || 'unknown'}` : ctx.location, ctx.tab ? `fee tab ${ctx.tab}` : '', ctx.payer ? `${ctx.payer} (${ctx.payerSource})` : '', ctx.codeKeyword ? `codes from "${ctx.codeKeyword}"${ctx.codeNote ? `: ${ctx.codeNote}` : ''}` : ''].filter(Boolean).join(' · '))}</p>
      <div class="filters calcgrid">
        <label>Plan type<select data-cin="planType">${opt(F.CALC_PLANS, b.planType)}</select></label>
        <label>Network<select data-cin="network">${opt([['in', 'In-network'], ['out', 'Out-of-network']], b.network)}</select></label>
        <label>How does this plan charge the patient?<select data-cin="mode"${b.planType === 'self_pay' ? ' disabled' : ''}>${opt(F.CALC_MODES, b.mode)}</select></label>
      </div>
      ${med ? `<div class="filters"><label class="inline"><input type="checkbox" data-cin="secCoins"${b.secCoins ? ' checked' : ''}> Secondary / Medigap covers coinsurance (also zeroes any copay)</label>
        <label class="inline"><input type="checkbox" data-cin="secDed"${b.secDed ? ' checked' : ''}> Secondary also covers the deductible</label></div>` : ''}
      <div class="filters calcgrid${b.planType === 'self_pay' ? ' off' : ''}">${numIn('deductible', 'Annual deductible ($)')}${numIn('deductibleMet', 'Deductible met so far ($)')}${numIn('coins', 'Coinsurance, patient pays (%)')}
        ${numIn('copay', 'Copay per visit ($)')}${numIn('oopMax', 'OOP max ($, 0 = none)')}${numIn('oopMet', 'OOP met so far ($)')}</div>
      <p class="hint">Pre-filled from Sohar${b.missing.length ? `; not returned: ${esc(b.missing.join(', '))} (counted as $0)` : ''}. ${ctx.feePayer ? `A change to "How does this plan charge" is remembered for ${esc(ctx.feePayer)} (Estimate Defaults sheet); other changes are for this estimate only.` : 'No fee payer column is mapped for this patient, so changes are for this estimate only and are not remembered.'}</p>
      ${serviceHtml(ctx)}
      <div class="estcodes">${estOver.codes.map((c, i) => `<span class="estcode"><input data-ecode="${i}" value="${esc(c.code)}" aria-label="Code ${i + 1}" maxlength="8"> x <input data-eunits="${i}" type="number" min="1" step="1" value="${esc(c.units)}" aria-label="Units for code ${i + 1}">
        <input data-ecoins="${i}" type="number" min="0" max="100" step="any" value="${esc(c.coins)}" placeholder="coins %" aria-label="Coinsurance % for code ${i + 1} (blank: the plan's)"> ${ruleSelect(ctx, c, i)} <button class="link" data-edel="${i}" aria-label="Remove code ${i + 1}">Remove</button></span>`).join('')}
        <button class="small" data-eadd="1">Add code</button> <button class="link" data-ereset="1">Reset</button></div>
      <div id="estResults"></div>`;
    renderEstimateResults();
  }
  function renderEstimateResults() {
    const out = $('estResults');
    if (!out || !estOver) return;
    const ctx = fees && fees.contexts ? fees.contexts[estOver.per] : null;
    if (!ctx) { out.innerHTML = ''; return; }
    const b = startInputs(estOver.inputs);
    const codes = calcCodes(estOver.codes);
    if (estOver.visits > 1) { out.innerHTML = seriesHtml(F.calcSeries(ctx, fees.tables, b, codes, estOver.visits), b); return; }
    const e = F.calcPatient(ctx, fees.tables, b, codes);
    const col = (lbl, est) => `<div class="estcol"><h4>${lbl}: ${esc(est && est.patient != null ? F.usd(est.patient) : '—')}</h4>${est ? `<ul class="estlines">${F.calcText(est, b).map((t) => `<li>${esc(t)}</li>`).join('')}</ul>` : ''}</div>`;
    out.innerHTML = `${e.flags.length ? `<ul class="pc-items">${e.flags.map((f) => `<li class="sev-medium">${esc(f)}</li>`).join('')}</ul>` : ''}
      ${e.basis ? `<p class="hint">${esc(e.basis)}</p>` : ''}
      ${e.md || e.np ? `<div class="estcols">${e.same ? col(b.planType === 'self_pay' ? 'Self pay' : 'MD and NP', e.md) : `${col('MD', e.md)}${col('NP', e.np)}`}</div>` : ''}`;
  }
  // ----- pricing services not yet booked (v0.23) -----
  // A service from Estimate Codes (or typed codes), repeated over a number of future visits, from today's benefits or
  // from where the booked visits leave them (the projection). Each code counts by its saved rule unless one is picked.
  /** Estimate Codes rows that have codes (interventions are "none"): [{i, label, codes}]. */
  const pricedServices = () => ((fees && fees.codeRows) || []).map((r, i) => ({ i, r, p: F.parseCodeList(r.Codes) }))
    .filter((x) => !x.p.none && x.p.codes.length).map((x) => ({ i: x.i, label: `${x.r['Event keyword']} (${x.p.codes.map((c) => `${c.code}${c.units > 1 ? ` x${c.units}` : ''}`).join(' + ')})`, codes: x.p.codes }));
  function serviceHtml(ctx) {
    const opts = pricedServices();
    return `<div class="filters calcgrid">
        <label>Service<select data-esvc="1"><option value=""${estOver.service === '' ? ' selected' : ''}>${esc(ctx.event ? `Booked: ${ctx.event}` : 'Codes below')}</option>
          ${opts.map((o) => `<option value="${o.i}"${String(o.i) === String(estOver.service) ? ' selected' : ''}>${esc(o.label)}</option>`).join('')}</select></label>
        <label>Visits<input type="number" min="1" max="52" step="1" data-evisits="1" value="${esc(estOver.visits)}"></label>
        <label>Start from<select data-estart="1"><option value="now"${estOver.start === 'now' ? ' selected' : ''}>Today's benefits</option>
          <option value="booked"${estOver.start === 'booked' ? ' selected' : ''}>After the booked visits (projection)</option></select></label>
      </div>`;
  }
  /** The rule picker on a code row: the saved rule (or the plan's charge mode), or a class for this estimate. */
  function ruleSelect(ctx, c, i) {
    const saved = (ctx.codeRules || {})[String(c.code || '').toUpperCase()];
    const cur = c.cls == null ? 'saved' : c.cls;
    const savedLabel = saved ? `Saved: ${F.ruleLabel(saved)}` : 'Plan charge mode';
    const save = ctx.ruleKey && c.code && ((cur !== 'saved' && cur !== 'mode') || (cur === 'mode' && saved))
      ? ` <button class="link" data-erulesave="${i}">${cur === 'mode' ? `Clear the saved rule for ${esc(ruleScope(ctx))}` : `Save for ${esc(ruleScope(ctx))}`}</button>` : '';
    return `<select data-erule="${i}" aria-label="How code ${i + 1} counts"><option value="saved"${cur === 'saved' ? ' selected' : ''}>${esc(savedLabel)}</option>
      ${saved ? `<option value="mode"${cur === 'mode' ? ' selected' : ''}>Plan charge mode</option>` : ''}
      ${F.CODE_CLASSES.map((k) => `<option value="${k.id}"${cur === k.id ? ' selected' : ''}>${esc(k.label)}</option>`).join('')}</select>${save}`;
  }
  /** The panel's codes for fees.js: rule undefined = the saved rule, '' = the plan's charge mode, else the class's toggles. */
  const calcCodes = (codes) => codes.map((c) => ({ ...c, rule: c.cls == null ? undefined : c.cls === 'mode' ? '' : (F.CODE_CLASSES.find((k) => k.id === c.cls) || {}).toggles }));
  /** The inputs, moved past the booked visits when "After the booked visits" is picked. */
  function startInputs(b) {
    if (estOver.start !== 'booked') return b;
    const c = detailKey ? patientCtx(detailKey) : null, p = c && c.proj;
    if (!p) return b;
    const add = (v, a) => (v === '' || v == null ? v : Math.round((Number(v) + (a || 0)) * 100) / 100);
    return { ...b, deductibleMet: add(b.deductibleMet, p.ded && p.ded.applied), oopMet: add(b.oopMet, p.oop && p.oop.applied) };
  }
  function seriesHtml(sr, b) {
    if (!sr.md && !sr.np) return `${sr.flags.length ? `<ul class="pc-items">${sr.flags.map((f) => `<li class="sev-medium">${esc(f)}</li>`).join('')}</ul>` : ''}`;
    const lv = (label, x) => {
      if (!x || x.none) return `<div class="estcol"><h4>${esc(label)}: —</h4><p class="hint">${esc((x && x.none) || 'No estimate')}</p></div>`;
      return `<div class="estcol"><h4>${esc(label)}: ${esc(F.usd(x.total))} over ${x.visits.length} visit${x.visits.length === 1 ? '' : 's'}</h4>
        <ul class="estlines">${x.visits.map((v) => `<li>Visit ${v.n}: ${esc(F.usd(v.patient))}${v.towardDeductible ? ` (${esc(F.usd(v.towardDeductible))} toward the deductible)` : ''}</li>`).join('')}</ul>
        <p class="hint">${esc([!(Number(b.deductible) > 0) ? 'No deductible' : x.dedAlready ? 'Deductible already met' : x.dedAt ? `Deductible met at visit ${x.dedAt}` : 'Deductible not met by these visits',
          !(Number(b.oopMax) > 0) ? 'No OOP max' : x.oopAlready ? 'OOP max already met' : x.oopAt ? `OOP max met at visit ${x.oopAt}` : 'OOP max not met by these visits'].join(' · '))}.</p></div>`;
    };
    return `${sr.flags.length ? `<ul class="pc-items">${sr.flags.map((f) => `<li class="sev-medium">${esc(f)}</li>`).join('')}</ul>` : ''}
      ${sr.basis ? `<p class="hint">${esc(sr.basis)}${estOver.start === 'booked' ? ' · starting after the booked visits' : ''}</p>` : ''}
      <div class="estcols">${sr.same ? lv(b.planType === 'self_pay' ? 'Self pay' : 'MD and NP', sr.md) : `${lv('MD', sr.md)}${lv('NP', sr.np)}`}</div>`;
  }
  $('detail').addEventListener('change', (e) => {
    const t = e.target;
    if (!estOver || !t.closest || !t.closest('#estPanel')) return;
    const ctx = fees && fees.contexts ? fees.contexts[estOver.per] : null;
    if (!ctx) return;
    if (t.dataset.esvc) {
      estOver.service = t.value;
      const svc = pricedServices().find((o) => String(o.i) === t.value);
      estOver.codes = (svc ? svc.codes : ctx.codes || []).map((c) => ({ ...c, coins: '' }));
      renderEstimatePanel(estOver.per, estOver.row);
    } else if (t.dataset.evisits) { estOver.visits = Math.max(1, Math.min(52, Math.floor(Number(t.value) || 1))); renderEstimateResults(); }
    else if (t.dataset.estart) { estOver.start = t.value; renderEstimateResults(); }
    else if (t.dataset.erule != null) {
      const c = estOver.codes[+t.dataset.erule];
      if (c) c.cls = t.value === 'saved' ? undefined : t.value;
      renderEstimatePanel(estOver.per, estOver.row);
    }
  });
  $('detail').addEventListener('click', (e) => {
    const b = e.target.closest('[data-erulesave]');
    if (!b || !estOver) return;
    const ctx = fees && fees.contexts ? fees.contexts[estOver.per] : null, c = estOver.codes[+b.dataset.erulesave];
    if (!ctx || !c || !ctx.ruleKey) return;
    const by = byOrAsk();
    if (!by) return;
    const cls = c.cls === 'mode' ? '' : c.cls;
    c.cls = undefined; // after the save, the saved rule is this one
    notice(`Saving how ${c.code} counts for ${ruleScope(ctx)}…`, true);
    toPane({ type: 'fee-code-rule', ruleKey: ctx.ruleKey, plan: ctx.rulePlan || '', code: String(c.code).toUpperCase(), cls, by });
  });
  function refreshEstimate() {
    const p = $('estPanel');
    if (!p || $('detail').hidden) return;
    if (!fees) { p.remove(); return; }
    // New fee data (an upload or saved defaults): what staff typed in the open panel is kept; rates follow the new data.
    const keep = estOver && estOver.per === p.dataset.per ? estOver : null;
    estOver = keep;
    renderEstimatePanel(p.dataset.per, keep ? keep.row : null);
  }
  // Plan type presets, as on the calculator page: Medicare 20% after the deductible; Medicaid and VA copay only.
  function planPreset(b) {
    if (b.planType !== 'medicare') { b.secCoins = false; b.secDed = false; }
    if (b.planType === 'medicare') { b.mode = 'ded_coins'; b.coins = 20; }
    if (b.planType === 'medicaid' || b.planType === 'va') { b.mode = 'copay_only'; b.coins = 0; b.deductible = 0; }
  }
  $('detail').addEventListener('input', (e) => {
    const c = e.target.closest('[data-ecode],[data-eunits],[data-ecoins],input[data-cin]');
    if (!c || !estOver) return;
    if (c.dataset.cin) {
      if (c.type === 'checkbox') return; // change event
      estOver.inputs[c.dataset.cin] = c.value === '' ? '' : Math.max(0, Number(c.value) || 0);
      renderEstimateResults();
      return;
    }
    const i = +(c.dataset.ecode ?? c.dataset.eunits ?? c.dataset.ecoins);
    if (!estOver.codes[i]) return;
    if (c.dataset.ecode != null) estOver.codes[i].code = c.value.trim().toUpperCase();
    else if (c.dataset.eunits != null) estOver.codes[i].units = Math.max(1, Number(c.value) || 1);
    else estOver.codes[i].coins = c.value;
    renderEstimateResults();
  });
  $('detail').addEventListener('change', (e) => {
    const s = e.target.closest('select[data-cin],input[type=checkbox][data-cin]');
    if (!s || !estOver) return;
    const k = s.dataset.cin, b = estOver.inputs;
    b[k] = s.type === 'checkbox' ? s.checked : s.value;
    if (k === 'planType') { planPreset(b); renderEstimatePanel(estOver.per, estOver.row); return; }
    if (k === 'mode') {
      // Only the charge mode is remembered, as the matching Estimate Defaults toggles, so the Benefits table agrees.
      const ctx = fees && fees.contexts ? fees.contexts[estOver.per] : null;
      if (ctx && ctx.feePayer) toPane({ type: 'fee-defaults', feePayer: ctx.feePayer, toggles: F.CALC_MODE_TOGGLES[s.value], by: adminName });
    }
    renderEstimateResults();
  });
  $('detail').addEventListener('click', (e) => {
    const b = e.target.closest('[data-eadd],[data-edel],[data-ereset]');
    if (!b || !estOver) return;
    const { per, row } = estOver;
    if (b.dataset.eadd) estOver.codes.push({ code: '', units: 1, coins: '' });
    else if (b.dataset.edel != null) estOver.codes.splice(+b.dataset.edel, 1);
    else estOver = null;
    renderEstimatePanel(per, row);
  });
  async function uploadFee(files) {
    const f = files && files[0];
    if (!f) return;
    if (/\.html?$/i.test(f.name)) {
      // The West Coast Patient Responsibility Calculator (v0.20): its built-in rates complete the saved schedule.
      try {
        const html = await f.text();
        if (!F.isCalculatorHtml(html)) { notice(`${f.name} has no built-in fee schedule. Drop the West Coast Patient Responsibility Calculator, or the fee schedule .xlsx.`, false); return; }
        $('feeState').textContent = `Sending ${f.name} to Excel…`;
        toPane({ type: 'fee-upload', name: f.name, html });
      } catch (e) { notice(e.message, false); }
      return;
    }
    if (!/\.xls[xm]$/i.test(f.name)) { notice(`${f.name} is not an .xlsx or .html file. Drop the fee schedule workbook or the West Coast Patient Responsibility Calculator.`, false); return; }
    try {
      const [file] = await readFiles([f]);
      $('feeState').textContent = `Sending ${f.name} to Excel…`;
      toPane({ type: 'fee-upload', name: file.name, base64: file.base64 });
    } catch (e) { notice(e.message, false); }
  }

  // ---------- clinic lists (v0.12) ----------
  const cSame = (a, b) => String(a || '').trim().toLowerCase() === String(b || '').trim().toLowerCase();
  function clinicFiltered() {
    const all = (clinic && clinic.rows) || [];
    const loc = $('cLoc').value, show = $('cShow').value;
    return all.filter((r) => (!loc || cSame(r.Location, loc))
      && (!show || (show === 'flagged' ? !!String(r['Review Items'] || '').trim() : show === 'skipped' ? !!r['Verification Skipped'] && !r['Re-verify Anyway']
        : show === 'asked' ? !!r['Re-verify Anyway'] : show === 'guar' ? !!r['Found Via Guarantor'] : true)));
  }
  function renderClinicLists() {
    const all = (clinic && clinic.rows) || [];
    const locs = [...new Set(all.map((r) => String(r.Location || '').trim()).filter(Boolean))].sort();
    const keep = $('cLoc').value;
    $('cLoc').innerHTML = '<option value="">All locations</option>' + locs.map((l) => `<option>${esc(l)}</option>`).join('');
    $('cLoc').value = locs.includes(keep) ? keep : '';
    const list = clinicFiltered();
    $('cShown').textContent = clinic ? `Showing ${list.length} of ${all.length}${clinic.runDate ? `, run ${clinic.runDate}` : ''}` : 'Upload the NextGen report in the pane first.';
    for (const id of ['btnCFile', 'btnCttFile']) { $(id).disabled = !$('cLoc').value; $(id).title = $('cLoc').value ? '' : 'Pick a clinic first'; }
    $('cTbl').querySelector('tbody').innerHTML = list.map((r) => `<tr>
      ${cell([r['Next Appt'], r['Next Time']].filter(Boolean).join(' '))}${cell(r.Location)}<td><b>${esc(name(r))}</b></td>${cell(idText(r))}
      <td>${esc(r['Next Event'])}<br><span class="hint">${esc(r['Next Provider'])}</span></td>
      <td>${esc(r['Primary Payer'] || 'None on file')}${r['Choose in NextGen'] ? `<br><span class="hint">NextGen: ${esc(r['Choose in NextGen'])}</span>` : ''}</td>
      <td>${esc(r['Sohar Status'])}${r.Plan ? `<br><span class="hint">${esc(r.Plan)}</span>` : ''}</td>
      <td class="pillc">${pillsHtml(r)}</td>
      <td>${r['Verification Skipped'] ? `${esc(r['Verification Skipped'])}<br><span class="hint">next check ${esc(r['Next Check'])}${r['Re-verify Anyway'] ? ' · re-verify asked' : ''}</span>` : r['Re-verify Anyway'] ? 'Re-verify asked' : ''}</td>
      <td>${esc(r['Benefit Flag'])}${r.Copay !== '' && r.Copay != null ? `<br><span class="hint">Copay ${esc(r.Copay)}</span>` : ''}</td></tr>`).join('')
      || `<tr><td colspan="10" class="hint">${all.length ? 'No one matches these filters.' : 'No patients with an upcoming visit yet.'}</td></tr>`;
  }
  /** Lists for export from the Clinic lists and Payer learning tabs (as shown, after the filters). */
  function listFor(kind) {
    const loc = $('cLoc').value;
    const tag = loc ? ` - ${loc.replace(/[\\/:*?"<>|]/g, '-')}` : '';
    if (kind === 'clinicList') return { name: C.fileName('clinicList').replace(/ (\d{4})/, `${tag} $1`), cols: R.CLINIC_COLS, data: clinicFiltered() };
    if (kind === 'clinicFlags') {
      const keys = new Set(clinicFiltered().map(keyOf));
      return { name: C.fileName('clinicFlags').replace(/ (\d{4})/, `${tag} $1`), cols: R.CLINIC_REVIEW_COLS, data: ((clinic && clinic.review) || []).filter((r) => keys.has(String(r.MRN || C.perKey(r['Per Nbr'])))) };
    }
    if (kind === 'skipped') return { name: C.fileName('skipped').replace(/ (\d{4})/, `${tag} $1`), cols: skipCols, data: skipped.filter((r) => !loc || cSame(r.Location, loc)) };
    if (kind === 'metrics') return { name: C.fileName('metrics'), cols: C.PAYER_METRIC_COLS, data: (learning && learning.metrics) || [] };
    if (kind === 'themes') return { name: C.fileName('themes'), cols: C.GUARANTOR_THEME_COLS, data: (learning && learning.themes) || [] };
    return { name: kind, cols: [], data: [] };
  }

  // ---------- payer learning (v0.12) ----------
  function tableInto(id, cols, data, empty) {
    const t = $(id);
    t.querySelector('thead').innerHTML = `<tr>${cols.map((c) => `<th>${esc(c)}</th>`).join('')}</tr>`;
    t.querySelector('tbody').innerHTML = data.length ? data.map((r) => `<tr>${cols.map((c) => cell(C.cellOf(r, c))).join('')}</tr>`).join('') : `<tr><td colspan="${cols.length}" class="hint">${esc(empty)}</td></tr>`;
  }
  function renderLearning() {
    const L = learning || {};
    const t = L.totals;
    $('lUnm').textContent = t ? t.unmappedAppts : 0;
    $('lFail').textContent = t ? t.failedAppts : 0;
    $('lTest').textContent = t && t.testsBack ? `${Math.round((100 * t.testsEligible) / t.testsBack)}%` : '—';
    $('lRec').textContent = t ? t.recurring : 0;
    tableInto('lMetrics', C.PAYER_METRIC_COLS, L.metrics || [], 'No unmapped or failed payers in this report.');
    const sum = C.payerTestSummary(L.tests || []);
    const testRows = [];
    for (const v of sum.values()) for (const c of v.candidates) testRows.push({ name: v.name, payer: `${c.payerName || c.payerId} (${c.payerId})${v.suggestion && v.suggestion.payerId === c.payerId ? ' · suggested' : ''}`, sent: c.sent, back: c.back, eligible: c.eligible });
    $('lTests').querySelector('tbody').innerHTML = testRows.length ? testRows.map((r) => `<tr>${cell(r.name)}${cell(r.payer)}${cell(r.sent)}${cell(r.back)}${cell(r.eligible)}</tr>`).join('') : '<tr><td colspan="5" class="hint">No payer tests yet. Config "Payer tests" = On sends them; the file is on the Upload &amp; save tab.</td></tr>';
    $('lTestNote').textContent = (L.payerTestRows || []).length ? `${L.payerTestRows.length} test check${L.payerTestRows.length === 1 ? '' : 's'} ready to send (Upload & save).` : 'Each test is one Sohar check: the same member ID under a similar Sohar payer.';
    const mp = L.mapping || [];
    $('lMapNote').textContent = mp.length ? `${mp.length} patient${mp.length === 1 ? '' : 's'} on the payer mapping discovery file (member ID sent so Sohar can name the payer). Save it on the Upload & save tab.` : 'No patients need the payer mapping discovery in this build.';
    tableInto('lThemes', C.GUARANTOR_THEME_COLS, L.themes || [], 'No guarantor searches back yet.');
    tableInto('lRows', C.PAYER_LEARNING_COLS, L.rows || [], 'Nothing learned yet.');
  }
  function renderGuarantorCall() {
    const n = guarantor.count || 0;
    $('guarCall').hidden = !n;
    if (n) $('guarText').textContent = `${n} patient${n === 1 ? '' : 's'} without results ${n === 1 ? 'has a guarantor' : 'have guarantors'}. Resubmit with the guarantor as the subscriber?${guarantor.noDob ? ` ${guarantor.noDob} wait for a guarantor DOB in the NextGen report.` : ''}`;
  }

  function queueClass(q) { return { 'Action needed': 'act', Unmatched: 'unm', Pending: 'pen', Clear: 'clr' }[q] || ''; }

  // ---------- tabs ----------
  function showTab(name) {
    tab = name;
    document.querySelectorAll('[data-tab]').forEach((b) => b.setAttribute('aria-selected', String(b.dataset.tab === name)));
    document.querySelectorAll('[data-panel]').forEach((p) => { p.hidden = p.dataset.panel !== name; });
    const tb = document.querySelector(`[data-tab="${name}"]`);
    $('vTitle').textContent = tb ? tb.firstChild.textContent.trim() : '';
    $('vSub').hidden = name !== 'prep';
    $('vNote').textContent = name === 'prep' || name === 'worklist' || name === 'benefits'
      ? `${new Date().toLocaleDateString('en-US', { weekday: 'long', month: 'long', day: 'numeric' })} · select a patient to open their record` : '';
    $('sharedFilters').hidden = name === 'upload' || name === 'import' || name === 'config' || name === 'clinic' || name === 'learning' || name === 'tickets';
    hideDetail(); renderLookupBar();
  }

  // ---------- v0.33: patient lookup (Brendan, 12/8): anyone, from every Sohar check on file; the pane searches ----------
  let lookup = { q: '', matches: null, busy: false, open: false };
  const mrnOf = (r) => String((r && r.MRN) ?? '').trim().replace(/^0+/, '');
  const lookupable = (q) => /^\d+$/.test(q) || /^[A-Za-z,]{3,}$/.test(q.replace(/\s+/g, ''));
  /** Under the search box: an offer to search all history, then what it found. */
  function renderLookupBar() {
    const bar = $('lookupBar');
    if (!bar) return;
    const q = $('fText').value.trim();
    if (!q || !lookupable(q) || $('sharedFilters').hidden) { bar.hidden = true; return; }
    bar.hidden = false;
    if (lookup.q === q && lookup.busy) { bar.innerHTML = `<p class="hint">Searching every Sohar check on file for “${esc(q)}”…</p>`; return; }
    if (lookup.q === q && lookup.matches) {
      bar.innerHTML = !lookup.matches.length ? `<p class="hint">No Sohar checks on file for “${esc(q)}”.</p>`
        : `<p class="hint">Every Sohar check on file for “${esc(q)}”${lookup.matches.length >= 25 ? ' (first 25)' : ''}:</p><div class="lookup-hits">${lookup.matches.map((m) => `<button type="button" class="lookup-hit" data-lookup="${esc(m.mrn)}"><b>${esc(m.lasfir || '—')}</b> <span class="hint">MRN ${esc(m.mrn)} · ${m.count} check${m.count === 1 ? '' : 's'}${m.latest ? ` · latest ${esc(sd(m.latest))}` : ''}</span> ${m.onList ? tag('green', 'On the list') : tag('grey', 'Not on the list')}</button>`).join('')}</div>`;
      return;
    }
    bar.innerHTML = `<button type="button" class="link" id="btnLookupAll">Search every Sohar check on file for “${esc(q)}”, patients not on the current list too</button>`;
  }
  function startLookup(q, open) {
    q = String(q || '').trim();
    if (!lookupable(q)) return;
    if (open && $('fText').value.trim() !== q) { $('fText').value = q; render(); }
    lookup = { q, matches: null, busy: true, open: !!open };
    renderLookupBar();
    if (inOffice) toPane({ type: 'lookup', q });
    else gotLookup({ q, matches: REC.lookupHistory(q, { history: checks.history, patient: checks.patient }).map((m) => ({ ...m, onList: rows.some((r) => mrnOf(r) === m.mrn) })) }); // demo: the checks already here
  }
  function gotLookup(m) {
    if (String(m.q || '').trim() !== lookup.q) return; // an older search
    lookup.matches = m.matches || []; lookup.busy = false;
    renderLookupBar();
    if (lookup.open) {
      const want = lookup.q.replace(/^0+/, '');
      const hit = lookup.matches.find((x) => x.mrn === want) || (lookup.matches.length === 1 ? lookup.matches[0] : null);
      if (hit) openLookup(hit);
    }
  }
  /** A patient on the list opens their record; anyone else opens a history-only view (every check, one list per policy). */
  function openLookup(m) {
    const r = rows.find((x) => mrnOf(x) === m.mrn);
    if (r) { showDetail(`${keyOf(r)}|${r['Sohar Ref'] || ''}`); return; }
    hideDetail();
    const tl = REC.policyTimeline(m.history, m.patient, m.mrn);
    const money = (v) => (v === '' || v == null ? '' : usd(v));
    const latest = tl.map((g) => { const x = g.rows[0];
      return `<tr><td><b>${esc(g.payer || 'Unknown payer')}</b>${g.policyKey ? `<br><span class="hint">${esc(g.payerId)} ending ${esc(g.last4 || '?')}</span>` : ''}</td><td>${esc(x['Sohar Status'] || '—')}</td><td>${esc(sd(x['Pulled At']) || '')}</td><td>${esc(x.Plan || '')}</td><td>${esc(money(x['Deductible Remaining']))}</td><td>${esc(money(x['OOP Remaining']))}</td></tr>`; }).join('');
    const box = $('detail');
    box.innerHTML = `<div class="pv pv-lookup">
      <aside class="pv-side" aria-label="Patient">
        <button type="button" class="pv-back" id="btnHide">← All patients</button>
        <div class="pv-who"><div class="pv-name"><h2 id="pvTitle">${esc(m.lasfir || 'Patient')}</h2><span class="pv-mrn">MRN ${esc(m.mrn)}</span></div>
          <div class="pv-pills">${tag('grey', 'Not on the current list')}</div></div>
      </aside>
      <div class="pv-main" role="region" aria-label="Sohar checks on file">
        <p class="hint">Not on the current appointment list, so there are no visits, tasks or estimates here. Every Sohar check on file: Verification History, the rotation and saved uploads.</p>
        ${tl.length ? `<section class="pv-card"><h4>Latest check per policy</h4><table class="watch"><thead><tr><th>Policy</th><th>Status</th><th>Checked</th><th>Plan</th><th>Deductible left</th><th>OOP left</th></tr></thead><tbody>${latest}</tbody></table></section>` : ''}
        ${checksByPolicyHtml(m.mrn, m) || '<p class="hint">No checks on file.</p>'}
      </div></div>`;
    box.setAttribute('role', 'dialog'); box.setAttribute('aria-modal', 'true'); box.setAttribute('aria-labelledby', 'pvTitle');
    box.hidden = false;
    if (!$('detailBackdrop')) { const bd = document.createElement('div'); bd.className = 'backdrop'; bd.id = 'detailBackdrop'; bd.addEventListener('click', hideDetail); document.body.append(bd); }
    fitDetail();
    $('btnHide').focus();
  }
  $('lookupBar').addEventListener('click', (e) => {
    if (e.target.closest('#btnLookupAll')) { startLookup($('fText').value.trim()); return; }
    const b = e.target.closest('[data-lookup]');
    const m = b && lookup.matches && lookup.matches.find((x) => x.mrn === b.dataset.lookup);
    if (m) openLookup(m);
  });

  // ---------- v0.31: Import and Config tabs (every workbook write goes to the pane) ----------
  let cfgData = null, daily = null, checks = { history: [], patient: [] };
  /** v0.31: every check of this patient, one list per policy (record.policyTimeline), newest first. */
  function checksByPolicyHtml(k, src) {
    const sr = src || checks;
    const tl = REC.policyTimeline(sr.history, sr.patient, k);
    if (!tl.length) return '';
    const row = (r) => `<div class="pv-pitem"><b>${esc(r.Kind || 'Check')}</b> · ${esc(sd(r['Pulled At']) || r['Pulled At'])} · ${esc(r['Sohar Status'] || '—')} <span class="hint">${esc(r.Source || '')}</span>${/^https:\/\//.test(r['Sohar Link'] || '') ? ` <a href="${esc(r['Sohar Link'])}" target="_blank" rel="noopener">Sohar</a>` : ''}</div>`;
    return `<section class="pv-card pv-prev"><h4>Checks by policy</h4>${tl.map((g, i) => `<details${i === 0 ? ' open' : ''}><summary><b>${esc(g.payer || 'Unknown payer')}</b> <span class="hint">${esc([g.policyKey ? `${g.payerId} ending ${g.last4 || '?'}` : '', `${g.rows.length} check${g.rows.length === 1 ? '' : 's'}`].filter(Boolean).join(' · '))}</span></summary>${g.rows.map(row).join('')}</details>`).join('')}</section>`;
  }
  function renderImportFs() {
    const d = $('dailyFs');
    if (d) {
      d.hidden = !(daily && daily.rows);
      d.innerHTML = daily && daily.rows ? `<p><b>Daily NextGen list</b>: ${esc(daily.rows.toLocaleString())} rows${daily.at ? `, refreshed ${esc(daily.at)}` : ''}. ${esc(daily.text || '')}</p>
        <button class="primary" id="btnDailyFs">Use the daily NextGen list</button>` : '';
    }
    const s = $('impSummary');
    if (s) {
      const ex = exportsData;
      s.innerHTML = ex ? `<p>${(ex.verification || []).length} verification row${(ex.verification || []).length === 1 ? '' : 's'}, ${(ex.discovery || []).length} discovery, ${(ex.flow || []).length} Flow row${(ex.flow || []).length === 1 ? '' : 's'} ready.${skipped.length ? ` ${skipped.length} skipped (already covered, or too early to re-verify).` : ''}</p>` : '<p class="hint">No report loaded yet.</p>';
    }
  }
  function payerItemHtml(it, i) {
    return `<div class="payer" data-pi="${i}"><div class="name">${esc(it.name)} <span class="n">(${it.n} patient${it.n === 1 ? '' : 's'})</span> <span class="conf ${it.needs ? 'low' : 'ok'}">${esc(it.label)}</span></div>
      <div class="guess">${it.guess ? `→ ${esc(it.guess)}` : '<span class="hint">No Sohar payer guessed</span>'}</div>
      ${it.evidence ? `<div class="hint ev">${esc(it.evidence)}</div>` : ''}${it.flag ? `<p class="warn">${esc(it.flag)}</p>` : ''}
      <div class="assign"><label>Sohar payer for ${esc(it.name)} <select data-pick="${i}"><option value="">Choose…</option>${it.choices.map((c, j) => `<option value="${j}">${esc(c.label)}</option>`).join('')}</select></label>
      <button class="small" data-pick-save="${i}" disabled>Save</button></div></div>`;
  }
  function renderConfigFs() {
    const box = $('cfgFs');
    if (!box || !window.SoharConfigUI) return;
    if (!cfgData) { box.innerHTML = '<p class="hint">Waiting for data from the pane…</p>'; return; }
    box.innerHTML = SoharConfigUI.html(cfgData.model, cfgData.look);
    const slot = box.querySelector('[data-cfg-payers]');
    const items = cfgData.payers || [];
    const need = items.filter((x) => x.needs);
    if (slot) slot.innerHTML = items.length ? `${need.length ? `<p class="warn"><b>${need.length} insurance name${need.length === 1 ? '' : 's'} need${need.length === 1 ? 's' : ''} manual classification.</b> Pick the right Sohar payer once and it is remembered.</p>` : ''}${items.map(payerItemHtml).join('')}` : '<p class="hint">No payer names need a decision in this report.</p>';
    SoharConfigUI.wire(box, (setting, value) => { SoharConfigUI.say(box, `Saving ${setting}…`, true); toPane({ type: 'config-set', setting, value }); }, (sheet) => toPane({ type: 'goto', sheet }));
  }
  function sendFile(type, files, stateId, what) {
    if (!files || !files.length) return;
    readFiles([...files]).then((fl) => {
      $(stateId).textContent = `Sending ${fl.map((f) => f.name).join(', ')} to Excel…`;
      toPane({ type, files: fl });
    }).catch((e) => notice(e.message, false));
  }
  function wireDrop(dropId, inputId, onFiles) {
    const d = $(dropId), inp = $(inputId);
    if (!d || !inp) return;
    d.addEventListener('click', () => inp.click());
    d.addEventListener('keydown', (e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); inp.click(); } });
    inp.addEventListener('change', (e) => { onFiles(e.target.files); e.target.value = ''; });
    d.addEventListener('dragover', (e) => { e.preventDefault(); d.classList.add('over'); });
    d.addEventListener('dragleave', () => d.classList.remove('over'));
    d.addEventListener('drop', (e) => { e.preventDefault(); d.classList.remove('over'); onFiles(e.dataTransfer.files); });
  }
  function wireImportConfig() {
    wireDrop('dropImportFs', 'fileImportFs', (f) => sendFile('import-upload', [...f].slice(0, 1), 'impState'));
    wireDrop('dropCredFs', 'fileCredFs', (f) => sendFile('cred-upload', [...f].slice(0, 1), 'cfgState'));
    wireDrop('dropIrFs', 'fileIrFs', (f) => sendFile('ir-upload', [...f].slice(0, 1), 'cfgState'));
    wireDrop('dropClinicFs', 'fileClinicFs', (f) => sendFile('clinic-back', f, 'cfgState'));
    $('dailyFs').addEventListener('click', (e) => { if (e.target.closest('#btnDailyFs')) { $('impState').textContent = 'Loading the daily NextGen list in Excel…'; toPane({ type: 'daily-list' }); } });
    $('cfgFs').addEventListener('change', (e) => {
      const s = e.target.closest('[data-pick]');
      if (s) { const b = $('cfgFs').querySelector(`[data-pick-save="${s.dataset.pick}"]`); if (b) b.disabled = s.value === ''; }
    });
    $('cfgFs').addEventListener('click', (e) => {
      const b = e.target.closest('[data-pick-save]');
      if (!b || !cfgData) return;
      const i = +b.dataset.pickSave, it = (cfgData.payers || [])[i];
      const s = $('cfgFs').querySelector(`[data-pick="${i}"]`);
      if (!it || !s || s.value === '') return;
      b.disabled = true; b.textContent = 'Saving…';
      toPane({ type: 'payer-pick', name: it.name, choice: it.choices[+s.value] });
    });
  }

  // ---------- uploads ----------
  async function readFiles(files) {
    const out = [];
    for (const f of files) {
      if (/\.csv$/i.test(f.name)) {
        const buf = await f.arrayBuffer();
        let text; try { text = new TextDecoder('utf-8', { fatal: true }).decode(buf); } catch (e) { text = new TextDecoder('windows-1252').decode(buf); }
        out.push({ name: f.name, text });
      } else if (/\.xls[xm]$/i.test(f.name)) {
        const bytes = new Uint8Array(await f.arrayBuffer());
        let bin = '';
        for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
        out.push({ name: f.name, base64: btoa(bin) });
      } else throw new Error(`${f.name} is not .csv or .xlsx.`);
    }
    return out;
  }
  async function upload(files) {
    if (!files.length) return;
    try {
      const fl = await readFiles([...files]);
      const kinds = fl.filter((f) => f.text != null).map((f) => `${f.name}: ${C.resultKind(C.parseCSV(f.text.split(/\r?\n/, 1)[0])[0] || []) || 'not a Sohar output'}`);
      $('upState').textContent = `Sending ${fl.length} file${fl.length > 1 ? 's' : ''} to Excel… ${kinds.join('; ')}`;
      toPane({ type: 'upload', files: fl });
    } catch (e) { notice(e.message, false); }
  }

  // ---------- saving ----------
  /** v0.27 IVN export clinic picker (same choice as the pane, remembered on this computer). */
  function fillIvnClinicsFs() {
    const sel = $('ivnClinicFs');
    if (!sel) return;
    const list = C.ivnClinics(new Map(ivn.visits));
    let want = sel.dataset.ready ? sel.value : '';
    if (!sel.dataset.ready) { try { want = localStorage.getItem('sohar.ivnClinic') || ''; } catch (e) { want = ''; } }
    sel.innerHTML = '<option value="">All clinics</option>' + list.map((c) => `<option value="${esc(c.clinic)}">${esc(c.clinic)} (${c.patients})</option>`).join('');
    sel.value = list.some((c) => c.clinic === want) ? want : '';
    if (!sel.dataset.ready) sel.addEventListener('change', () => { try { localStorage.setItem('sohar.ivnClinic', sel.value); } catch (e) { /* private mode */ } });
    sel.dataset.ready = '1';
  }
  function save(kind) {
    let name, cols, data, extra = '', safe = false; // safe: typed notes, so guard against Excel formulas
    if (kind === 'verification' || kind === 'discovery') {
      if (!exportsData) { notice('No Sohar import built yet. Upload the NextGen report in the pane first.', false); return; }
      name = C.fileName(kind);
      cols = kind === 'verification' ? C.VERIFICATION_COLS : C.DISCOVERY_COLS; data = exportsData[kind] || [];
    } else if (kind === 'flow') {
      // v0.21: the Sohar Flow import (record.FLOW_IMPORT_COLS), built by the pane with the other imports.
      if (!exportsData || !(exportsData.flow || []).length) { notice('No Sohar Flow file built yet. Upload the NextGen report in the pane first.', false); return; }
      name = REC.flowImportFileName(); cols = REC.FLOW_IMPORT_COLS; data = exportsData.flow;
    } else if (kind === 'discoveryVerify') {
      if (!discVerify.length) { notice('No discovery patients are waiting for verification. Upload a discovery output with coverage found first.', false); return; }
      try { C.namesMissing(discVerify); } catch (e) { notice(e.message, false); return; }
      name = C.fileName('discoveryVerify'); cols = C.VERIFICATION_COLS; data = discVerify;
    } else if (kind === 'verifyFailed') {
      if (!verFailed.length) { notice('No failed verifications are waiting for discovery.', false); return; }
      try { C.namesMissing(verFailed); } catch (e) { notice(e.message, false); return; }
      name = C.fileName('verifyFailed'); cols = C.DISCOVERY_COLS; data = verFailed;
    } else if (kind === 'mapping') {
      const d = (learning && learning.mapping) || [];
      if (!d.length) { notice('No payer mapping discovery rows in this build.', false); return; }
      name = C.fileName('mapping'); cols = C.MAPPING_DISCOVERY_COLS; data = d;
      extra = ' memberId is added at the end of the Sohar discovery template: check that Sohar accepts it.';
    } else if (kind === 'payerTests') {
      const d = (learning && learning.payerTestRows) || [];
      if (!d.length) { notice('No payer tests to send. Turn them on with Config "Payer tests" = On and rebuild.', false); return; }
      name = C.fileName('payerTests'); cols = C.VERIFICATION_COLS; data = d;
    } else if (kind === 'clinicList' || kind === 'clinicFlags' || kind === 'skipped' || kind === 'metrics' || kind === 'themes') {
      const x = listFor(kind);
      if (!x.data.length) { notice('Nothing in this list.', false); return; }
      name = x.name; cols = x.cols; data = x.data;
    } else if (kind === 'tasks') { name = C.fileName('tasks').replace('Tasks', 'Tasks (open)'); cols = C.TASK_COLS; data = tasks.filter(open); safe = true; }
    else if (kind === 'allTasks') { name = C.fileName('tasks'); cols = C.TASK_COLS; data = tasks; safe = true; }
    else if (kind === 'tracker') {
      // v0.27 IVN export: all clinics or the one picked (kept or expected visits there on the report).
      const clinic = ($('ivnClinicFs') && $('ivnClinicFs').value) || '';
      const out = C.trackerExport(rows, new Date().toLocaleString(), new Map(ivn.secondary), { clinic, visits: new Map(ivn.visits) });
      if (!out.rows.length) { notice(clinic && out.otherClinic ? `No verified patients have a kept or expected visit at ${clinic} on this report.` : 'No verified patients yet. The IVN export needs at least one Sohar verification result.', false); return; }
      name = C.ivnFileName(clinic); cols = C.TRACKER_EXPORT_COLS; data = out.rows;
      if (clinic && out.otherClinic) extra += ` ${out.otherClinic} verified patient${out.otherClinic === 1 ? '' : 's'} with no kept or expected visit at ${clinic} left out.`;
      if (out.pending.length) extra += ` ${out.pending.length} left out, still waiting on the verification of what discovery found.`;
    }
    else if (kind === 'benefits') { name = C.fileName('benefits'); cols = C.BENEFIT_SHEET_COLS; data = C.benefitsView(rows).rows; }
    else if (kind === 'ir') {
      if (!irRows.length) { notice('No IR Portal cross-check yet. Upload the IR Portal file in the pane.', false); return; }
      name = C.fileName('ir'); cols = C.IR_COLS; data = irRows;
    }
    else { name = C.fileName('worklist'); cols = C.RESULTS_COLS; data = filteredRows(); }
    const csv = C.toCSV(cols, data, { safe });
    const url = URL.createObjectURL(new Blob([csv], { type: 'text/csv;charset=utf-8' }));
    const a = document.createElement('a');
    a.href = url; a.download = name;
    document.body.appendChild(a); a.click();
    setTimeout(() => { URL.revokeObjectURL(url); a.remove(); }, 1000);
    notice(`Saved ${name} (${data.length} rows) to your Downloads folder.${extra}`, true);
    // Excel on the web may block downloads in this frame; offer a top-level save tab, then the Export sheet.
    if (inOffice && web) {
      const n = $('notice');
      const tab = document.createElement('button'); tab.className = 'link'; tab.textContent = 'Save in a new tab';
      tab.addEventListener('click', () => saveInTab(name, csv));
      const sheet = document.createElement('button'); sheet.className = 'link'; sheet.textContent = 'put it on the Export sheet';
      sheet.addEventListener('click', () => { notice('Writing to the Export sheet…', true); toPane({ type: 'export', name, cols, rows: data }); });
      n.append(' Nothing there? ', tab, ' or ', sheet, '.');
    }
  }
  function saveInTab(name, csv) {
    const w = window.open(new URL('save.html', location.href).href, '_blank');
    if (!w) { notice('The browser blocked the new tab. Allow pop-ups for Excel, or use the Export sheet.', false); return; }
    let got = false, tries = 0;
    const onMsg = (e) => { if (e.origin === location.origin && e.data && e.data.type === 'sohar-save-got') { got = true; window.removeEventListener('message', onMsg); } };
    window.addEventListener('message', onMsg);
    const send = () => {
      if (got || ++tries > 40 || w.closed) { window.removeEventListener('message', onMsg); return; }
      try { w.postMessage({ type: 'sohar-save', name, csv }, location.origin); } catch (e) { /* not loaded yet */ }
      setTimeout(send, 250);
    };
    send();
  }

  function notice(text, ok) { const n = $('notice'); n.hidden = false; n.textContent = text; n.className = `notice ${ok ? 'ok' : 'bad'}`; }
  function esc(s) { return String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }

  // ---------- wiring ----------
  document.querySelectorAll('[data-tab]').forEach((b) => b.addEventListener('click', () => showTab(b.dataset.tab)));
  ['fSent', 'fLoc', 'fPill', 'fFrom', 'fTo', 'fQueue', 'fBen', 'fBenView', 'fDone', 'fTask', 'msgMode', 'cLoc', 'cShow'].forEach((id) => $(id).addEventListener('change', render));
  document.querySelectorAll('[data-csave]').forEach((b) => b.addEventListener('click', () => save({ list: 'clinicList', flags: 'clinicFlags', skipped: 'skipped' }[b.dataset.csave])));
  document.querySelectorAll('[data-lsave]').forEach((b) => b.addEventListener('click', () => save(b.dataset.lsave)));
  $('btnCFile').addEventListener('click', () => { if ($('cLoc').value) { notice(`Saving the clinic file for ${$('cLoc').value}…`, true); toPane({ type: 'clinic-file', location: $('cLoc').value }); } });
  $('btnCttFile').addEventListener('click', () => { if ($('cLoc').value) { notice(`Saving the Clinic Template Tool file for ${$('cLoc').value}…`, true); toPane({ type: 'ctt-file', location: $('cLoc').value }); } });
  $('btnGuar').addEventListener('click', () => { notice('Adding guarantors to the discovery file…', true); toPane({ type: 'guarantor-resubmit' }); });
  $('fText').addEventListener('input', render);
  document.querySelectorAll('[data-queue]').forEach((b) => b.addEventListener('click', () => { $('fQueue').value = b.dataset.queue; $('fBen').value = ''; render(); }));
  document.querySelectorAll('[data-benefit]').forEach((b) => b.addEventListener('click', () => { $('fBen').value = b.dataset.benefit; $('fQueue').value = ''; render(); }));
  document.addEventListener('click', (e) => {
    const pr = e.target.closest('button.prow[data-key]'); // Prep rows are buttons (v0.25)
    if (pr) { showDetail(pr.dataset.key, pr); return; }
    if (e.target.closest('a, input, button')) return;
    const tr = e.target.closest('tr[data-key]');
    if (tr) showDetail(tr.dataset.key, tr);
  });
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && !$('detail').hidden) { hideDetail(); return; } if (e.key === 'Enter') { const tr = e.target.closest && e.target.closest('tr[data-key]'); if (tr) showDetail(tr.dataset.key, tr); } });
  document.addEventListener('change', (e) => {
    const cb = e.target.closest && e.target.closest('input[data-task]');
    if (!cb) return;
    const key = cb.dataset.task;
    tasks = tasks.map((t) => (t['Task Key'] === key ? { ...t, Done: cb.checked ? 'Yes' : '' } : t));
    toPane({ type: 'task-done', key, done: cb.checked });
    document.querySelectorAll(`input[data-task="${CSS.escape(key)}"]`).forEach((x) => { x.checked = cb.checked; });
    $('taskCount').textContent = tasks.filter(open).length || '';
    renderTasks(); renderPrep(); renderMessage();
    if (!$('detail').hidden && $('detail').contains(cb)) renderDetail(`input[data-task="${CSS.escape(key)}"]`);
  });
  wireImportConfig(); // v0.31
  $('drop').addEventListener('click', () => $('fileUp').click());
  $('drop').addEventListener('keydown', (e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); $('fileUp').click(); } });
  $('fileUp').addEventListener('change', (e) => { upload(e.target.files); e.target.value = ''; });
  $('drop').addEventListener('dragover', (e) => { e.preventDefault(); $('drop').classList.add('over'); });
  $('drop').addEventListener('dragleave', () => $('drop').classList.remove('over'));
  $('drop').addEventListener('drop', (e) => { e.preventDefault(); $('drop').classList.remove('over'); upload(e.dataTransfer.files); });
  document.querySelectorAll('[data-save]').forEach((b) => b.addEventListener('click', () => save(b.dataset.save)));
  // v0.31: interactive HTML exports, built and saved by the pane from the workbook. v0.32: one page with everything,
  // for all clinics or the one picked.
  document.querySelectorAll('[data-html]').forEach((b) => b.addEventListener('click', () => toPane({ type: 'export-html', kind: b.dataset.html, clinic: ($('htmlClinic') || {}).value || '' })));
  /** The web page export's clinic picker: the pane's list (results and the rotation's checks), else the results' Next Location. */
  function fillHtmlClinics(list) {
    const sel = $('htmlClinic'); if (!sel) return;
    const keep = sel.value;
    const locs = (list && list.length ? list : [...new Set(rows.map((r) => String(r['Next Location'] || '').trim()).filter(Boolean))]).slice().sort();
    sel.innerHTML = '<option value="">All clinics</option>' + locs.map((l) => `<option value="${esc(l)}">${esc(l)}</option>`).join('');
    if (locs.includes(keep)) sel.value = keep;
  }
  $('btnFee').addEventListener('click', () => $('fileFee').click());
  $('fileFee').addEventListener('change', (e) => { uploadFee(e.target.files); e.target.value = ''; });
  $('btnCopy').addEventListener('click', async () => {
    const ta = $('msg');
    let ok = false;
    try { await navigator.clipboard.writeText(ta.value); ok = true; } catch (e) {
      ta.focus(); ta.select(); try { ok = document.execCommand('copy'); } catch (e2) { ok = false; }
    }
    notice(ok ? 'Message copied. Paste it into Outlook or Teams.' : 'Copy was blocked. Select the message text and press Ctrl+C.', ok);
  });

  // Browser preview outside Office: synthetic rows only.
  function demo() {
    $('boot').hidden = true;
    whoUsers = [{ name: 'Sam O.' }, { name: 'Ana R.' }, { name: 'Jo K.' }]; renderWho(); // made-up names
    const b = document.createElement('div');
    b.className = 'banner';
    b.textContent = 'Demo mode. Synthetic data only.';
    document.body.insertBefore(b, document.querySelector('nav'));
    const mk = (o) => { const r = Object.fromEntries(C.RESULTS_COLS.map((c) => [c, ''])); return Object.assign(r, o); };
    const res = [
      mk({ 'Next Appt': '10/20/2026', 'Next Time': '9:00 AM', 'Next Event': 'TMS Treatment Unilateral', 'Next Location': 'San Rafael', 'Next Provider': 'Lark, Jordan PMHNP', 'Upcoming Appts': 12, 'Upcoming Detail': '10/20 TMS Treatment Unilateral; 10/21 TMS Treatment Unilateral; +10 more', 'Per Nbr': '100100', MRN: '80100', 'Last Name': 'Rivera', 'First Name': 'Ana', DOB: '03/04/1980', 'Sent As': 'Verification', 'Sohar Status': 'complete.eligible', Action: 'Eligible. No action.', Plan: 'SYNTH GOLD PPO', Network: 'PR', 'Coverage Level': 'IND', Copay: '40', Coinsurance: '20%', Deductible: '1500', 'Deductible Remaining': '0', 'Deductible Status': 'Met', 'OOP Max': '5000', 'OOP Remaining': '800', 'OOP Status': 'Approaching', 'NextGen Payer': 'UMR', 'Sohar Payer': 'UMR', Match: 'Per Nbr', 'Sohar Ref': 'q-1' }),
      mk({ 'Next Appt': '10/20/2026', 'Next Time': '1:30 PM', 'Next Event': 'Telepsych', 'Next Location': 'San Rafael', 'Upcoming Appts': 1, 'Per Nbr': '100101', 'Last Name': 'Okafor', 'First Name': 'Chidi', 'Sent As': 'Discovery', 'Sohar Status': 'Coverage found', Action: 'Coverage found. Add it to NextGen, then verify. Get the member ID from the Sohar link.', 'Choose in NextGen': 'Not in Payer Map: Partnership HealthPlan Medi-Cal (SYN01)', 'NextGen Payer': 'Cigna', 'Sohar Payer': 'Partnership HealthPlan Medi-Cal', 'Sohar payerId': 'SYN01', 'Coverage Differs': 'Yes', Match: 'Per Nbr', 'Sohar Link': 'https://example.test/r-1', 'Sohar Ref': 'r-1' }),
      mk({ 'Next Appt': '10/22/2026', 'Next Time': '10:00 AM', 'Next Event': 'Med Management In-Office', 'Next Location': 'Walnut Creek', 'Upcoming Appts': 2, 'Per Nbr': '100102', 'Last Name': 'Lindqvist', 'First Name': 'Sven', 'Sent As': 'Verification', 'Sohar Status': 'error.member.id', Action: 'Member ID rejected. Check the card, fix in NextGen, re-verify.', 'NextGen Payer': 'Kaiser Foundation Northern California', 'NextGen Member ID': 'SYN555', Match: 'Per Nbr', 'Sohar Ref': 'q-2' }),
      mk({ 'Next Appt': '10/23/2026', 'Next Time': '11:00 AM', 'Next Event': 'Telepsych', 'Next Location': 'Walnut Creek', 'Upcoming Appts': 4, 'Per Nbr': '100103', 'Last Name': 'Mensah', 'First Name': 'Afia', 'Sent As': 'Verification', 'Sohar Status': 'complete.eligible', Action: 'Eligible. No action.', Copay: '0', Coinsurance: '0%', Deductible: '0', 'Deductible Remaining': '0', 'Deductible Status': 'None', 'OOP Max': '3000', 'OOP Remaining': '0', 'OOP Status': 'Met', 'NextGen Payer': 'QMB Noridian Northern CA', 'Sohar Payer': 'Medicare of California', Plan: 'MEDICARE PART B', Match: 'Per Nbr', 'Sohar Ref': 'q-3' }),
      mk({ 'Sent As': 'Verification', 'Sohar Status': 'error.member.id', Action: 'Not matched to a patient in the Import report. Member ID rejected. Check the card, fix in NextGen, re-verify.', Match: 'No match', 'Sohar Ref': 'q-9' }),
    ].map((r) => ({ ...r, 'Benefit Flag': C.benefitFlag(r), 'Work Queue': C.workQueue(r) }));
    // v0.20 patient record: Rivera's earlier checks (a discovery, then a verification with less of the deductible met),
    // one older check from the payer outcomes history, Flow estimates, pronouns and a guarantor check. All made up.
    res[0]['Sohar Date'] = '2026-10-18T16:05:00Z';
    res.push(
      { ...res[0], 'Sent As': 'Verification', 'Sohar Status': 'complete.eligible', 'Sohar Date': '2026-09-12T15:30:00Z', 'Deductible Remaining': '600', 'Deductible Status': 'Not met', 'OOP Remaining': '3100', 'OOP Status': 'Not met', Action: 'Superseded by a later result', 'Sohar Ref': 'q-1a', 'Work Queue': 'Clear' },
      { ...res[0], 'Sent As': 'Discovery', 'Sohar Status': 'Coverage found', 'Sohar Date': '2026-08-30T17:10:00Z', Plan: '', Deductible: '', 'Deductible Remaining': '', 'OOP Max': '', 'OOP Remaining': '', Copay: '', Coinsurance: '', 'Deductible Status': '', 'OOP Status': '', Action: 'Coverage found: verify it.', 'Sohar Ref': 'q-1b', 'Work Queue': 'Clear' });
    const demoOutcomes = [{ MRN: '80100', Kind: 'Verification', 'Sohar Status': 'complete.ineligible', 'Sohar Date': '2026-06-02T15:00:00Z', 'Returned Payer': 'Old Synthetic Plan', 'NextGen Payer': 'Old Synthetic Plan', Signal: '' }];
    const fl = (o) => ({ ...Object.fromEntries(REC.FLOW_SHEET_COLS.map((c) => [c, ''])), MRN: '80100', LASFIR: C.lasfir('Rivera', 'Ana'), Location: 'San Rafael', 'Run Status': 'COMPLETE', 'Discovery Status': 'complete',
      'Policy vs NextGen': 'Same policy as NextGen', 'Estimate Policy': 'NextGen', Network: 'INN', 'Sohar Payer': 'UMR', 'Fee Tab': 'Marin', File: 'Flow Results.csv',
      Started: '2026-10-18T16:20:00Z', 'Last Updated': '2026-10-18T16:24:00Z', ...o });
    // Four booked visits: TMS (no estimate), two priced visits that reach the OOP max, and a sandbox one (left out).
    const demoFlow = [fl({ Key: 'd1', 'Appt Date': '10/20/2026', Time: '9:00 AM', Event: 'TMS Treatment Unilateral', 'Rate Level': 'NP', 'Est Codes': '', 'Estimate Note': 'TMS (intervention): no estimate; verify deductible, OOP max and insurance status' }),
      fl({ Key: 'd2', 'Appt Date': '10/27/2026', Time: '9:00 AM', Event: 'Med Management In-Office', 'Rate Level': 'NP', 'Est Codes': '99214 + 90836', 'Sohar Est Patient': '420.00', 'Sohar Est Plan Pays': '100.00' }),
      fl({ Key: 'd3', 'Appt Date': '11/03/2026', Time: '9:00 AM', Event: 'Med Management In-Office', 'Rate Level': 'NP', 'Est Codes': '99214 + 90836', 'Sohar Est Patient': '420.00', 'Sohar Est Plan Pays': '100.00' }),
      fl({ Key: 'd4', 'Appt Date': '11/10/2026', Time: '9:00 AM', Event: 'Med Management In-Office', 'Rate Level': 'NP', 'Est Codes': '99214', 'Sohar Est Patient': '71.11', 'Sohar Est Plan Pays': '100.00', File: 'Flow Results (SANDBOX).csv' })];
    const demoProfiles = { 100100: { pronouns: 'They, Them, Theirs', genderIdentity: '', currentGender: 'Female', guarantor: 'RIVANA (the patient)', checks: [
      { sentAs: 'Verification', payer: 'UMR', date: '2026-10-18', subscriber: 'RIVLUI', ...REC.guarantorCheck({ patient: { firstName: 'Ana', lastName: 'Rivera' }, guarantor: { firstName: 'Ana', lastName: 'Rivera' }, guarantorSelf: true }, { firstName: 'Luis', lastName: 'Rivera' }) }] } };
    // Report visits with Pre-Check Complete (made up): Rivera's first visit done in NextGen, Lindqvist's not.
    const dv = (key, date, time, event, loc, pc, ticks) => {
      const v = { date, time, event, loc, provider: '', status: '', precheck: pc, hasPrecheck: true, key };
      return { ...v, lasfir: '', items: REC.precheckItems(v, key, ticks || []) };
    };
    const demoVisits = {
      100100: [dv('80100', '10/20/2026', '9:00 AM', 'TMS Treatment Unilateral', 'San Rafael', 'Yes', [{ Key: '80100|10/20/2026|9:00 AM', Item: 'nextgen', Done: 'Yes', By: 'Jordan Lee', When: '10/19/2026 4:10 PM' }]),
        dv('80100', '10/27/2026', '9:00 AM', 'Med Management In-Office', 'San Rafael', ''), dv('80100', '11/03/2026', '9:00 AM', 'Med Management In-Office', 'San Rafael', '')],
      100102: [dv('PER-100102', '10/22/2026', '10:00 AM', 'Med Management In-Office', 'Walnut Creek', 'No')],
    };
    const demoPills = { 100100: 'NP-TMS', 100101: 'Medi-Cal; New Medi-Cal; Re-verify', 100102: 'Kaiser/VA MM no auth; Kaiser/VA MM', 100103: 'QMB' };
    for (const r of res) r.Pills = demoPills[r['Per Nbr']] || '';
    // ?fees=1: fee estimates with the made-up demo fee schedule (fees.js), as the pane would send them.
    let demoFees = null;
    if (F && /[?&]fees=1\b/.test(location.search)) {
      const s = F.demoSchedule();
      // UMR is mapped on Marin (as another patient's visit would have done) and 99214 is classified copay only for it.
      const payerMap = [{ Payer: 'UMR', 'Fee Tab': 'Marin', 'Fee Payer': 'UMR', Confidence: 'High', Source: 'manual', 'Auto Match': '' }];
      const defaults = F.rememberCodeRule([], 'UMR', '99214', F.CODE_CLASSES.find((k) => k.id === 'copay_waived').toggles, '10/19/2026 4:15 PM', 'Jordan Lee', 'SYNTH GOLD PPO');
      const prep = F.prepareEstimates({ results: res, scheduleRows: s.rows, tabSummary: s.tabs, appts: [], teleKeywords: ['Tele'], cfgDefaults: F.TOGGLE_DEFAULTS, when: '', payerMap, defaults });
      demoFees = { on: true, status: F.feeStatus(F.feeMetaRows('Demo fee schedule (made-up rates).xlsx', new Date().toISOString(), s), s.rows.length, new Date()), contexts: prep.contexts, tables: prep.tables, toggles: F.TOGGLES,
        codeRows: prep.codeRows.map((r) => ({ 'Event keyword': r['Event keyword'], Codes: r.Codes, Note: r.Note })) };
    }
    // Clinic lists and payer learning, as the pane would send them (synthetic).
    const crow = (r, o) => Object.assign(Object.fromEntries(R.CLINIC_COLS.map((c) => [c, r[c] == null ? '' : r[c]])), { Location: r['Next Location'], 'Primary Payer': r['NextGen Payer'] }, o || {});
    const demoClinic = { runDate: '10/20/2026', rows: [
      crow(res[0], { 'Verification Skipped': 'Verified eligible 10/18/2026', 'Next Check': '10/25/2026' }),
      crow(res[1], { 'Review Items': 'Medi-Cal is not accepted' }),
      crow(res[2], { 'Verification Skipped': 'Verified eligible 10/19/2026', 'Next Check': '10/26/2026', 'Re-verify Anyway': 'Yes' }),
      crow(res[3], { 'Found Via Guarantor': 'Yes', Pills: 'QMB; Via guarantor' }),
    ], review: [] };
    const demoSkipped = [{ Location: 'San Rafael', 'Next Appt': '10/20/2026', MRN: '80100', 'Per Nbr': '100100', 'Last Name': 'Rivera', 'First Name': 'Ana', Verified: '10/18/2026', 'Next Check': '10/25/2026', 'Other Insurance Sent': '' }];
    const metric = (name, conf, um, ua, fp, fa, ts, tb, te) => ({ 'NextGen Payer': name, Confidence: conf, 'Unmapped patients': String(um), 'Unmapped appts': String(ua), 'Failed verification patients': String(fp), 'Failed verification appts': String(fa),
      'Most common failure': fp ? 'error.payer (1)' : '', 'Payer tests sent': String(ts), 'Payer tests back': String(tb), 'Payer tests eligible': String(te), 'Test success rate': tb ? `${Math.round(100 * te / tb)}%` : '', 'Best test payer': te ? 'Blue Shield of California (94036)' : '', 'Days with issues': '4', Recurring: 'Yes' });
    const demoLearning = { totals: { unmappedPatients: 3, unmappedAppts: 14, failedPatients: 1, failedAppts: 2, testsSent: 6, testsBack: 4, testsEligible: 2, recurring: 1 },
      metrics: [metric('Blue Shield CA Blue Card', 'Auto-Low', 2, 12, 0, 0, 6, 4, 2), metric('Odd Local Plan', 'Unmapped', 1, 2, 1, 2, 0, 0, 0)],
      tests: [['94036', 'Blue Shield of California', 'complete.eligible'], ['94036', 'Blue Shield of California', 'complete.eligible'], ['47198', 'Blue Cross of California', 'complete.ineligible'], ['47198', 'Blue Cross of California', 'error.payer']]
        .map(([id, nm, st], i) => ({ 'Test Id': `8${i}-T1`, MRN: `8${i}`, 'NextGen Payer': 'Blue Shield CA Blue Card', 'Candidate payerId': id, 'Candidate Payer': nm, Status: st })),
      themes: [{ Theme: 'Guarantor only', 'NextGen Payer': 'None on file', 'Found for patient': '—', 'Found for guarantor': 'Blue Shield of California', Patients: '1' }],
      rows: [], mapping: [{ id: '80101-M' }], payerTestRows: [] };
    function demoBilling() {
      const day = (n) => { const d = new Date(); d.setDate(d.getDate() + n); return `${d.getMonth() + 1}/${d.getDate()}/${d.getFullYear()}`; };
      const t = (id, mrn, lasfir, clinic, status, sub, conf, resd, extra) => ({ 'Ticket Id': id, Submitted: day(sub), Clinic: clinic, LASFIR: lasfir, MRN: mrn, Status: status, 'Task Type': 'Refund request',
        'Confirmation Due': day(conf), 'Resolution Due': day(resd), 'Last Reply At': '', ...(extra || {}) });
      const ticketRows = [t('301', '80100', 'RIVANA', 'San Rafael', 'MHS - Submitted to Arietis', -9, -7, -2), t('302', '80100', 'RIVANA', 'San Rafael', 'Arietis - Confirmed Receipt', -2, 0, 1, { 'Last Reply At': day(-1) }),
        t('303', '80101', 'DEMPAT', 'Newport Beach', 'MHS - Submitted to Arietis', -4, -2, 3), t('304', '', '', 'Mission Viejo', 'Arietis - Confirmed Receipt', -15, -13, -8)];
      const k = '80100';
      return { ticketRows, data: { at: new Date(Date.now() - 3 * 36e5).toISOString(), errors: [], count: 7 },
        billing: { [k]: { mrn: k, tickets: REC.openTicketsOf(ticketRows, k, new Date()), balance: { balance: 145.5, asOf: REC.shortDate(day(-1)) },
          notes: [{ note: 'Payment plan agreed: $50 a month', category: 'Balance', ticket: '', by: 'Sam Ortiz', when: `${day(-3)} 2:10 PM` }] } } };
    }
    // One task the clinic ticked done with a note (Clinic Template Tool file or the clinic inbox), made up.
    const demoTasks = C.buildTasks(res).map((t, i) => (i === 0 ? { ...t, Done: `Yes (clinic ${t['Next Location']})`, 'Clinic Note': `Called the patient, new card scanned (Front desk, ${t['Next Location']}, 10/19)` } : t));
    load({ results: res, tasks: demoTasks, ivn: { visits: res.filter((r) => r['Per Nbr'] && r['Next Location']).map((r) => [r['Per Nbr'], { [r['Next Location']]: r['Next Event'] || '' }]), secondary: [] }, exports: { verification: [], discovery: [] }, asOf: '2026-10-13T00:00:00.000Z', fees: demoFees,
      clinic: demoClinic, skipped: demoSkipped, skipCols: ['Location', 'Next Appt', 'MRN', 'Per Nbr', 'Last Name', 'First Name', 'Verified', 'Next Check', 'Other Insurance Sent'], learning: demoLearning, guarantor: { count: 2, noDob: 1 },
      flow: demoFlow, outcomes: demoOutcomes, profiles: demoProfiles, visits: demoVisits, admins: ['Jordan Lee', 'Sam Ortiz'],
      notes: { 80100: [{ note: 'Called the patient; new card scanned, plan unchanged', by: 'Jordan Lee', when: '10/19/2026 4:12 PM', visit: '' }] },
      // v0.30: made-up billing tickets, a balance and a financial note (Power Query in a real workbook).
      ...demoBilling(),
      // v0.31: the Config tab with defaults and a made-up payer name (edits are not sent in demo mode).
      config: { model: C.configModel({}, F ? F.PLAN_YEAR_CONFIG_ROWS : []), look: { feesOn: false, feePayerMap: [], estimateCodes: F ? F.ESTIMATE_CODE_SEEDS.slice(0, 12) : [] },
        payers: [{ name: 'Synthetic Health Plan', n: 2, label: 'Not mapped', needs: true, guess: '', evidence: '', flag: '', choices: [{ label: 'Synthetic Health (00001)', kind: 'use', payerId: '00001', payerName: 'Synthetic Health' }, { label: 'Not a payer (self-pay, VIP, a placeholder)', kind: 'not', payerId: '', payerName: '' }] }] },
      daily: { rows: 42, at: '11/12/2026 7:30 AM', text: 'Up to date.' },
      // v0.31: made-up checks for one patient on two policies (the old one stays after a new one is found).
      checks: { history: [
        { MRN: '80100', 'Pulled At': '2026-11-10T15:00:00.000Z', Kind: 'Verification', 'Sohar Status': 'complete.eligible', 'Sohar Payer': 'Blue Shield of California', 'Policy Key': '94036#0101', Source: 'Import', 'Sohar ID': 'demo-v1' },
        { MRN: '80100', 'Pulled At': '2026-09-02T15:00:00.000Z', Kind: 'Verification', 'Sohar Status': 'complete.eligible', 'Sohar Payer': 'Synth Mutual', 'Policy Key': '00001#7777', Source: 'Flow', 'Sohar ID': 'demo-v0' },
        // v0.33: a made-up patient who is not on the list, for the lookup (#lookup:80999)
        { MRN: '80999', LASFIR: 'DEMPAT', 'Pulled At': '2026-11-20T15:00:00.000Z', Kind: 'Verification', 'Sohar Status': 'complete.eligible', 'Sohar Payer': 'Synth Mutual', Plan: 'Synth Gold PPO', 'Deductible Remaining': '250', 'OOP Remaining': '1800', 'Policy Key': '00001#4242', Source: 'Saved upload', 'Sohar ID': 'demo-v9' },
        { MRN: '80999', LASFIR: 'DEMPAT', 'Pulled At': '2026-08-14T15:00:00.000Z', Kind: 'Verification', 'Sohar Status': 'complete.ineligible', 'Sohar Payer': 'Synth Mutual', 'Policy Key': '00001#4242', Source: 'Import', 'Sohar ID': 'demo-v8' }],
        patient: [{ 'Row Key': 'demo-r1', MRN: '80100', When: '2026-10-20T14:00:00Z', Kind: 'Verification', Detail: 'complete.eligible · Blue Shield of California', Source: 'Rotation', Ref: 'demo-r1' }] },
      lastUpdated: { report: new Date(Date.now() - 2 * 36e5).toISOString(), sohar: new Date(Date.now() - 3 * 864e5).toISOString(), flow: new Date().toISOString() } });
    // #patient opens the first demo patient's record (for checking the layout), #patient/<section> a section of it;
    // other hashes pick a tab.
    // #patient/visits/2 also opens the third visit row.
    const ph = location.hash.match(/^#patient(?:\/(\w+))?(?:\/(\d+))?$/);
    if (ph) {
      const dk = `${keyOf(res[0])}|${res[0]['Sohar Ref']}`;
      // #patient/audit: the account audit with made-up InstaMed, Arietis and NextGen files (audit.demoRows) already in.
      if (ph[1] === 'audit' && AU) {
        const r0 = res[0], k0 = keyOf(r0), w = { lasfir: name(r0), mrn: k0 };
        const d = AU.demoRows(w.lasfir.slice(0, 3), w.lasfir.slice(3), k0, Date.now()); // names that give the same LASFIR
        const s = auditOf(k0);
        const put = (kind, file, parsed) => { s.files[kind] = { name: file, parsed, id: AU.identify(kind, parsed, w) }; };
        put('instamed', 'ReportOutput (demo).xls', AU.parseInstamed(d.instamed));
        put('arietis', 'AccountDetailReport (demo).xlsx', AU.parseArietis(d.arietis));
        put('appointments', 'Appointments (demo).xls', AU.parseAppointments(d.appointments));
      }
      showDetail(dk, document.querySelector(`#prepList [data-key="${CSS.escape(dk)}"]`));
      if (ph[2]) uiOf(keyOf(res[0])).open = +ph[2];
      if (ph[1] && SECTIONS.some(([k]) => k === ph[1])) { sec = ph[1]; renderDetail(); }
      // ?fees=1&svc=med management&visits=4&start=booked#patient/calc prices a service in the calculator.
      const qs = new URLSearchParams(location.search);
      // ?open=1#patient/audit opens every balance line.
      if (qs.get('open') === '1') document.querySelectorAll('#detail .au-bucket').forEach((x) => { x.open = true; });
      if (sec === 'calc' && estOver && qs.get('svc')) {
        const svc = pricedServices().find((o) => fees.codeRows[o.i]['Event keyword'] === qs.get('svc'));
        if (svc) { estOver.service = String(svc.i); estOver.codes = svc.codes.map((c) => ({ ...c, coins: '' })); }
        estOver.visits = Math.max(1, Math.min(52, +qs.get('visits') || 1)); estOver.start = qs.get('start') === 'booked' ? 'booked' : 'now';
        renderEstimatePanel(estOver.per, estOver.row);
      }
    }
    else if (/^#lookup:/.test(location.hash)) startLookup(decodeURIComponent(location.hash.slice(8)), true);
    else if (location.hash) showTab(location.hash.slice(1) === 'exports' ? 'upload' : location.hash.slice(1));
  }

  // Dev Update notices (dev-updates.js): the bell's home is right of the name in the title bar (.du-home); a red dot
  // means new, a click opens the history. What is opened here goes back to the pane (and the pane's come in by onParent).
  const bellTools = () => {
    // ⟳ asks the pane to read the workbook again (it sends the new data back); the demo just reloads.
    $('btnDRefresh').addEventListener('click', () => { if (!inOffice) { location.reload(); return; } refreshing(true); toPane({ type: 'refresh' }); });
    // light / dark (theme.js): kept per computer and passed to the pane, so both match
    const TH = window.SoharTheme, b = $('btnTheme');
    if (!TH) { b.hidden = true; return; }
    TH.paint(b);
    b.addEventListener('click', () => { TH.toggle(); if (inOffice) toPane({ type: 'theme', theme: TH.get() }); });
  };
  bellTools();
  const bell = () => { if (window.DevUpdates) DevUpdates.init({ app: 'sohar', send: inOffice ? (m) => toPane(m) : null }); };
  // Boot last, so everything above is initialized before demo() or the first message can use it.
  if (window.Office && Office.onReady) {
    Office.onReady(() => {
      if (Office.context && Office.context.ui && Office.context.ui.messageParent) {
        inOffice = true; adminName = ''; bell();
        Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, onParent, () => {
          Office.context.ui.messageParent(JSON.stringify({ type: 'ready' }));
        });
        $('btnClose').hidden = false;
        $('btnClose').addEventListener('click', () => Office.context.ui.messageParent(JSON.stringify({ type: 'close' })));
      } else { bell(); demo(); }
    });
  } else { bell(); demo(); }
})();
