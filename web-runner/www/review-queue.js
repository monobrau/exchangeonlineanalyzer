const state = { items: [], selected: '', item: null, busy: false, openSeq: 0 };

const $ = (id) => document.getElementById(id);

function asArray(value) {
  if (Array.isArray(value)) return value;
  if (value == null || value === '') return [];
  return [value];
}

async function api(path, options = {}, timeoutMs = 20000) {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  try {
    const res = await fetch(path, {
      headers: { 'Content-Type': 'application/json', ...(options.headers || {}) },
      ...options,
      signal: controller.signal,
    });
    const text = await res.text();
    let body = text;
    try { body = text ? JSON.parse(text) : null; } catch { /* plain text */ }
    if (!res.ok) {
      const err = typeof body === 'object' && body?.error ? body.error : text;
      throw new Error(err || res.statusText);
    }
    return body;
  } finally {
    clearTimeout(timer);
  }
}

function setStatus(id, text, tone) {
  const el = $(id);
  if (!el) return;
  el.textContent = text || '';
  el.className = 'status' + (tone ? ` ${tone}` : ' muted');
}

function formatTime(value) {
  if (!value) return '';
  const date = new Date(value);
  return Number.isNaN(date.getTime()) ? String(value) : date.toLocaleString();
}

const STATE_LABELS = { pending: 'Pending review', reviewed: 'Reviewed', dismissed: 'Dismissed' };

function outcomeText(item) {
  const reason = item.reason ? `: ${item.reason}` : '';
  switch (item.outcome) {
    case 'pulled': return item.reason ? `Logs pulled. ${item.reason}` : 'Logs pulled';
    case 'needs-person': return `Left for a person${reason}`;
    case 'general': return reason && reason !== 'General investigation' ? `General investigation: ${reason}` : 'General investigation';
    case 'already-pulled': return `Not pulled${reason}`;
    case 'failed': return `Failed${reason}`;
    default: return `${item.outcome || 'Unknown'}${reason}`;
  }
}

function shortOutcome(outcome) {
  return { pulled: 'Pulled', 'needs-person': 'Left for a person', general: 'General investigation', 'already-pulled': 'Already in MCP', failed: 'Failed' }[outcome] || outcome || '';
}

function fillFacts(dl, pairs) {
  dl.replaceChildren();
  pairs.forEach(([label, value]) => {
    const dt = document.createElement('dt');
    dt.textContent = label;
    const dd = document.createElement('dd');
    if (value && typeof value === 'object' && value.collapsed) {
      const items = asArray(value.items).map((line) => String(line || '').trim()).filter(Boolean);
      if (!items.length) return;
      const details = document.createElement('details');
      details.className = 'collapsed-list';
      const summary = document.createElement('summary');
      summary.textContent = `${label} (${items.length})`;
      const ul = document.createElement('ul');
      ul.className = 'compact';
      items.forEach((line) => {
        const li = document.createElement('li');
        li.textContent = line;
        ul.appendChild(li);
      });
      details.append(summary, ul);
      dl.appendChild(details);
      return;
    }
    if (Array.isArray(value)) {
      if (!value.length) {
        dd.textContent = 'None';
        dd.className = 'muted';
      } else {
        const ul = document.createElement('ul');
        ul.className = 'compact';
        value.forEach((line) => {
          const li = document.createElement('li');
          li.textContent = line;
          ul.appendChild(li);
        });
        dd.appendChild(ul);
      }
    } else if (value && typeof value === 'object' && value.className) {
      dd.textContent = value.text;
      dd.className = value.className;
    } else {
      dd.textContent = value === undefined || value === null || value === '' ? 'None' : String(value);
      if (dd.textContent === 'None') dd.className = 'muted';
    }
    dl.append(dt, dd);
  });
}

function signInText(result) {
  if (!result) return '';
  if (result.attempted === false) return 'Not attempted';
  return result.ok ? 'Signed in' : `Failed: ${result.error || 'no reason returned'}`;
}

function logLabels(list) {
  return asArray(list).map((log) => log.label || log.key);
}

const VERDICT_LABELS = ['False positive', 'True positive', 'Authorized activity', 'Next steps'];

function rowVerdict(item) {
  const verdict = String(item.verdict || '').trim();
  if (VERDICT_LABELS.includes(verdict)) return verdict;
  if (item.outcome === 'needs-person') return 'Left for a person';
  return '';
}

function verdictClass(label) {
  return {
    'False positive': 'badge badge-false',
    'True positive': 'badge badge-true',
    'Authorized activity': 'badge badge-authorized',
    'Next steps': 'badge badge-next',
    'Left for a person': 'badge badge-person',
  }[label] || 'badge badge-person';
}

function renderList() {
  const body = $('itemRows');
  body.replaceChildren();
  const want = $('filterVerdict') ? $('filterVerdict').value : 'all';
  state.items.filter((item) => want === 'all' || rowVerdict(item) === want).forEach((item) => {
    const tr = document.createElement('tr');
    tr.className = 'item' + (item.ticketId === state.selected ? ' selected' : '');
    tr.title = outcomeText(item);
    if (item.mergeInto) tr.title += ` Merge into ${item.mergeInto}.`;
    else if (asArray(item.recommendedTickets).length) tr.title += ' Other tickets are only recommended.';
    const verdict = rowVerdict(item);
    const cells = [
      item.ticketId,
      verdict,
      item.company,
      item.summary,
      shortOutcome(item.outcome) + (Number(item.recommendationCount) > 0 ? ` · ${item.recommendationCount} recommendation${Number(item.recommendationCount) === 1 ? '' : 's'}` : ''),
      STATE_LABELS[item.state] || item.state,
      formatTime(item.checkedAt),
    ];
    cells.forEach((text, index) => {
      const td = document.createElement('td');
      if (index === 0) {
        const button = document.createElement('button');
        button.type = 'button';
        button.className = 'ticketId';
        button.textContent = text || '';
        button.addEventListener('click', (event) => {
          event.stopPropagation();
          openItem(item.ticketId).catch((e) => setStatus('listStatus', e.message, 'bad'));
        });
        td.appendChild(button);
      } else if (index === 1 && text) {
        const badge = document.createElement('span');
        badge.className = verdictClass(text);
        badge.textContent = text;
        td.appendChild(badge);
      } else {
        td.textContent = text || '';
      }
      if (index === 5) td.className = `state-${item.state}`;
      tr.appendChild(td);
    });
    tr.addEventListener('click', () => openItem(item.ticketId).catch((e) => setStatus('listStatus', e.message, 'bad')));
    body.appendChild(tr);
  });
}

async function refreshList() {
  const filter = $('filterState').value;
  const data = await api(`/api/triage/review-queue?state=${encodeURIComponent(filter)}`, {}, 20000);
  state.items = asArray(data.items);
  const counts = data.counts || {};
  const recs = asArray(data.appRecommendations);
  const list = $('appRecommendations');
  const summary = $('appRecommendationsSummary');
  if (summary) summary.textContent = `App recommendations (${recs.length})`;
  list.replaceChildren();
  if (!recs.length) {
    const li = document.createElement('li');
    li.textContent = 'None yet.';
    list.appendChild(li);
  } else {
    recs.forEach((row) => {
      const li = document.createElement('li');
      const button = document.createElement('button');
      button.type = 'button';
      button.className = 'recLink';
      button.textContent = `Ticket ${row.ticketId} · ${formatTime(row.at)} · ${row.text || ''}`;
      button.addEventListener('click', () => openItem(row.ticketId).catch((e) => setStatus('listStatus', e.message, 'bad')));
      li.appendChild(button);
      list.appendChild(li);
    });
  }
  const statusText = `${counts.pending || 0} pending review, ${counts.reviewed || 0} reviewed, ${counts.dismissed || 0} dismissed.${data.folder ? ` Results: ${data.folder}` : ''}`;
  state.listStatus = statusText;
  setStatus('listStatus', statusText);
  renderList();
}

function renderItem(item) {
  state.item = item;
  $('detailEmpty').hidden = true;
  $('detail').hidden = false;
  $('detailTitle').textContent = `Ticket ${item.ticketId}${item.summary ? ` - ${item.summary}` : ''}`;
  fillFacts($('detailFacts'), [
    ['Company', item.company],
    ['Mailbox', item.mailbox],
    ['Outcome', outcomeText(item)],
    ['Ticket status', item.status],
    ['Checked', formatTime(item.checkedAt)],
  ]);
  const keeper = item.keeper || {};
  fillFacts($('detailKeeper'), item.keeper ? [
    ['Account', keeper.title],
    ['Source', keeper.source],
    ['Result', keeper.status],
    ['Kind', keeper.kind],
    ['Authenticator code', keeper.hasTotp ? 'Yes' : 'No'],
    ['Keeper note', keeper.reason],
  ] : [['Account', 'Keeper was not asked']]);
  const plan = item.plan || {};
  const pull = item.pull || {};
  const logs = item.logs || {};
  fillFacts($('detailLogs'), [
    ['Log plan note', plan.note],
    ['Window', plan.days ? `${plan.days} day(s)` : ''],
    [logs.estimated ? 'Downloaded (estimated from the plan)' : 'Downloaded', logLabels(logs.downloaded)],
    ['Planned but not collected', asArray(logs.plannedNotCollected).map((log) => `${log.label || log.key}${log.reason ? `: ${log.reason}` : ''}`)],
    ['Skipped', logLabels(logs.skipped)],
    ['Not collected', { collapsed: true, items: logLabels(logs.notCollected) }],
    ['MCP case', pull.mcpCase],
    ['MCP log files', asArray(pull.mcpSources)],
    ['Sign-ins', item.pull ? pull.signIns : ''],
    ['Exchange Online sign-in', signInText(pull.exchangeSignIn)],
    ['Graph sign-in', signInText(pull.graphSignIn)],
    ['Sign-in source', asArray(pull.signInSources).length ? `${asArray(pull.signInSources).join(' and ')} (unified audit ${pull.ualSignIns ?? 0}, Graph ${pull.graphSignIns ?? 0})` : (item.pull ? 'Not collected' : '')],
    ['Licensing', pull.graphSignInsLicensed === false ? 'Graph sign-in logs need Entra ID P1/P2; this tenant does not have it. Upload the Entra portal CSV below. Unified audit sign-ins are still kept.' : (pull.graphSignInsLicensed === true ? 'Entra ID P1/P2 present, Graph sign-ins allowed.' : '')],
    ['Sign-in note', pull.signInNote],
    ['Unified audit', pull.auditReason],
    ['Tenant change made', asArray(item.tenantChanges).length
      ? { text: asArray(item.tenantChanges).map((c) => `${formatTime(c.time)}: ${c.command}`).join('; '), className: 'tenant-change' }
      : ''],
    ['Pull notes', asArray(pull.pullNotes)],
  ]);
  const review = item.review;
  const labels = item.logLabels || {};
  let repull = 'None suggested';
  if (review && (Number(review.repullDays) > 0 || asArray(review.repullLogs).length)) {
    const names = asArray(review.repullLogs).map((key) => labels[key] || key);
    repull = `Pull ${Number(review.repullDays) > 0 ? `${review.repullDays} day(s)` : 'again'}${names.length ? ` of ${names.join(', ')}` : ''}`;
  }
  const relations = item.relations || {};
  const relationLine = (row) => {
    if (!row) return '';
    if (typeof row === 'string') return row;
    return `${row.ticketId || ''}${row.why ? `: ${row.why}` : ''}`.trim();
  };
  fillFacts($('detailReviewFacts'), review ? [
    ['Verdict', { text: review.verdict || 'None', className: 'verdict' }],
    ['Repull suggestion', repull],
    ['Linked tickets', asArray(relations.linked).map(relationLine).filter(Boolean).join(' | ') || 'None'],
    ['Recommended only', asArray(relations.recommended).map(relationLine).filter(Boolean).join(' | ') || 'None'],
    ['Merge suggestion', relations.mergeInto ? `Keep ticket ${relations.mergeInto}. This check does not merge.` : 'None'],
    ['Manage link', relations.manageLink === 'unavailable' ? (relations.manageLinkReason || 'Not available in this app.') : (relations.manageLink || 'None')],
  ] : [['Verdict', 'No Hatz review for this result']]);
  $('detailReviewText').textContent = review?.text || 'No review text.';
  $('detailReviewText').hidden = !review;
  const manage = $('btnManage');
  if (item.manageUrl) {
    manage.hidden = false;
    manage.href = item.manageUrl;
  } else {
    manage.hidden = true;
    manage.removeAttribute('href');
  }
  $('clientQuestions').textContent = item.clientQuestions || item.clientNoteError || 'For the client is not ready yet.';
  resetCopyButton();
  const queue = item.queue || {};
  fillFacts($('detailQueue'), [
    ['State', { text: STATE_LABELS[queue.state] || queue.state, className: `state-${queue.state}` }],
    ['Changed by', queue.changedBy],
    ['Changed', formatTime(queue.changedAt)],
    ['Note', queue.note],
    ['History', asArray(queue.history).map((h) => `${formatTime(h.changedAt)} ${h.changedBy}: ${STATE_LABELS[h.state] || h.state}${h.note ? ` - ${h.note}` : ''}`)],
  ]);
  $('reviewNote').value = queue.note || '';
  renderEntraUpload(item);
  syncButtons();
}

function renderEntraUpload(item) {
  const box = $('entraUpload');
  if (!box) return;
  const pull = item.pull || {};
  const manual = item.manualSignIns;
  const show = pull.graphSignInsLicensed === false || Number(manual && manual.count) > 0;
  box.hidden = !show;
  if (!show) {
    setStatus('entraStatus', '');
    return;
  }
  const body = $('entraRows');
  const wrap = $('entraRowsWrap');
  body.replaceChildren();
  const rows = asArray(manual?.rows);
  wrap.hidden = rows.length === 0;
  rows.forEach((row) => {
    const tr = document.createElement('tr');
    ['created', 'user', 'app', 'ip', 'location', 'status'].forEach((key) => {
      const td = document.createElement('td');
      td.textContent = row?.[key] || '';
      tr.appendChild(td);
    });
    body.appendChild(tr);
  });
  if (show && Number(manual?.count) > 0) {
    const shown = rows.length < Number(manual.count) ? ` Showing the first ${rows.length}.` : '';
    setStatus('entraStatus', `Uploaded ${manual.count} sign-in row(s) from ${manual.fileName || 'the Entra CSV'}.${shown}`);
  } else if (show) {
    setStatus('entraStatus', '');
  }
}

async function uploadEntraCsv() {
  if (!state.item || state.busy) return;
  const input = $('entraFile');
  const file = input.files && input.files[0];
  if (!file) {
    setStatus('entraStatus', 'Choose the CSV downloaded from the Entra portal.', 'bad');
    return;
  }
  if (file.size > 8 * 1024 * 1024) {
    setStatus('entraStatus', 'That CSV is larger than 8 MB. Download a shorter Entra sign-in window.', 'bad');
    return;
  }
  state.busy = true;
  syncButtons();
  $('btnEntraUpload').disabled = true;
  try {
    const csv = await file.text();
    const data = await api('/api/triage/review-queue/entra-signins', {
      method: 'POST',
      body: JSON.stringify({ ticketId: state.item.ticketId, fileName: file.name, csv }),
    }, 60000);
    state.item.manualSignIns = data.manualSignIns;
    renderEntraUpload(state.item);
    input.value = '';
  } catch (e) {
    setStatus('entraStatus', e.message, 'bad');
  } finally {
    state.busy = false;
    $('btnEntraUpload').disabled = false;
    syncButtons();
  }
}

function syncButtons() {
  const current = state.item?.queue?.state;
  $('btnReviewed').disabled = state.busy || current === 'reviewed';
  $('btnDismiss').disabled = state.busy || current === 'dismissed';
  $('btnReopen').disabled = state.busy || current === 'pending';
}

async function openItem(ticketId) {
  const seq = ++state.openSeq;
  const id = String(ticketId);
  state.selected = id;
  renderList();
  const known = state.items.find((item) => String(item.ticketId) === id);
  $('detailEmpty').hidden = true;
  $('detail').hidden = false;
  if (known) $('detailTitle').textContent = `Ticket ${known.ticketId}${known.summary ? ` - ${known.summary}` : ''}`;
  $('detailReviewText').textContent = '';
  $('clientQuestions').textContent = '';
  resetCopyButton();
  const manage = $('btnManage');
  manage.hidden = true;
  manage.removeAttribute('href');
  setStatus('listStatus', `Opening ticket ${id}…`);
  const data = await api(`/api/triage/review-queue/item?id=${encodeURIComponent(id)}`, {}, 120000);
  if (seq !== state.openSeq || state.selected !== id) return;
  renderItem(data.item);
  setStatus('listStatus', state.listStatus || '');
}

async function setItemState(next) {
  if (!state.item || state.busy) return;
  state.busy = true;
  syncButtons();
  try {
    const data = await api('/api/triage/review-queue/state', {
      method: 'POST',
      body: JSON.stringify({ ticketId: state.item.ticketId, state: next, note: $('reviewNote').value }),
    }, 20000);
    state.busy = false;
    renderItem(data.item);
    setStatus('actionStatus', `Ticket ${data.item.ticketId} is ${(STATE_LABELS[next] || next).toLowerCase()} on this PC. Nothing was written to the ticket.`);
    await refreshList();
  } catch (e) {
    setStatus('actionStatus', e.message, 'bad');
  } finally {
    state.busy = false;
    syncButtons();
  }
}

$('filterState').addEventListener('change', () => refreshList().catch((e) => setStatus('listStatus', e.message, 'bad')));
$('filterVerdict').addEventListener('change', () => renderList());
$('btnRefresh').addEventListener('click', () => refreshList().catch((e) => setStatus('listStatus', e.message, 'bad')));
$('btnReviewed').addEventListener('click', () => setItemState('reviewed'));
$('btnDismiss').addEventListener('click', () => setItemState('dismissed'));
$('btnReopen').addEventListener('click', () => setItemState('pending'));
$('btnEntraUpload').addEventListener('click', () => uploadEntraCsv());
$('btnCopyClient').addEventListener('click', () => copyClientNote());

function resetCopyButton() {
  const btn = $('btnCopyClient');
  if (!btn) return;
  btn.textContent = 'Copy';
}

async function copyClientNote() {
  const el = $('clientQuestions');
  const btn = $('btnCopyClient');
  const text = el ? (el.textContent || '') : '';
  if (!text.trim()) return;
  try {
    if (!navigator.clipboard || !navigator.clipboard.writeText) throw new Error('clipboard');
    await navigator.clipboard.writeText(text);
    btn.textContent = 'Copied';
    setTimeout(() => { if (btn.textContent === 'Copied') btn.textContent = 'Copy'; }, 2000);
  } catch {
    const range = document.createRange();
    range.selectNodeContents(el);
    const selection = window.getSelection();
    selection.removeAllRanges();
    selection.addRange(range);
    btn.textContent = 'Copy';
  }
}

refreshList().catch((e) => setStatus('listStatus', e.message, 'bad'));
