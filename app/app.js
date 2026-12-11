// Giao diện app nhập liệu công trường. Dữ liệu và luật nằm ở store.js; file này chỉ vẽ màn hình và gọi store.
import * as S from './store.js';

const KEY = 'siteupdate.v1';
const UI_KEY = 'siteupdate.ui';
const app = document.getElementById('app');

let state = load();
let ui = loadUi(); // bộ lọc / bước đang chọn của từng bảng
let draft = null; // dòng mới đang nhập (chưa lưu)

function load() {
	try {
		const s = JSON.parse(localStorage.getItem(KEY));
		if (s && s.device) return Object.assign(S.emptyState(), s);
	} catch { /* dữ liệu hỏng thì làm lại từ đầu */ }
	return S.emptyState();
}
function save() {
	try {
		localStorage.setItem(KEY, JSON.stringify(state));
	} catch {
		alert('Browser storage is full, could not save. Send your updates, then load fresh data from Excel.');
	}
}
function loadUi() {
	try { return JSON.parse(localStorage.getItem(UI_KEY)) || {}; } catch { return {}; }
}
function saveUi() { localStorage.setItem(UI_KEY, JSON.stringify(ui)); }
function uiFor(tid) {
	ui[tid] ||= { q: '', filters: {}, step: '', todo: true, date: '' };
	return ui[tid];
}

// ---------- tiện ích ----------

const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const fold = (s) => String(s ?? '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/đ/g, 'd');
const enc = encodeURIComponent;

let toastTimer;
function toast(msg, action) {
	const el = document.getElementById('toast');
	el.innerHTML = `<span>${esc(msg)}</span>` + (action ? `<button type="button">${esc(action.label)}</button>` : '');
	el.hidden = false;
	if (action) el.querySelector('button').onclick = () => { el.hidden = true; action.fn(); };
	clearTimeout(toastTimer);
	toastTimer = setTimeout(() => { el.hidden = true; }, action ? 6000 : 3000);
}

function snapshot() { return JSON.stringify({ edits: state.edits, newRows: state.newRows, seq: state.seq }); }
function restore(snap) {
	Object.assign(state, JSON.parse(snap));
	save();
	render();
}

function rowName(t, r) {
	return S.value(state, t.id, r.id, t.nameField) || r.id;
}
function rowInfo(t, r) {
	return [...t.filters, ...t.extras].map((f) => S.value(state, t.id, r.id, f)).filter(Boolean).join(' · ');
}
function showValue(f, v) {
	if (!v) return '';
	return f?.type === 'date' ? S.showDate(v) : v;
}
function fmtTime(iso) {
	if (!iso) return '';
	return `${S.showDate(iso.slice(0, 10))} ${iso.slice(11, 16)}`;
}

// ---------- điều hướng (giống app chia tiền: nút Back Android dùng được) ----------

function go(hash) {
	history.pushState({ depth: (history.state?.depth ?? 0) + 1 }, '', hash);
	render();
}
function replace(hash) {
	history.replaceState({ depth: history.state?.depth ?? 0 }, '', hash);
	render();
}
function back(parent) {
	if ((history.state?.depth ?? 0) > 0) history.back();
	else replace(parent);
}
window.addEventListener('popstate', render);

let lastHash = null;
function render() {
	const fresh = location.hash !== lastHash;
	lastHash = location.hash;
	const y = window.scrollY;
	renderRoute();
	window.scrollTo(0, fresh ? 0 : y);
}

function renderRoute() {
	const p = location.hash.replace(/^#\/?/, '').split('/').filter(Boolean).map(decodeURIComponent);
	if (!(p[0] === 't' && p[2] === 'new')) draft = null;
	if (!state.user || p[0] === 'name') return renderName();
	if (p[0] === 'send') return renderSend();
	if (p[0] === 'history') return renderHistory();
	if (p[0] === 'day') return renderDay();
	if (p[0] === 'saved') return renderSaved(Number(p[1] || 0));
	if (p[0] === 't' && S.table(state, p[1])) {
		const t = S.table(state, p[1]);
		if (p[2] === 'new') return renderNewRow(t);
		if (p[2] === 'r' && S.rows(state, t.id).some((r) => r.id === p[3])) return renderRow(t, p[3]);
		return renderTable(t);
	}
	return renderHome();
}

function bar(title, backTo, extra = '') {
	const btn = backTo != null ? `<button class="icon-btn" data-act="back" data-to="${esc(backTo)}" aria-label="Back">←</button>` : '';
	return `<header class="bar">${btn}<h1>${esc(title)}</h1>${extra}</header>`;
}

// ---------- màn hình: tên người nhập ----------

function renderName() {
	app.innerHTML = `${bar('Your name', state.user ? '#/' : null)}
	<div class="page form">
		<p class="hint">Your name is written into each update file, so Excel knows who entered what (Import Log sheet).</p>
		<label class="field">Name<input type="text" id="user" value="${esc(state.user)}" autocomplete="name" placeholder="e.g. Huy"></label>
		<button class="btn primary big" data-act="save-name">Save</button>
	</div>`;
	if (!state.user) document.getElementById('user').focus();
}

// ---------- màn hình: trang chính ----------

function renderHome() {
	const d = state.dataset;
	const pending = S.pendingCount(state);
	let body;
	if (!d) {
		body = `<div class="empty">
			<p><b>No data yet.</b></p>
			<p>On the computer: open the project Excel file → <b>Site Update</b> tab → <b>Export to Phone</b>.
			Get the .json file onto this phone (from Google Drive, Zalo, email…), then tap the button below and pick it.</p>
		</div>
		<button class="btn primary big" data-act="receive">Load data from Excel</button>`;
	} else {
		body = `<div class="summary"><b>${esc(d.project || 'Project')}</b>
			<span>Excel data as of ${esc(fmtTime(d.exportedAt))}</span></div>`;
		if (pending) {
			body += `<button class="card pending-card" data-act="nav" data-to="#/send">
				<span class="grow"><b>${pending} unsent change${pending > 1 ? 's' : ''}</b><small>Send them to whoever keeps the Excel file</small></span>
				<span class="tag">Send ›</span></button>`;
		}
		for (const t of d.tables) body += tableCard(t);
		const todayN = d.tables.filter((t) => t.kind === 'fixed').reduce((n, t) => n + S.doneOnDate(state, t, S.today()).reduce((a, x) => a + x.count, 0), 0);
		if (d.tables.some((t) => t.kind === 'fixed' && S.stepFields(t).some((f) => f.type === 'date'))) {
			body += `<button class="card" data-act="nav" data-to="#/day">
				<span class="grow"><b>Daily progress</b><small>Today: ${todayN} step${todayN === 1 ? '' : 's'} done</small></span>
				<span class="tag">›</span></button>`;
		}
		body += `<div class="export">
			<button class="btn" data-act="receive">Load new data from Excel</button>
			<button class="btn" data-act="nav" data-to="#/history">Sent updates (${state.history.length})</button>
		</div>`;
	}
	app.innerHTML = `${bar('Site Update', null)}
	<div class="page">${body}
		<p class="version">User: <button class="link" data-act="nav" data-to="#/name">${esc(state.user)}</button>
		· device ${esc(state.device)} · <span id="ver"></span></p>
	</div>`;
	showVersion();
}

function tableCard(t) {
	const list = S.rows(state, t.id);
	const added = list.filter((r) => r.isNew).length;
	let inner = '';
	if (t.kind === 'fixed') {
		for (const g of S.groupProgress(state, t)) {
			const pct = g.total ? Math.round((g.done / g.total) * 100) : 0;
			inner += `<div class="prog"><span>${esc(g.group || 'Other')}</span><i><em style="width:${pct}%"></em></i>
				<small>${pct}% · ${g.rowsDone}/${list.length} done</small></div>`;
		}
	}
	return `<button class="card table-card" data-act="nav" data-to="#/t/${enc(t.id)}">
		<span class="grow"><b>${esc(t.title)}</b><small>${list.length} rows${added ? ` · ${added} new on this phone` : ''}</small>${inner}</span>
		<span class="tag">›</span></button>`;
}

// ---------- màn hình: tiến độ theo ngày ----------

function shiftDay(iso, n) {
	const d = new Date(`${iso}T12:00:00`);
	d.setDate(d.getDate() + n);
	return S.today(d);
}

function renderDay() {
	const day = ui._day || S.today();
	let html = `${bar('Daily progress', '#/')}
	<div class="filters"><div class="row day-nav">
		<button class="mini-btn" data-act="day-shift" data-n="-1" aria-label="Previous day">◀</button>
		<input type="date" id="day-date" value="${esc(day)}">
		<button class="mini-btn" data-act="day-shift" data-n="1" aria-label="Next day">▶</button>
		${day !== S.today() ? '<button class="mini-btn today" data-act="day-shift" data-n="0">Today</button>' : ''}
	</div></div><div class="page">`;
	let any = false;
	for (const t of state.dataset.tables.filter((x) => x.kind === 'fixed')) {
		const counts = S.doneOnDate(state, t, day).filter((x) => x.count);
		if (!counts.length) continue;
		any = true;
		const total = counts.reduce((a, x) => a + x.count, 0);
		html += `<div class="section"><span>${esc(t.title)} · ${total} step${total === 1 ? '' : 's'} on ${esc(S.showDate(day))}</span></div>
			<div class="card info">`;
		let g = null;
		for (const x of counts) {
			if (x.group !== g) {
				g = x.group;
				html += `<div class="kv"><b class="dgroup">${esc(g || 'Other')}</b></div>`;
			}
			html += `<button class="kv link-row" data-act="day-open" data-t="${esc(t.id)}" data-f="${esc(x.field)}">
				<span>${esc(x.field)}</span><b>${x.count}</b></button>`;
		}
		html += '</div>';
	}
	if (!any) html += `<p class="empty">Nothing recorded on ${esc(S.showDate(day))}.</p>`;
	else html += `<div class="row report-btns">
		<button class="btn primary" data-act="day-share">Share report</button>
		<button class="btn" data-act="day-copy">Copy</button></div>`;
	html += '<p class="hint">Counts dates in Excel plus changes made on this phone. Tap a step to see it in quick entry.</p></div>';
	app.innerHTML = html;
}

/**
 * Báo cáo chữ của một ngày, mỗi hạng mục một khối:
 *   PT and CT test - 19/11/2026: (7 panels)
 *   MV-A01
 *   ...
 */
function dayReport(day) {
	const blocks = [];
	for (const t of state.dataset.tables.filter((x) => x.kind === 'fixed')) {
		const byId = new Map(S.rows(state, t.id).map((r) => [r.id, r]));
		for (const x of S.doneOnDate(state, t, day).filter((c) => c.count)) {
			// tên trong Excel có thể chứa xuống dòng (Alt+Enter): gộp thành một dòng để tin nhắn không bị ngắt
			const oneLine = (v) => String(v).replace(/\s+/g, ' ').trim();
			const names = x.rows.map((id) => oneLine(rowName(t, byId.get(id))))
				.sort((p, q) => p.localeCompare(q, undefined, { numeric: true }));
			blocks.push([`${oneLine(x.field)} - ${S.showDate(day)}: (${x.count} panel${x.count === 1 ? '' : 's'})`, ...names].join('\n'));
		}
	}
	return blocks.join('\n\n');
}

async function copyText(text) {
	try {
		await navigator.clipboard.writeText(text);
		return true;
	} catch {
		// trình duyệt cũ / không cho dùng clipboard: chép qua ô ẩn
		const ta = document.createElement('textarea');
		ta.value = text;
		ta.style.position = 'fixed';
		ta.style.opacity = '0';
		document.body.append(ta);
		ta.select();
		const ok = document.execCommand('copy');
		ta.remove();
		return ok;
	}
}

// ---------- màn hình: danh sách dòng của một bảng ----------

function renderTable(t) {
	const u = uiFor(t.id);
	const steps = S.stepFields(t);
	if (u.step && !S.field(t, u.step)) u.step = '';
	const filterSelects = t.filters.map((f) => {
		const vals = [...new Set(S.rows(state, t.id).map((r) => S.value(state, t.id, r.id, f)).filter(Boolean))]
			.sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
		return `<select data-filter="${esc(f)}" aria-label="${esc(f)}"><option value="">${esc(f)}</option>
			${vals.map((v) => `<option ${u.filters[f] === v ? 'selected' : ''}>${esc(v)}</option>`).join('')}</select>`;
	}).join('');
	const stepSel = steps.length ? `<select id="step" class="step-sel"><option value="">Quick entry by step: (off)</option>
		${groupOptions(steps, u.step)}</select>` : '';
	const stepOpts = u.step ? stepOptions(t, u) : '';
	app.innerHTML = `${bar(t.title, '#/')}
	<div class="filters">
		<input type="search" id="q" placeholder="Search name, group, remark…" value="${esc(u.q)}">
		${filterSelects ? `<div class="row">${filterSelects}</div>` : ''}
		${stepSel}${stepOpts}
	</div>
	<div class="page" id="list"></div>
	${t.kind === 'append' ? `<button class="fab" data-act="nav" data-to="#/t/${enc(t.id)}/new">＋ Add ${esc(t.title)}</button>` : ''}`;
	renderList(t);
}

function groupOptions(fields, selected) {
	const groups = new Map();
	for (const f of fields) {
		if (!groups.has(f.group)) groups.set(f.group, []);
		groups.get(f.group).push(f);
	}
	return [...groups].map(([g, fs]) => `<optgroup label="${esc(g || 'Other')}">
		${fs.map((f) => `<option value="${esc(f.name)}" ${f.name === selected ? 'selected' : ''}>${esc(f.name)}</option>`).join('')}</optgroup>`).join('');
}

function stepOptions(t, u) {
	const f = S.field(t, u.step);
	const dateInput = f.type === 'date'
		? `<label class="inline">Date <input type="date" id="stamp-date" value="${esc(u.date || S.today())}"></label>` : '';
	return `<div class="row step-opts">
		<label class="inline"><input type="checkbox" id="todo" ${u.todo ? 'checked' : ''}> Not done only</label>${dateInput}</div>`;
}

function filteredRows(t, ignoreTodo = false) {
	const u = uiFor(t.id);
	const q = fold(u.q.trim());
	return S.rows(state, t.id).filter((r) => {
		if (q && !fold(`${rowName(t, r)} ${rowInfo(t, r)} ${r.id}`).includes(q)) return false;
		for (const [f, v] of Object.entries(u.filters)) if (v && S.value(state, t.id, r.id, f) !== v) return false;
		if (!ignoreTodo && u.step && u.todo && S.value(state, t.id, r.id, u.step) !== '') return false;
		return true;
	});
}

/**
 * Tiến độ của các dòng khớp bộ lọc (không tính ô "Not done only"):
 * đã chọn bước -> một thanh "đã xong X / Y"; chưa chọn bước mà đang lọc -> bảng mọi bước, bấm để vào nhập nhanh.
 */
function filterProgress(t, u, stepF, steps, active) {
	if (t.kind !== 'fixed' || !steps.length || (!stepF && !active)) return '';
	const scope = filteredRows(t, true);
	const parts = Object.entries(u.filters).filter(([, v]) => v).map(([f, v]) => `${f} ${v}`);
	if (u.q.trim()) parts.push(`"${u.q.trim()}"`);
	const label = parts.length ? parts.join(' · ') : 'all rows';
	const doneOf = (f) => scope.filter((r) => S.value(state, t.id, r.id, f.name) !== '').length;
	if (stepF) {
		const done = doneOf(stepF);
		const extra = stepF.type === 'date' ? stepF.options || [] : [];
		const na = extra.length ? scope.filter((r) => extra.includes(S.value(state, t.id, r.id, stepF.name))).length : 0;
		const pct = scope.length ? Math.round((done / scope.length) * 100) : 0;
		return `<div class="card fprog"><small>${esc(stepF.name)} · ${esc(label)}</small>
			<div class="prog"><span>${done} / ${scope.length}</span><i><em style="width:${pct}%"></em></i>
			<small>${pct}% done${na ? ` · incl. ${na} N/A` : ''}</small></div></div>`;
	}
	let html = `<div class="card fprog"><small>Progress · ${esc(label)} · ${scope.length} rows</small>`;
	let g = null;
	for (const f of steps) {
		if ((f.group || '') !== g) {
			g = f.group || '';
			html += `<div class="kv"><b class="dgroup">${esc(g || 'Other')}</b></div>`;
		}
		const done = doneOf(f);
		const full = scope.length && done === scope.length;
		html += `<button class="kv link-row" data-act="step-open" data-f="${esc(f.name)}">
			<span>${esc(f.name)}</span><b class="${full ? 'ok' : ''}">${done} / ${scope.length}${full ? ' ✓' : ''}</b></button>`;
	}
	return html + '</div>';
}

function renderList(t) {
	const u = uiFor(t.id);
	const list = filteredRows(t);
	const total = S.rows(state, t.id).length;
	const stepF = u.step ? S.field(t, u.step) : null;
	const steps = S.stepFields(t);
	let dayCount = '';
	if (stepF?.type === 'date') {
		const d = u.date || S.today();
		const n = S.rows(state, t.id).filter((r) => S.value(state, t.id, r.id, stepF.name) === d).length;
		dayCount = ` · <b class="daycount">${n} done on ${esc(S.showDate(d))}</b>`;
	}
	const active = Boolean(u.q.trim()) || Object.values(u.filters).some(Boolean);
	let html = filterProgress(t, u, stepF, steps, active);
	html += `<div class="day"><span>${list.length === total ? `${total} rows` : `${list.length} / ${total} rows`}${dayCount}</span>
		${active ? '<button class="link" data-act="clear-filters">Clear filters</button>' : ''}</div>`;
	if (!list.length) html += `<p class="empty small">${u.step && u.todo ? 'All rows have this step done 👍' : 'No rows.'}</p>`;
	for (const r of list) {
		const changed = t.fields.some((f) => S.editState(state, t.id, r.id, f.name)) || (r.isNew && !r.sent);
		let right;
		if (stepF) {
			const v = S.value(state, t.id, r.id, stepF.name);
			const extra = stepF.type === 'date' ? stepF.options || [] : [];
			right = v
				? `<span class="stamp done${extra.includes(v) ? ' na' : ''}">${esc(showValue(stepF, v))}</span>`
				: `<span class="stamps">${extra.map((o) => `<button class="stamp alt" data-act="stamp" data-row="${esc(r.id)}" data-v="${esc(o)}">${esc(o)}</button>`).join('')}<button class="stamp" data-act="stamp" data-row="${esc(r.id)}">${stepF.type === 'mark' ? `＋ ${esc(stepF.mark || 'o')}` : '＋ Today'}</button></span>`;
		} else if (t.kind === 'fixed' && steps.length) {
			const p = S.rowProgress(state, t, r.id);
			right = `<span class="mini"><i><em style="width:${Math.round((p.done / p.total) * 100)}%"></em></i>${p.done}/${p.total}</span>`;
		} else right = '<span class="tag">›</span>';
		html += `<div class="card item${changed ? ' changed' : ''}">
			<button class="grow open" data-act="nav" data-to="#/t/${enc(t.id)}/r/${enc(r.id)}">
				<b>${esc(rowName(t, r))}${r.isNew ? ' <span class="new">new</span>' : ''}</b><small>${esc(rowInfo(t, r))}</small></button>
			${right}</div>`;
	}
	document.getElementById('list').innerHTML = html;
}

function stampRow(t, rowId, fixed) {
	const u = uiFor(t.id);
	const f = S.field(t, u.step);
	const v = fixed || (f.type === 'mark' ? (f.mark || 'o') : (u.date || S.today()));
	const snap = snapshot();
	S.setValue(state, t.id, rowId, f.name, v);
	save();
	renderList(t);
	const r = S.rows(state, t.id).find((x) => x.id === rowId);
	toast(`${rowName(t, r)}: ${f.name} = ${showValue(f, v)}`, { label: 'Undo', fn: () => restore(snap) });
}

// ---------- màn hình: một dòng ----------

function renderRow(t, rowId) {
	const r = S.rows(state, t.id).find((x) => x.id === rowId);
	const info = [...t.filters, ...t.extras].map((name) => {
		const v = S.value(state, t.id, r.id, name);
		return v ? `<div class="kv"><span>${esc(name)}</span><b>${esc(v)}</b></div>` : '';
	}).join('');
	let html = `${bar(rowName(t, r), `#/t/${enc(t.id)}`)}<div class="page">`;
	if (info) html += `<div class="card info">${info}</div>`;
	if (r.isNew) html += `<p class="hint">New row added on this phone${r.sent ? ' (sent, waiting for Excel import)' : ', not sent yet'}.</p>`;
	html += fieldGroups(t, (f) => S.value(state, t.id, r.id, f.name), (f) => S.editState(state, t.id, r.id, f.name));
	if (r.isNew && !r.sent) html += `<button class="btn danger" data-act="del-row" data-row="${esc(r.id)}">Delete this row</button>`;
	html += '</div>';
	app.innerHTML = html;
	app.dataset.table = t.id;
	app.dataset.row = r.id;
}

/** Các ô nhập, chia theo nhóm cột. getVal(f) -> giá trị, getState(f) -> 'unsent' | 'sent' | null. */
function fieldGroups(t, getVal, getState, onlyInput = false) {
	const groups = new Map();
	for (const f of t.fields) {
		if (onlyInput && f.access !== 'input') continue;
		if (!groups.has(f.group)) groups.set(f.group, []);
		groups.get(f.group).push(f);
	}
	let html = '';
	for (const [g, fs] of groups) {
		if (g || groups.size > 1) html += `<div class="section"><span>${esc(g || 'Other')}</span></div>`;
		html += '<div class="card fields">';
		for (const f of fs) html += fieldRow(t, f, getVal(f), getState(f));
		html += '</div>';
	}
	return html;
}

function fieldRow(t, f, v, st) {
	const dot = st ? `<i class="dot ${st}" title="${st === 'unsent' ? 'Not sent' : 'Sent, waiting for Excel import'}"></i>` : '';
	const label = `<span class="fl">${dot}${esc(f.name)}${f.required ? ' <em>*</em>' : ''}</span>`;
	const name = esc(f.name);
	if (f.access !== 'input') return `<div class="frow">${label}<span class="ro">${esc(showValue(f, v)) || '—'}</span></div>`;
	switch (f.type) {
		case 'date': {
			const extra = f.options || [];
			if (v && extra.includes(v)) {
				// giá trị đặc biệt khai báo ở Options (vd. N/A)
				return `<div class="frow">${label}<span class="ctl"><span class="date-val na">${esc(v)}</span>
					<button class="mini-btn" data-act="clear" data-f="${name}" aria-label="Clear">✕</button></span></div>`;
			}
			if (v && !/^\d{4}-\d\d-\d\d$/.test(v)) {
				// ô ngày trong Excel đang ghi chữ (vd. "N/A"): cho sửa dạng chữ
				return `<div class="frow">${label}<span class="ctl"><input type="text" data-f="${name}" value="${esc(v)}">
					<button class="mini-btn" data-act="clear" data-f="${name}" aria-label="Clear">✕</button></span></div>`;
			}
			const picker = `<input type="date" class="hidden-date" data-f="${name}" value="${esc(v)}" tabindex="-1" aria-hidden="true">`;
			const ctl = v
				? `<button class="date-val" data-act="pick">${esc(S.showDate(v))}</button>
					<button class="mini-btn" data-act="clear" data-f="${name}" aria-label="Clear">✕</button>`
				: `<button class="mini-btn today" data-act="today" data-f="${name}">Today</button>
					<button class="mini-btn" data-act="pick" aria-label="Pick another date">📅</button>
					${extra.map((o) => `<button class="mini-btn opt" data-act="setv" data-f="${name}" data-v="${esc(o)}">${esc(o)}</button>`).join('')}`;
			return `<div class="frow">${label}<span class="ctl">${picker}${ctl}</span></div>`;
		}
		case 'mark': {
			const on = v !== '';
			return `<div class="frow">${label}<button class="toggle ${on ? 'on' : ''}" data-act="toggle" data-f="${name}" data-mark="${esc(f.mark || 'o')}">
				${on ? `✓ ${esc(v)}` : 'Not yet'}</button></div>`;
		}
		case 'choice':
			return `<div class="frow">${label}<select data-f="${name}"><option value=""></option>
				${f.options.map((o) => `<option ${o === v ? 'selected' : ''}>${esc(o)}</option>`).join('')}
				${v && !f.options.includes(v) ? `<option selected>${esc(v)}</option>` : ''}</select></div>`;
		case 'link': {
			const lt = S.table(state, f.link);
			const names = lt ? S.rows(state, lt.id).map((r) => rowName(lt, r)) : [];
			return `<div class="frow">${label}<select data-f="${name}"><option value=""></option>
				${names.map((o) => `<option ${o === v ? 'selected' : ''}>${esc(o)}</option>`).join('')}
				${v && !names.includes(v) ? `<option selected>${esc(v)}</option>` : ''}</select></div>`;
		}
		case 'number':
			return `<div class="frow">${label}<input type="text" inputmode="decimal" data-f="${name}" value="${esc(v)}"></div>`;
		default:
			return `<div class="frow col">${label}<textarea rows="2" data-f="${name}">${esc(v)}</textarea></div>`;
	}
}

/** Ghi một ô từ màn hình dòng / màn thêm dòng. redraw = false khi đổi từ ô gõ chữ (vẽ lại lúc rời ô sẽ làm
 *  mất ô người dùng vừa chạm vào tiếp). */
function setField(name, v, redraw = true) {
	if (draft) {
		draft.v[name] = v;
		if (redraw) renderRoute();
		return;
	}
	const tid = app.dataset.table;
	const rid = app.dataset.row;
	const t = S.table(state, tid);
	const f = S.field(t, name);
	if (f?.type === 'number' && v && !/^-?\d+([.,]\d+)?$/.test(v.trim())) {
		toast('Numbers only (use . for decimals).');
		render();
		return;
	}
	if (f?.type === 'number') v = v.replace(',', '.');
	if (S.setValue(state, tid, rid, name, v)) save();
	if (redraw) render();
}

// ---------- màn hình: thêm dòng ----------

function renderNewRow(t) {
	if (!draft || draft.table !== t.id) {
		draft = { table: t.id, v: {} };
		// cột Chọn bắt buộc (vd. STATUS) điền sẵn lựa chọn đầu tiên
		for (const f of t.fields) if (f.required && f.type === 'choice' && f.options.length) draft.v[f.name] = f.options[0];
	}
	app.innerHTML = `${bar(`Add ${t.title}`, `#/t/${enc(t.id)}`)}
	<div class="page form">
		${fieldGroups(t, (f) => draft.v[f.name] ?? '', () => null, true)}
		<p class="error" id="err"></p>
		<button class="btn primary big" data-act="save-row">Save new row</button>
	</div>`;
}

// ---------- màn hình: gửi cập nhật ----------

function renderSend() {
	const items = [];
	for (const [key, e] of Object.entries(state.edits)) {
		if (e.batch != null) continue;
		const [tid, rid, name] = S.splitKey(key);
		const t = S.table(state, tid);
		const r = t && S.rows(state, tid).find((x) => x.id === rid);
		const f = t && S.field(t, name);
		items.push(`<div class="card change"><span class="grow"><b>${esc(r ? rowName(t, r) : rid)}</b>
			<small>${esc(name)}: ${esc(showValue(f, e.old)) || '(empty)'} → <b>${esc(showValue(f, e.new)) || '(cleared)'}</b></small></span></div>`);
	}
	for (const r of state.newRows) {
		if (r.batch != null) continue;
		const t = S.table(state, r.table);
		items.push(`<div class="card change"><span class="grow"><b>＋ New ${esc(t?.title || r.table)}</b>
			<small>${esc(Object.values(r.v).join(' · '))}</small></span></div>`);
	}
	app.innerHTML = `${bar('Send updates', '#/')}
	<div class="page">
		${items.length ? `<p class="hint">Share the update file to <b>Google Drive → SiteUpdate / from-phone</b> (or by Zalo, email… to whoever keeps the
			Excel file). In Excel they click <b>Site Update → Import Updates</b>. Sending the same file twice is harmless.</p>
			${items.join('')}
			<button class="btn primary big" data-act="send">Send update file (${items.length} change${items.length > 1 ? 's' : ''})</button>
			<button class="btn danger" data-act="discard">Discard all unsent changes</button>`
		: '<p class="empty">No unsent changes.</p>'}
	</div>`;
}

async function sendBatch() {
	const b = S.buildBatch(state);
	if (!b) return;
	const how = await shareFile(b.name, b.text);
	if (!how) return;
	S.markSent(state, b);
	save();
	if (how === 'downloaded') return replace('#/saved');
	toast('Update file sent.');
	replace('#/');
}

/** Lỗi lần chia sẻ gần nhất (hiện trên màn "đã lưu vào Download" để chẩn đoán). */
let shareError = '';

/**
 * Chia sẻ file (Drive, Zalo, email…). Gửi dạng .txt và chỉ thử MỘT lần: Chrome Android không cho chia sẻ .json,
 * và sau một lần share() bị từ chối thì lần thử thứ hai mất "cử chỉ người dùng" nên cũng hỏng. Add-in đọc được .txt.
 * Không chia sẻ được thì tải về thư mục Download.
 */
async function shareFile(name, text) {
	const fname = name.replace(/\.json$/, '.txt');
	const file = new File([text], fname, { type: 'text/plain' });
	shareError = '';
	if (navigator.canShare?.({ files: [file] })) {
		try {
			await navigator.share({ files: [file] });
			return 'shared';
		} catch (err) {
			if (err.name === 'AbortError') return null; // người dùng đóng bảng chia sẻ
			shareError = `${err.name}: ${err.message}`;
		}
	} else {
		shareError = navigator.share ? 'This browser cannot share files' : 'This browser has no share panel';
	}
	const a = document.createElement('a');
	a.href = URL.createObjectURL(new Blob([text], { type: 'text/plain' }));
	a.download = fname;
	document.body.append(a);
	a.click();
	a.remove();
	setTimeout(() => URL.revokeObjectURL(a.href), 10000);
	return 'downloaded';
}

// ---------- màn hình: file đã lưu vào Download (không mở được bảng chia sẻ) ----------

function renderSaved(i) {
	const h = state.history[i] || state.history[0];
	const fname = h ? h.name.replace(/\.json$/, '.txt') : '';
	app.innerHTML = `${bar('Saved to Download', '#/')}
	<div class="page">
		<div class="card info"><p>The phone did not open the share panel, so the update file was saved to the
			<b>Download</b> folder instead:</p><p><b>${esc(fname)}</b></p></div>
		<button class="btn primary big" data-act="resend" data-i="${state.history.indexOf(h)}">Try sharing again</button>
		<p class="hint">Or send it yourself: open the <b>Google Drive</b> app → <b>＋</b> → <b>Upload</b> → Download →
			pick the file, then move it into the <b>from-phone</b> folder. (Zalo works too: attach the file from Download.)</p>
		${shareError ? `<p class="hint small">Reason: ${esc(shareError)}</p>` : ''}
		<button class="btn" data-act="nav" data-to="#/">Done</button>
	</div>`;
}

// ---------- màn hình: phiếu đã gửi ----------

function renderHistory() {
	app.innerHTML = `${bar('Sent updates', '#/')}
	<div class="page">
		<p class="hint">Tap an update file to send it again (if the Excel keeper did not get it). Excel skips files it has already imported.</p>
		${state.history.map((h, i) => `<button class="card" data-act="resend" data-i="${i}">
			<span class="grow"><b>${esc(fmtTime(h.createdAt))}</b><small>${h.count} change${h.count > 1 ? 's' : ''} · ${esc(h.name)}</small></span>
			<span class="tag">Resend</span></button>`).join('') || '<p class="empty">No update files sent yet.</p>'}
	</div>`;
}

// ---------- nhận file từ Excel ----------

async function receiveFile(file) {
	let doc;
	try {
		doc = S.parseExport(await file.text());
	} catch (err) {
		alert(err.message);
		return;
	}
	const cur = state.dataset;
	if (cur && cur.project && doc.project && cur.project !== doc.project
		&& !confirm(`This file is for project "${doc.project}", but you are using "${cur.project}". Switch to the new project?`)) return;
	if (cur && doc.exportedAt < cur.exportedAt
		&& !confirm(`This file was exported at ${fmtTime(doc.exportedAt)}, older than your current data (${fmtTime(cur.exportedAt)}). Use it anyway?`)) return;
	const r = S.receiveExport(state, doc);
	save();
	draft = null;
	let msg = `Data loaded (${doc.tables.map((t) => `${t.title}: ${t.rows.length}`).join(', ')}).`;
	if (r.applied) msg += ` ${r.applied} of your changes are now in Excel.`;
	if (r.kept) msg += ` ${r.kept} changes not in Excel yet, kept.`;
	if (r.replaced) msg += ` ${r.replaced} sent change(s) were edited in Excel since, now showing Excel's value.`;
	toast(msg);
	if (r.changedByOthers) {
		alert(`${r.changedByOthers} cell(s) you changed (not sent yet) were also changed by someone else in Excel. When you send, Excel will put them in the "Needs Review" sheet.`);
	}
	replace('#/');
}

// ---------- sự kiện ----------

app.addEventListener('click', (e) => {
	const el = e.target.closest('[data-act]');
	if (!el) return;
	const act = el.dataset.act;
	const p = location.hash.replace(/^#\/?/, '').split('/').map(decodeURIComponent);
	const t = p[0] === 't' ? S.table(state, p[1]) : null;
	switch (act) {
		case 'nav': return go(el.dataset.to);
		case 'back': draft = null; return back(el.dataset.to);
		case 'save-name': {
			const v = document.getElementById('user').value.trim();
			if (!v) return toast('Please enter your name.');
			state.user = v;
			save();
			return replace('#/');
		}
		case 'receive': return document.getElementById('file').click();
		case 'stamp': return stampRow(t, el.dataset.row, el.dataset.v);
		case 'step-open': {
			const u = uiFor(t.id);
			u.step = el.dataset.f;
			saveUi();
			return renderTable(t);
		}
		case 'clear-filters': {
			const u = uiFor(t.id);
			u.q = '';
			u.filters = {};
			saveUi();
			return renderTable(t);
		}
		case 'today': return setField(el.dataset.f, S.today());
		case 'day-shift': {
			const n = Number(el.dataset.n);
			ui._day = n ? shiftDay(ui._day || S.today(), n) : '';
			if (ui._day === S.today()) ui._day = '';
			saveUi();
			return renderDay();
		}
		case 'day-copy':
			return copyText(dayReport(ui._day || S.today())).then((ok) => toast(ok ? 'Report copied. Paste it into Zalo / a message.' : 'Could not copy on this phone.'));
		case 'day-share': {
			const text = dayReport(ui._day || S.today());
			if (navigator.share) {
				return navigator.share({ text }).catch((err) => {
					if (err.name !== 'AbortError') copyText(text).then((ok) => ok && toast('Report copied instead. Paste it into a message.'));
				});
			}
			return copyText(text).then((ok) => toast(ok ? 'Report copied. Paste it into Zalo / a message.' : 'Could not copy on this phone.'));
		}
		case 'day-open': {
			const u = uiFor(el.dataset.t);
			u.step = el.dataset.f;
			u.todo = false;
			u.date = (ui._day || S.today()) === S.today() ? '' : ui._day;
			saveUi();
			return go(`#/t/${enc(el.dataset.t)}`);
		}
		case 'setv': return setField(el.dataset.f, el.dataset.v);
		case 'pick': {
			const input = el.closest('.frow').querySelector('.hidden-date');
			try { input.showPicker(); } catch { input.focus(); input.click(); }
			return;
		}
		case 'clear': return setField(el.dataset.f, '');
		case 'toggle': {
			const on = el.classList.contains('on');
			return setField(el.dataset.f, on ? '' : el.dataset.mark);
		}
		case 'del-row':
			if (!confirm('Delete this new row?')) return;
			S.deleteNewRow(state, t.id, el.dataset.row);
			save();
			return back(`#/t/${enc(t.id)}`);
		case 'save-row': {
			const miss = S.missingRequired(t, draft.v);
			if (miss.length) {
				document.getElementById('err').textContent = `Required: ${miss.join(', ')}`;
				return;
			}
			S.addRow(state, t.id, draft.v);
			save();
			draft = null;
			toast(`New ${t.title} added (not sent yet).`);
			return back(`#/t/${enc(t.id)}`);
		}
		case 'send': return sendBatch();
		case 'discard':
			if (!confirm('Discard all unsent changes? This cannot be undone.')) return;
			S.discardPending(state);
			save();
			return replace('#/');
		case 'resend': {
			const h = state.history[Number(el.dataset.i)];
			return shareFile(h.name, h.text).then((how) => {
				if (how === 'downloaded') return location.hash.startsWith('#/saved') ? renderSaved(Number(el.dataset.i)) : go(`#/saved/${el.dataset.i}`);
				if (how && location.hash.startsWith('#/saved')) replace('#/');
				if (how) toast('Update file sent again.');
			});
		}
	}
});

app.addEventListener('change', (e) => {
	const el = e.target;
	const p = location.hash.replace(/^#\/?/, '').split('/').map(decodeURIComponent);
	const t = p[0] === 't' ? S.table(state, p[1]) : null;
	if (el.dataset.f) return setField(el.dataset.f, el.value, !(el.tagName === 'TEXTAREA' || el.type === 'text'));
	if (el.id === 'day-date') {
		ui._day = el.value && el.value !== S.today() ? el.value : '';
		saveUi();
		return renderDay();
	}
	if (!t) return;
	const u = uiFor(t.id);
	if (el.dataset.filter) {
		u.filters[el.dataset.filter] = el.value;
	} else if (el.id === 'step') {
		u.step = el.value;
		saveUi();
		return renderTable(t);
	} else if (el.id === 'todo') {
		u.todo = el.checked;
	} else if (el.id === 'stamp-date') {
		u.date = el.value === S.today() ? '' : el.value;
	} else return;
	saveUi();
	renderList(t);
});

app.addEventListener('input', (e) => {
	if (e.target.id !== 'q') return;
	const t = S.table(state, decodeURIComponent(location.hash.split('/')[2] || ''));
	uiFor(t.id).q = e.target.value;
	saveUi();
	renderList(t);
});

app.addEventListener('keydown', (e) => {
	if (e.key === 'Enter' && e.target.id === 'user') document.querySelector('[data-act="save-name"]').click();
});

document.getElementById('file').addEventListener('change', (e) => {
	const f = e.target.files[0];
	e.target.value = '';
	if (f) receiveFile(f);
});

// ---------- PWA ----------

function showVersion() {
	const el = document.getElementById('ver');
	if (!el || !navigator.serviceWorker?.controller) return;
	caches.keys().then((k) => { el.textContent = k.find((x) => x.startsWith('site-update-'))?.replace('site-update-', '') || ''; });
}

if ('serviceWorker' in navigator && location.protocol === 'https:') {
	navigator.serviceWorker.register('sw.js').then((reg) => {
		document.addEventListener('visibilitychange', () => { if (!document.hidden) reg.update(); });
	});
	let reloading = false;
	navigator.serviceWorker.addEventListener('controllerchange', () => {
		if (reloading) return;
		const b = document.getElementById('update');
		b.hidden = false;
		b.onclick = () => { reloading = true; location.reload(); };
	});
}
navigator.storage?.persist?.();

render();
