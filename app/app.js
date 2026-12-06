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
		alert('Bộ nhớ trình duyệt đầy, không lưu được. Hãy gửi cập nhật rồi nhận lại dữ liệu mới.');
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
	if (p[0] === 't' && S.table(state, p[1])) {
		const t = S.table(state, p[1]);
		if (p[2] === 'new') return renderNewRow(t);
		if (p[2] === 'r' && S.rows(state, t.id).some((r) => r.id === p[3])) return renderRow(t, p[3]);
		return renderTable(t);
	}
	return renderHome();
}

function bar(title, backTo, extra = '') {
	const btn = backTo != null ? `<button class="icon-btn" data-act="back" data-to="${esc(backTo)}" aria-label="Quay lại">←</button>` : '';
	return `<header class="bar">${btn}<h1>${esc(title)}</h1>${extra}</header>`;
}

// ---------- màn hình: tên người nhập ----------

function renderName() {
	app.innerHTML = `${bar('Tên người nhập', state.user ? '#/' : null)}
	<div class="page form">
		<p class="hint">Tên này ghi vào phiếu cập nhật để trong Excel biết ai nhập (sheet Nhật ký).</p>
		<label class="field">Tên của bạn<input type="text" id="user" value="${esc(state.user)}" autocomplete="name" placeholder="VD: Huy"></label>
		<button class="btn primary big" data-act="save-name">Lưu</button>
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
			<p><b>Chưa có dữ liệu.</b></p>
			<p>Trên máy tính: mở file Excel dự án → tab <b>Công trường</b> → <b>Xuất cho điện thoại</b>.
			Gửi file .json sang điện thoại (Zalo, email…), tải về máy, rồi bấm nút dưới.</p>
		</div>
		<button class="btn primary big" data-act="receive">Nhận dữ liệu từ Excel</button>`;
	} else {
		body = `<div class="summary"><b>${esc(d.project || 'Dự án')}</b>
			<span>Dữ liệu Excel lúc ${esc(fmtTime(d.exportedAt))}</span></div>`;
		if (pending) {
			body += `<button class="card pending-card" data-act="nav" data-to="#/send">
				<span class="grow"><b>${pending} thay đổi chưa gửi</b><small>Gửi về cho người giữ file Excel</small></span>
				<span class="tag">Gửi ›</span></button>`;
		}
		for (const t of d.tables) body += tableCard(t);
		body += `<div class="export">
			<button class="btn" data-act="receive">Nhận dữ liệu mới từ Excel</button>
			<button class="btn" data-act="nav" data-to="#/history">Phiếu đã gửi (${state.history.length})</button>
		</div>`;
	}
	app.innerHTML = `${bar('Nhập liệu công trường', null)}
	<div class="page">${body}
		<p class="version">Người nhập: <button class="link" data-act="nav" data-to="#/name">${esc(state.user)}</button>
		· máy ${esc(state.device)} · <span id="ver"></span></p>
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
			inner += `<div class="prog"><span>${esc(g.group || 'Khác')}</span><i><em style="width:${pct}%"></em></i>
				<small>${pct}% · ${g.rowsDone}/${list.length} xong</small></div>`;
		}
	}
	return `<button class="card table-card" data-act="nav" data-to="#/t/${enc(t.id)}">
		<span class="grow"><b>${esc(t.title)}</b><small>${list.length} dòng${added ? ` · ${added} mới trên máy này` : ''}</small>${inner}</span>
		<span class="tag">›</span></button>`;
}

// ---------- màn hình: danh sách dòng của một bảng ----------

function renderTable(t) {
	const u = uiFor(t.id);
	const steps = S.stepFields(t);
	if (u.step && !S.field(t, u.step)) u.step = '';
	const filterSelects = t.filters.map((f) => {
		const vals = [...new Set(S.rows(state, t.id).map((r) => S.value(state, t.id, r.id, f)).filter(Boolean))]
			.sort((a, b) => a.localeCompare(b, 'vi', { numeric: true }));
		return `<select data-filter="${esc(f)}" aria-label="${esc(f)}"><option value="">${esc(f)}</option>
			${vals.map((v) => `<option ${u.filters[f] === v ? 'selected' : ''}>${esc(v)}</option>`).join('')}</select>`;
	}).join('');
	const stepSel = steps.length ? `<select id="step" class="step-sel"><option value="">Ghi nhanh theo bước: (không)</option>
		${groupOptions(steps, u.step)}</select>` : '';
	const stepOpts = u.step ? stepOptions(t, u) : '';
	app.innerHTML = `${bar(t.title, '#/')}
	<div class="filters">
		<input type="search" id="q" placeholder="Tìm tên, nhóm, ghi chú…" value="${esc(u.q)}">
		${filterSelects ? `<div class="row">${filterSelects}</div>` : ''}
		${stepSel}${stepOpts}
	</div>
	<div class="page" id="list"></div>
	${t.kind === 'append' ? `<button class="fab" data-act="nav" data-to="#/t/${enc(t.id)}/new">＋ Thêm ${esc(t.title)}</button>` : ''}`;
	renderList(t);
}

function groupOptions(fields, selected) {
	const groups = new Map();
	for (const f of fields) {
		if (!groups.has(f.group)) groups.set(f.group, []);
		groups.get(f.group).push(f);
	}
	return [...groups].map(([g, fs]) => `<optgroup label="${esc(g || 'Khác')}">
		${fs.map((f) => `<option value="${esc(f.name)}" ${f.name === selected ? 'selected' : ''}>${esc(f.name)}</option>`).join('')}</optgroup>`).join('');
}

function stepOptions(t, u) {
	const f = S.field(t, u.step);
	const dateInput = f.type === 'date'
		? `<label class="inline">Ngày <input type="date" id="stamp-date" value="${esc(u.date || S.today())}"></label>` : '';
	return `<div class="row step-opts">
		<label class="inline"><input type="checkbox" id="todo" ${u.todo ? 'checked' : ''}> Chỉ chưa xong</label>${dateInput}</div>`;
}

function filteredRows(t) {
	const u = uiFor(t.id);
	const q = fold(u.q.trim());
	return S.rows(state, t.id).filter((r) => {
		if (q && !fold(`${rowName(t, r)} ${rowInfo(t, r)} ${r.id}`).includes(q)) return false;
		for (const [f, v] of Object.entries(u.filters)) if (v && S.value(state, t.id, r.id, f) !== v) return false;
		if (u.step && u.todo && S.value(state, t.id, r.id, u.step) !== '') return false;
		return true;
	});
}

function renderList(t) {
	const u = uiFor(t.id);
	const list = filteredRows(t);
	const total = S.rows(state, t.id).length;
	const stepF = u.step ? S.field(t, u.step) : null;
	const steps = S.stepFields(t);
	let html = `<div class="day"><span>${list.length === total ? `${total} dòng` : `${list.length} / ${total} dòng`}</span>
		${u.q || Object.values(u.filters).some(Boolean) ? '<button class="link" data-act="clear-filters">Bỏ lọc</button>' : ''}</div>`;
	if (!list.length) html += `<p class="empty small">${u.step && u.todo ? 'Tất cả đã xong bước này 👍' : 'Không có dòng nào.'}</p>`;
	for (const r of list) {
		const changed = t.fields.some((f) => S.editState(state, t.id, r.id, f.name)) || (r.isNew && !r.sent);
		let right;
		if (stepF) {
			const v = S.value(state, t.id, r.id, stepF.name);
			right = v
				? `<span class="stamp done">${esc(showValue(stepF, v))}</span>`
				: `<button class="stamp" data-act="stamp" data-row="${esc(r.id)}">${stepF.type === 'mark' ? `＋ ${esc(stepF.mark || 'o')}` : '＋ Ghi'}</button>`;
		} else if (t.kind === 'fixed' && steps.length) {
			const p = S.rowProgress(state, t, r.id);
			right = `<span class="mini"><i><em style="width:${Math.round((p.done / p.total) * 100)}%"></em></i>${p.done}/${p.total}</span>`;
		} else right = '<span class="tag">›</span>';
		html += `<div class="card item${changed ? ' changed' : ''}">
			<button class="grow open" data-act="nav" data-to="#/t/${enc(t.id)}/r/${enc(r.id)}">
				<b>${esc(rowName(t, r))}${r.isNew ? ' <span class="new">mới</span>' : ''}</b><small>${esc(rowInfo(t, r))}</small></button>
			${right}</div>`;
	}
	document.getElementById('list').innerHTML = html;
}

function stampRow(t, rowId) {
	const u = uiFor(t.id);
	const f = S.field(t, u.step);
	const v = f.type === 'mark' ? (f.mark || 'o') : (u.date || S.today());
	const snap = snapshot();
	S.setValue(state, t.id, rowId, f.name, v);
	save();
	renderList(t);
	const r = S.rows(state, t.id).find((x) => x.id === rowId);
	toast(`${rowName(t, r)}: ${f.name} = ${showValue(f, v)}`, { label: 'Hoàn tác', fn: () => restore(snap) });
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
	if (r.isNew) html += `<p class="hint">Dòng mới thêm trên máy này${r.sent ? ' (đã gửi, chờ Excel nhập)' : ', chưa gửi'}.</p>`;
	html += fieldGroups(t, (f) => S.value(state, t.id, r.id, f.name), (f) => S.editState(state, t.id, r.id, f.name));
	if (r.isNew && !r.sent) html += `<button class="btn danger" data-act="del-row" data-row="${esc(r.id)}">Xóa dòng này</button>`;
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
		if (g || groups.size > 1) html += `<div class="section"><span>${esc(g || 'Khác')}</span></div>`;
		html += '<div class="card fields">';
		for (const f of fs) html += fieldRow(t, f, getVal(f), getState(f));
		html += '</div>';
	}
	return html;
}

function fieldRow(t, f, v, st) {
	const dot = st ? `<i class="dot ${st}" title="${st === 'unsent' ? 'Chưa gửi' : 'Đã gửi, chờ Excel nhập'}"></i>` : '';
	const label = `<span class="fl">${dot}${esc(f.name)}${f.required ? ' <em>*</em>' : ''}</span>`;
	const name = esc(f.name);
	if (f.access !== 'input') return `<div class="frow">${label}<span class="ro">${esc(showValue(f, v)) || '—'}</span></div>`;
	switch (f.type) {
		case 'date': {
			if (v && !/^\d{4}-\d\d-\d\d$/.test(v)) {
				// ô ngày trong Excel đang ghi chữ (vd. "N/A"): cho sửa dạng chữ
				return `<div class="frow">${label}<span class="ctl"><input type="text" data-f="${name}" value="${esc(v)}">
					<button class="mini-btn" data-act="clear" data-f="${name}" aria-label="Xóa">✕</button></span></div>`;
			}
			const picker = `<input type="date" class="hidden-date" data-f="${name}" value="${esc(v)}" tabindex="-1" aria-hidden="true">`;
			const ctl = v
				? `<button class="date-val" data-act="pick">${esc(S.showDate(v))}</button>
					<button class="mini-btn" data-act="clear" data-f="${name}" aria-label="Xóa">✕</button>`
				: `<button class="mini-btn today" data-act="today" data-f="${name}">Hôm nay</button>
					<button class="mini-btn" data-act="pick" aria-label="Chọn ngày khác">📅</button>`;
			return `<div class="frow">${label}<span class="ctl">${picker}${ctl}</span></div>`;
		}
		case 'mark': {
			const on = v !== '';
			return `<div class="frow">${label}<button class="toggle ${on ? 'on' : ''}" data-act="toggle" data-f="${name}" data-mark="${esc(f.mark || 'o')}">
				${on ? `✓ ${esc(v)}` : 'Chưa'}</button></div>`;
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
		toast('Ô số chỉ nhập chữ số (dùng dấu . cho phần thập phân).');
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
	app.innerHTML = `${bar(`Thêm ${t.title}`, `#/t/${enc(t.id)}`)}
	<div class="page form">
		${fieldGroups(t, (f) => draft.v[f.name] ?? '', () => null, true)}
		<p class="error" id="err"></p>
		<button class="btn primary big" data-act="save-row">Lưu dòng mới</button>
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
			<small>${esc(name)}: ${esc(showValue(f, e.old)) || '(trống)'} → <b>${esc(showValue(f, e.new)) || '(xóa)'}</b></small></span></div>`);
	}
	for (const r of state.newRows) {
		if (r.batch != null) continue;
		const t = S.table(state, r.table);
		items.push(`<div class="card change"><span class="grow"><b>＋ ${esc(t?.title || r.table)} mới</b>
			<small>${esc(Object.values(r.v).join(' · '))}</small></span></div>`);
	}
	app.innerHTML = `${bar('Gửi cập nhật', '#/')}
	<div class="page">
		${items.length ? `<p class="hint">Gửi file này cho người giữ file Excel (Zalo, email…). Trong Excel bấm
			<b>Công trường → Nhập cập nhật</b>. Gửi trùng 2 lần cũng không sao.</p>
			${items.join('')}
			<button class="btn primary big" data-act="send">Gửi phiếu (${items.length} thay đổi)</button>
			<button class="btn danger" data-act="discard">Bỏ tất cả thay đổi chưa gửi</button>`
		: '<p class="empty">Không có thay đổi nào chưa gửi.</p>'}
	</div>`;
}

async function sendBatch() {
	const b = S.buildBatch(state);
	if (!b) return;
	const how = await shareFile(b.name, b.text);
	if (!how) return;
	S.markSent(state, b);
	save();
	toast(how === 'shared' ? 'Đã gửi phiếu.' : 'Đã lưu phiếu vào thư mục Tải xuống, hãy gửi file đó đi.');
	replace('#/');
}

/** Chia sẻ file (Zalo, email…). Máy không chia sẻ được file .json thì thử .txt, cuối cùng là tải về. */
async function shareFile(name, text) {
	const tries = [new File([text], name, { type: 'application/json' }), new File([text], name.replace(/\.json$/, '.txt'), { type: 'text/plain' })];
	for (const file of tries) {
		if (navigator.canShare?.({ files: [file] })) {
			try {
				await navigator.share({ files: [file], title: file.name });
				return 'shared';
			} catch (err) {
				if (err.name === 'AbortError') return null; // người dùng đóng bảng chia sẻ
			}
		}
	}
	const a = document.createElement('a');
	a.href = URL.createObjectURL(new Blob([text], { type: 'application/json' }));
	a.download = name;
	document.body.append(a);
	a.click();
	a.remove();
	setTimeout(() => URL.revokeObjectURL(a.href), 10000);
	return 'downloaded';
}

// ---------- màn hình: phiếu đã gửi ----------

function renderHistory() {
	app.innerHTML = `${bar('Phiếu đã gửi', '#/')}
	<div class="page">
		<p class="hint">Bấm vào phiếu để gửi lại (khi người giữ Excel chưa nhận được). Excel tự bỏ qua phiếu đã nhập.</p>
		${state.history.map((h, i) => `<button class="card" data-act="resend" data-i="${i}">
			<span class="grow"><b>${esc(fmtTime(h.createdAt))}</b><small>${h.count} thay đổi · ${esc(h.name)}</small></span>
			<span class="tag">Gửi lại</span></button>`).join('') || '<p class="empty">Chưa gửi phiếu nào.</p>'}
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
		&& !confirm(`File này của dự án "${doc.project}", đang dùng "${cur.project}". Thay bằng dự án mới?`)) return;
	if (cur && doc.exportedAt < cur.exportedAt
		&& !confirm(`File này xuất lúc ${fmtTime(doc.exportedAt)}, cũ hơn dữ liệu đang có (${fmtTime(cur.exportedAt)}). Vẫn dùng?`)) return;
	const r = S.receiveExport(state, doc);
	save();
	draft = null;
	let msg = `Đã nhận dữ liệu (${doc.tables.map((t) => `${t.title}: ${t.rows.length}`).join(', ')}).`;
	if (r.applied) msg += ` ${r.applied} thay đổi của bạn đã có trong Excel.`;
	if (r.kept) msg += ` ${r.kept} thay đổi chưa có trong Excel, vẫn giữ.`;
	toast(msg);
	if (r.changedByOthers) {
		alert(`${r.changedByOthers} ô bạn sửa (chưa gửi) đã bị người khác sửa trong Excel. Khi bạn gửi, Excel sẽ đưa các ô này vào "Cần xem lại".`);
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
			if (!v) return toast('Nhập tên trước đã.');
			state.user = v;
			save();
			return replace('#/');
		}
		case 'receive': return document.getElementById('file').click();
		case 'stamp': return stampRow(t, el.dataset.row);
		case 'clear-filters': {
			const u = uiFor(t.id);
			u.q = '';
			u.filters = {};
			saveUi();
			return renderTable(t);
		}
		case 'today': return setField(el.dataset.f, S.today());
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
			if (!confirm('Xóa dòng mới này?')) return;
			S.deleteNewRow(state, t.id, el.dataset.row);
			save();
			return back(`#/t/${enc(t.id)}`);
		case 'save-row': {
			const miss = S.missingRequired(t, draft.v);
			if (miss.length) {
				document.getElementById('err').textContent = `Chưa nhập: ${miss.join(', ')}`;
				return;
			}
			S.addRow(state, t.id, draft.v);
			save();
			draft = null;
			toast(`Đã thêm ${t.title} mới (chưa gửi).`);
			return back(`#/t/${enc(t.id)}`);
		}
		case 'send': return sendBatch();
		case 'discard':
			if (!confirm('Bỏ tất cả thay đổi chưa gửi? Không lấy lại được.')) return;
			S.discardPending(state);
			save();
			return replace('#/');
		case 'resend': {
			const h = state.history[Number(el.dataset.i)];
			return shareFile(h.name, h.text).then((how) => how && toast('Đã gửi lại phiếu.'));
		}
	}
});

app.addEventListener('change', (e) => {
	const el = e.target;
	const p = location.hash.replace(/^#\/?/, '').split('/').map(decodeURIComponent);
	const t = p[0] === 't' ? S.table(state, p[1]) : null;
	if (el.dataset.f) return setField(el.dataset.f, el.value, !(el.tagName === 'TEXTAREA' || el.type === 'text'));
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
