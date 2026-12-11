// Logic dữ liệu của app (không đụng tới giao diện, test được bằng Node). Định dạng file: docs/FORMAT.md.
//
// state = {
//   user, device, seq,               // tên người nhập, mã máy (ghép vào mã phiếu / mã dòng mới)
//   dataset,                         // file xuất gần nhất từ Excel (nguyên văn)
//   edits: { key: { old, new, at, batch } },   // ô đã sửa; batch = mã phiếu đã gửi (null = chưa gửi)
//   newRows: [{ table, id, at, v, batch }],     // dòng thêm mới (bảng "Thêm dòng")
//   history: [{ batchId, createdAt, count, name, text }]   // phiếu đã gửi, để gửi lại
// }

export const EXPORT_FORMAT = 'site-update/1';
export const CHANGES_FORMAT = 'site-update-changes/1';
const SEP = '\u0001';

export const cellKey = (table, row, field) => [table, row, field].join(SEP);
export const splitKey = (key) => key.split(SEP);

export function randomId(n = 4) {
	const abc = 'abcdefghijkmnpqrstuvwxyz23456789';
	let s = '';
	for (let i = 0; i < n; i++) s += abc[Math.floor(Math.random() * abc.length)];
	return s;
}

export function emptyState() {
	return { user: '', device: randomId(), seq: 0, dataset: null, edits: {}, newRows: [], history: [] };
}

const pad = (n, w = 2) => String(n).padStart(w, '0');
export const localIso = (d = new Date()) =>
	`${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}T${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
export const today = (d = new Date()) => localIso(d).slice(0, 10);
export const stamp = (d = new Date()) => localIso(d).slice(0, 16).replace(/[-:]/g, '').replace('T', '-');

/** "2026-12-05" -> "05/12/2026"; chuỗi khác giữ nguyên. */
export function showDate(s) {
	const m = /^(\d{4})-(\d\d)-(\d\d)$/.exec(s || '');
	return m ? `${m[3]}/${m[2]}/${m[1]}` : s || '';
}

// ---------- đọc dữ liệu ----------

export function table(state, id) {
	return state.dataset?.tables.find((t) => t.id === id) || null;
}

export function field(t, name) {
	return t.fields.find((f) => f.name === name) || null;
}

/** Các dòng của bảng: dòng từ Excel + dòng thêm mới trên máy này. */
export function rows(state, tableId) {
	const t = table(state, tableId);
	const fromExcel = t ? t.rows.map((r) => ({ id: r.id, v: r.v, isNew: false })) : [];
	const ids = new Set(fromExcel.map((r) => r.id));
	const added = state.newRows.filter((r) => r.table === tableId && !ids.has(r.id))
		.map((r) => ({ id: r.id, v: r.v, isNew: true, sent: r.batch != null }));
	return [...fromExcel, ...added];
}

function findNewRow(state, tableId, rowId) {
	return state.newRows.find((r) => r.table === tableId && r.id === rowId) || null;
}

/** Giá trị gốc (theo Excel lúc xuất, hoặc giá trị lúc tạo dòng mới). */
export function baseValue(state, tableId, rowId, name) {
	const t = table(state, tableId);
	const r = t?.rows.find((x) => x.id === rowId) || findNewRow(state, tableId, rowId);
	return r?.v?.[name] ?? '';
}

/** Giá trị đang hiển thị (đã tính các ô sửa trên máy này). */
export function value(state, tableId, rowId, name) {
	const e = state.edits[cellKey(tableId, rowId, name)];
	return e ? e.new : baseValue(state, tableId, rowId, name);
}

/** 'unsent' | 'sent' | null: ô này đã sửa trên máy chưa gửi / đã gửi nhưng Excel chưa nhập. */
export function editState(state, tableId, rowId, name) {
	const e = state.edits[cellKey(tableId, rowId, name)];
	if (e) return e.batch == null ? 'unsent' : 'sent';
	const nr = findNewRow(state, tableId, rowId);
	if (nr && name in (nr.v || {})) return nr.batch == null ? 'unsent' : 'sent';
	return null;
}

/** Cột theo dõi tiến độ: cột Nhập kiểu Ngày hoặc Dấu. */
export function stepFields(t) {
	return t.fields.filter((f) => f.access === 'input' && (f.type === 'date' || f.type === 'mark'));
}

export function rowProgress(state, t, rowId) {
	const steps = stepFields(t);
	const done = steps.filter((f) => value(state, t.id, rowId, f.name) !== '').length;
	return { done, total: steps.length };
}

/** Số dòng có ngày = date ở từng cột Ngày (kể cả thay đổi trên máy chưa gửi). Cột Dấu không có ngày nên không tính. */
export function doneOnDate(state, t, date) {
	const list = rows(state, t.id);
	return stepFields(t).filter((f) => f.type === 'date').map((f) => {
		const hit = list.filter((r) => value(state, t.id, r.id, f.name) === date);
		return { field: f.name, group: f.group || '', count: hit.length, rows: hit.map((r) => r.id) };
	});
}

/** Tiến độ theo nhóm cột (INSTALLATION, SAT…): % ô đã có giá trị. */
export function groupProgress(state, t) {
	const groups = new Map();
	const list = rows(state, t.id);
	for (const f of stepFields(t)) {
		const g = f.group || '';
		if (!groups.has(g)) groups.set(g, { group: g, done: 0, total: 0, rowsDone: 0, steps: [] });
		groups.get(g).steps.push(f);
	}
	for (const g of groups.values()) {
		for (const r of list) {
			let all = true;
			for (const f of g.steps) {
				g.total++;
				if (value(state, t.id, r.id, f.name) !== '') g.done++;
				else all = false;
			}
			if (all) g.rowsDone++;
		}
	}
	return [...groups.values()];
}

export function pendingCount(state) {
	return Object.values(state.edits).filter((e) => e.batch == null).length
		+ state.newRows.filter((r) => r.batch == null).length;
}

// ---------- sửa ----------

/** Đặt giá trị một ô. Trả về true nếu có thay đổi. */
export function setValue(state, tableId, rowId, name, raw, now = localIso()) {
	const val = String(raw ?? '').replace(/\r\n/g, '\n').trim();
	const nr = findNewRow(state, tableId, rowId);
	if (nr && nr.batch == null) {
		// dòng mới chưa gửi: sửa thẳng vào dòng
		if ((nr.v[name] ?? '') === val) return false;
		if (val === '') delete nr.v[name];
		else nr.v[name] = val;
		nr.at = now;
		return true;
	}
	const key = cellKey(tableId, rowId, name);
	const e = state.edits[key];
	if (e && e.batch == null) {
		if (e.new === val) return false;
		if (val === e.old) delete state.edits[key];
		else Object.assign(e, { new: val, at: now });
		return true;
	}
	// chưa sửa, hoặc đã gửi rồi sửa tiếp: Excel (sau khi nhập phiếu trước) sẽ có giá trị e.new
	const old = e ? e.new : baseValue(state, tableId, rowId, name);
	if (old === val) return false;
	state.edits[key] = { old, new: val, at: now, batch: null };
	return true;
}

export function addRow(state, tableId, values, now = localIso()) {
	state.seq = (state.seq || 0) + 1;
	const id = `N-${state.device}-${pad(state.seq, 4)}`;
	const v = {};
	for (const [k, x] of Object.entries(values)) {
		const s = String(x ?? '').trim();
		if (s) v[k] = s;
	}
	state.newRows.push({ table: tableId, id, at: now, v, batch: null });
	return id;
}

export function deleteNewRow(state, tableId, rowId) {
	const i = state.newRows.findIndex((r) => r.table === tableId && r.id === rowId && r.batch == null);
	if (i < 0) return false;
	state.newRows.splice(i, 1);
	return true;
}

/** Bỏ mọi thay đổi chưa gửi. */
export function discardPending(state) {
	for (const [k, e] of Object.entries(state.edits)) if (e.batch == null) delete state.edits[k];
	state.newRows = state.newRows.filter((r) => r.batch != null);
}

/** Thiếu ô bắt buộc nào (tên cột). */
export function missingRequired(t, v) {
	return t.fields.filter((f) => f.required && f.access === 'input' && !String(v[f.name] ?? '').trim()).map((f) => f.name);
}

// ---------- nhận file từ Excel ----------

export function parseExport(text) {
	let doc;
	try {
		doc = JSON.parse(text.replace(/^﻿/, ''));
	} catch {
		throw new Error('Cannot read this file (not JSON).');
	}
	if (doc?.format === CHANGES_FORMAT) throw new Error('This is an update file for Excel, not a file exported from Excel.');
	if (doc?.format !== EXPORT_FORMAT || !Array.isArray(doc.tables)) throw new Error('Not an "Export to Phone" file from the Site Update add-in.');
	return doc;
}

/**
 * Thay dữ liệu bằng bản xuất mới. Ô đã sửa mà Excel giờ đã có đúng giá trị đó thì coi như đã nhập xong, bỏ đi;
 * dòng mới đã có trong Excel cũng bỏ. Trả về { applied, kept, changedByOthers }.
 */
export function receiveExport(state, doc) {
	state.dataset = doc;
	let applied = 0;
	let kept = 0;
	let changedByOthers = 0;
	let replaced = 0;
	// Bản xuất có danh sách phiếu Excel đã nhập (add-in 1.2+): thay đổi thuộc các phiếu đó coi như đã xử lý xong,
	// Excel là bản gốc dù ô giờ mang giá trị gì (kể cả bị xóa về giá trị cũ sau khi nhập).
	const imported = new Set(Array.isArray(doc.imported) ? doc.imported : []);
	for (const nr of [...state.newRows]) {
		if (table(state, nr.table)?.rows.some((r) => r.id === nr.id) || (nr.batch != null && imported.has(nr.batch))) {
			state.newRows.splice(state.newRows.indexOf(nr), 1);
			applied++;
		}
	}
	for (const [key, e] of Object.entries(state.edits)) {
		const [t, r, f] = splitKey(key);
		const now = baseValue(state, t, r, f);
		if (now === e.new) {
			delete state.edits[key];
			applied++;
		} else if (e.batch != null && (imported.has(e.batch) || now !== e.old)) {
			// đã gửi nhưng Excel giờ có giá trị khác cả cũ lẫn mới: Excel đã sửa ô này (tay, hoặc xung đột lúc nhập).
			// Excel là bản gốc -> bỏ thay đổi trên máy. Phiếu cũ nếu nhập sau sẽ vào sheet Needs Review, không ghi đè.
			delete state.edits[key];
			replaced++;
		} else {
			kept++;
			if (e.batch == null && now !== e.old) changedByOthers++;
		}
	}
	return { applied, kept, changedByOthers, replaced };
}

// ---------- gửi phiếu ----------

/** Tạo phiếu từ các thay đổi chưa gửi (không đổi state). null nếu không có gì. */
export function buildBatch(state, now = new Date()) {
	const changes = Object.entries(state.edits).filter(([, e]) => e.batch == null).map(([key, e]) => {
		const [t, r, f] = splitKey(key);
		return { table: t, row: r, field: f, old: e.old, new: e.new, at: e.at };
	});
	const newRows = state.newRows.filter((r) => r.batch == null).map(({ table: t, id, at, v }) => ({ table: t, id, at, v }));
	if (!changes.length && !newRows.length) return null;
	const createdAt = localIso(now);
	const doc = {
		format: CHANGES_FORMAT,
		batchId: `B-${state.device}-${stamp(now)}${pad(now.getSeconds())}`,
		device: state.device,
		user: state.user,
		project: state.dataset?.project || '',
		createdAt,
		basedOn: state.dataset?.exportId || '',
		changes,
		newRows,
	};
	const who = (state.user || 'phone').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/đ/gi, 'd').replace(/[^\w-]+/g, '-');
	return { doc, name: `update_${who}_${stamp(now)}.json`, text: JSON.stringify(doc, null, 1), count: changes.length + newRows.length };
}

/** Đánh dấu các thay đổi trong phiếu là đã gửi, lưu phiếu vào lịch sử (giữ 30 phiếu gần nhất). */
export function markSent(state, batch) {
	const id = batch.doc.batchId;
	for (const e of Object.values(state.edits)) if (e.batch == null) e.batch = id;
	for (const r of state.newRows) if (r.batch == null) r.batch = id;
	state.history.unshift({ batchId: id, createdAt: batch.doc.createdAt, count: batch.count, name: batch.name, text: batch.text });
	state.history = state.history.slice(0, 30);
}
