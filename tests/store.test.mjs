import { test } from 'node:test';
import assert from 'node:assert/strict';
import * as S from '../app/store.js';

const exportDoc = () => ({
	format: 'site-update/1', exportId: 'E1', project: 'Demo', tables: [
		{ id: 'panels', title: 'Tủ', kind: 'fixed', nameField: 'NAME', filters: ['GROUP'], extras: [],
			fields: [
				{ name: 'Put', group: 'INST', type: 'date', access: 'input', options: [], mark: '', required: false, link: '' },
				{ name: 'Del', group: 'INIT', type: 'mark', access: 'input', options: [], mark: 'o', required: false, link: '' },
				{ name: 'Pct', group: '', type: 'text', access: 'view', options: [], mark: '', required: false, link: '' }],
			rows: [{ id: 'P0001', v: { NAME: 'A1', GROUP: 'G1', Put: '2026-11-01', Del: 'o' } }, { id: 'P0002', v: { NAME: 'A2', GROUP: 'G1' } }] },
		{ id: 'pending', title: 'Pending', kind: 'append', nameField: 'DESC', filters: [], extras: [],
			fields: [{ name: 'DESC', group: '', type: 'text', access: 'input', options: [], mark: '', required: true, link: '' }],
			rows: [] }],
});

function fresh() {
	const s = S.emptyState();
	s.user = 'Huy';
	S.receiveExport(s, exportDoc());
	return s;
}

test('setValue ghi old/new, sửa về giá trị cũ thì bỏ', () => {
	const s = fresh();
	assert.equal(S.setValue(s, 'panels', 'P0002', 'Put', '2026-12-05'), true);
	assert.equal(S.value(s, 'panels', 'P0002', 'Put'), '2026-12-05');
	assert.equal(S.pendingCount(s), 1);
	S.setValue(s, 'panels', 'P0002', 'Put', '2026-12-06');
	const e = s.edits[S.cellKey('panels', 'P0002', 'Put')];
	assert.equal(e.old, '');
	assert.equal(e.new, '2026-12-06');
	S.setValue(s, 'panels', 'P0002', 'Put', '');
	assert.equal(S.pendingCount(s), 0);
	assert.equal(S.setValue(s, 'panels', 'P0001', 'Del', 'o'), false);
});

test('tiến độ theo dòng và nhóm', () => {
	const s = fresh();
	const t = S.table(s, 'panels');
	assert.deepEqual(S.rowProgress(s, t, 'P0001'), { done: 2, total: 2 });
	S.setValue(s, 'panels', 'P0002', 'Del', 'o');
	const g = S.groupProgress(s, t).find((x) => x.group === 'INIT');
	assert.equal(g.done, 2);
	assert.equal(g.rowsDone, 2);
});

test('gửi phiếu, sửa tiếp sau khi gửi lấy old = giá trị đã gửi', () => {
	const s = fresh();
	S.setValue(s, 'panels', 'P0002', 'Put', '2026-12-05');
	const id = S.addRow(s, 'pending', { DESC: 'Thiếu bulông' });
	S.setValue(s, 'pending', id, 'DESC', 'Thiếu bulông M12');
	const b = S.buildBatch(s, new Date(2026, 11, 6, 16, 5, 9));
	assert.equal(b.doc.format, 'site-update-changes/1');
	assert.equal(b.doc.changes.length, 1);
	assert.equal(b.doc.newRows[0].v.DESC, 'Thiếu bulông M12');
	assert.equal(b.name, 'update_Huy_20261206-1605.json');
	S.markSent(s, b);
	assert.equal(S.pendingCount(s), 0);
	assert.equal(S.buildBatch(s), null);
	assert.equal(S.editState(s, 'panels', 'P0002', 'Put'), 'sent');
	S.setValue(s, 'panels', 'P0002', 'Put', '2026-12-07');
	const e = s.edits[S.cellKey('panels', 'P0002', 'Put')];
	assert.deepEqual([e.old, e.new, e.batch], ['2026-12-05', '2026-12-07', null]);
	// sửa dòng mới đã gửi -> thành thay đổi thường
	S.setValue(s, 'pending', id, 'DESC', 'Đã có hàng');
	assert.equal(S.buildBatch(s).doc.changes.find((c) => c.table === 'pending').old, 'Thiếu bulông M12');
});

test('nhận bản xuất mới: bỏ thay đổi Excel đã có, giữ cái chưa nhập, đếm cái bị sửa chỗ khác', () => {
	const s = fresh();
	S.setValue(s, 'panels', 'P0002', 'Put', '2026-12-05');
	S.setValue(s, 'panels', 'P0002', 'Del', 'o');
	S.setValue(s, 'panels', 'P0001', 'Put', '2026-11-02');
	const id = S.addRow(s, 'pending', { DESC: 'x' });
	S.markSent(s, S.buildBatch(s));
	const doc = exportDoc();
	doc.tables[0].rows[1].v.Put = '2026-12-05';             // đã nhập
	doc.tables[0].rows[0].v.Put = '2026-10-30';             // người khác sửa
	doc.tables[1].rows.push({ id, v: { DESC: 'x' } });       // dòng mới đã nhập
	const r = S.receiveExport(s, doc);
	assert.equal(r.applied, 2);
	assert.equal(r.kept, 1);                                 // Del: Excel chưa nhập, vẫn chờ
	assert.equal(r.replaced, 1);                             // đã gửi, Excel sửa khác -> theo Excel
	assert.equal(S.value(s, 'panels', 'P0001', 'Put'), '2026-10-30');
	assert.equal(S.editState(s, 'panels', 'P0001', 'Put'), null);
	assert.equal(s.newRows.length, 0);
	assert.equal(S.rows(s, 'pending').length, 1);
});

test('parseExport từ chối file sai', () => {
	assert.throws(() => S.parseExport('abc'), /JSON/);
	assert.throws(() => S.parseExport('{"format":"site-update-changes/1"}'), /update file/);
	assert.equal(S.parseExport('﻿' + JSON.stringify(exportDoc())).exportId, 'E1');
});

test('bắt buộc và hủy thay đổi', () => {
	const s = fresh();
	assert.deepEqual(S.missingRequired(S.table(s, 'pending'), {}), ['DESC']);
	S.setValue(s, 'panels', 'P0002', 'Put', '2026-12-05');
	S.addRow(s, 'pending', { DESC: 'x' });
	S.discardPending(s);
	assert.equal(S.pendingCount(s), 0);
	assert.equal(S.showDate('2026-12-05'), '05/12/2026');
});

test('đếm số dòng xong theo ngày', () => {
	const s = fresh();
	const t = S.table(s, 'panels');
	const before = S.doneOnDate(s, t, '2026-12-05').find((x) => x.field === 'Put').count;
	S.setValue(s, 'panels', 'P0002', 'Put', '2026-12-05');
	const after = S.doneOnDate(s, t, '2026-12-05');
	assert.equal(after.find((x) => x.field === 'Put').count, before + 1);
	assert.ok(after.every((x) => x.field !== 'Del'));              // cột Dấu không có ngày
});

test('phiếu đã nhập rồi bị xóa trong Excel: theo Excel, hết chờ', () => {
	const s = fresh();
	S.setValue(s, 'panels', 'P0002', 'Put', '2026-12-05');      // gốc trống
	const b = S.buildBatch(s);
	S.markSent(s, b);
	const doc = exportDoc();                                      // Excel đã nhập rồi xóa -> vẫn trống
	let r = S.receiveExport(s, doc);
	assert.equal(S.editState(s, 'panels', 'P0002', 'Put'), 'sent'); // không có danh sách: vẫn chờ (như cũ)
	doc.imported = [b.doc.batchId];
	r = S.receiveExport(s, doc);
	assert.equal(r.replaced, 1);
	assert.equal(S.value(s, 'panels', 'P0002', 'Put'), '');
	assert.equal(S.editState(s, 'panels', 'P0002', 'Put'), null);
});
