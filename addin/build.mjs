// Chuẩn bị mã VBA để nhập vào Excel: trình soạn VBA chỉ hiểu bảng mã ANSI, nên
//  - chuỗi "…" có ký tự ngoài ASCII  -> U("…~XXXX…")  (SU_Util.U giải mã lúc chạy)
//  - chú thich '… có dấu             -> bỏ dấu
// Đọc addin/src/*.bas, ghi addin/build/*.bas (ASCII, CRLF).
import { readdirSync, readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { join, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

const here = dirname(fileURLToPath(import.meta.url));
const srcDir = join(here, 'src');
const outDir = join(here, 'build');
mkdirSync(outDir, { recursive: true });

const stripMarks = (s) => s.normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/đ/g, 'd').replace(/Đ/g, 'D')
	.replace(/[^\x00-\x7f]/g, (c) => ({ '…': '...', '–': '-', '—': '-', '→': '->', '•': '*', '“': '"', '”': '"' }[c] ?? '?'));

function encodeLiteral(body) {
	// body = nội dung giữa hai dấu " (dấu "" bên trong vẫn để nguyên)
	if (!/[^\x00-\x7f]/.test(body)) return `"${body}"`;
	let out = '';
	for (const ch of body.normalize('NFC')) {
		const code = ch.codePointAt(0);
		if (ch === '~') out += '~~';
		else if (code > 0xffff) out += '?';
		else if (code > 127) out += '~' + code.toString(16).toUpperCase().padStart(4, '0');
		else out += ch;
	}
	return `U("${out}")`;
}

function convertLine(line, file, no) {
	let out = '';
	let i = 0;
	while (i < line.length) {
		const ch = line[i];
		if (ch === '"') {
			let j = i + 1;
			let body = '';
			for (;;) {
				if (j >= line.length) throw new Error(`${file}:${no}: chuỗi chưa đóng`);
				if (line[j] === '"') {
					if (line[j + 1] === '"') { body += '""'; j += 2; continue; }
					break;
				}
				body += line[j++];
			}
			out += encodeLiteral(body);
			i = j + 1;
		} else if (ch === "'") {
			out += stripMarks(line.slice(i));
			break;
		} else {
			if (ch.charCodeAt(0) > 127) throw new Error(`${file}:${no}: ký tự ngoài ASCII trong mã: ${ch}`);
			out += ch;
			i++;
		}
	}
	if (/^\s*(Public |Private )?Const .*U\("/.test(out)) throw new Error(`${file}:${no}: Const không được chứa chữ có dấu`);
	return out;
}

for (const name of readdirSync(srcDir).filter((f) => f.endsWith('.bas'))) {
	const lines = readFileSync(join(srcDir, name), 'utf8').replace(/^﻿/, '').split(/\r?\n/);
	const out = lines.map((l, k) => convertLine(l, name, k + 1)).join('\r\n');
	writeFileSync(join(outDir, name), out, 'latin1');
	console.log('ok', name);
}
