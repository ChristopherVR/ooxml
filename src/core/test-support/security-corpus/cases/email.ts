import { zlibSync } from 'fflate';
import { buildCompoundFile, type CompoundFileNode } from '@christophervr/ole2/ole2-tree-write';
import { encodeBase64 } from '../../../digest/base64';
import { encodePng } from '../../../drawingml/raster-encode';
import {
	decompressRtf,
	EmailLimitError,
	exportEmailHtml,
	exportEmailPdf,
	parseEml,
	parseMsg,
	rtfBody,
} from '../../../email/index';
import { msgRecurrence } from '../../../email/msg-recurrence';
import { readSmime } from '../../../email/smime';
import { latin1 } from '../../../email/charsets';
import { EmailBudget } from '../../../email/limits';
import type { SecurityCase } from '../case';

const limitCode = (run: () => unknown) => {
	try {
		run();
		return { code: 'none' };
	} catch (error) {
		return { code: error instanceof EmailLimitError ? error.code : String(error) };
	}
};

/** `levels` multiparts, each holding the next: unbounded, the reader recursed once per level. */
function nestedMultipart(levels: number): Uint8Array {
	const open: string[] = [];
	const close: string[] = [];
	for (let level = 0; level < levels; level++) {
		open.push(`Content-Type: multipart/mixed; boundary="b${level}"\r\n\r\n--b${level}\r\n`);
		close.push(`\r\n--b${level}--`);
	}
	const body = `Subject: deep\r\n${open.join('')}Content-Type: text/plain\r\n\r\nx${close.reverse().join('')}`;
	return new TextEncoder().encode(body);
}

/** A .msg whose attachment storages outnumber the attachment limit. */
function manyMsgAttachments(count: number): Uint8Array {
	const header = new Uint8Array(32);
	const nodes: CompoundFileNode[] = [{ path: ['__properties_version1.0'], data: header }];
	for (let index = 0; index < count; index++)
		nodes.push({
			path: [
				`__attach_version1.0_#${index.toString(16).padStart(8, '0')}`,
				'__properties_version1.0',
			],
			data: new Uint8Array(8),
		});
	return buildCompoundFile(nodes);
}

const binary = (text: string) => {
	const bytes = new Uint8Array(text.length);
	for (let at = 0; at < text.length; at++) bytes[at] = text.charCodeAt(at);
	return bytes;
};

/** A PDF without a cross-reference table, which the reader then rebuilds. */
const pdf = (objects: readonly string[]) =>
	binary(
		`%PDF-1.7\n${objects.map((body, index) => `${index + 1} 0 obj\n${body}\nendobj\n`).join('')}trailer\n<< /Root 1 0 R >>\n%%EOF`,
	);

/** A PDF of `count` pages, each in an object stream of its own that unpacks to 20 MiB. */
function objectStreamBomb(count: number): Uint8Array {
	const pages = Array.from({ length: count }, (_, index) => 3 + count + index);
	let out = '%PDF-1.7\n';
	const rows: number[][] = [[0, 0]];
	const add = (body: string) => {
		rows.push([1, out.length]);
		out += `${rows.length - 1} 0 obj\n${body}\nendobj\n`;
	};
	add('<< /Type /Catalog /Pages 2 0 R >>');
	add(`<< /Type /Pages /Kids [${pages.map((page) => `${page} 0 R`).join(' ')}] >>`);
	const space = ' '.repeat(20 * 1024 * 1024);
	for (const page of pages) {
		const packed = latin1(zlibSync(binary(`${page} 0 << /Type /Page >>${space}`)));
		add(
			`<< /Type /ObjStm /N 1 /First ${`${page} 0 `.length} /Filter /FlateDecode /Length ${packed.length} >>\nstream\n${packed}\nendstream`,
		);
	}
	pages.forEach((_, index) => rows.push([2, 3 + index]));
	const at = out.length;
	const table = rows
		.map(([type, value]) =>
			String.fromCharCode(
				type!,
				value! >> 24,
				(value! >> 16) & 255,
				(value! >> 8) & 255,
				value! & 255,
				0,
			),
		)
		.join('');
	out += `${rows.length} 0 obj\n<< /Type /XRef /W [1 4 1] /Size ${rows.length} /Root 1 0 R /Length ${table.length} >>\nstream\n${table}\nendstream\nendobj\nstartxref\n${at}\n%%EOF`;
	return binary(out);
}

/** What an export with its attached files added says of each. */
async function appended(files: readonly { name: string; bytes: Uint8Array }[]) {
	const { bytes, report } = await exportEmailPdf(
		{
			format: 'eml',
			subject: 'Files',
			to: [],
			cc: [],
			bcc: [],
			headers: [],
			body: { text: 'x' },
			attachments: files.map((file) => ({ ...file, mimeType: '', inline: false })),
			warnings: [],
		},
		{ appendAttachments: true },
	);
	return { bytes, files: report.appended?.map(({ pages, reason }) => reason ?? pages) };
}

const TOO_LARGE = 'the file is damaged, too large or could not be printed';

// Mail is untrusted input whose structure nests and repeats without bound: multiparts in
// multiparts, attached messages in attached messages, thousands of parts, and compressed RTF
// that declares its own output size. Each is refused at a fixed limit before the work it bounds.
export const cases: readonly SecurityCase[] = [
	{
		name: 'MIME multiparts nested thousands deep are refused at the depth limit',
		limits: { ms: 3_000, heapMb: 256 },
		run: () => limitCode(() => parseEml(nestedMultipart(50_000))),
		expected: { code: 'depth' },
	},
	{
		name: 'a .msg with more attachment storages than the limit is refused',
		limits: { ms: 5_000, heapMb: 256 },
		run: () => limitCode(() => parseMsg(manyMsgAttachments(600))),
		expected: { code: 'attachments' },
	},
	{
		name: 'compressed RTF declaring a 4 GB body is refused before allocating it',
		limits: { ms: 1_000, heapMb: 128 },
		run() {
			const input = new Uint8Array(32);
			const view = new DataView(input.buffer);
			view.setUint32(0, 28, true);
			view.setUint32(4, 0xffffffff, true);
			view.setUint32(8, 0x75465a4c, true);
			return limitCode(() => decompressRtf(input, new EmailBudget()));
		},
		expected: { code: 'rtf-size' },
	},
	{
		name: 'email HTML uses its inline picture allowance before embedding another image',
		limits: { ms: 1_000, heapMb: 64 },
		async run() {
			const bytes = encodePng(1, 1, Uint8Array.of(255, 255, 255));
			const result = await exportEmailHtml(
				{
					format: 'eml',
					subject: 'Pictures',
					to: [],
					cc: [],
					bcc: [],
					headers: [],
					body: { html: '<img src="cid:pic@x"><img src="cid:pic@x" alt="second picture">' },
					attachments: [
						{ name: 'pic.png', mimeType: 'image/png', bytes, contentId: 'pic@x', inline: true },
					],
					warnings: [],
				},
				{ maxInlinePictureBytes: 'data:image/png;base64,'.length + encodeBase64(bytes).length },
			);
			return {
				images: (result.html.match(/<img /g) ?? []).length,
				fallback: result.html.includes('[second picture]'),
				omitted: result.report.omitted.map(({ kind }) => kind),
			};
		},
		expected: { images: 1, fallback: true, omitted: ['picture-budget'] },
	},
	{
		name: 'an Outlook recurrence declaring four billion cancelled dates is given up at once',
		limits: { ms: 500, heapMb: 64 },
		run() {
			const bytes = new Uint8Array(64);
			const view = new DataView(bytes.buffer);
			view.setUint16(0, 0x3004, true);
			view.setUint32(14, 1440, true);
			view.setUint32(22, 0x2023, true);
			view.setUint32(34, 0xffffffff, true);
			return msgRecurrence(bytes) ?? 'none';
		},
		expected: 'none',
	},
	{
		name: 'signed data nested a million levels deep is given up at a fixed depth',
		limits: { ms: 1_000, heapMb: 128 },
		run() {
			const nested = new Uint8Array(2_000_000);
			for (let at = 0; at < nested.length; at += 2) nested.set([0x30, 0x80], at);
			// The same within the content's octet string.
			const head = binary(
				'\x30\x80\x06\x09\x2a\x86\x48\x86\xf7\x0d\x01\x07\x02\xa0\x80\x30\x80\x02\x01\x01\x31\x00\x30\x80\x06\x01\x01\xa0\x80',
			);
			const octets = new Uint8Array(head.length + 2_000_000);
			octets.set(head);
			for (let at = head.length; at + 1 < octets.length; at += 2) octets.set([0x24, 0x80], at);
			return [readSmime(nested).kind, readSmime(octets).kind];
		},
		expected: ['unreadable', 'unreadable'],
	},
	{
		name: 'an RTF body keeps a bounded amount of pictures and table columns',
		limits: { ms: 10_000, heapMb: 512 },
		run() {
			// 30 pictures of 1 MiB, then 2,000 rows whose cells all end elsewhere.
			const picture = `{\\pict\\pngblip 89504e47${'00'.repeat(1024 * 1024)}}`;
			const rows = Array.from({ length: 2_000 }, (_, row) => {
				const cells = Array.from(
					{ length: 64 },
					(__, cell) => `\\cellx${(cell + 1) * 400 + row * 16}`,
				);
				return `\\trowd${cells.join('')} ${'x\\cell '.repeat(64)}\\row`;
			});
			const { html = '', omitted } = rtfBody(
				binary(`{\\rtf1 ${picture.repeat(30)}\\par${rows.join('')}}`),
			);
			return {
				pictures: html.split('<img').length - 1,
				notes: html.split('cannot be shown').length - 1,
				rows: html.split('<tr>').length - 1,
				told: omitted?.length,
			};
		},
		expected: { pictures: 23, notes: 7, rows: 2_000, told: 1 },
	},
	{
		name: 'an attached PDF whose pages all inherit large resources holds them once',
		limits: { ms: 10_000, heapMb: 512 },
		async run() {
			const resources = `<< /Font << ${Array.from({ length: 60_000 }, (_, index) => `/F${index} null`).join(' ')} >> >>`;
			const pages = Array.from({ length: 400 }, () => '<< /Type /Page /Parent 2 0 R >>');
			const bytes = pdf([
				'<< /Type /Catalog /Pages 2 0 R >>',
				`<< /Type /Pages /Resources ${resources} /Kids [${pages.map((_, index) => `${index + 3} 0 R`).join(' ')}] >>`,
				...pages,
			]);
			const result = await appended([{ name: 'a.pdf', bytes }]);
			return { files: result.files, small: result.bytes.length < 2 * bytes.length };
		},
		expected: { files: [400], small: true },
	},
	{
		name: 'an attached PDF loses its actions and references to files on other machines',
		limits: { ms: 5_000, heapMb: 256 },
		async run() {
			const { bytes, files } = await appended([
				{
					name: 'a.pdf',
					bytes: pdf([
						'<< /Type /Catalog /Pages 2 0 R /OpenAction << /S /JavaScript /JS (x) >> >>',
						'<< /Type /Pages /Kids [3 0 R] >>',
						'<< /Type /Page /Parent 2 0 R /AA << /O 5 0 R >> /Resources << /XObject << /I 4 0 R >> >> /Annots [<< /Subtype /Link /Rect [0 0 9 9] /A 5 0 R >>] >>',
						'<< /Subtype /Image /Width 1 /Height 1 /F (\\\\\\\\host\\\\share) /Length 0 >>\nstream\n\nendstream',
						'<< /S /GoToR /F (\\\\\\\\host\\\\share) >>',
					]),
				},
			]);
			const text = Array.from(bytes, (byte) => String.fromCharCode(byte)).join('');
			return {
				files,
				left: ['/JavaScript', '/GoToR', '/F <', '/Annots'].filter((key) => text.includes(key)),
			};
		},
		expected: { files: [1], left: [] },
	},
	{
		name: 'messages attached within messages stop at a fixed depth and fetch nothing',
		limits: { ms: 5_000, heapMb: 256 },
		async run() {
			let eml =
				'Subject: end\r\nContent-Type: text/html\r\n\r\n<img src="https://example.test/a.png">';
			for (let level = 0; level < 10; level++)
				eml = `Subject: ${level}\r\nContent-Type: application/octet-stream; name="m.eml"\r\nContent-Disposition: attachment; filename="m.eml"\r\nContent-Transfer-Encoding: base64\r\n\r\n${encodeBase64(binary(eml))}`;
			return (await appended([{ name: 'm.eml', bytes: binary(eml) }])).files;
		},
		expected: [3],
	},
	{
		name: 'an attached PDF whose object streams unpack without end is left out of the export',
		limits: { ms: 15_000, heapMb: 512 },
		async run() {
			return (await appended([{ name: 'a.pdf', bytes: objectStreamBomb(30) }])).files;
		},
		expected: [TOO_LARGE],
	},
];
