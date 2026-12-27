import { zipSync, zlibSync } from 'fflate';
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
import { emailHtmlBlocks } from '../../../email/html-flow';
import { readSmime } from '../../../email/smime';
import { latin1 } from '../../../email/charsets';
import { buildMsg } from '../../../email/test-support/msg-builder';
import { openPdf } from '../../../pdf/index';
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

const utf16 = (text: string) => {
	const bytes = new Uint8Array(text.length * 2);
	for (let at = 0; at < text.length; at++) {
		bytes[at * 2] = text.charCodeAt(at) & 0xff;
		bytes[at * 2 + 1] = text.charCodeAt(at) >> 8;
	}
	return bytes;
};

const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const relationships = (...rows: [id: string, type: string, target: string][]) =>
	binary(
		`<Relationships xmlns="${PACKAGE}/relationships">${rows.map(([id, type, target]) => `<Relationship Id="${id}" Type="${OFFICE}/${type}" Target="${target}"/>`).join('')}</Relationships>`,
	);
const contentTypes = (...parts: [name: string, type: string][]) =>
	binary(
		`<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>${parts.map(([name, type]) => `<Override PartName="/${name}" ContentType="application/vnd.openxmlformats-officedocument.${type}+xml"/>`).join('')}</Types>`,
	);

/** A Word file with the given body and, as relationship `h`, a header. */
function docx(body: string, header = ''): Uint8Array {
	const word = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
	return zipSync({
		'[Content_Types].xml': contentTypes(
			['word/document.xml', 'wordprocessingml.document.main'],
			['word/header1.xml', 'wordprocessingml.header'],
		),
		'_rels/.rels': relationships(['r', 'officeDocument', 'word/document.xml']),
		'word/_rels/document.xml.rels': relationships(['h', 'header', 'header1.xml']),
		'word/header1.xml': binary(`<w:hdr ${word}>${header}</w:hdr>`),
		'word/document.xml': binary(`<w:document ${word}><w:body>${body}</w:body></w:document>`),
	});
}

/** A PowerPoint file of empty slides on one master with many shapes. */
function deck(slides: number, shapes: number): Uint8Array {
	const names = `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${OFFICE}"`;
	const tree = (content: string) =>
		`<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${content}</p:spTree></p:cSld>`;
	const shape = (id: number) =>
		`<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="s"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="900000" cy="900000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp>`;
	const numbers = Array.from({ length: slides }, (_, index) => index + 1);
	const master = tree(Array.from({ length: shapes }, (_, index) => shape(index + 2)).join(''));
	return zipSync({
		'[Content_Types].xml': contentTypes(
			['ppt/presentation.xml', 'presentationml.presentation.main'],
			['ppt/slideMasters/slideMaster1.xml', 'presentationml.slideMaster'],
			['ppt/slideLayouts/slideLayout1.xml', 'presentationml.slideLayout'],
			...numbers.map((n): [string, string] => [`ppt/slides/slide${n}.xml`, 'presentationml.slide']),
		),
		'_rels/.rels': relationships(['r', 'officeDocument', 'ppt/presentation.xml']),
		'ppt/presentation.xml': binary(
			`<p:presentation ${names}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="m"/></p:sldMasterIdLst><p:sldIdLst>${numbers.map((n) => `<p:sldId id="${255 + n}" r:id="s${n}"/>`).join('')}</p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/></p:presentation>`,
		),
		'ppt/_rels/presentation.xml.rels': relationships(
			['m', 'slideMaster', 'slideMasters/slideMaster1.xml'],
			...numbers.map((n): [string, string, string] => [`s${n}`, 'slide', `slides/slide${n}.xml`]),
		),
		'ppt/slideMasters/slideMaster1.xml': binary(
			`<p:sldMaster ${names}>${master}<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="l"/></p:sldLayoutIdLst></p:sldMaster>`,
		),
		'ppt/slideMasters/_rels/slideMaster1.xml.rels': relationships([
			'l',
			'slideLayout',
			'../slideLayouts/slideLayout1.xml',
		]),
		'ppt/slideLayouts/slideLayout1.xml': binary(`<p:sldLayout ${names}>${tree('')}</p:sldLayout>`),
		'ppt/slideLayouts/_rels/slideLayout1.xml.rels': relationships([
			'm',
			'slideMaster',
			'../slideMasters/slideMaster1.xml',
		]),
		...Object.fromEntries(
			numbers.flatMap((n) => [
				[`ppt/slides/slide${n}.xml`, binary(`<p:sld ${names}>${tree('')}</p:sld>`)],
				[
					`ppt/slides/_rels/slide${n}.xml.rels`,
					relationships(['l', 'slideLayout', '../slideLayouts/slideLayout1.xml']),
				],
			]),
		),
	});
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
		limits: { ms: 20_000, heapMb: 512 },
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
		limits: { ms: 30_000, heapMb: 512 },
		async run() {
			return (await appended([{ name: 'a.pdf', bytes: objectStreamBomb(30) }])).files;
		},
		expected: [TOO_LARGE],
	},
	{
		// 1.3 million empty paragraphs in 12 KB ended the process at a 2 GB heap.
		name: 'attached Office files that hold too much are refused before they are read',
		limits: { ms: 10_000, heapMb: 256 },
		async run() {
			const many = (count: number, text: string) => text.repeat(count);
			const { files } = await appended([
				{ name: 'a.docx', bytes: docx(many(1_300_000, '<w:p/>')) },
				{ name: 'b.docx', bytes: docx(`<w:p>${many(1_300_000, '<w:r/>')}</w:p>`) },
				// The part is found by its content, not its name, and in UTF-16, too.
				{
					name: 'c.odt',
					bytes: zipSync({
						mimetype: [binary('application/vnd.oasis.opendocument.text'), { level: 0 }],
						'media/a.png': utf16(`<a>${many(100_000, '<text:p/>')}</a>`),
					}),
				},
				{ name: 'd.pptx', bytes: zipSync({ 'a.xml': binary(many(300_000, '<a:p></a:p>')) }) },
				{ name: 'e.xlsx', bytes: zipSync({ 'a.xml': binary(many(900_000, '<c/>')) }) },
				{ name: 'f.csv', bytes: binary(many(1_000_000, '1,2,3\n')) },
				{ name: 'g.rtf', bytes: binary(`{\\rtf1 ${many(330_000, 'a\\par ')}}`) },
			]);
			return files;
		},
		expected: Array.from({ length: 7 }, () => 'the file holds too much to print'),
	},
	{
		name: 'an attached Word file of endless pages stops while it is laid out',
		limits: { ms: 20_000, heapMb: 768 },
		run: async () =>
			(await appended([{ name: 'a.docx', bytes: docx('<w:p/>'.repeat(59_000)) }])).files,
		expected: ['the attached files have too many pages'],
	},
	{
		// 15 s and more before, in `parseMsg` itself.
		name: 'RTF rows merged into one cell and runs of line breaks take time in proportion',
		limits: { ms: 5_000, heapMb: 512 },
		run() {
			const first = `\\trowd\\clvmgf\\cellx500${'\\par'.repeat(30_000)} a\\cell\\row`;
			const next = '\\trowd\\clvmrg\\clbrdrb\\brdrs\\brdrw10\\cellx500 b\\cell\\row';
			const shaded = `\\trowd${'\\clcbpat1'.repeat(50_000)}\\clvmgf\\cellx500 c\\cell\\row`;
			const color = '{\\colortbl;\\red1\\green1\\blue1;}';
			const merged = rtfBody(
				binary(`{\\rtf1${color}${first}${next.repeat(1_000)}${shaded}${next.repeat(1_000)}}`),
			);
			const breaks = rtfBody(binary(`{\\rtf1 ${`${'\\par'.repeat(100_000)} x`.repeat(3)}}`));
			return {
				cells: merged.html!.split('<td').length - 1,
				shades: merged.html!.split('background-color').length - 1,
				text: breaks.text!.length,
			};
		},
		expected: { cells: 2, shades: 1, text: 300_003 },
	},
	{
		name: 'a .msg name of a million zero characters is trimmed at once',
		limits: { ms: 3_000, heapMb: 256 },
		run: () =>
			parseMsg(buildMsg({ props: [{ id: 0x0037, unicode: `${'\0'.repeat(1_000_000)}x` }] })).subject
				.length,
		expected: 1_000_001,
	},
	{
		name: 'the name of an attached file cannot pass for lines of the list or turn its words round',
		limits: { ms: 5_000, heapMb: 256 },
		async run() {
			const name = `a.pdf${' '.repeat(1_000_000)}\u202e\n2. b.pdf 3 pages.`;
			const { bytes } = await appended([{ name, bytes: binary('MZ') }]);
			const { spans } = await (await openPdf(bytes)).page(0);
			const text = spans.map((span) => span.text).join(' ');
			return {
				numbers: text.match(/\b1\./g)?.length,
				status: text.split('Not added').length - 1,
				turned: /[\u202a-\u202e]/.test(text),
				short: text.length < 600,
			};
		},
		expected: { numbers: 1, status: 1, turned: false, short: true },
	},
	{
		name: 'a file that the body only names in a comment or hides is still listed',
		limits: { ms: 5_000, heapMb: 256 },
		async run() {
			const png = encodeBase64(encodePng(1, 1, Uint8Array.of(1, 2, 3)));
			const listed = [];
			for (const html of ['<!-- cid:c1 -->', '<img src="cid:c1" hidden style="display:none">']) {
				const message = parseEml(
					binary(
						`Subject: S\r\nContent-Type: multipart/related; boundary=b\r\n\r\n--b\r\nContent-Type: text/html\r\n\r\n${html}\r\n--b\r\nContent-Type: image/png; name="a.png"\r\nContent-ID: <c1>\r\nContent-Transfer-Encoding: base64\r\n\r\n${png}\r\n--b--`,
					),
				);
				listed.push((await exportEmailPdf(message)).attachments.length);
				listed.push((await exportEmailHtml(message)).attachments.length);
			}
			return listed;
		},
		expected: [1, 1, 1, 1],
	},
	{
		// The low bytes of these prefixes are those of ">" and a space: 900,000 paragraphs passed.
		name: 'the paragraphs of a UTF-16 Word file count whatever its namespace prefix is',
		limits: { ms: 10_000, heapMb: 256 },
		async run() {
			const files = ['\u043e', '\u0420'].flatMap((prefix) => {
				const little = utf16(`\ufeff<a>${`<${prefix}:p/>`.repeat(100_000)}</a>`);
				const big = little.map((_, at) => little[at ^ 1]!);
				return [little, big].map((part) => ({
					name: 'a.docx',
					bytes: zipSync({ 'word/document.xml': part }),
				}));
			});
			return (await appended(files)).files;
		},
		expected: Array.from({ length: 4 }, () => 'the file holds too much to print'),
	},
	{
		// 2.2 KB took 16 s: the header is drawn on each of the 490 pages.
		name: 'the paragraphs of a Word header count on every page',
		limits: { ms: 10_000, heapMb: 512 },
		async run() {
			const pages = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'.repeat(490);
			const section =
				'<w:sectPr><w:headerReference xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" w:type="default" r:id="h"/></w:sectPr>';
			const bytes = docx(`${pages}${section}`, '<w:p/>'.repeat(2_000));
			return (await appended([{ name: 'a.docx', bytes }])).files;
		},
		expected: ['the file holds too much to print'],
	},
	{
		// 32 s for 491 slides on a master of 2,000 shapes.
		name: 'the shapes of a slide master count on every slide',
		limits: { ms: 15_000, heapMb: 512 },
		run: async () => (await appended([{ name: 'a.pptx', bytes: deck(200, 2_000) }])).files,
		expected: ['the file holds too much to print'],
	},
	{
		name: 'an OpenDocument text whose space elements expand to millions is refused',
		limits: { ms: 5_000, heapMb: 256 },
		async run() {
			const urn = 'urn:oasis:names:tc:opendocument:xmlns:';
			const spaces = '<t:s t:c="65536"/>'.repeat(210);
			const bytes = zipSync({
				mimetype: [binary('application/vnd.oasis.opendocument.text'), { level: 0 }],
				'content.xml': binary(
					`<o:document-content xmlns:o="${urn}office:1.0" xmlns:t="${urn}text:1.0"><o:body><o:text><t:p>a${spaces}b</t:p></o:text></o:body></o:document-content>`,
				),
			});
			return (await appended([{ name: 'a.odt', bytes }])).files;
		},
		expected: [TOO_LARGE],
	},
	{
		// The address was decoded for every link before its length was looked at: 10 s for a file.
		name: 'links that share an address of megabytes are left out without reading it',
		limits: { ms: 5_000, heapMb: 512 },
		async run() {
			const link = '<< /Subtype /Link /Rect [0 0 9 9] /A << /S /URI /URI 4 0 R >> >>';
			const bytes = pdf([
				'<< /Type /Catalog /Pages 2 0 R >>',
				'<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
				`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 99 99] /Annots [${link.repeat(2_000)}] >>`,
				`(https://e.test/${'x'.repeat(4_000_000)})`,
			]);
			return (await appended([{ name: 'a.pdf', bytes }])).files;
		},
		expected: [1],
	},
	{
		// The PowerPoint parser skips what stands in front of the root element, and the count did
		// not look at a part that does not start with a tag.
		name: 'the shapes of a slide part that starts with a letter or a signature count',
		limits: { ms: 10_000, heapMb: 256 },
		async run() {
			const files = ['x', '\u0089PNG\r\n'].map((start) => ({
				name: 'a.pptx',
				bytes: zipSync({ 'ppt/a.png': binary(start + '<p:sp></p:sp>'.repeat(1_000_000)) }),
			}));
			return (await appended(files)).files;
		},
		expected: ['the file holds too much to print', 'the file holds too much to print'],
	},
	{
		name: 'the text of a field or comment in a repeated OpenDocument cell counts each time',
		limits: { ms: 10_000, heapMb: 512 },
		async run() {
			const urn = 'urn:oasis:names:tc:opendocument:xmlns:';
			const long = 'x'.repeat(1_000_000);
			const cells = [
				`<t:title>${long}</t:title>`,
				`<o:annotation><t:p>${long}</t:p></o:annotation>`,
				`<t:title>${'<t:span/>'.repeat(100_000)}</t:title>`,
			];
			return (
				await appended(
					cells.map((cell) => ({
						name: 'a.odt',
						bytes: zipSync({
							mimetype: [binary('application/vnd.oasis.opendocument.text'), { level: 0 }],
							'content.xml': binary(
								`<o:document-content xmlns:o="${urn}office:1.0" xmlns:t="${urn}text:1.0" xmlns:b="${urn}table:1.0"><o:body><o:text><b:table><b:table-row><b:table-cell b:number-columns-repeated="5000"><t:p>${cell}</t:p></b:table-cell></b:table-row></b:table></o:text></o:body></o:document-content>`,
							),
						}),
					})),
				)
			).files;
		},
		expected: [TOO_LARGE, TOO_LARGE, TOO_LARGE],
	},
	{
		// Each run carried the whole name and the whole address: gigabytes for a file of a megabyte.
		name: 'a font name or link address of a megabyte in a repeated OpenDocument cell is left out',
		limits: { ms: 20_000, heapMb: 768 },
		async run() {
			const urn = 'urn:oasis:names:tc:opendocument:xmlns:';
			const long = 'x'.repeat(1_000_000);
			const note = '<t:note><t:note-body><t:p>n</t:p></t:note-body></t:note>';
			const cells = [
				'<t:span t:style-name="T">a</t:span>',
				`<t:a l:href="https://e.test/${long}">${`a${note}`.repeat(3)}</t:a>`,
			];
			const { loadOdt } = await import('../../../docx/load/odt');
			const sizes: boolean[] = [];
			for (const cell of cells) {
				const loaded = await loadOdt(
					zipSync({
						mimetype: [binary('application/vnd.oasis.opendocument.text'), { level: 0 }],
						'content.xml': binary(
							`<o:document-content xmlns:o="${urn}office:1.0" xmlns:t="${urn}text:1.0" xmlns:b="${urn}table:1.0" xmlns:s="${urn}style:1.0" xmlns:f="${urn}xsl-fo-compatible:1.0" xmlns:l="http://www.w3.org/1999/xlink"><o:automatic-styles><s:style s:name="T" s:family="text"><s:text-properties f:font-family="${long}"/></s:style></o:automatic-styles><o:body><o:text><b:table><b:table-row><b:table-cell b:number-columns-repeated="5000"><t:p>${cell}</t:p></b:table-cell></b:table-row></b:table></o:text></o:body></o:document-content>`,
						),
					}),
				);
				sizes.push(JSON.stringify(loaded.model.blocks).length < 50_000_000);
			}
			return sizes;
		},
		expected: [true, true],
	},
	{
		// The search for the white space at the end of a paragraph tried again from each space.
		name: 'a long gap inside a preformatted line of a message body is passed over once',
		limits: { ms: 1500, heapMb: 256 },
		run() {
			const { blocks } = emailHtmlBlocks(`<pre>${' '.repeat(100_000)}x</pre>`);
			return JSON.stringify(blocks).match(/ {100000}x/)?.length;
		},
		expected: 1,
	},
];
