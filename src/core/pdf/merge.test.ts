import { describe, expect, it } from 'vitest';
import { openPdf } from './index';
import { mergePdfs, openForMerge } from './merge';

/** A PDF of the given objects (numbered from 1; the first is the catalog). */
function pdf(objects: string[], trailer = ''): Uint8Array {
	let out = '%PDF-1.7\n';
	const offsets = objects.map((body, index) => {
		const at = out.length;
		out += `${index + 1} 0 obj\n${body}\nendobj\n`;
		return at;
	});
	const start = out.length;
	out += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n${offsets.map((at) => `${String(at).padStart(10, '0')} 00000 n \n`).join('')}trailer\n<< /Size ${objects.length + 1} /Root 1 0 R ${trailer} >>\nstartxref\n${start}\n%%EOF\n`;
	return Uint8Array.from(out, (char) => char.charCodeAt(0));
}
const stream = (data: string, entries = '') =>
	`<< /Length ${data.length} ${entries} >>\nstream\n${data}\nendstream`;
const TEXT = 'BT /F1 12 Tf 20 100 Td (Hello) Tj ET';
const FONT = '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>';

const simple = (page = '', extra: string[] = [], catalog = '') =>
	pdf([
		`<< /Type /Catalog /Pages 2 0 R ${catalog} >>`,
		'<< /Type /Pages /Kids [3 0 R] /Count 1 /MediaBox [0 0 200 150] /Resources << /Font << /F1 5 0 R >> >> >>',
		`<< /Type /Page /Parent 2 0 R /Contents 4 0 R ${page} >>`,
		stream(TEXT),
		FONT,
		...extra,
	]);
const latin = (bytes: Uint8Array) =>
	Array.from(bytes, (byte) => String.fromCharCode(byte)).join('');
async function merge(...files: Uint8Array[]) {
	const sources = await Promise.all(
		files.map(async (bytes, index) => ({
			document: await openForMerge(bytes),
			title: `File ${index} é`,
		})),
	);
	return mergePdfs(sources);
}

describe('mergePdfs', () => {
	it('keeps the pages of each file in order, with inherited attributes and an outline', async () => {
		const { bytes, undrawn } = await merge(simple(), simple('/Rotate 90'));
		const merged = await openPdf(bytes);
		expect(merged.pageCount).toBe(2);
		for (const index of [0, 1]) {
			const page = await merged.page(index);
			expect(page.spans.map((span) => span.text).join('')).toBe('Hello');
		}
		expect(undrawn).toBe(0);
		const text = latin(bytes);
		expect(text).toContain('/MediaBox [0 0 200 150]');
		expect(text).toContain('/Rotate 90');
		expect(text.match(/\/Title/g)).toHaveLength(2);
	});

	it('leaves behind scripts, actions, attached files and data kept in other files', async () => {
		const bytes = simple(
			'/AA << /O << /S /JavaScript /JS (app.alert\\(1\\)) >> >> /Annots [<< /Subtype /Link /Rect [0 0 9 9] /A << /S /Launch /F (calc.exe) >> >> << /Subtype /Link /Rect [0 0 9 9] /A << /S /URI /URI (https://example.test/) >> >> << /Subtype /Link /Rect [0 0 9 9] /A << /S /URI /URI (file://host/share) >> >>]',
			[
				'<< /S /JavaScript /JS (evil) >>',
				stream('', '/F (\\\\\\\\host\\\\share) /Subtype /Image /Width 1 /Height 1'),
			],
			'/OpenAction 6 0 R /Names << /EmbeddedFiles 6 0 R >>',
		);
		const withImage = Uint8Array.from(latin(bytes).replace('/F1 5 0 R', '/F1 7 0 R'), (char) =>
			char.charCodeAt(0),
		);
		const text = latin((await merge(withImage)).bytes);
		// `https://example.test/` in hexadecimal.
		expect(text).toContain('/URI <68747470733a2f2f6578616d706c652e746573742f>');
		expect(text.match(/\/Subtype \/Link/g)).toHaveLength(1);
		for (const gone of ['JavaScript', 'Launch', 'OpenAction', 'EmbeddedFiles', '/F <'])
			expect(text).not.toContain(gone);
	});

	it('keeps the look of a form field and counts notes without one', async () => {
		const { bytes, undrawn } = await merge(
			simple(
				'/Annots [<< /Subtype /Widget /FT /Tx /Rect [0 0 50 20] /AP << /N 6 0 R >> >> << /Subtype /Highlight /Rect [0 0 9 9] >> << /Subtype /Text /F 2 /Rect [0 0 9 9] >>]',
				[stream('BT ET', '/Type /XObject /Subtype /Form /BBox [0 0 50 20]')],
			),
		);
		expect(latin(bytes)).toContain('/Subtype /Stamp');
		expect(latin(bytes)).not.toContain('/Widget');
		expect(undrawn).toBe(1);
	});

	it('says nothing about a check box that is not ticked', async () => {
		const box = (state: string) =>
			`/Annots [<< /Subtype /Widget /FT /Btn /Rect [0 0 9 9] /AS /${state} /AP << /N << /Yes 6 0 R >> >> >>]`;
		const form = [stream('BT ET', '/Type /XObject /Subtype /Form /BBox [0 0 9 9]')];
		const off = await merge(simple(box('Off'), form));
		expect([off.undrawn, latin(off.bytes).includes('/Stamp')]).toEqual([0, false]);
		const on = await merge(simple(box('Yes'), form));
		expect([on.undrawn, latin(on.bytes).includes('/Stamp')]).toEqual([0, true]);
		expect((await merge(simple(box('Other'), form))).undrawn).toBe(1);
	});

	it('keeps a stamp in its layer, and layers meant for print only', async () => {
		const { bytes } = await merge(
			simple(
				'/Annots [<< /Subtype /Stamp /Rect [0 0 9 9] /OC 7 0 R /AP << /N 6 0 R >> >>]',
				[
					stream('BT ET', '/Type /XObject /Subtype /Form /BBox [0 0 9 9]'),
					'<< /Type /OCG /Name (Hidden) >>',
				],
				'/OCProperties << /OCGs [7 0 R] /D << /OFF [7 0 R] /AS [<< /Event /Print /Category [/Print] /OCGs [7 0 R] >>] >> >>',
			),
		);
		const text = latin(bytes);
		const layer = /\/OC (\d+ 0 R)/.exec(text)![1]!;
		expect(text).toContain(
			`/OFF [${layer}] /AS [<< /Event /Print /Category [/Print] /OCGs [${layer}] >>]`,
		);
	});

	it('copies names that are not UTF-8 and small numbers as they are', async () => {
		const names = latin(simple())
			.replace('/F1 5 0 R', '/#CB#CE 5 0 R /#BA#DA 5 0 R /#c3#8b 5 0 R')
			.replace(
				'/BaseFont /Helvetica',
				'/BaseFont /#CB#CE#CC#E5 /FontMatrix [0.00048828125 0 0 .0000001 0 0]',
			);
		const text = latin((await merge(Uint8Array.from(names, (char) => char.charCodeAt(0)))).bytes);
		for (const name of ['/#cb#ce ', '/#ba#da ', '/#c3#8b ', '/BaseFont /#cb#ce#cc#e5'])
			expect(text).toContain(name);
		expect(text).toContain('[0.00048828125 0 0 0.0000001 0 0]');
	});

	it('leaves out a link with an endless address', async () => {
		const link = `/Annots [<< /Subtype /Link /Rect [0 0 9 9] /A << /S /URI /URI (https://e.test/${'x'.repeat(3_000)}) >> >>]`;
		const { bytes, undrawn } = await merge(simple(link));
		expect([undrawn, latin(bytes).includes('/Link')]).toEqual([1, false]);
		// The length alone decides, before the text is read.
		const shared = Array.from(
			{ length: 50 },
			() => '<< /Subtype /Link /Rect [0 0 9 9] /A << /S /URI /URI 6 0 R >> >>',
		);
		const many = await merge(simple(`/Annots [${shared.join(' ')}]`, [`(${'x'.repeat(100_000)})`]));
		expect(many.undrawn).toBe(50);
	});

	it('keeps layers that start hidden hidden', async () => {
		const { bytes } = await merge(
			simple(
				'/Resources << /Properties << /L 6 0 R >> /Font << /F1 5 0 R >> >>',
				['<< /Type /OCG /Name (Draft) >>'],
				'/OCProperties << /OCGs [6 0 R] /D << /OFF [6 0 R] >> >>',
			),
		);
		expect(latin(bytes)).toMatch(/\/OCProperties << \/OCGs \[(\d+ 0 R)\] .*\/OFF \[\1\]/);
	});

	it('refuses damaged files and files past a limit', async () => {
		await expect(openForMerge(Uint8Array.of(1, 2))).rejects.toThrow();
		await expect(openForMerge(pdf(['<< /Type /Catalog >>']))).rejects.toThrow('no pages');
		await expect(
			openForMerge(simple('', ['<< /Filter /Standard /V 1 /R 2 /O (x) /U (y) /P 0 >>'])).then(
				(document) => mergePdfs([{ document, title: '' }]),
			),
		).resolves.toBeDefined();
		const missing = await openForMerge(
			Uint8Array.from(latin(simple()).replace('/Contents 4', '/Contents 9'), (char) =>
				char.charCodeAt(0),
			),
		);
		await expect(mergePdfs([{ document: missing, title: '' }])).rejects.toThrow('damaged');
		const document = await openForMerge(simple());
		const limits = { maxObjects: 10, maxBytes: 1e6, maxAnnotations: 10, deadline: Infinity };
		const run = (change: Partial<typeof limits>) =>
			mergePdfs([{ document, title: '', limits: { ...limits, ...change } }]);
		await expect(run({})).resolves.toBeDefined();
		await expect(run({ maxObjects: 1 })).rejects.toThrow('too many objects');
		await expect(run({ maxBytes: 50 })).rejects.toThrow('too much data');
		await expect(run({ deadline: 0 })).rejects.toThrow('too long');
	});
});
