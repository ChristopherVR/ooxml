// Basic drawing shapes and sheet passwords of ODF 1.3 Part 3 (sections 10.3, 19.701, 19.702).
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { digestSync, encodeBase64 } from '../../digest/index';
import { legacyPasswordHash, verifySheetPassword } from '../edit/protection';
import { createEditSession } from '../edit/session';
import type { UnsupportedDrawingObject } from '../model';
import { createWorkbook } from '../workbook';
import { loadOds } from './read';
import { odsPackage, table } from './test-support';
import { saveOds } from './write';

const GRAPHIC =
	'<style:style style:name="g1" style:family="graphic"><style:graphic-properties draw:fill="solid" draw:fill-color="#ffcc00" draw:opacity="50%" draw:stroke="solid" svg:stroke-color="#112233" svg:stroke-width="2pt"/></style:style>';
const cell = (content: string) =>
	table(`<table:table-row><table:table-cell>${content}</table:table-cell></table:table-row>`);
const box = 'svg:x="1pt" svg:y="2pt" svg:width="72pt" svg:height="36pt"';
const load = async (content: string, automatic = GRAPHIC) =>
	loadOds(await odsPackage({ automatic, body: cell(content) }));
const shapes = (book: Awaited<ReturnType<typeof load>>) =>
	book.sheets[0]!.drawings.map((d) => (d as UnsupportedDrawingObject).shape!);
const contentOf = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file('content.xml')!.async('string');

describe('OpenDocument drawing shapes', () => {
	it('reads rectangles, ellipses, lines and text boxes and writes them back', async () => {
		const book = await load(
			`<draw:rect draw:name="Box" draw:style-name="g1" ${box} draw:corner-radius="9pt"/>` +
				`<draw:ellipse draw:style-name="g1" ${box}><svg:desc>Oval</svg:desc></draw:ellipse>` +
				'<draw:line draw:style-name="g1" svg:x1="50pt" svg:y1="5pt" svg:x2="10pt" svg:y2="25pt"/>' +
				`<draw:frame ${box}><draw:text-box><text:p>One</text:p><text:p>Two</text:p></draw:text-box></draw:frame>`,
		);
		const check = (all: ReturnType<typeof shapes>) => {
			expect(all.map((s) => s.geometry)).toEqual(['roundRect', 'ellipse', 'line', 'rect']);
			expect(all[0]).toMatchObject({
				name: 'Box',
				adjustments: { adj: 25_000 },
				fill: {
					kind: 'solid',
					color: { value: 'FFCC00', transforms: [{ name: 'alpha', value: '50000' }] },
				},
				line: { widthEmu: 25_400, fill: { kind: 'solid', color: { value: '112233' } } },
			});
			expect(all[1]!.description).toBe('Oval');
			expect(all[2]).toMatchObject({ flipH: true });
			expect(all[2]!.flipV).toBeUndefined();
			expect(all[3]).toMatchObject({
				textBox: true,
				text: { text: 'One\nTwo' },
				fill: { kind: 'none' },
				line: { fill: { kind: 'none' } },
			});
		};
		check(shapes(book));
		expect(book.sheets[0]!.drawings[0]!.anchor).toMatchObject({
			from: { row: 0, col: 0, colOffset: 12_700, rowOffset: 25_400 },
			ext: { cx: 914_400, cy: 457_200 },
		});
		let lost: string[] = [];
		const bytes = await saveOds(book, { onLoss: (m) => (lost = m) });
		expect(lost).toEqual([]);
		check(shapes(await loadOds(bytes)));
	});

	it('keeps the font, colour and alignment of text in shapes', async () => {
		const styles =
			'<style:style style:name="g2" style:family="graphic"><style:graphic-properties draw:fill="none" draw:textarea-vertical-align="middle"/></style:style>' +
			'<style:style style:name="P1" style:family="paragraph"><style:paragraph-properties fo:text-align="center"/><style:text-properties fo:font-size="14pt"/></style:style>' +
			'<style:style style:name="T1" style:family="text"><style:text-properties fo:font-weight="bold" fo:color="#ff0000" fo:font-family="Arial"/></style:style>';
		const book = await load(
			`<draw:rect draw:style-name="g2" ${box}><text:p text:style-name="P1">Big <text:span text:style-name="T1">red</text:span></text:p><text:p>plain</text:p></draw:rect>`,
			styles,
		);
		const check = (shape: ReturnType<typeof shapes>[number]) =>
			expect(shape.text).toEqual({
				text: 'Big red\nplain',
				anchor: 'ctr',
				paragraphs: [
					{
						align: 'ctr',
						runs: [
							{ text: 'Big ', sizePt: 14 },
							{
								text: 'red',
								sizePt: 14,
								bold: true,
								typeface: 'Arial',
								color: { kind: 'srgb', value: 'FF0000', transforms: [] },
							},
						],
					},
					{ runs: [{ text: 'plain' }] },
				],
			});
		expect(book.warnings).toEqual([]);
		check(shapes(book)[0]!);
		let lost: string[] = [];
		const bytes = await saveOds(book, { onLoss: (m) => (lost = m) });
		expect(lost).toEqual([]);
		check(shapes(await loadOds(bytes))[0]!);
	});

	it('reports what else a save to .ods leaves out', async () => {
		const book = createWorkbook();
		const sheet = book.sheets[0]!;
		sheet.preserved.set('extLst', ['<extLst><ext><x14:sparklineGroups><x14:sparklineGroup/>']);
		sheet.preserved.set('protectedRanges', ['<protectedRanges><protectedRange name="a"/>']);
		sheet.comments.push({
			address: { row: 0, col: 0 },
			author: 'A',
			text: 'Q',
			replies: [{ author: 'B', text: 'R' }],
		});
		let lost: string[] = [];
		await saveOds(book, { onLoss: (m) => (lost = m) });
		expect(lost).toEqual(
			expect.arrayContaining([
				'Sparklines are not saved in .ods.',
				'Ranges that can be edited on a protected sheet are not saved in .ods.',
				'Replies and the state of comments are not saved in .ods.',
			]),
		);
	});

	it('reads the centre and radius of a circle', async () => {
		const book = await load(
			'<draw:circle draw:style-name="g1" svg:cx="50pt" svg:cy="40pt" svg:r="30pt"/>',
		);
		expect(book.sheets[0]!.drawings[0]!.anchor).toMatchObject({
			from: { colOffset: 254_000, rowOffset: 127_000 },
			ext: { cx: 762_000, cy: 762_000 },
		});
	});

	it('reports shapes it does not read instead of guessing them', async () => {
		for (const xml of [
			`<draw:custom-shape ${box}><draw:enhanced-geometry draw:type="ellipse"/></draw:custom-shape>`,
			`<draw:ellipse ${box} draw:kind="arc"/>`,
			`<draw:rect ${box} draw:transform="skewX (0.5)"/>`,
			`<draw:rect ${box} draw:transform="rotate (0.5) rotate"/>`,
			`<draw:rect ${box} draw:transform="matrix (1 0 0 1 5 6)"/>`,
			`<draw:rect ${box} draw:transform="scale (0)"/>`,
			`<draw:rect ${box} draw:transform="${'scale(1) '.repeat(40)}"/>`,
			`<draw:polygon ${box} svg:viewBox="0 0 1 1" draw:points="0,0 1,1"/>`,
			'<draw:rect svg:x="1pt"/>',
			'<draw:line svg:x1="1pt" svg:y1="1e30pt" svg:x2="2pt" svg:y2="3pt"/>',
		]) {
			const book = await load(xml);
			expect(book.sheets[0]!.drawings).toEqual([]);
			expect(book.warnings).toContain('Some drawings, charts or pictures could not be imported.');
		}
	});

	it('reports the shapes a save leaves out', async () => {
		const book = createWorkbook();
		const session = createEditSession(book);
		const anchor = {
			from: { row: 1, col: 1, colOffset: 0, rowOffset: 0 },
			ext: { cx: 914_400, cy: 457_200 },
		};
		session.addShape(0, anchor, { kind: 'preset', preset: 'rect', name: 'A & B' });
		session.addShape(0, anchor, { kind: 'preset', preset: 'star5', name: 'Star' });
		let lost: string[] = [];
		const bytes = await saveOds(book, { onLoss: (m) => (lost = m) });
		expect(lost).toEqual(['Some shapes and other drawing objects are not saved in .ods.']);
		const back = shapes(await loadOds(bytes));
		expect(back.map((s) => s.name)).toEqual(['A & B']);
		expect(back[0]!.fill?.kind).toBe('solid');
	});
});

describe('OpenDocument sheet passwords', () => {
	const key = (algorithm: string, bytes: Uint8Array) => encodeBase64(digestSync(algorithm, bytes)!);
	const utf8 = new TextEncoder().encode('p\u00e4ss');
	const locked = (attrs: string) => table('', 'Sheet1', ` table:protected="true"${attrs}`);
	const open = async (attrs: string) => loadOds(await odsPackage({ body: locked(attrs) }));
	const SHA256 = 'http://www.w3.org/2000/09/xmldsig#sha256';

	it('checks SHA-1 (the default) and SHA-256 keys and writes them back', async () => {
		for (const [algorithm, iri] of [
			['SHA-1', ''],
			['SHA-256', ` table:protection-key-digest-algorithm="${SHA256}"`],
		] as const) {
			const book = await open(` table:protection-key="${key(algorithm, utf8)}"${iri}`);
			expect(verifySheetPassword(book.sheets[0], 'p\u00e4ss')).toBe(true);
			expect(verifySheetPassword(book.sheets[0], 'pass')).toBe(false);
			expect(verifySheetPassword(book.sheets[0], '')).toBe(false);
			let lost: string[] = [];
			const again = await loadOds(await saveOds(book, { onLoss: (m) => (lost = m) }));
			expect(lost).toEqual([]);
			expect(again.sheets[0]!.protection).toEqual(book.sheets[0]!.protection);
		}
	});

	it('accepts a digest of the UTF-16 password', async () => {
		const wide = Uint8Array.from([...'abc'].flatMap((c) => [c.charCodeAt(0), 0]));
		const book = await open(` table:protection-key="${key('SHA-1', wide)}"`);
		expect(verifySheetPassword(book.sheets[0], 'abc')).toBe(true);
	});

	it('lets the digest decide when the 16-bit hash is there too', () => {
		const protection = {
			sheet: true,
			passwordHash: legacyPasswordHash('wrong'),
			odfKey: { algorithm: 'SHA-1' as const, key: key('SHA-1', utf8) },
		};
		expect(verifySheetPassword(protection, 'wrong')).toBe(false);
		expect(verifySheetPassword(protection, 'p\u00e4ss')).toBe(true);
	});

	it('does not keep a key of another procedure or the wrong length', async () => {
		for (const attrs of [
			` table:protection-key="${key('SHA-1', utf8)}" table:protection-key-digest-algorithm="urn:other"`,
			` table:protection-key="${key('SHA-1', utf8)}" table:protection-key-digest-algorithm="constructor"`,
			' table:protection-key="AAAA"',
		]) {
			const book = await open(attrs);
			expect(book.sheets[0]!.protection).toEqual({ sheet: true });
			expect(book.warnings).toContain(
				'Sheet protection was imported without its OpenDocument password.',
			);
		}
	});

	it('gives a password set in an OpenDocument file its digest', async () => {
		const book = await loadOds(await odsPackage({ body: table('') }));
		createEditSession(book).setSheetProtection(0, { sheet: true }, 'secret');
		const xml = await contentOf(await saveOds(book));
		expect(xml).toContain(
			`table:protection-key="${key('SHA-256', new TextEncoder().encode('secret'))}"`,
		);
		expect(xml).toContain(`table:protection-key-digest-algorithm="${SHA256}"`);
	});

	it('writes no digest for a workbook that is not OpenDocument', () => {
		const book = createWorkbook();
		createEditSession(book).setSheetProtection(0, { sheet: true }, 'secret');
		expect(book.sheets[0]!.protection).not.toHaveProperty('odfKey');
	});

	it('reads hidden-and-protected as a hidden formula', async () => {
		const automatic =
			'<style:style style:name="c" style:family="table-cell"><style:table-cell-properties style:cell-protect="hidden-and-protected"/></style:style>';
		const book = await loadOds(
			await odsPackage({
				automatic,
				body: table(
					'<table:table-row><table:table-cell table:style-name="c" office:value-type="float" office:value="1"/></table:table-row>',
				),
			}),
		);
		const id = book.sheets[0]!.rows.get(0)!.get(0)!.styleId!;
		expect(book.styles[id]!.protection).toEqual({ locked: true, hidden: true });
	});
});
