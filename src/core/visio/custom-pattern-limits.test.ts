import { describe, expect, it } from 'vitest';
import { encodePng } from '../drawingml/raster-encode';
import { mergeVisioPages, parseVsdxPages } from './parse-incremental';
import { getSubstituteFontFamily } from '../text';
import { PATTERN_BUDGET } from './custom-pattern-use';
import { visioPatternShapes } from './pattern-shapes';
import { visioShapeSvgBytes } from './ui/svg-estimate';
import type { VisioPage } from './model';
import { parseVsdx } from './parser';
import {
	box,
	draw,
	ink,
	manyArcs,
	manyPieces,
	patternMasters,
	patternNotices,
	use,
} from './pattern-test-fixtures';
import {
	cell,
	fixture,
	rectangle,
	relation,
	relations,
	row,
	section,
	shape,
} from './test-fixtures';
import { generatedTheme, themeRelationship } from './theme-fixtures';
import { assertViewableDocument } from './ui/scene-validation';

const TOO_OFTEN = 'it repeats too often',
	NO_ROOM = 'the drawing has too many custom patterns';
const filled = (id: number, name: string, size = 8) =>
	shape(String(id), box(size) + cell('FillPattern', 254, use(name)) + rectangle);
const many = (count: number, each: (id: number) => string) =>
	Array.from({ length: count }, (_, index) => each(index + 1)).join('');
const patterned = ({ shapes }: VisioPage) =>
	shapes.filter(({ geometry }) => geometry[0]!.pattern).length;

describe('limits of custom patterns', () => {
	it('bends repeats along a line of very many pieces in time that grows with the line', async () => {
		const started = performance.now();
		const { pattern, notices } = await draw(manyPieces(20_000, 'dash'), [
			{ name: 'dash', flags: 1, shapes: shape('5', box(0.05, 0.2) + ink + rectangle) },
		]);
		expect(performance.now() - started).toBeLessThan(5000);
		expect(notices).toEqual([]);
		expect(pattern!.line![0]!.path.match(/m/gi)).toHaveLength(4000);
	});
	it('fills an outline of very many arcs, but does not sample a line of them', async () => {
		const started = performance.now();
		const masters = [
			{ name: 'dots', flags: 4 },
			{ name: 'dash', flags: 33 },
		];
		const fill = await draw(
			manyArcs(20_000, cell('FillPattern', 254, use('dots')) + cell('LinePattern', 0)),
			masters,
		);
		expect([fill.pattern!.fill!.length, fill.notices]).toEqual([1, []]);
		const pen = cell('LineWeight', 0.1) + cell('LinePattern', 254, use('dash'));
		const line = await draw(manyArcs(20_000, pen + cell('FillPattern', 0)), masters);
		expect(performance.now() - started).toBeLessThan(5000);
		expect(line.pattern).toBeUndefined();
		expect(line.notices).toEqual([
			{
				code: 'unsupported-custom-line-pattern',
				message: `A custom line pattern is not drawn: ${TOO_OFTEN}; a solid line is shown.`,
				shapeId: '1',
			},
		]);
	});
	it('opens a drawing that has no memory left for its patterns', async () => {
		const bytes = await fixture({
			pages: [{ id: '0', contents: `<Shapes>${many(40, (id) => filled(id, 'fine', 4))}</Shapes>` }],
			masters: patternMasters([{ name: 'fine', flags: 4, size: 0.2 }]),
		});
		const read = (maxXmlHeapBytes: number) => parseVsdx(bytes, { limits: { maxXmlHeapBytes } });
		// The least memory the same drawing opens with when nothing has a pattern of its own.
		const plain = await fixture({
			pages: [
				{
					id: '0',
					contents: `<Shapes>${many(40, (id) => filled(id, 'fine', 4)).replaceAll('254', '1')}</Shapes>`,
				},
			],
			masters: patternMasters([{ name: 'fine', flags: 4, size: 0.2 }]),
		});
		let [low, high] = [0, 64 * 1024 * 1024];
		while (high - low > 1024) {
			const middle = Math.floor((low + high) / 2);
			const opens = await parseVsdx(plain, { limits: { maxXmlHeapBytes: middle } }).then(
				() => true,
				() => false,
			);
			if (opens) high = middle;
			else low = middle;
		}
		const short = await read(high + 200_000);
		expect(patterned(short.pages[0]!)).toBeLessThan(40);
		expect(patternNotices(short).some(({ message }) => message.includes(NO_ROOM))).toBe(true);
		expect(patterned((await read(64 * 1024 * 1024)).pages[0]!)).toBe(40);
	});
	it('counts the work of a pattern that is left out, but not what it would have drawn', async () => {
		const { model } = await draw(
			many(12, (id) => filled(id, id % 2 ? 'dust' : 'dots', id % 2 ? 8 : 1)),
			[
				// Each repeat is a curve, so that the limit is only met while it is drawn.
				{ name: 'dust', flags: 4, size: 0.0405 },
				{ name: 'dots', flags: 4 },
			],
		);
		const [page] = model.pages;
		expect(patterned(page!)).toBeGreaterThanOrEqual(6);
		const use = page!.patternUse!;
		const drawn = page!.shapes.flatMap(({ geometry }) => geometry[0]!.pattern?.fill ?? []);
		expect(use.paints).toBe(drawn.length);
		expect(use.characters).toBe(drawn.reduce((sum, { path }) => sum + path.length, 0));
		expect(use.work).toBeLessThan(PATTERN_BUDGET.work);
	});
	it.each([
		['linear', 28],
		['in two parts', 31],
		['in four parts', 35],
		['radial', 40],
	])('leaves room for the export of a page with many %s gradients', async (_, index) => {
		const tube = shape(
			'5',
			box(0.2) +
				cell('LinePattern', 0) +
				cell('FillPattern', index) +
				cell('FillForegnd', '#ff0000') +
				cell('FillBkgnd', '#ffff00') +
				rectangle,
		);
		const { model } = await draw(
			many(400, (id) => filled(id, 'tube', 1)),
			[{ name: 'tube', flags: 4, shapes: tube }],
		);
		const [page] = model.pages;
		expect(patterned(page!)).toBeGreaterThan(0);
		// As the export adds it up before it draws.
		const images = new Map<Uint8Array, Set<string>>();
		const size = page!.shapes
			.flatMap((item) => [
				{ item, pattern: false },
				...visioPatternShapes(item).map((of) => ({ item: of, pattern: true })),
			])
			.reduce(
				(sum, { item, pattern }) =>
					sum +
					visioShapeSvgBytes(
						item,
						images,
						(font) => getSubstituteFontFamily(font).length,
						undefined,
						pattern,
					),
				0,
			);
		const notices = model.diagnostics.reduce(
			(sum, { message }) => sum + 384 + message.length * 36,
			0,
		);
		expect(size + notices).toBeLessThan(16 * 1024 * 1024 - 100_000);
	});
	it('keeps a custom end on a line of very many arcs', async () => {
		const pen = cell('LineWeight', 0.1) + cell('EndArrow', 254, use('dots'));
		const open = manyArcs(3001, pen).replace('IX="0">', `IX="0">${cell('NoFill', 1)}`);
		const { pattern, notices } = await draw(open, [{ name: 'dots', flags: 2 }]);
		expect([pattern!.over!.length, notices]).toEqual([1, []]);
	});
	it('takes both custom ends off a line where one is too much', async () => {
		const huge = many(400, (id) => shape(String(id + 4), box(0.2) + rectangle));
		const ends = cell('BeginArrow', 254, use('one')) + cell('EndArrow', 254, use('many'));
		const parts = Array.from({ length: 40 }, (_, index) => rectangleLine(index)).join('');
		const { shape: drawn, notices } = await draw(
			shape('1', box(1, 0) + cell('LineWeight', 0.1) + ends + parts),
			[
				{ name: 'one', flags: 2 },
				{ name: 'many', flags: 2, shapes: huge },
			],
		);
		// Both have the same notice, which is kept once.
		expect(notices.map(({ code }) => code)).toEqual(['unsupported-custom-line-end']);
		// Once it failed neither end is tried on the sections after it.
		const last = drawn.geometry.map(({ pattern }) => !!pattern).lastIndexOf(true);
		expect(last).toBeGreaterThan(0);
		expect(last).toBeLessThan(39);
	});
});

const rectangleLine = (index: number) =>
	`<Section N="Geometry" IX="${index}">${cell('NoFill', 1)}<Row IX="1" T="MoveTo">${cell('X', 0)}${cell('Y', index / 10)}</Row><Row IX="2" T="LineTo">${cell('X', 1)}${cell('Y', index / 10)}</Row></Section>`;

describe('custom patterns on several pages', () => {
	it('keeps local patterns on both pages when a reference reaches a group too large to search', async () => {
		const line = (id: number, formula: string, members = '') =>
			shape(
				String(id),
				box(1) + cell('LineWeight', 0.2) + cell('LinePattern', 254, formula) + rectangle + members,
				members ? 'Type="Group"' : '',
			);
		const local = line(1, `IF(1,${use('dots')},${use('dots')})`);
		const group = line(
			10,
			use('dots'),
			`<Shapes>${many(5000, (i) => shape(String(10 + i), '<Text>x</Text>'))}</Shapes>`,
		);
		const bytes = await fixture({
			pages: [
				{
					id: '0',
					contents: `<Shapes>${local}${line(2, 'Pages[Page 2]!Sheet.10!LinePattern')}</Shapes>`,
				},
				{ id: '1', contents: `<Shapes>${local}${group}</Shapes>` },
			],
			masters: patternMasters([{ name: 'dots', flags: 1 }]),
		});
		const whole = await parseVsdx(bytes);
		for (const page of whole.pages)
			expect(page.shapes[0]!.geometry[0]!.pattern?.line).toBeDefined();
		expect(whole.pages[0]!.shapes[1]!.geometry[0]!.pattern).toBeUndefined();
		expect(patternNotices(whole).map(({ shapeId }) => shapeId)).toEqual(['2']);
	});

	const document = (counts: readonly number[], size: number, theme = '') =>
		fixture({
			pages: counts.map((count, index) => ({
				id: String(index),
				contents: `<Shapes>${many(count, (id) => filled(id, 'fine'))}</Shapes>`,
				pageCells: theme && index === 0 ? theme : '',
			})),
			masters: patternMasters([{ name: 'fine', flags: 4, size }]),
		});
	it('reads one page again as the whole drawing has it', async () => {
		const bytes = await document([2, 8, 1], 0.0831);
		const whole = await parseVsdx(bytes);
		// The second page has no room for all of its own patterns, whatever the others hold.
		expect(whole.pages.map(patterned)).toEqual([2, 3, 1]);
		expect(whole.pages.map(({ patternUse }) => patternUse!.omitted)).toEqual([
			undefined,
			'page',
			undefined,
		]);
		for (const { id } of whole.pages)
			expect(await parseVsdxPages(bytes, whole, [id])).toEqual(whole);
	});
	it('asks for a whole read where the pages share the limits of the drawing', async () => {
		const bytes = await document(
			Array.from({ length: 8 }, () => 4),
			0.0831,
		);
		const whole = await parseVsdx(bytes);
		expect(patternNotices(whole).some(({ message }) => message.includes(NO_ROOM))).toBe(true);
		expect(() => assertViewableDocument(whole)).not.toThrow();
		expect(await parseVsdxPages(bytes, whole, ['7'])).toBeUndefined();
		// Also where neither read met a limit, but both together would.
		const { patternUse, ...page } = whole.pages[0]!;
		const near = { ...patternUse!, characters: PATTERN_BUDGET.characters - 10 };
		const previous = { ...whole, pages: [{ ...page, patternUse: near }, whole.pages[1]!] };
		const partial = { ...whole, pages: [whole.pages[1]!], diagnostics: [] };
		expect(mergeVisioPages(previous, partial, ['1'])).toBeUndefined();
	});
	const captions = (count: number, characters: number, size = 1) =>
		many(count, (id) =>
			shape(
				String(id),
				box(size) +
					(id <= 5 ? cell('FillPattern', 254, use('dots')) : cell('FillPattern', 1)) +
					rectangle +
					`<Text>${'words '.repeat(20).slice(0, characters)}</Text>`,
			),
		);
	const onBackground = (front: string, back: string, size = 0.2) =>
		fixture({
			pages: [
				{ id: '0', contents: `<Shapes>${front}</Shapes>`, attributes: 'BackPage="1"' },
				{ id: '1', contents: `<Shapes>${back}</Shapes>`, attributes: 'Background="1"' },
			],
			masters: patternMasters([{ name: 'dots', flags: 4, size }]),
		});
	it('draws the patterns of a page with much text and a background', async () => {
		const model = await parseVsdx(await onBackground(captions(180, 25), ''));
		expect([patterned(model.pages[0]!), patternNotices(model)]).toEqual([5, []]);
		// Such a page is too large to export with or without them.
		const { model: large } = await draw(captions(600, 25), [{ name: 'dots', flags: 4 }]);
		expect([patterned(large.pages[0]!), patternNotices(large)]).toEqual([5, []]);
	});
	it('takes patterns off where only a page and its background together are too large', async () => {
		const fills = (count: number) => many(count, (id) => filled(id, 'dots', 8));
		const bytes = await onBackground(fills(30), fills(30), 0.2);
		const model = await parseVsdx(bytes);
		expect(model.pages.map(patterned)).toEqual([0, 30]);
		expect(patternNotices(model)).toEqual([
			{
				code: 'unsupported-custom-pattern',
				message: 'Custom patterns are not drawn: the page would be too large to export.',
				shapeId: undefined,
			},
		]);
		// A page read apart cannot tell, so the whole drawing is read again.
		expect(await parseVsdxPages(bytes, model, ['0'])).toBeUndefined();
	});
	it('reads one of two pages again where one is the background of the other', async () => {
		const bytes = await onBackground(captions(8, 5), captions(6, 5));
		const whole = await parseVsdx(bytes);
		expect(whole.pages.map(patterned)).toEqual([5, 5]);
		for (const id of ['0', '1']) expect(await parseVsdxPages(bytes, whole, [id])).toEqual(whole);
	});
	it('leaves the memory a later page needs, and keeps the notices of each page together', async () => {
		const pages = (pattern: number) =>
			fixture({
				pages: [
					many(20, (id) => filled(id, 'fine', 8)) + filled(21, 'gone', 1),
					many(300, (id) => shape(String(id))) + filled(301, 'gone', 1),
				].map((contents, index) => ({
					id: String(index),
					contents: `<Shapes>${contents.replaceAll('254', String(pattern))}</Shapes>`,
				})),
				masters: patternMasters([{ name: 'fine', flags: 4, size: 0.2 }]),
			});
		const [plain, custom] = [await pages(1), await pages(254)];
		const read = (bytes: Uint8Array, maxXmlHeapBytes: number) =>
			parseVsdx(bytes, { limits: { maxXmlHeapBytes } });
		let [low, high] = [0, 64 * 1024 * 1024];
		while (high - low > 1024) {
			const middle = Math.floor((low + high) / 2);
			const opens = await read(plain, middle).then(
				() => true,
				() => false,
			);
			if (opens) high = middle;
			else low = middle;
		}
		// The formulas that name the patterns take a little themselves.
		const model = await read(custom, high + 200_000);
		expect(patterned(model.pages[0]!)).toBe(20);
		const { diagnostics } = await read(custom, 64 * 1024 * 1024);
		const ids = diagnostics.flatMap(({ pageId }) => pageId ?? []);
		expect(ids).toEqual([...ids].sort());
		expect(new Set(ids)).toEqual(new Set(['0', '1']));
	});
	it('takes patterns off again where the drawing would hold too many outlines', async () => {
		const bytes = await fixture({
			pages: [
				{ id: '0', contents: `<Shapes>${many(20, (id) => filled(id, 'dots', 1))}</Shapes>` },
				{ id: '1', contents: `<Shapes>${many(40, (id) => shape(String(id)))}</Shapes>` },
			],
			masters: patternMasters([{ name: 'dots', flags: 4 }]),
		});
		expect(patterned((await parseVsdx(bytes, { maxShapes: 80 })).pages[0]!)).toBe(20);
		const model = await parseVsdx(bytes, { maxShapes: 79 });
		expect(patterned(model.pages[0]!)).toBe(0);
		expect(patternNotices(model)).toEqual([
			{
				code: 'unsupported-custom-pattern',
				message: `Custom patterns are not drawn: ${NO_ROOM}.`,
				shapeId: undefined,
			},
		]);
	});
	it('takes the theme of a pattern from its own master, not from the page', async () => {
		const themed = shape(
			'5',
			box(0.4) +
				cell('LinePattern', 0) +
				cell('FillPattern', 1) +
				cell('FillForegnd', 'Themed', 'THEMEVAL()') +
				cell('ColorSchemeIndex', 65534) +
				cell('QuickStyleFillColor', 2) +
				cell('QuickStyleFillMatrix', 2) +
				rectangle,
		);
		const scheme = (id: number) =>
			cell('ColorSchemeIndex', id) +
			cell('EffectSchemeIndex', id) +
			cell('ConnectorSchemeIndex', id);
		const colors = async (page: number, master: number) => {
			const bytes = await fixture({
				pages: [page, 0].map((id, index) => ({
					id: String(index),
					contents: `<Shapes>${filled(1, 'it', 1)}</Shapes>`,
					pageCells: scheme(id),
				})),
				masters: patternMasters([{ name: 'it', flags: 4, shapes: themed, sheet: scheme(master) }]),
				edit(zip) {
					zip.file('visio/theme/theme1.xml', generatedTheme());
					const path = 'visio/_rels/document.xml.rels';
					const relation = `<Relationship Id="theme" Type="${themeRelationship}" Target="theme/theme1.xml"/></Relationships>`;
					return void zip.file(path, RELATIONS.replace('</Relationships>', relation));
				},
			});
			const { pages } = await parseVsdx(bytes);
			return pages.map(({ shapes }) => shapes[0]!.geometry[0]!.pattern!.fill![0]!.style.fill);
		};
		const own = await colors(0, 42);
		expect(own[0]).toBe(own[1]);
		expect(await colors(42, 42)).toEqual(own);
		const none = await colors(42, 0);
		expect(none[0]).toBe(none[1]);
		expect(none).not.toEqual(own);
	});
});
const RELATIONS =
	'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/visio/2010/relationships/pages" Target="pages/pages.xml"/><Relationship Id="rId2" Type="http://schemas.microsoft.com/visio/2010/relationships/masters" Target="masters/masters.xml"/></Relationships>';

describe('limits of pictures and round gradients in custom patterns', () => {
	const kind = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
	const addPicture =
		(side: number): NonNullable<Parameters<typeof draw>[3]> =>
		(zip) => {
			zip.file('visio/media/image1.png', encodePng(side, side, new Uint8Array(3 * side * side)));
			zip.file(
				'visio/masters/_rels/master1.xml.rels',
				relations(
					relation('rId1', 'image', '../media/image1.png').replace(
						/Type="[^"]*"/,
						`Type="${kind}"`,
					),
				),
			);
		};
	const picture = (size: number) =>
		shape(
			'5',
			box(size) +
				cell('LinePattern', 0) +
				'<ForeignData ForeignType="Bitmap" CompressionType="PNG"><Rel r:id="rId1"/></ForeignData>',
			'Type="Foreign"',
		);
	const master = (size: number, flags = 4) => [{ name: 'it', flags, shapes: picture(size) }];

	it('leaves the patterns out whose pictures a drawing has no room for', async () => {
		const read = (count: number) =>
			draw(
				many(count, (id) => filled(id, 'it', 1)),
				master(0.5),
				'',
				addPicture(1800),
			);
		const { model, notices } = await read(100);
		expect(patterned(model.pages[0]!)).toBe(0);
		expect(notices).toMatchObject([{ message: `Custom patterns are not drawn: ${NO_ROOM}.` }]);
		expect(() => assertViewableDocument(model)).not.toThrow();
		const few = await read(20);
		expect([patterned(few.model.pages[0]!), few.notices]).toEqual([20, []]);
	});
	it('repeats no specks, and gives only so many repeats a place of their own', async () => {
		const speck = await draw(filled(1, 'it', 100), master(0.001), '', addPicture(2));
		expect(speck.pattern).toBeUndefined();
		expect(speck.notices[0]!.message).toContain(TOO_OFTEN);
		const far = shape(
			'1',
			box(10) +
				cell('FillPattern', 254, use('it')) +
				cell('RotationXAngle', 0.5) +
				cell('Perspective', 1) +
				rectangle,
		);
		const { pattern, notices } = await draw(far, master(0.1), '', addPicture(2));
		expect(pattern!.fill).toHaveLength(1);
		expect(notices[0]!.message).toContain('approximately');
		const line = await draw(manyPieces(10, 'it'), master(0.02, 81), '', addPicture(2));
		expect(line.pattern).toBeUndefined();
		expect(line.notices[0]!.message).toContain(TOO_OFTEN);
	});
	it.each([0, 1e-9, 0.002])(
		'gives up on round gradients of a shape %j inches wide',
		async (size) => {
			const at = (x: number, y: number, index: number) =>
				row(index, index > 1 ? 'LineTo' : 'MoveTo', cell('X', x) + cell('Y', y));
			const round = shape(
				'5',
				box(size) +
					cell('FillPattern', 40) +
					cell('FillForegnd', '#ff0000') +
					cell('FillBkgnd', '#ffc800') +
					section('Geometry', at(0, 0, 1) + at(9, 0, 2) + at(9, 9, 3) + at(0, 9, 4) + at(0, 0, 5)),
			);
			const started = performance.now();
			const { pattern } = await draw(filled(1, 'it'), [
				{ name: 'it', flags: 4, shapes: round + shape('6', box(1) + ink + rectangle) },
			]);
			expect(performance.now() - started).toBeLessThan(2000);
			expect(pattern!.fill!.length).toBeLessThan(10);
		},
	);
});
