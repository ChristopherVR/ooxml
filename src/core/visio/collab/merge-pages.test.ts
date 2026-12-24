// A number that a deleted page or master had can stand for another one in a saved drawing.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { createVsdx, parseVsdx } from '../index';
import { mergeDrawingSnapshots } from './merge-snapshots';
import { type Step, apply } from './test-support/merge-cases';
import { faultsIn } from './test-support/sound';
import { patchPart } from './test-support/wide-edits';

const PAGES = 'visio/pages/pages.xml';
const add = (name: string, pageId = '1'): Step => ({
	type: 'insert-page',
	pageId,
	afterPageId: '0',
	name,
});
const drop: Step = { type: 'delete-page', pageId: '1' };
const rename = (name: string): Step => ({ type: 'rename-page', pageId: '1', name });
const draw = (text: string, x = 2, shapeId = '1'): readonly Step[] => [
	{ type: 'create-rectangle', pageId: '1', shapeId, x, y: 2, width: 1, height: 1 },
	{ type: 'replace-plain-text', pageId: '1', shapeId, text },
];
/** Takes the marks off a page that say that a person named it, as on a page that Visio just added. */
const unnamed = (name: string): Step =>
	((bytes: Uint8Array) =>
		patchPart(bytes, PAGES, (xml) =>
			xml.replace(/<Page\b[^>]*>/g, (tag) =>
				tag.includes(`"${name}"`) ? tag.replace(/ IsCustomNameU?="1"/g, '') : tag,
			),
		)) as Step;

const start = async (...steps: Step[]) => apply(await createVsdx(), steps);
/** The pages with the texts on them, such as `Page-1: | New: a, b`. */
async function pagesOf(bytes: Uint8Array): Promise<string> {
	expect(await faultsIn(bytes)).toEqual([]);
	const { pages } = await parseVsdx(bytes);
	expect(new Set(pages.map(({ id }) => id)).size).toBe(pages.length);
	return pages
		.map(({ name, shapes }) => `${name}: ${shapes.map((s) => s.text.plainText.trim()).join()}`)
		.sort()
		.join(' | ');
}
/** The result, or where the merge asks with the result for each side. */
async function merge(base: Uint8Array, mine: readonly Step[], theirs: readonly Step[]) {
	const files = [base, await apply(base, mine), await apply(base, theirs)] as const;
	const open = await mergeDrawingSnapshots(...files);
	if (open.status === 'merged') return pagesOf(open.bytes);
	const settled: string[] = [];
	for (const side of ['mine', 'theirs'] as const) {
		const choices = Object.fromEntries(open.overlaps!.map(({ id }) => [id, side]));
		const result = await mergeDrawingSnapshots(...files, { choices });
		if (result.status !== 'merged') throw new Error(result.issues.join());
		settled.push(await pagesOf(result.bytes));
	}
	return { where: open.overlaps!.map(({ where }) => where), mine: settled[0], theirs: settled[1] };
}
/** Merges both ways round and expects the same with the sides swapped. */
async function expectBoth(
	base: Uint8Array,
	one: readonly Step[],
	other: readonly Step[],
	expected: string | { where: string[]; one: string; other: string },
) {
	const [first, second] = [await merge(base, one, other), await merge(base, other, one)];
	if (typeof expected === 'string') {
		expect(first).toBe(expected);
		expect(second).toBe(expected);
		return;
	}
	const { where, one: a, other: b } = expected;
	expect(first).toEqual({ where, mine: a, theirs: b });
	expect(second).toEqual({ where, mine: b, theirs: a });
}

describe('a page whose number another one has now', () => {
	it('asks about a drawing on an empty page that the other version replaced', async () => {
		await expectBoth(await start(add('Plan')), [drop, add('Costs'), ...draw('New')], draw('Old'), {
			where: ['Page Plan'],
			one: 'Costs: New | Page-1: ',
			other: 'Costs: New | Page-1:  | Plan: Old',
		});
	});

	it('asks also when the new page is still empty', async () => {
		await expectBoth(await start(add('Plan')), [drop, add('Costs')], draw('Old'), {
			where: ['Page Plan'],
			one: 'Costs:  | Page-1: ',
			other: 'Costs:  | Page-1:  | Plan: Old',
		});
	});

	it('knows a page with an automatic name as a new one', async () => {
		await expectBoth(
			await start(add('Page-2'), unnamed('Page-2')),
			[drop, add('Page-3'), unnamed('Page-3')],
			draw('Old'),
			{
				where: ['Page Page-2'],
				one: 'Page-1:  | Page-3: ',
				other: 'Page-1:  | Page-2: Old | Page-3: ',
			},
		);
	});

	it('does not take a shape on the new page for one that was on the old', async () => {
		await expectBoth(
			await start(add('Plan'), ...draw('Old')),
			[drop, add('Costs'), ...draw('New', 5)],
			[{ type: 'format-shape', pageId: '1', shapeId: '1', fillColor: '#00FF00' }],
			{
				where: ['Page Plan'],
				one: 'Costs: New | Page-1: ',
				other: 'Costs: New | Page-1:  | Plan: Old',
			},
		);
	});

	it('says nothing when the other version left the old page alone', async () => {
		await expectBoth(
			await start(add('Plan')),
			[drop, add('Costs'), ...draw('New')],
			[{ type: 'rename-page', pageId: '0', name: 'First' }],
			'Costs: New | First: ',
		);
	});

	it('keeps the new pages of both versions', async () => {
		await expectBoth(
			await start(add('Plan')),
			[drop, add('Costs'), ...draw('One')],
			[drop, add('Risks'), ...draw('Two')],
			'Costs: One | Page-1:  | Risks: Two',
		);
	});

	it.each([
		['with an automatic name', 'Page-2', [unnamed('Page-2')]],
		['that a person had named', 'Plan', []],
	])('puts a drawing on a page %s that the other version renamed', async (_name, name, after) => {
		await expectBoth(
			await start(add(name), ...after),
			[rename('Costs')],
			draw('Drawn'),
			'Costs: Drawn | Page-1: ',
		);
		await expectBoth(
			await start(add(name), ...after, ...draw('Known')),
			[rename('Costs'), { type: 'move-shape', pageId: '1', shapeId: '1', x: 6, y: 6 }],
			draw('Drawn', 4, '2'),
			'Costs: Known,Drawn | Page-1: ',
		);
	});

	it('loses nothing when a page may have been renamed or replaced and both drew', async () => {
		const base = await start(add('Page-2'), unnamed('Page-2'));
		await expectBoth(base, [rename('Costs'), ...draw('One')], draw('Two'), {
			where: ['Page Page-2'],
			one: 'Costs: One | Page-1: ',
			other: 'Costs: One | Page-1:  | Page-2: Two',
		});
		await expectBoth(
			base,
			[rename('Costs'), ...draw('One')],
			[rename('Risks'), ...draw('Two')],
			'Costs: One | Page-1:  | Risks: Two',
		);
		expect(
			await merge(base, [rename('Costs'), ...draw('One')], [rename('Costs'), ...draw('Two')]),
		).toMatch(/^Costs: (?:One,Two|Two,One) \| Page-1: $/);
	});
});

describe('the names of pages', () => {
	/** Adds a link to `page` on the first shape, or to that page of `file`. */
	const link = (page: string, file = ''): Step =>
		((bytes: Uint8Array) =>
			patchPart(bytes, 'visio/pages/page1.xml', (xml) => {
				const row = `<Row N="${page}${file}"><Cell N="SubAddress" V="${page}"/><Cell N="Address" V="${file}"/></Row>`;
				const open = '<Section N="Hyperlink">';
				return xml.includes(open)
					? xml.replace(open, open + row)
					: xml.replace('</Shape>', `${open}${row}</Section></Shape>`);
			})) as Step;
	const cells = (text: string): Step =>
		((bytes: Uint8Array) =>
			patchPart(bytes, 'visio/pages/page1.xml', (xml) =>
				xml.replace('</Shape>', `${text}</Shape>`),
			)) as Step;
	const onFirst: Step = {
		type: 'create-rectangle',
		pageId: '0',
		shapeId: '1',
		x: 1,
		y: 1,
		width: 1,
		height: 1,
	};
	/** The pages by name, and the cells that name one, of an automatic merge or of one choice. */
	async function namesOf(
		files: readonly [Uint8Array, Uint8Array, Uint8Array],
		side?: 'mine' | 'theirs',
	) {
		const open = await mergeDrawingSnapshots(...files);
		expect(open.status).toBe(side ? 'unresolved' : 'merged');
		const choices = Object.fromEntries(
			open.status === 'merged' ? [] : open.overlaps!.map(({ id }) => [id, side!]),
		);
		const result = await mergeDrawingSnapshots(...files, { choices });
		if (result.status !== 'merged') throw new Error(result.issues.join());
		const pages = await pagesOf(result.bytes);
		const zip = await JSZip.loadAsync(result.bytes);
		const xml = await zip.file('visio/pages/page1.xml')!.async('string');
		return { pages, xml };
	}

	it('stay different when the old page is kept beside a new one of its name', async () => {
		const base = await start(onFirst, add('Plan'), ...draw('Old'), add('Last', '2'));
		const keeps = await apply(base, [...draw('Mine', 5, '2'), link('Plan/Sheet.1')]);
		// Cells of the version that has the new page mean that one.
		const replaces = await apply(base, [
			drop,
			add('Plan', '3'),
			cells('<Cell N="EventXFMod" V="0" F="Pages[Plan]!ThePage!PageWidth*2"/>'),
		]);
		for (const { pages, xml } of [
			await namesOf([base, keeps, replaces], 'mine'),
			await namesOf([base, replaces, keeps], 'theirs'),
		]) {
			expect(pages).toBe('Last:  | Page-1:  | Plan.2:  | Plan: Old,Mine');
			expect(xml).toContain('V="Plan/Sheet.1"');
			expect(xml).toContain('F="Pages[Plan.2]!ThePage!PageWidth*2"');
		}
	});

	it('stay different when one version adds the name that the other gives a page', async () => {
		const base = await start(onFirst, add('Plan'), ...draw('Old'), link('Plan'));
		const renamed = await apply(base, [rename('Costs')]);
		const added = await apply(base, [
			add('costs', '2'),
			link('costs'),
			link('costs', 'a.vsdx'),
			cells(
				'<Cell N="EventXFMod" V="0" F="Pages[costs]!ThePage!PageWidth"/><Cell N="EventDblClick" V="0" F="GOTOPAGE(&quot;costs&quot;)"/><Cell N="EventDrop" V="0" F="Pages[\'Plan\']!ThePage!PageWidth"/>',
			),
		]);
		for (const { pages, xml } of [
			await namesOf([base, renamed, added]),
			await namesOf([base, added, renamed]),
		]) {
			expect(pages).toBe('Costs: Old | Page-1:  | costs.2: ');
			expect(xml).toContain('<Cell N="SubAddress" V="Costs"/>');
			expect(xml).toContain('<Cell N="SubAddress" V="costs.2"/>');
			// A page of another file.
			expect(xml).toContain('<Cell N="SubAddress" V="costs"/>');
			expect(xml).toContain('F="Pages[costs.2]!ThePage!PageWidth"');
			expect(xml).toContain('F="GOTOPAGE(&quot;costs.2&quot;)"');
			// The universal name, which a person gave, stays.
			expect(xml).toContain(`F="Pages['Plan']!ThePage!PageWidth"`);
		}
	});

	it('stay different when both give one name to different pages', async () => {
		const base = await start(add('Plan'), ...draw('One'), add('Risks', '2'), {
			type: 'create-rectangle',
			pageId: '2',
			shapeId: '1',
			x: 2,
			y: 2,
			width: 1,
			height: 1,
		});
		const field = (page: string, name: string): Step =>
			((bytes: Uint8Array) =>
				patchPart(bytes, `visio/pages/page${page}.xml`, (xml) =>
					xml.replace(
						'</Shape>',
						`<Section N="Field"><Row IX="0"><Cell N="Value" V="${name}" F="PAGENAME()"/></Row></Section></Shape>`,
					),
				)) as Step;
		const fields = await apply(base, [field('2', 'Plan'), field('3', 'Risks')]);
		const one = await apply(fields, [rename('Costs')]);
		const other = await apply(fields, [{ type: 'rename-page', pageId: '2', name: 'Costs' }]);
		for (const [files, pages] of [
			[[fields, one, other], 'Costs.2: One | Costs:  | Page-1: '],
			[[fields, other, one], 'Costs.2:  | Costs: One | Page-1: '],
		] as const) {
			const result = await mergeDrawingSnapshots(...files);
			if (result.status !== 'merged') throw new Error(result.issues.join());
			expect(await pagesOf(result.bytes)).toBe(pages);
			const zip = await JSZip.loadAsync(result.bytes);
			const shown = await Promise.all(
				zip.file(/pages\/page\d\.xml$/).map(async (file) => {
					const xml = await file.async('string');
					return / V="([^"]*)" F="PAGENAME\(\)"/.exec(xml)?.[1];
				}),
			);
			expect(shown.filter(Boolean).sort()).toEqual(['Costs', 'Costs.2']);
		}
	});

	it('are left as they are where one file has two alike', async () => {
		const twice = (name: string): Step =>
			((bytes: Uint8Array) =>
				patchPart(bytes, PAGES, (xml) => xml.replaceAll(`"${name}"`, '"Same"'))) as Step;
		const base = await start(add('Plan'));
		const mine = await apply(base, [add('Costs', '2'), twice('Costs'), twice('Plan')]);
		const theirs = await apply(base, [{ type: 'rename-page', pageId: '0', name: 'First' }]);
		const result = await mergeDrawingSnapshots(base, mine, theirs);
		if (result.status !== 'merged') throw new Error(result.issues.join());
		const { pages } = await parseVsdx(result.bytes);
		expect(pages.map(({ name }) => name).sort()).toEqual(['First', 'Same', 'Same']);
	});
});

describe('a master whose number another one has now', () => {
	const REL = 'http://schemas.microsoft.com/visio/2010/relationships/master';
	const box = (fill: string) =>
		`<Shape ID="5" Type="Shape"><Cell N="PinX" V="1"/><Cell N="FillForegnd" V="${fill}"/></Shape>`;
	/** The drawing with these masters, which have neither a `BaseID` nor a `UniqueID`. */
	const withMaster = (name: string, shape: string): Step => withMasters([name, shape]);
	const withMasters =
		(...masters: [name: string, shape: string][]): Step =>
		async (bytes) => {
			const zip = await JSZip.loadAsync(bytes);
			const NS = 'http://schemas.microsoft.com/office/visio/2012/main';
			const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
			const each = (text: (name: string, n: number) => string) =>
				masters.map(([name], i) => text(name, i + 1)).join('');
			zip.file(
				'visio/masters/masters.xml',
				`<Masters xmlns="${NS}" xmlns:r="${R}">${each((name, n) => `<Master ID="${n + 1}" NameU="${name}" Name="${name}"><PageSheet/><Rel r:id="rId${n}"/></Master>`)}</Masters>`,
			);
			zip.file(
				'visio/masters/_rels/masters.xml.rels',
				`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${each((_name, n) => `<Relationship Id="rId${n}" Type="${REL}" Target="master${n}.xml"/>`)}</Relationships>`,
			);
			for (const [i, [, shape]] of masters.entries())
				zip.file(
					`visio/masters/master${i + 1}.xml`,
					`<MasterContents xmlns="${NS}"><Shapes>${shape}</Shapes></MasterContents>`,
				);
			const path = 'visio/_rels/document.xml.rels';
			const own = await zip.file(path)!.async('string');
			if (!own.includes('/masters"'))
				zip.file(
					path,
					own.replace(
						'</Relationships>',
						`<Relationship Id="rIdM" Type="${REL}s" Target="masters/masters.xml"/></Relationships>`,
					),
				);
			const types = await zip.file('[Content_Types].xml')!.async('string');
			const TYPE = 'ContentType="application/vnd.ms-visio.master';
			const added = [
				`<Override PartName="/visio/masters/masters.xml" ${TYPE}s+xml"/>`,
				...masters.map(
					(_master, i) => `<Override PartName="/visio/masters/master${i + 1}.xml" ${TYPE}+xml"/>`,
				),
			].filter((tag) => !types.includes(tag));
			zip.file('[Content_Types].xml', types.replace('</Types>', `${added.join('')}</Types>`));
			return zip.generateAsync({ type: 'uint8array' });
		};
	const mastersOf = async (base: Uint8Array, mine: Step, theirs: Step) => {
		const files = [base, await apply(base, [mine]), await apply(base, [theirs])] as const;
		const open = await mergeDrawingSnapshots(...files);
		const where = open.status === 'merged' ? [] : open.overlaps!.map((overlap) => overlap.where);
		const choices = Object.fromEntries(
			open.status === 'merged' ? [] : open.overlaps!.map(({ id }) => [id, 'theirs' as const]),
		);
		const result = await mergeDrawingSnapshots(...files, { choices });
		if (result.status !== 'merged') throw new Error(result.issues.join());
		const zip = await JSZip.loadAsync(result.bytes);
		const xml = await zip.file('visio/masters/masters.xml')!.async('string');
		return { where, names: [...xml.matchAll(/ NameU="([^"]*)"/g)].map(([, name]) => name).sort() };
	};

	it('asks when one version replaced a master that the other edited', async () => {
		const base = await start(withMaster('Pump', box('1')));
		expect(
			await mastersOf(base, withMaster('Valve', box('7')), withMaster('Pump', box('3'))),
		).toEqual({ where: ['Master Pump'], names: ['Pump', 'Valve'] });
	});

	it('gives no two masters one name when the old one is kept', async () => {
		const base = await start(withMaster('Pump', box('1')));
		const two = withMasters(['Valve', box('7')], ['Pump', box('8')]);
		const formula = patchPart(await apply(base, [two]), 'visio/masters/master1.xml', (xml) =>
			xml.replace('<Cell N="PinX"', `<Cell N="PinY" V="1" F="Masters[Pump]!Width"/>$&`),
		);
		const mine = await formula;
		const theirs = await apply(base, [withMaster('Pump', box('3'))]);
		for (const [own, other, side] of [
			[mine, theirs, 'theirs'],
			[theirs, mine, 'mine'],
		] as const) {
			const open = await mergeDrawingSnapshots(base, own, other);
			const choices = {
				[open.status === 'unresolved' ? open.overlaps![0]!.id : '']: side,
			};
			const result = await mergeDrawingSnapshots(base, own, other, { choices });
			if (result.status !== 'merged') throw new Error(result.issues.join());
			expect(await faultsIn(result.bytes)).toEqual([]);
			const zip = await JSZip.loadAsync(result.bytes);
			const xml = await zip.file('visio/masters/masters.xml')!.async('string');
			expect([...xml.matchAll(/ NameU="([^"]*)"/g)].map(([, name]) => name).sort()).toEqual([
				'Pump',
				'Pump.2',
				'Valve',
			]);
			const parts = await Promise.all(
				zip.file(/masters\/master\d+\.xml$/).map((file) => file.async('string')),
			);
			expect(parts.join()).toContain('F="Masters[Pump.2]!Width"');
		}
	});

	it('puts an edit on a master that the other version renamed', async () => {
		const base = await start(withMaster('Pump', box('1')));
		expect(
			await mastersOf(base, withMaster('Valve', box('1')), withMaster('Pump', box('3'))),
		).toEqual({ where: [], names: ['Valve'] });
	});
});

describe('a style whose number another one has now', () => {
	const DOC = 'visio/document.xml';
	const NEW =
		'<StyleSheet ID="90" NameU="Old style" IsCustomNameU="1" Name="Old style" IsCustomName="1"><Cell N="LineWeight" V="0.01"/></StyleSheet>';
	const style =
		(from: string, to: string): Step =>
		(bytes: Uint8Array) =>
			patchPart(bytes, DOC, (xml) => xml.replace(from, () => to));

	it('is not what the other version changed or used', async () => {
		const base = await start(style('</StyleSheets>', `${NEW}</StyleSheets>`));
		const mine = await apply(base, [
			style(NEW, NEW.replaceAll('Old style', 'New style').replace('0.01', '0.05')),
		]);
		const theirs = await apply(base, [style(NEW, NEW.replace('0.01', '0.03'))]);
		const open = await mergeDrawingSnapshots(base, mine, theirs);
		if (open.status === 'merged') throw new Error('Merged without asking.');
		expect(open.overlaps!.map(({ where }) => where)).toEqual(['Style Old style']);
		const names = async (side: 'mine' | 'theirs') => {
			const choices = { [open.overlaps![0]!.id]: side };
			const result = await mergeDrawingSnapshots(base, mine, theirs, { choices });
			if (result.status !== 'merged') throw new Error(result.issues.join());
			expect(await faultsIn(result.bytes)).toEqual([]);
			const zip = await JSZip.loadAsync(result.bytes);
			const xml = await zip.file(DOC)!.async('string');
			return [...xml.matchAll(/ NameU="((?:Old|New) style)"/g)].map(([, name]) => name).sort();
		};
		expect(await names('mine')).toEqual(['New style']);
		expect(await names('theirs')).toEqual(['New style', 'Old style']);
	});

	it('and the new one have different names when the old one is added again', async () => {
		const base = await start(style('</StyleSheets>', `${NEW}</StyleSheets>`));
		const replaced =
			NEW.replaceAll('Old style', 'New style') +
			NEW.replace('ID="90"', 'ID="91"').replace('0.01', '0.05');
		const mine = await apply(base, [style(NEW, replaced)]);
		const theirs = await apply(base, [style(NEW, NEW.replace('0.01', '0.03'))]);
		for (const [own, other, side] of [
			[mine, theirs, 'theirs'],
			[theirs, mine, 'mine'],
		] as const) {
			const open = await mergeDrawingSnapshots(base, own, other);
			const choices = { [open.status === 'merged' ? '' : open.overlaps![0]!.id]: side };
			const result = await mergeDrawingSnapshots(base, own, other, { choices });
			if (result.status !== 'merged') throw new Error(result.issues.join());
			const zip = await JSZip.loadAsync(result.bytes);
			const xml = await zip.file(DOC)!.async('string');
			const names = [...xml.matchAll(/ NameU="((?:Old|New) style[^"]*)"/g)].map((m) => m[1]);
			expect(names.sort()).toEqual(['New style', 'Old style', 'Old style.2']);
		}
	});
});
