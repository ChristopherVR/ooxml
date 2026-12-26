import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import evidence from './__fixtures__/group-lines-native.json';
import { editVsdx } from './edit';
import { shapeChain } from './edit-connector-world';
import { VisioPackage } from './package';
import { parseVsdx } from './parser';
import { attribute, children } from './sheet';
import { BOX_LINE, c, drawnPoints, lineDrawing, row } from './stencil-line-test-fixtures';
import { visioUngroupCommand } from './ui/shape-group';

/**
 * Pages saved by Visio 16 (`scripts/office/visio/record-visio-group-lines.ps1`): a turned or
 * flipped group with a line in it, and that line after `Ungroup`.
 */
const PART = 'visio/pages/page1.xml';
const withPage = async (source: Uint8Array, xml: string) => {
	const zip = await JSZip.loadAsync(source);
	zip.file(PART, xml);
	return zip.generateAsync({ type: 'uint8array' });
};
const dynamic = readFileSync(new URL('./__fixtures__/group-glued-connector.vsdx', import.meta.url));
/** The Angled connector's path of three points, as its master draws it. */
const ANGLED = BOX_LINE('(BeginX+EndX)/2')
	.replace(c('ObjType', 2), '')
	.replace('GUARD((BeginY+EndY)/2)', '(BeginY+EndY)/2')
	.replace(
		/<Row T="LineTo".*<\/Row>/,
		row(2, 'LineTo', c('X', 0, 'Width*0') + c('Y', 0.2)) +
			row(3, 'LineTo', c('X', 1.2, 'Width*1') + c('Y', 1.6, 'Height*1')),
	);

/** The stencil's masters and styles are not in the repository: drop what only they have. */
const plain = (xml: string) =>
	xml
		.replace(/ (?:Line|Fill|Text)Style='3'/g, '')
		.replace(/<Cell N='(?:Txt\w+|LayerMember)'[^>]*>/g, '')
		.replace(/<Section N='Actions'>.*?<\/Section>/g, '')
		.replace(/<Row T='Connection' IX='[23]'>.*?<\/Row>/g, '');
const load = async (kind: 'connectors' | 'stencilLines', xml: string) =>
	kind === 'connectors'
		? withPage(dynamic, xml)
		: withPage(await lineDrawing({ master: ANGLED, connector: '' }), plain(xml));
const line = async (bytes: Uint8Array) =>
	shapeChain(await (await VisioPackage.open(bytes)).readXml(PART), '3')!.at(-1)!;
/** Every cell of a sheet by where it is, with its value and formula. */
function sheet(shape: Element): Map<string, { v: string; f: string; u: string }> {
	const found = new Map<string, { v: string; f: string; u: string }>();
	const add = (at: string, cell: Element) =>
		found.set(at + attribute(cell, 'N'), {
			v: attribute(cell, 'V') ?? '',
			f: attribute(cell, 'F') ?? '',
			u: attribute(cell, 'U') ?? '',
		});
	for (const cell of children(shape, 'Cell')) add('', cell);
	for (const section of children(shape, 'Section'))
		for (const entry of children(section, 'Row'))
			for (const cell of children(entry, 'Cell'))
				add(`${attribute(section, 'N')}.${attribute(entry, 'IX') ?? attribute(entry, 'N')}.`, cell);
	return found;
}
/** Points of a curve's formula, in inches from the corner of a box of this size. */
function curve(formula: string, width: number, height: number): number[] {
	const [last, , xType, yType, ...rest] = formula.slice(6, -1).split(',').map(Number);
	return [
		last!,
		...rest.map((value, index) =>
			index % 4 === 0 && !xType
				? value * width
				: index % 4 === 1 && !yType
					? value * height
					: value,
		),
	];
}
const ungroup = async (bytes: Uint8Array) =>
	(await editVsdx(bytes, [visioUngroupCommand((await parseVsdx(bytes)).pages[0]!, ['4'])!])).bytes;

const CASES = (['connectors', 'stencilLines'] as const).flatMap((kind) =>
	Object.entries(evidence[kind]).map(([name, item]) => [kind, name, item] as const),
);

describe.each(CASES)('%s, %s, leaves its group as from Visio 16', (kind, _name, item) => {
	it('has the cells Visio wrote', async () => {
		const actual = sheet(await line(await ungroup(await load(kind, item.grouped))));
		const alone = `<PageContents xmlns="http://schemas.microsoft.com/office/visio/2012/main"><Shapes>${item.ungrouped}</Shapes></PageContents>`;
		const expected = sheet(await line(await load(kind, alone)));
		const size = ['Width', 'Height'].map((name) => Number(expected.get(name)!.v));
		for (const [name, cell] of expected) {
			// Written by `Ungroup` for every shape: no shadow of its own.
			if (name === 'ShapeShdwShow') continue;
			const own = actual.get(name);
			if (cell.v.startsWith('NURBS')) {
				// Without the unit Visio reads an error and draws a straight line.
				expect(own!.u).toBe('NURBS');
				const points = curve(cell.f, size[0]!, size[1]!);
				curve(own!.f, size[0]!, size[1]!).forEach((value, index) =>
					expect(value, `${name} ${index}`).toBeCloseTo(points[index]!, 6),
				);
				continue;
			}
			// The middle of a curve is measured along it, to a hair of the same place.
			const digits = /Txt|Control/.test(name) ? 3 : 6;
			expect(own?.f, name).toBe(cell.f);
			expect(Number(own!.v), name).toBeCloseTo(Number(cell.v), digits);
		}
	});

	it('moves, turns and resizes with its group before it leaves', async () => {
		const bytes = await load(kind, item.grouped);
		const at = { pageId: '0', shapeId: '4' };
		const page = (await parseVsdx(bytes)).pages[0]!;
		const [{ width, height, rotation }] = page.shapes as [(typeof page.shapes)[0]];
		const before = drawnPoints(page, '3');
		const same = async (result: Uint8Array) => {
			const after = drawnPoints((await parseVsdx(result)).pages[0]!, '3');
			expect(after).toHaveLength(before.length);
			after.flat().forEach((value, i) => expect(value).toBeCloseTo(before.flat()[i]!, 4));
		};
		const { pinX, pinY, angle } = rotation!;
		const anchor = { x: 0.5, y: 0.5 } as const;
		const edited = (
			await editVsdx(bytes, [
				{ type: 'move-shape', ...at, x: pinX + 1, y: pinY - 1 },
				{ type: 'rotate-shape', ...at, angle: angle + 1 },
				{ type: 'resize-shape', ...at, width: width * 2, height: height * 2, anchor },
			])
		).bytes;
		// Leaving and joining again after the edits gives a page the editor still reads and edits.
		const loose = (await parseVsdx(await ungroup(edited))).pages[0]!;
		expect(loose.shapes.map(({ id }) => id)).toEqual(['1', '2', '3']);
		expect(loose.connectors).toHaveLength(page.connectors.length);
		await same(
			(
				await editVsdx(edited, [
					{ type: 'resize-shape', ...at, width, height, anchor },
					{ type: 'rotate-shape', ...at, angle },
					{ type: 'move-shape', ...at, x: pinX, y: pinY },
				])
			).bytes,
		);
	});
});
