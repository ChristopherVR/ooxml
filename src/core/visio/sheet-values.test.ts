import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { parseVsdx } from './parser';
import { readVisioShapeSheet, type VisioShapeSheetTarget } from './shape-sheet';

// What Visio 16 stores for the same edits: `__fixtures__/sheet-values-native.md`.
const file = (name: string) => readFileSync(new URL(`./__fixtures__/${name}`, import.meta.url));
interface Step {
	sheet: string;
	cell?: string;
	formula?: string;
	section?: string;
	name?: string;
}
const native = JSON.parse(file('sheet-values-native.json').toString('utf8')) as {
	shapes: string[];
	edits: Step[];
	after: Record<string, string>;
	narrow: Record<string, string>;
};
const pageId = '0';
const target = (sheet: string) =>
	sheet === 'document' ? {} : sheet === 'page' ? { pageId } : { pageId, shapeId: sheet };
const edits = native.edits.flatMap((step): VisioEdit[] => {
	const at = target(step.sheet);
	if (step.section)
		return [
			{
				type: 'insert-sheet-row',
				...at,
				section: step.section,
				...(step.name && { name: step.name }),
			} as VisioEdit,
		];
	if (!step.formula) return [];
	const type =
		step.sheet === 'document'
			? 'set-document-cell'
			: step.sheet === 'page'
				? 'set-page-cell'
				: 'set-sheet-cell';
	return [{ type, ...at, cell: step.cell, formula: step.formula } as VisioEdit];
});
const apply = async (bytes: Uint8Array, list: readonly VisioEdit[]) => {
	for (const edit of list) bytes = (await editVsdx(bytes, [edit])).bytes;
	return bytes;
};
const spaced = (text: string) => text.replace(/\s+/g, '').toLowerCase();
/** Formula and value as our window shows them, in the spelling of the recording. */
async function cells(bytes: Uint8Array, names: readonly string[]): Promise<Record<string, string>> {
	const sheets = new Map<string, Map<string, { formula: string; value: string }>>();
	const result: Record<string, string> = {};
	for (const name of names) {
		const [sheet, cell] = name.split('!') as [string, string];
		let known = sheets.get(sheet);
		if (!known) {
			const at = (
				sheet === 'document' ? { document: true } : target(sheet)
			) as VisioShapeSheetTarget;
			const { sections } = await readVisioShapeSheet(bytes, at);
			known = new Map(
				sections
					.flatMap((section) => [...section.cells, ...section.rows.flatMap((row) => row.cells)])
					.map((item) => [item.reference, item]),
			);
			sheets.set(sheet, known);
		}
		const found = known.get(cell);
		const value = found?.value.replace(/^"|"$/g, '') ?? 'missing';
		// Visio shows this flag as a word although it saves the number.
		result[name] = spaced(cell.endsWith('.CanGlue') ? (value === '1' ? 'TRUE' : 'FALSE') : value);
	}
	return result;
}
/** The recorded results, where Visio writes `RGB(1, 2, 3)` and `4.5000` for our `#010203` and `4.5`. */
const recorded = (record: Record<string, string>) =>
	Object.fromEntries(
		Object.entries(record).map(([name, entry]) => {
			const value = entry.split('|').at(-2)!;
			const color = /^RGB\((\d+), (\d+), (\d+)\)$/.exec(value);
			const plain = color
				? `#${color
						.slice(1)
						.map((part) => Number(part).toString(16).padStart(2, '0'))
						.join('')}`
				: value.replace(/^(-?\d+\.\d*?)0+(?= in$|$)/, '$1').replace(/\.(?= in$|$)/, '');
			return [name, spaced(plain)];
		}),
	);

describe('cells and rows as Visio stores them', () => {
	it('gives every cell the result it has after the same edits in Visio', async () => {
		const bytes = await apply(file('sheet-values-original.vsdx'), edits);
		const names = Object.keys(native.after);
		expect(await cells(bytes, names)).toEqual(recorded(native.after));
		// The formulas follow the shape: Visio's own results at a width of 1.5 in.
		const narrow = await apply(
			bytes,
			native.shapes.map((shapeId) => ({
				type: 'resize-shape',
				pageId,
				shapeId,
				width: 1.5,
				height: 1,
			})),
		);
		expect(await cells(narrow, names)).toEqual(recorded(native.narrow));
		const { pages } = await parseVsdx(narrow);
		for (const id of native.shapes)
			expect(pages[0]!.shapes.find((shape) => shape.id === id)!.style.fill).toBe('#00c8ff');
	});
});
