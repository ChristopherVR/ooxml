import { readFileSync } from 'node:fs';
import { strFromU8, unzipSync } from 'fflate';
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

	it('joins small numbers and percentages as Visio does, or not at all', async () => {
		const [shapeId] = native.shapes as [string];
		const set = (cell: string, formula: string): VisioEdit => ({
			type: 'set-sheet-cell',
			pageId,
			shapeId,
			cell,
			formula,
		});
		const start = await apply(file('sheet-values-original.vsdx'), [
			set('User.Next', 'User.Tint&" t"'),
			set('User.Size', 'IF(STRSAME(User.Next,"0.5 t"),"yes","no")'),
			set('User.Tint', '0.5'),
		]);
		const names = ['User.Next', 'User.Size', 'User.Tint'].map((cell) => `${shapeId}!${cell}`);
		expect(Object.values(await cells(start, names))).toEqual(['0.5t', 'yes', '0.5']);
		// Visio saves `V='1' U='PER' F='50%*2'` and joins the cell as "100%".
		const percent = await apply(start, [set('User.Next', '"-"'), set('User.Tint', '50%*2')]);
		await expect(editVsdx(percent, [set('User.Next', 'User.Tint&""')])).rejects.toThrow(
			/cannot be calculated/,
		);
		for (const formula of ['50%*2', 'Width*2', 'Width*Height', 'Angle*2']) {
			await expect(editVsdx(start, [set('User.Tint', formula)]), formula).rejects.toThrow();
			const typed = await apply(start, [set('User.Next', '"-"'), set('User.Tint', formula)]);
			await expect(editVsdx(typed, [set('User.Next', 'User.Tint&""')]), formula).rejects.toThrow();
		}
		const plain = await apply(percent, [
			set('User.Tint', '0.25'),
			set('User.Next', 'User.Tint&""'),
		]);
		expect(Object.values(await cells(plain, names))).toEqual(['0.25', 'no', '0.25']);
	});

	it('follows a colour that is one of the palette at one size and RGB at another', async () => {
		for (const shapeId of native.shapes) {
			const set = (cell: string, formula: string): VisioEdit => ({
				type: 'set-sheet-cell',
				pageId,
				shapeId,
				cell,
				formula,
			});
			const resize = (width: number): VisioEdit => ({
				type: 'resize-shape',
				pageId,
				shapeId,
				width,
				height: 1,
			});
			const names = ['LineColor', 'FillForegnd', 'User.Tint', 'User.Next'].map(
				(cell) => `${shapeId}!${cell}`,
			);
			const wide = await apply(file('sheet-values-original.vsdx'), [
				set('LineColor', 'IF(Width>2 in,RGB(1,2,250),4)'),
				set('FillForegnd', 'IF(Width>2 in,3,RGB(9,8,7))'),
				set('User.Tint', 'LineColor'),
				set('User.Next', 'FillForegnd&""'),
			]);
			expect(Object.values(await cells(wide, names))).toEqual(['#0102fa', '3', '#0102fa', '3']);
			const narrow = await apply(wide, [resize(1.5)]);
			const small = ['4', '#090807', '4', 'rgb(9,8,7)'];
			expect(Object.values(await cells(narrow, names))).toEqual(small);
			const again = await apply(narrow, [set('Width', '3 in'), set('Width', '1.5 in')]);
			expect(Object.values(await cells(again, names))).toEqual(small);
		}
	});

	it('takes the unit of what is typed, as Visio saves it', async () => {
		const [shapeId] = native.shapes as [string];
		const typed = async (formula: string) => {
			const { bytes } = await editVsdx(file('sheet-values-original.vsdx'), [
				{ type: 'set-sheet-cell', pageId, shapeId, cell: 'User.Tint', formula },
			]);
			const page = strFromU8(unzipSync(bytes)['visio/pages/page1.xml']!);
			return /<Row N=["']Tint["']><Cell ([^>]*?)\/?>/.exec(page)![1]!.replaceAll('"', "'");
		};
		expect(await typed('Width*2')).toBe("N='Value' V='6' U='DL' F='Width*2'");
		expect(await typed('30 deg*2')).toContain("U='DA' F='30 deg*2'");
		expect(await typed('50%*2')).toBe("N='Value' V='1' U='PER' F='50%*2'");
		expect(await typed('Width/Height')).toBe("N='Value' V='3' F='Width/Height'");
	});

	it('gives a text formula the result it has in Visio, or refuses it', async () => {
		const { shape, text } = JSON.parse(file('sheet-text-native.json').toString('utf8')) as {
			shape: string;
			text: Record<string, string>;
		};
		const refused: string[] = [];
		for (const [formula, expected] of Object.entries(text)) {
			const edit = { type: 'set-sheet-cell', pageId, shapeId: shape, cell: 'User.Next', formula };
			try {
				const bytes = await apply(file('sheet-values-original.vsdx'), [edit as VisioEdit]);
				const name = `${shape}!User.Next`;
				expect((await cells(bytes, [name]))[name], formula).toBe(spaced(expected));
			} catch (error) {
				if (!/cannot be calculated/.test(String(error))) throw error;
				refused.push(formula);
			}
		}
		expect(refused.filter((formula) => !/%|"0|TRUE|\u1fb3/.test(text[formula]! + formula))).toEqual(
			[
				'(Width*2)&""',
				'(Width*Height)&""',
				'(Angle*2)&""',
				'LineWeight&""',
				'FlipX&""',
				'Geometry1.NoFill&""',
			],
		);
		expect(refused).not.toContain('FORMAT(0.3,"0.00")');
	});
});
