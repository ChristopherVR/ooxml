import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseXml } from '../xml/index';
import { editVsdx, type VisioEdit } from './edit';
import { parseVsdx } from './parser';
import { attribute, children } from './sheet';
import { DocumentHistory } from './ui/document-history';

/**
 * `redirected-values-native.vsdx` is drawn by Visio 16, one page per case, and the JSON next to it
 * holds what `Shape.SetCenter`, `SetBegin`, `Resize`, `FlipHorizontal`, `Selection.Rotate` and
 * `Selection.Move` left in the cells of every shape of the page
 * (`scripts/office/visio/record-visio-redirected-values.ps1`).
 */
type Cells = Record<string, { formula: string; value: number }>;
interface Case {
	readonly operation: 'move' | 'stay' | 'slide' | 'resize' | 'rotate' | 'flip' | 'end';
	readonly kind: 'shape' | 'line' | 'group' | 'stencil';
	readonly name: string;
	readonly cell: string;
	readonly pageId: string;
	readonly shapeId: string;
	readonly readerId: string;
	/** The edited shape. */
	readonly before: Cells;
	/** What the edit changed, by shape (`page` is the page sheet). */
	readonly changed: Record<string, Cells>;
}
const url = (name: string) => new URL(`./__fixtures__/${name}`, import.meta.url);
const native = () => new Uint8Array(readFileSync(url('redirected-values-native.vsdx')));
const { cases } = JSON.parse(readFileSync(url('redirected-values-native.json'), 'utf8')) as {
	cases: Case[];
};
const title = (item: Case) => `${item.kind} ${item.operation} ${item.name}`;

function command(item: Case): VisioEdit {
	const target = { pageId: item.pageId, shapeId: item.shapeId };
	const value = (name: string) => item.before[name]!.value;
	switch (item.operation) {
		case 'move':
			return { type: 'move-shape', ...target, x: value('PinX') + 2.25, y: value('PinY') + 1 };
		case 'stay':
		case 'slide':
			return { type: 'move-shape', ...target, x: value('PinX'), y: value('PinY') + 1 };
		case 'resize':
			return {
				type: 'resize-shape',
				...target,
				width: value('Width') + 1,
				height: value('Height'),
				anchor: { x: 0, y: 0.5 },
			};
		case 'rotate':
			return { type: 'rotate-shape', ...target, angle: value('Angle') + Math.PI / 4 };
		case 'flip':
			return { type: 'flip-shape', ...target, axis: 'horizontal' };
		case 'end':
			return { type: 'move-line-endpoint', ...target, endpoint: 'begin', x: 2.5, y: 3 };
	}
}

/**
 * The recorded drawing. The sheet that reads a stencil shape loses its formula: such a formula
 * still refuses the edit of a stencil shape (`assertNoPageDependents`).
 */
async function drawing(item: Case): Promise<Uint8Array> {
	if (item.kind !== 'stencil') return native();
	const zip = await JSZip.loadAsync(native());
	for (const path of Object.keys(zip.files).filter((name) => /pages\/page\d+\.xml$/.test(name)))
		zip.file(
			path,
			(await zip.file(path)!.async('string')).replace(/ F='Sheet\.\d+![A-Za-z]+\*2'/, ''),
		);
	return zip.generateAsync({ type: 'uint8array' });
}

const named = (nodes: Element[], name: string) =>
	nodes.find((node) => attribute(node, 'N') === name);
/** Reads one page of a saved drawing: the cells of its sheet (`page`) and of its shapes. */
async function reader(bytes: Uint8Array, pageId: string) {
	const zip = await JSZip.loadAsync(bytes);
	const xml = async (path: string) =>
		parseXml(await zip.file(path)!.async('string')).documentElement;
	const pages = await xml('visio/pages/pages.xml');
	const page = children(pages, 'Page').find((node) => attribute(node, 'ID') === pageId)!;
	const relation = children(page, 'Rel')[0]!;
	const id = Array.from(relation.attributes).find((entry) => entry.localName === 'id')!.value;
	const target = Array.from((await xml('visio/pages/_rels/pages.xml.rels')).children).find(
		(node) => attribute(node, 'Id') === id,
	)!;
	const root = await xml(`visio/pages/${attribute(target, 'Target')}`);
	return (shapeId: string, name: string) => {
		const sheet =
			shapeId === 'page'
				? children(page, 'PageSheet')[0]!
				: Array.from(root.getElementsByTagName('*')).find(
						(node) => node.localName === 'Shape' && attribute(node, 'ID') === shapeId,
					)!;
		const [section, row] = name.split('.') as [string, string?];
		const cell = row
			? named(
					children(
						named(children(named(children(sheet, 'Section'), section)!, 'Row'), row)!,
						'Cell',
					),
					'Value',
				)
			: named(children(sheet, 'Cell'), name);
		return (
			cell && { value: Number(attribute(cell, 'V')), formula: attribute(cell, 'F') ?? undefined }
		);
	};
}
/** A formula as either side spells it: `4.25 in` and `4.25IN` are one value. */
const plain = (formula: string | undefined) =>
	formula
		?.replace(/\s+/g, '')
		.replace(/(\d+(?:\.\d+)?)(DEG)\b/gi, (_, value) => `${(Number(value) * Math.PI) / 180}RAD`)
		.replace(/\d+\.\d+/g, (value) => String(Number(Number(value).toPrecision(10))))
		.toUpperCase();
const constant = (formula: string) => /^(-?[\d.]+( (in|deg))?|TRUE|FALSE)$/.test(formula);

/** What this editor refuses, and why it does not follow the recording. */
const REFUSED: Readonly<Record<string, string>> = {
	'shape move other-pin': 'would move another shape',
	'line move bound': 'would change the length of the line',
	'shape resize local-bound': 'Visio moves the side that should stay',
	'shape resize local-setatref': 'Visio moves the side that should stay',
	'shape flip bound-off': 'the shape would not flip',
	'shape flip angle-bound': 'Visio reads limits below zero in another turn',
};
/** `SetCenter` writes the axis that stays too; `Selection.Move` and this editor leave it alone. */
const compared = cases.filter(
	(item) =>
		item.operation !== 'stay' &&
		// Visio's Resize keeps a constant local pin and moves the side that should stay.
		title(item) !== 'shape resize local-constant' &&
		!REFUSED[title(item)],
);

describe('a value written to a formula that takes it', () => {
	it.each(['guarded-target', 'guard-around'])(
		'keeps %s and its readers intact through glue, undo and redo',
		async (name) => {
			const item = cases.find(
				(entry) => entry.name === name && title(entry).startsWith('shape move'),
			)!;
			const { pageId, shapeId, readerId } = item;
			const { bytes: start } = await editVsdx(native(), [
				{
					type: 'create-line',
					pageId,
					shapeId: '4',
					beginX: 2,
					beginY: 2,
					endX: 2,
					endY: 7.5,
					connect: { begin: shapeId, end: '1' },
				},
			]);
			const history = new DocumentHistory(start);
			const original = await reader(start, pageId);
			const result = await editVsdx(start, [command(item)]);
			history.append(result.bytes, result.diagnostics);
			const check = async (y: number) => {
				const { bytes } = history.current;
				const read = await reader(bytes, pageId);
				for (const key of ['PinX', 'User.Target', 'User.Next'])
					expect(read(shapeId, key)).toEqual(original(shapeId, key));
				expect(read(readerId, 'User.Follow')).toEqual({ value: 4, formula: 'Sheet.2!PinX*2' });
				const page = (await parseVsdx(bytes)).pages.find((p) => p.id === pageId)!;
				const moved = page.shapes.find((s) => s.id === shapeId)!;
				expect(moved.rotation).toMatchObject({ pinX: 2, pinY: y, angle: 0 });
				expect(moved.transform.slice(4)).toEqual([1, y - 0.5]);
				expect(page.connectors.map((c) => [c.fromShapeId, c.toShapeId]).sort()).toEqual([
					['4', '1'],
					['4', shapeId],
				]);
				expect(['BeginX', 'BeginY', 'EndX', 'EndY'].map((cell) => read('4', cell)!.value)).toEqual([
					2,
					y + 0.5,
					2,
					7,
				]);
				expect(read('4', 'BeginY')!.formula).toBe(original('4', 'BeginY')!.formula);
			};
			await check(3);
			history.accept(history.plan('undo')!);
			expect(history.current.bytes).toEqual(start);
			await check(2);
			history.accept(history.plan('redo')!);
			await check(3);
		},
	);
	it.each(compared.map((item) => [title(item), item] as const))(
		'%s: leaves the cells as Visio does',
		async (_, item) => {
			const { bytes, diagnostics } = await editVsdx(await drawing(item), [command(item)]);
			if (item.kind === 'stencil') delete item.changed[item.readerId];
			const read = await reader(bytes, item.pageId);
			const all = { [item.shapeId]: { ...item.before, ...item.changed[item.shapeId] } };
			for (const [shapeId, cells] of Object.entries({ ...item.changed, ...all }))
				for (const [name, { value, formula }] of Object.entries(cells)) {
					const saved = read(shapeId, name);
					const where = `${shapeId} ${name}`;
					// A cell the file leaves to its default did not change.
					if (!saved) expect(item.changed[shapeId]?.[name], where).toBeUndefined();
					else expect(saved.value, where).toBeCloseTo(value, 9);
					if (
						item.kind === 'stencil' &&
						item.name === 'setatref-inherited' &&
						/^SETATREF/.test(formula)
					)
						expect(saved?.formula, where).toBe('Inh');
					// `Inh` keeps the formula of the master, as Visio saves it.
					if (saved?.formula === 'Inh') expect(item.before[name]!.formula, where).toBe(formula);
					else if (item.changed[shapeId]?.[name])
						expect(plain(saved?.formula), where).toBe(
							constant(formula) ? undefined : plain(formula),
						);
				}
			expect(diagnostics.filter((entry) => entry.code === 'FORMULA_STALE')).toEqual([]);
		},
	);
	it.each(cases.filter((item) => REFUSED[title(item)]).map((item) => [title(item), item] as const))(
		'%s: is refused, and the drawing stays as it was',
		async (_, item) => {
			await expect(editVsdx(native(), [command(item)])).rejects.toMatchObject({
				code: expect.stringMatching(/^(EDIT_|UNSUPPORTED_)/),
			});
		},
	);
	it('leaves the axis a drag does not move alone, as Selection.Move does', () => {
		for (const item of cases.filter(
			({ operation, kind }) => operation === 'slide' && kind !== 'line',
		))
			expect(item.changed[item.shapeId]!['PinX'], title(item)).toBeUndefined();
	});
});
