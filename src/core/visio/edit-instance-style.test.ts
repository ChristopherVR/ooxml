import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import type { VisioShape } from './model';
import { VisioPackage } from './package';
import { parseVsdx } from './parser';
import { visioXml } from './parts';
import { attribute, children } from './sheet';
import { standaloneInstance } from './stencil-instance';
import { masterTemplate } from './edit-text-scope';
import { fixture, shape } from './test-fixtures';

/** Instances of one master with a style of their own, made in Visio 16 (`instance-style-native.md`). */
const native = () =>
	new Uint8Array(
		readFileSync(new URL('./__fixtures__/instance-style-native.vsdx', import.meta.url)),
	);
const all = (shapes: readonly VisioShape[]): VisioShape[] =>
	shapes.flatMap((item) => [item, ...all(item.children)]);
const read = async (bytes: Uint8Array, id: string) =>
	all((await parseVsdx(bytes)).pages[0]!.shapes).find((item) => item.id === id)!;
const pageId = async (bytes: Uint8Array) => (await parseVsdx(bytes)).pages[0]!.id;
const edited = async (bytes: Uint8Array, id: string, edit: object) =>
	read(
		(await editVsdx(bytes, [{ pageId: await pageId(bytes), shapeId: id, ...edit } as VisioEdit]))
			.bytes,
		id,
	);
const cell = (name: string, value: string | number, formula = '') =>
	`<Cell N="${name}" V="${value}"${formula ? ` F="${formula}"` : ''}/>`;

describe('an instance with a style of its own', () => {
	it('takes a format that only its master has', async () => {
		const bytes = native();
		expect((await read(bytes, '5')).text.runs[0]!.fontSize).toBeCloseTo(14 / 72);
		for (const id of ['5', '14'])
			expect(
				(await edited(bytes, id, { type: 'format-text', fontSize: 8 })).text.runs[0]!.fontSize,
			).toBeCloseTo(8 / 72);
		const aligned = await edited(bytes, '5', {
			type: 'format-text',
			horizontalAlign: 'right',
			verticalAlign: 'bottom',
		});
		expect(aligned.text.verticalAlign).toBe('bottom');
		expect(aligned.text.paragraphs?.[0]?.horizontalAlign).toBe('right');
		const dashed = await edited(bytes, '3', { type: 'format-shape', linePattern: 2 });
		expect(dashed.style.linePattern).toBe(2);
	});

	it('does not calculate with a value of its master that it does not have', async () => {
		const bytes = native();
		const edit = { type: 'set-sheet-cell', cell: 'Height', formula: 'LineWeight*20' };
		// A shape without a style of its own reads the 1 pt line of the master.
		expect((await edited(bytes, '2', edit)).height).toBeCloseTo(20 / 72, 4);
		// This one has a line style of its own, whose 3 pt line the calculation does not read yet.
		await expect(edited(bytes, '3', edit)).rejects.toMatchObject({ code: 'UNSUPPORTED_FORMULA' });
	});

	it('keeps its look as a master of its own', async () => {
		const pkg = await VisioPackage.open(native());
		const page = await visioXml(pkg, 'visio/pages/page1.xml', 'PageContents');
		const local = Array.from(page.getElementsByTagName('Shape')).find(
			(node) => node.getAttribute('ID') === '3',
		)!;
		const copy = await standaloneInstance(local, masterTemplate(pkg), () => {});
		const names = children(copy, 'Cell').map((node) => attribute(node, 'N'));
		expect(attribute(copy, 'LineStyle')).toBe(attribute(local, 'LineStyle'));
		expect(names).not.toContain('LineColor');
		expect(names).toContain('FillForegnd');
	});
});

describe('locks and line gradients come from the fill style', () => {
	const source = (master: string, styles: string) =>
		fixture({
			document: `<StyleSheets><StyleSheet ID="0">${cell('LockFormat', 0)}</StyleSheet>${styles}</StyleSheets>`,
			masters: [{ id: '2', shapes: shape('6', box, `Type="Shape" ${master}`) }],
			pages: [
				{
					id: '0',
					contents: `<Shapes><Shape ID="3" Type="Shape" Master="2">${cell('PinX', 5)}</Shape></Shapes>`,
				},
			],
		});
	const box = cell('PinX', 2) + cell('PinY', 2) + cell('Width', 2) + cell('Height', 1);

	it('clears a lock the style of the master sets', async () => {
		const bytes = await source(
			'FillStyle="8"',
			`<StyleSheet ID="8" FillStyle="0">${cell('LockDelete', 1)}</StyleSheet>`,
		);
		expect((await read(bytes, '3')).locks?.delete).toBe(true);
		const result = await edited(bytes, '3', {
			type: 'set-shape-protection',
			locks: { delete: false },
		});
		expect(result.locks?.delete ?? false).toBe(false);
	});

	it('refuses a line transparency only where a gradient is painted', async () => {
		const style = `<StyleSheet ID="8" FillStyle="0" LineStyle="0">${cell('LineGradientEnabled', 1)}</StyleSheet>`;
		const change = { type: 'format-shape', lineTransparency: 50 };
		await expect(edited(await source('FillStyle="8"', style), '3', change)).rejects.toMatchObject({
			code: 'UNSUPPORTED_FORMAT_EDIT',
		});
		await expect(edited(await source('LineStyle="8"', style), '3', change)).resolves.toBeDefined();
	});
});
