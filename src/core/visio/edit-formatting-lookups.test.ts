import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { spellsOutItsCells } from './edit-formatting-lookups';
import { parseVisioFormula } from './formula';
import { cell, fixture, rectangle, section, shape } from './test-fixtures';

const spells = (formula: string) =>
	spellsOutItsCells(parseVisioFormula(formula, { qualified: true }));
const fill: VisioEdit = { type: 'format-shape', pageId: '0', shapeId: '1', fillColor: '#ff0000' };
const source = (formula: string) =>
	fixture({
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape(
					'1',
					cell('PinX', 2) +
						cell('PinY', 2) +
						cell('Width', 1) +
						cell('Height', 1) +
						cell('FillForegnd', '#ffffff') +
						cell('FillPattern', 1) +
						rectangle,
				)}${shape(
					'2',
					cell('PinX', 5) +
						cell('PinY', 2) +
						cell('Width', 1) +
						cell('Height', 1) +
						section('User', `<Row N="Probe">${cell('Value', 1, formula)}</Row>`) +
						rectangle,
				)}</Shapes>`,
			},
		],
	});

describe('formatting next to formulas that look sheets up by diagram structure', () => {
	it.each([
		'IFERROR(CONTAINERSHEETREF(1)!User.Style,1)',
		'CONTAINERSHEETREF(LISTSHEETREF(),1,"CFF Container")!LineWeight',
		'1+DEPENDSON(User.numLanes)',
		'SETF(GetRef(CONTAINERSHEETREF(1)!User.Lanes),LISTMEMBERCOUNT())',
		'SETATREF(Sheet.1!User.Tint)*2',
	])('knows the cells of %s', (formula) => expect(spells(formula)).toBe(true));
	it.each([
		'Width*2',
		'INDIRECT("Sheet."&User.Id&"!FillForegnd")',
		'CONTAINERSHEETREF(1)!User.Style+UNKNOWNFN()',
		'SETF("Sheet.1!FillForegnd",LISTMEMBERCOUNT())',
		'SETATREF("Sheet.1!FillForegnd")',
	])('claims nothing about %s', (formula) => expect(spells(formula)).toBe(false));
	it.each([
		'IFERROR(CONTAINERSHEETREF(1)!User.Style,1)',
		'1+DEPENDSON(User.Other)',
		'SETATREF(User.Other)',
	])('formats a shape beside %s and keeps that formula and its value', async (formula) => {
		const { bytes } = await editVsdx(await source(formula), [fill]);
		const xml = await (await JSZip.loadAsync(bytes)).file('visio/pages/page1.xml')!.async('string');
		expect(xml).toContain('RGB(255,0,0)');
		expect(xml).toContain(`V="1" F="${formula}"`);
	});
	it.each([
		'CONTAINERSHEETREF(1)!FillForegnd',
		'SETATREF(Sheet.1!FillForegnd)',
		'1+DEPENDSON(Sheet.1!FillForegnd)',
		'UNKNOWNFN()',
	])('still refuses beside %s', async (formula) => {
		await expect(editVsdx(await source(formula), [fill])).rejects.toThrow(/depend/i);
	});
	it.each([
		['IF(CONTAINERCOUNT()>0,THEMEVAL(&quot;FillColor&quot;),0)', 'a theme colour'],
		['DEPENDSON(User.Other)+THEMEVAL(&quot;LineWeight&quot;)', 'a theme width'],
	])('refuses a Quick Style for %s, which takes %s from it unnamed', async (formula) => {
		// The formula sits on shape 2: it reads that shape's own style, and no other.
		const bytes = await source(formula);
		const style = (shapeId: string): VisioEdit => ({
			type: 'format-shape',
			pageId: '0',
			shapeId,
			quickStyle: { color: 2, matrix: 2 },
		});
		await expect(editVsdx(bytes, [style('2')])).rejects.toMatchObject({
			code: 'EDIT_UNSUPPORTED_FORMAT_DEPENDENCY',
		});
		await expect(editVsdx(bytes, [style('1')])).resolves.toBeDefined();
	});
	it('refuses a Quick Style when the master of the shape takes a theme colour beside a lookup', async () => {
		const sheet = (extra = '') =>
			cell('PinX', 2) + cell('PinY', 2) + cell('Width', 1) + cell('Height', 1) + extra + rectangle;
		const styled = async (formula: string) =>
			editVsdx(
				await fixture({
					pages: [
						{
							id: '0',
							contents: `<Shapes>${shape('1', sheet(), 'Type="Shape" Master="4"')}</Shapes>`,
						},
					],
					masters: [
						{
							id: '4',
							shapes: shape(
								'5',
								sheet(section('User', `<Row N="P">${cell('Value', 0, formula)}</Row>`)),
								'Type="Shape"',
							),
						},
					],
				}),
				[
					{
						type: 'format-shape',
						pageId: '0',
						shapeId: '1',
						quickStyle: { color: 2, matrix: 2 },
					},
				],
			);
		await expect(styled('IF(CONTAINERCOUNT()&gt;0,1,0)')).resolves.toBeDefined();
		await expect(
			styled('IF(CONTAINERCOUNT()&gt;0,THEMEVAL(&quot;FillColor&quot;),0)'),
		).rejects.toMatchObject({ code: 'EDIT_UNSUPPORTED_FORMAT_DEPENDENCY' });
	});
	it('fills a swimlane of a cross-functional flowchart, and refuses its line weight', async () => {
		const chart = new Uint8Array(
			readFileSync(new URL('./__fixtures__/cross-functional-native.vsdx', import.meta.url)),
		);
		const { bytes } = await editVsdx(chart, [{ ...fill, shapeId: '6' } as VisioEdit]);
		expect(bytes.length).toBeGreaterThan(0);
		// The lanes copy a line weight through CONTAINERSHEETREF(...)!LineWeight.
		await expect(
			editVsdx(chart, [{ type: 'format-shape', pageId: '0', shapeId: '6', lineWeight: 2 }]),
		).rejects.toMatchObject({ code: 'EDIT_UNSUPPORTED_FORMAT_DEPENDENCY' });
	});
	it.each([
		['1', true],
		['0', false],
		['4', false],
	])('keeps the parts of a lane true to its fill in chart style %s', async (style, admitted) => {
		// The lane body inherits User.FillForegnd = IF(style 1 to 3, theme, Sheet.5!FillForegnd).
		// Visio 16 changes that value with the lane's fill in every other style.
		const zip = await JSZip.loadAsync(
			readFileSync(new URL('./__fixtures__/cross-functional-native.vsdx', import.meta.url)),
		);
		// The page or, where it says nothing, the master holds the part's copy of the style.
		let written = 0;
		for (const path of ['visio/pages/page1.xml', 'visio/masters/master4.xml'])
			zip.file(
				path,
				(await zip.file(path)!.async('string')).replace(
					/(<Row N='CFFStyle'><Cell N='Value' V=)'1'/g,
					(_, start: string) => `${start}'${(written++, style)}'`,
				),
			);
		expect(written).toBeGreaterThan(0);
		const edit = editVsdx(await zip.generateAsync({ type: 'uint8array' }), [
			{ ...fill, shapeId: '6' } as VisioEdit,
		]);
		if (admitted) await expect(edit).resolves.toBeDefined();
		else await expect(edit).rejects.toMatchObject({ code: 'EDIT_UNSUPPORTED_FORMAT_DEPENDENCY' });
	});
});
