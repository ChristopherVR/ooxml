import { describe, expect, it } from 'vitest';

import { labelPainter, type LabelColors } from './label-paint';

const ACCENT = '#4472C4';
const paint = (label: string | undefined, colors?: LabelColors, accent = ACCENT) =>
	labelPainter(colors)(label, accent);

describe('fill of a style label', () => {
	it('leaves the item roles to the palette', () => {
		expect(paint('node1')).toEqual({});
		expect(paint(undefined)).toEqual({});
	});

	it('leaves text roles unfilled, and lines with their outline only', () => {
		expect(paint('revTx')).toEqual({ fill: 'none' });
		expect(paint('parChTrans1D2')).toMatchObject({ fill: 'none', stroke: ACCENT });
	});

	it('gives panels a see-through light fill, an accent outline and dark words', () => {
		expect(paint('fgAcc1')).toEqual({
			fill: '#FFFFFF',
			fillOpacity: 0.9,
			stroke: ACCENT,
			strokeWidth: 1,
			fontColor: '#000000',
		});
	});

	it('halves the opacity of a Venn circle and tints a backdrop', () => {
		expect(paint('vennNode1')).toMatchObject({ fill: ACCENT, fillOpacity: 0.5 });
		expect(paint('bgShp', {}, '#000000').fill?.toLowerCase()).toBe('#999999');
	});
});

describe("colours of a label, from the diagram's theme", () => {
	it('fills a panel with the light colour of the theme and keeps its words readable', () => {
		expect(paint('fgAcc1', { light: '1E1E1E' })).toMatchObject({
			fill: '#1E1E1E',
			fontColor: '#ffffff',
		});
		// Mostly page: what shows is the dark light colour, not the pale tint of the accent.
		expect(paint('trBgShp', { light: '#101010' }, '#FFFFFF').fontColor).toBe('#ffffff');
	});

	it('falls back to white for a colour that is not one', () => {
		expect(paint('fgAcc1', { light: 'url(#x)' }).fill).toBe('#FFFFFF');
	});
});

describe("colours of a label, from the diagram's own definition", () => {
	const roles = {
		fgAcc1: { fill: ['#FFF8E1'], line: ['#AA0000', '#00AA00'], textFill: ['#112233'] },
		revTx: { fill: [], line: [], textFill: ['#EEEEEE'] },
		bgShp: { fill: ['#ABCDEF'], line: [] },
	};

	it('wins over the theme and the palette', () => {
		expect(paint('fgAcc1', { roles, light: '#1E1E1E' })).toEqual({
			fill: '#FFF8E1',
			fillOpacity: 0.9,
			stroke: '#AA0000',
			strokeWidth: 1,
			fontColor: '#112233',
		});
		// The list holds the resolved colour: the default tint is not put on it again.
		expect(paint('bgShp', { roles })).toEqual({ fill: '#ABCDEF', fontColor: '#000000' });
		expect(paint('revTx', { roles })).toEqual({ fill: 'none', fontColor: '#EEEEEE' });
	});

	it('goes round a list of several colours, one label at a time', () => {
		const label = labelPainter({ roles });
		const strokes = [1, 2, 3].map(() => {
			label('bgShp', ACCENT);
			return label('fgAcc1', ACCENT).stroke;
		});
		expect(strokes).toEqual(['#AA0000', '#00AA00', '#AA0000']);
	});

	it('does not take a label name from the prototype', () => {
		expect(paint('conFgAcc1', { roles: Object.create({ conFgAcc1: roles.fgAcc1 }) }).fill).toBe(
			'#FFFFFF',
		);
	});
});
