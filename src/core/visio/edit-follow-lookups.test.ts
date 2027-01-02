import { describe, expect, it } from 'vitest';
import { parseXml } from '../xml/index';
import { asksForSheet, followedFormula } from './edit-follow-lookups';
import { instanceSheet } from './edit-instance-sheet';
import { parseVisioFormula } from './formula';
import { attribute } from './sheet';
import { cell, section, shape } from './test-fixtures';

const related = (...terms: string[]) =>
	terms.length ? cell('Relationships', 0, `SUM(${terms.join(',')})`) : '';
const depends = (kind: number, ...ids: string[]) =>
	`DEPENDSON(${[kind, ...ids.map((id) => `Sheet.${id}!SheetRef()`)].join(',')})`;
const categories = (value: string) =>
	section('User', `<Row N="msvShapeCategories"><Cell N="Value" V="${value}" U="STR"/></Row>`);

/** The formula as it is worked out on shape 1 of a page with `shapes`. */
function found(formula: string, shapes: Record<string, string>, part = false) {
	const sheets = new Map(
		Object.entries(shapes).map(([id, cells]) => {
			const xml = `<Shapes xmlns="http://schemas.microsoft.com/office/visio/2012/main">${shape(id, cells)}</Shapes>`;
			const node = Array.from(parseXml(xml).documentElement.childNodes)[0] as Element;
			expect(attribute(node, 'ID')).toBe(id);
			return [id, instanceSheet(node, node)] as const;
		}),
	);
	const ast = followedFormula(parseVisioFormula(formula, { qualified: true }), '1', part, (id) =>
		sheets.get(id),
	);
	if (asksForSheet(ast)) return 'unknown';
	if (ast.kind === 'call' && ast.name === 'NA') return 'nothing';
	return ast.kind === 'reference' ? `${ast.reference.shapeId}!${ast.reference.cell}` : ast.kind;
}

describe('the shape a container or list lookup finds', () => {
	const member = { '1': related(depends(4, '2')), '2': related(depends(1, '1')) };
	const laned = {
		'1': related(depends(5, '2')),
		'2': related(depends(2, '1'), depends(4, '3')),
		'3': related(depends(1, '2')) + categories('Chart;Lanes'),
	};
	it.each([
		['CONTAINERSHEETREF(1)!LineWeight', member, '@2!LineWeight'],
		['CONTAINERSHEETREF(2)!LineWeight', member, 'nothing'],
		['CONTAINERSHEETREF(1)!LineWeight', { '1': '' }, 'nothing'],
		['LISTSHEETREF()!LineWeight', laned, '@2!LineWeight'],
		['LISTSHEETREF()!LineWeight', member, 'nothing'],
		['CONTAINERSHEETREF(LISTSHEETREF(),1)!LineWeight', laned, '@3!LineWeight'],
		['CONTAINERSHEETREF(LISTSHEETREF(),1,"Chart")!LineWeight', laned, '@3!LineWeight'],
		['CONTAINERSHEETREF(LISTSHEETREF(),1,"Other")!LineWeight', laned, 'nothing'],
	])('%s is found as Visio finds it', (formula, shapes, expected) => {
		expect(found(formula, shapes)).toBe(expected);
	});
	it('finds nothing for a part of a stencil shape', () => {
		expect(found('CONTAINERSHEETREF(1)!LineWeight', member, true)).toBe('nothing');
	});
	it.each([
		[
			'several containers',
			'CONTAINERSHEETREF(1)!LineWeight',
			{ ...member, '1': related(depends(4, '2', '3')) },
		],
		[
			'a container that does not name its member',
			'CONTAINERSHEETREF(1)!LineWeight',
			{ ...member, '2': '' },
		],
		['a missing container', 'CONTAINERSHEETREF(1)!LineWeight', { '1': member['1'] }],
		[
			'a category that differs in case',
			'CONTAINERSHEETREF(LISTSHEETREF(),1,"chart")!LineWeight',
			laned,
		],
		['a computed number', 'CONTAINERSHEETREF(Width)!LineWeight', member],
		[
			'the container of a container',
			'CONTAINERSHEETREF(CONTAINERSHEETREF(1),1)!LineWeight',
			{
				'1': member['1'],
				'2': related(depends(1, '1'), depends(4, '3')),
				'3': related(depends(1, '2')),
			},
		],
	])('leaves %s open', (_, formula, shapes) => {
		expect(found(formula, shapes)).toBe('unknown');
	});
	it('reads a redirected and a theme guarded value as what they name', () => {
		expect(found('SETATREF(Sheet.2!User.To,SETATREFEXPR()*2)', {})).toBe('2!User.To');
		expect(found('THEMEGUARD(FillForegnd)', {})).toBe('undefined!FillForegnd');
	});
});
