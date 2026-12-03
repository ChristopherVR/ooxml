import { describe, expect, it } from 'vitest';
import { parseXml } from '../xml/index';
import { VISIO_NS } from './sheet';
import { recalculateVisioCells } from './edit-recalculate';

const page = (shapes: string) =>
	parseXml(`<PageContents xmlns="${VISIO_NS}"><Shapes>${shapes}</Shapes></PageContents>`)
		.documentElement;
const cell = (name: string, value: string, formula = '') =>
	`<Cell N="${name}" V="${value}" ${formula ? `F="${formula}"` : ''}/>`;
const width = [{ pageId: '0', shapeId: '1', cell: 'Width' }];
const cells = (root: Element) => [...root.getElementsByTagNameNS(VISIO_NS, 'Cell')];
const editable = () =>
	page(`<Shape ID="1">${cell('Width', '8')}${cell('LocPinX', '1', 'Width*0.5')}</Shape>`);
/** Indexing this page fails (duplicate shape IDs), so a recalculation that reads it throws. */
const unindexable = () => page(`<Shape ID="1"/><Shape ID="1"/>`);

describe('recalculation reads only the pages an edit touches', () => {
	it('follows the formulas of the edited page without indexing the others', () => {
		const root = editable();
		cells(root)[0]!.setAttribute('V', '10');
		const pages = recalculateVisioCells(
			new Map([
				['0', root],
				['1', unindexable()],
			]),
			width,
		);
		expect(pages).toEqual(['0']);
		expect(cells(root)[1]!.getAttribute('V')).toBe('5');
	});
	it('still indexes the edited page itself', () => {
		expect(() => recalculateVisioCells(new Map([['0', unindexable()]]), width)).toThrow(/unique/i);
	});
	it('reads every page when a changed cell names a page it does not have', () => {
		expect(() =>
			recalculateVisioCells(
				new Map([
					['0', editable()],
					['1', unindexable()],
				]),
				[{ pageId: 'missing', shapeId: '1', cell: 'Width' }],
			),
		).toThrow(/unique/i);
	});
});
