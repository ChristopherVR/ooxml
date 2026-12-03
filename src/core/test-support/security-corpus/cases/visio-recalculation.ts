import { parseXml } from '../../../xml/index';
import { recalculateVisioCells } from '../../../visio/edit-recalculate';
import {
	createVisioRecalculationContext,
	setVisioRecalculationContext,
} from '../../../visio/edit-recalculate-context';
import { VISIO_NS } from '../../../visio/sheet';
import type { SecurityCase } from '../case';

const page = (shape: string) =>
	parseXml(`<PageContents xmlns="${VISIO_NS}"><Shapes>${shape}</Shapes></PageContents>`)
		.documentElement;
const pages = parseXml(
	`<Pages xmlns="${VISIO_NS}"><Page ID="0" Name="One" NameU="One"/><Page ID="1" Name="Two" NameU="Two"/></Pages>`,
).documentElement;

export const cases: SecurityCase[] = [
	{
		name: 'a huge formula full of page qualifiers is not scanned for the pages it reads',
		limits: { ms: 3000, heapMb: 128 },
		run: () => {
			const one = page('<Shape ID="1"><Cell N="Width" V="1"/></Shape>');
			const hostile = 'Pages['.repeat(70_000);
			const two = page(`<Shape ID="1"><Cell N="Width" V="2" F="${hostile}"/></Shape>`);
			const roots = new Map([
				['0', one],
				['1', two],
			]);
			setVisioRecalculationContext(roots, createVisioRecalculationContext(pages));
			return recalculateVisioCells(roots, [{ pageId: '0', shapeId: '1', cell: 'Width' }]);
		},
		expected: [],
	},
];
