import type { PivotTable } from '../../../xlsx/model';
import { pivotGrid } from '../../../xlsx/pivot/aggregate';
import type { SecurityCase } from '../case';

const RECORDS = 100_000;

export const cases: readonly SecurityCase[] = [
	{
		name: 'calculated items that alternate between fields share one limit on their passes',
		limits: { ms: 8000, heapMb: 256 },
		run() {
			const pivot: PivotTable = {
				name: 'Alternating',
				source: `A1:C${RECORDS + 1}`,
				fields: ['A', 'B', 'Amount'],
				rowField: 'A',
				columnField: 'B',
				valueField: 'Amount',
				valueCaption: 'Sum of Amount',
				aggregate: 'sum',
				records: Array.from({ length: RECORDS }, () => ['x', 'y', 1]),
				location: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
				calculatedItems: Array.from({ length: 254 }, (_, i) =>
					i % 2
						? { field: 'A', name: `Item ${i}`, formula: 'A[x]' }
						: { field: 'B', name: `Item ${i}`, formula: 'B[y]' },
				),
			};
			try {
				return pivotGrid(pivot).values.length;
			} catch (error) {
				return (error as Error).message;
			}
		},
		expected: 'The calculated items of this PivotTable need too many calculations.',
	},
];
