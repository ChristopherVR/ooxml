import { renderChartSummarySvg } from '../../../chart/render/render-space';
import type { SecurityCase } from '../case';

const POINTS = 20_000;

export const cases: readonly SecurityCase[] = [
	{
		name: 'a tiny axis font does not multiply the parent labels of a multi-level chart',
		limits: { ms: 1_500, heapMb: 160 },
		run() {
			const level = Array.from({ length: POINTS }, (_, index) => (index % 2 ? 'a' : 'b'));
			const svg = renderChartSummarySvg(
				{
					chartType: 'column',
					showLegend: false,
					series: [{ name: 'Sales', categories: level, values: [1] }],
					// The same array for every level: the input is small, its labels are not.
					categoryLevels: Array.from({ length: 64 }, () => level),
					formatting: {
						sourceXml: '',
						entries: { categoryAxis: { sourceXml: '', fontSize: 0.01 } },
					},
				},
				{ width: 480, height: 300 },
			);
			return { drawn: svg.includes('>b</text>'), bounded: svg.length < 1_000_000 };
		},
		expected: { drawn: true, bounded: true },
	},
];
