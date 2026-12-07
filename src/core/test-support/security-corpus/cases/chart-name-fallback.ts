import { parseChartSpace } from '../../../chart/parse-space';
import { NS } from '../../../xml/index';
import type { SecurityCase } from '../case';

export const cases: readonly SecurityCase[] = [
	{
		name: 'an unrecognized plot child leaves a supported chart group intact',
		limits: { ms: 2_000, heapMb: 64 },
		run() {
			const chart =
				`<c:chartSpace xmlns:c="${NS.c}"><c:chart><c:plotArea>` +
				'<c:futurePlotDecoration/><c:pieChart><c:ser><c:idx val="0"/>' +
				'<c:order val="0"/></c:ser></c:pieChart>' +
				'</c:plotArea></c:chart></c:chartSpace>';
			return parseChartSpace(chart).chartSpace.plotArea.groups.map(({ kind, series }) => ({
				kind,
				seriesCount: series.length,
			}));
		},
		expected: [{ kind: 'pie', seriesCount: 1 }],
	},
];
