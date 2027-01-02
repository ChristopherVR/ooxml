// The data of an edited chart that has no workbook.
import type { ChartExData, ChartExSpace, ChartExText } from './model';

/**
 * `after`, an edit of the chart `before` that has no workbook, with what the edit changed as literal
 * data. A dimension or a series name is either a cell reference with a copy of its cells or a
 * literal value ([MS-ODRAWXML] CT_StringDimension, CT_NumericDimension, CT_TextData), so the
 * reference of a changed copy is left out: there are no cells it could be read from or written to.
 * What the edit did not change stays as written.
 */
export function chartExEditsAsLiterals(before: ChartExSpace, after: ChartExSpace): ChartExSpace {
	const data = (space: ChartExSpace): ChartExData[] => [
		...space.chartData.data,
		...space.plotArea.series.flatMap((series) => (series.data ? [series.data] : [])),
	];
	const written = new Set<string>();
	for (const { dimensions } of data(before))
		for (const dimension of dimensions) written.add(JSON.stringify(dimension));
	for (const { tx } of before.plotArea.series) if (tx) written.add(JSON.stringify(tx));

	const literalData = (item: ChartExData): ChartExData => ({
		...item,
		dimensions: item.dimensions.map((dimension) => {
			if (!dimension.formula || !dimension.levels.length || written.has(JSON.stringify(dimension)))
				return dimension;
			const { formula: _formula, nameFormula: _nameFormula, ...literal } = dimension;
			return literal;
		}),
	});
	const literalText = (text: ChartExText): ChartExText => {
		if (!text.formula || written.has(JSON.stringify(text))) return text;
		const { formula: _formula, ...literal } = text;
		return literal.rich ? literal : { ...literal, value: literal.value ?? '' };
	};
	return {
		...after,
		chartData: { ...after.chartData, data: after.chartData.data.map(literalData) },
		plotArea: {
			...after.plotArea,
			series: after.plotArea.series.map((series) => ({
				...series,
				...(series.tx && { tx: literalText(series.tx) }),
				...(series.data && { data: literalData(series.data) }),
			})),
		},
	};
}
