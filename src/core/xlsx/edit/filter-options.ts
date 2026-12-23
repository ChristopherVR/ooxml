import { shownConditionalFormats } from '../conditional-extensions';
import type { FilterEvalOptions } from '../filter-rows';
import { createConditionalFormatEvaluator } from '../layout/cf-evaluator';
import type { AutoFilter, Worksheet } from '../model';
import type { EditContext } from './context';

/** Conditional-format output for colour and icon filters, built only when a column needs it. */
export function filterOptions(
	ctx: EditContext,
	sheet: Worksheet,
	filter: Pick<AutoFilter, 'columns'>,
): FilterEvalOptions {
	const needs = filter.columns?.some((c) => c.color || c.icon);
	const index = ctx.workbook.sheets.indexOf(sheet);
	if (!needs || index < 0 || !shownConditionalFormats(sheet).length) return {};
	try {
		const cf = createConditionalFormatEvaluator(ctx.workbook, index, (formula, at) =>
			ctx.calc.evaluate(formula, at),
		);
		return { formatAt: (row, col) => cf.at(row, col) };
	} catch {
		return {};
	}
}
