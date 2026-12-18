import { fail } from '../../xlsx/formula/values';
import { isCellError, type CellValue } from '../../xlsx/model';
import { formatRange, quoteSheetName, rangeSize } from '../../xlsx/address';
import { FunctionInputs, functionArray, scalar } from './excel-functions-args';
import { excelValue } from './excel-values';
import { VbaHostError } from './host-objects';
import type { VbaWireValue } from './wire';

// Worksheet functions the formula engine already implements. Excel spells a dotted name with an
// underscore (`Percentile_Inc` is PERCENTILE.INC). Anything that reads or writes outside the
// arguments (INDIRECT, OFFSET, HYPERLINK, web and cube functions) is not here.
const few = `Ceiling Even Fact Floor Ln Log
Log10 MRound Odd Pi Power Round RoundDown RoundUp Large Small Rank
Rank_Eq Percentile Percentile_Inc Quartile Quartile_Inc Correl Slope Intercept Forecast
Text Trim Proper Substitute Replace Rept Clean Find Search IfError Transpose MMult Npv Irr Pmt
Fv Pv Rate Nper Ipmt Ppmt NetworkDays WorkDay EoMonth EDate
Norm_Dist Norm_S_Dist Norm_Inv Var_S StDev_S AverageIf AverageIfs MaxIfs
MinIfs CountBlank`;
const many = 'SumProduct SumSq Gcd Lcm Concat TextJoin';
const manyNames = many.split(' ');
export const engineNames = [...few.split(/\s+/), ...manyNames];
const params = Array.from({ length: 30 }, (_, i) => `Arg${i + 1}`);
export const engineMembers = engineNames.map((name) => ({
	name,
	get: true,
	params: params.slice(0, manyNames.includes(name) ? 30 : 8),
}));

function literal(arg: VbaWireValue, input: FunctionInputs): string {
	if (arg.t === 'missing') return '';
	if (arg.t === 'null') throw new VbaHostError(13);
	if (arg.t === 'object') {
		// The engine reads a Range itself, so blank cells keep their meaning and it sees earlier writes.
		const { sheet, areas } = input.refs.reference(arg);
		input.reserve(areas.reduce((n, area) => n + rangeSize(area), 0));
		const text = areas.map((area) => `${quoteSheetName(sheet.name)}!${formatRange(area)}`);
		return text.length > 1 ? `(${text.join(',')})` : text[0]!;
	}
	// A value is read once under the budget every function call shares.
	const { rows, cols, cells } = input.grid(arg);
	const one = (value: ReturnType<typeof scalar>) =>
		typeof value === 'string'
			? `"${value.replaceAll('"', '""')}"`
			: typeof value === 'boolean'
				? String(value).toUpperCase()
				: isCellError(value)
					? value.error
					: String(value);
	if (rows * cols === 1) return one(cells[0]!);
	const lines: string[] = [];
	for (let row = 0; row < rows; row++)
		lines.push(Array.from({ length: cols }, (_, col) => one(cells[col * rows + row]!)).join(','));
	return `{${lines.join(';')}}`;
}

/** Calls the engine's own implementation. An error value comes back as an ErrorSignal. */
export function engineCall(
	name: string,
	args: readonly VbaWireValue[],
	input: FunctionInputs,
	evaluate: ((formula: string) => CellValue[][]) | undefined,
): VbaWireValue {
	if (!evaluate) throw new VbaHostError(438);
	const formula = `${name.replaceAll('_', '.').toUpperCase()}(${args.map((arg) => literal(arg, input)).join(',')})`;
	const grid = evaluate(formula);
	const value = grid[0]?.[0] ?? null;
	if (grid.length === 1 && grid[0]!.length === 1) {
		if (isCellError(value)) fail(value);
		return excelValue(value);
	}
	return functionArray(grid.length, grid[0]?.length ?? 0, (row, col) => grid[row]![col] ?? null);
}
