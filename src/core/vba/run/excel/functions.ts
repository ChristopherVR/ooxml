import { ErrorSignal, fail } from '../../../xlsx/formula/values';
import { isCellError, type CellValue } from '../../../xlsx/model';
import { formatRange, quoteSheetName, rangeSize } from '../../../xlsx/address';
import { FunctionInputs, functionArray, scalar } from '../excel-functions-args';
import { excelValue } from '../excel-values';
import type { ExcelFunctionExtras } from '../excel-extras';
import { VbaHostError } from '../host-objects';
import type { VbaWireValue } from '../wire';

// Worksheet functions the formula engine already implements. Excel spells a dotted name with an
// underscore (`Percentile_Inc` is PERCENTILE.INC). Anything that reads or writes outside the
// arguments (INDIRECT, OFFSET, HYPERLINK, web and cube functions) is not here.
const few = `Acos Asin Atan2 Ceiling Ceiling_Math Combin Degrees Even Fact Floor Floor_Math Ln Log
Log10 MRound Odd Pi Power Quotient Radians Round RoundDown RoundUp Large Small Rank
Rank_Eq Percentile Percentile_Inc Quartile Quartile_Inc Correl Covar Slope Intercept RSq Forecast
Text Trim Proper Substitute Replace Rept Clean Find Search IfError Transpose MMult Npv Irr Pmt
Fv Pv Rate Nper Ipmt Ppmt Days NetworkDays WorkDay EoMonth EDate YearFrac Roman Arabic Fisher
Norm_Dist Norm_S_Dist Norm_Inv Var_S StDev_S Mode_Sngl Standardize AverageIf AverageIfs MaxIfs
MinIfs CountBlank IsNumber IsText IsNA IsError IsLogical IsNonText IsEven IsOdd Weekday Choose`;
const many = 'SumProduct SumSq Gcd Lcm Concat TextJoin';
const manyNames = many.split(' ');
export const engineNames = [...few.split(/\s+/), ...manyNames];
// The number of parameters of each member of Excel's WorksheetFunction, from its type library
// (more than one argument per name when several share a count). Anything not listed takes 1.
const counts: Record<number, string> = {
	0: 'Pi',
	2: `Atan2 Ceiling Combin Floor Log MRound Power Quotient Round RoundDown RoundUp Large Small
Percentile Percentile_Inc Quartile Quartile_Inc Correl Covar Slope Intercept RSq Text Rept IfError
MMult Irr Days EoMonth EDate Roman Norm_S_Dist Weekday`,
	3: `Ceiling_Math Floor_Math Rank Rank_Eq Forecast Find Search NetworkDays WorkDay YearFrac
Norm_Inv Standardize AverageIf`,
	4: 'Substitute Replace Norm_Dist',
	5: 'Pmt Fv Pv Nper',
	6: 'Rate Ipmt Ppmt',
	29: 'AverageIfs MaxIfs MinIfs Concat TextJoin',
	30: 'Npv Var_S StDev_S Mode_Sngl Choose SumProduct SumSq Gcd Lcm',
};
const maxArgs = new Map(
	Object.entries(counts).flatMap(([n, names]) =>
		names.split(/\s+/).map((name) => [name, +n] as const),
	),
);
const params = Array.from({ length: 30 }, (_, i) => `Arg${i + 1}`);
export const engineMembers = engineNames.map((name) => ({
	name,
	get: true,
	params: params.slice(0, maxArgs.get(name) ?? 1),
}));

const BLANK = 'XFD1048576';
const keepsArray = (name: string, args: readonly VbaWireValue[]): boolean =>
	name === 'MMult' || (name === 'Transpose' && args[0]?.t === 'array');

function literal(arg: VbaWireValue, input: FunctionInputs): string {
	if (arg.t === 'missing') return '';
	// Empty is a blank cell to Excel (Concat skips it, Trim gives "", IsNumber is False, Text sees
	// 0): the engine gets the last cell of the sheet, which engineCall has checked is blank.
	if (arg.t === 'empty') return BLANK;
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
	if (args.some((arg) => arg.t === 'empty') && evaluate(`ISBLANK(${BLANK})`)[0]?.[0] !== true)
		throw new VbaHostError(1004);
	const formula = `${name.replaceAll('_', '.').toUpperCase()}(${args.map((arg) => literal(arg, input)).join(',')})`;
	const grid = evaluate(formula);
	const value = grid[0]?.[0] ?? null;
	// MMult gives an array even for one element, and Transpose does when it was given one.
	if (grid.length === 1 && grid[0]!.length === 1) {
		if (isCellError(value)) fail(value);
		if (!keepsArray(name, args)) return excelValue(value);
	}
	return functionArray(grid.length, grid[0]?.length ?? 0, (row, col) => grid[row]![col] ?? null);
}

/** The functions as `excelVbaHost` takes them. The error signal never leaves this entry. */
export const functionExtras: ExcelFunctionExtras = {
	members: engineMembers,
	call(name, args, { refs, evaluate, strict }) {
		try {
			// Excel trims trailing Null and omitted arguments.
			let end = args.length;
			while (end && (args[end - 1]!.t === 'null' || args[end - 1]!.t === 'missing')) end--;
			return engineCall(name, args.slice(0, end), new FunctionInputs(refs), evaluate);
		} catch (error) {
			if (!(error instanceof ErrorSignal)) throw error;
			if (strict) throw new VbaHostError(1004);
			return excelValue(error.value);
		}
	},
};
