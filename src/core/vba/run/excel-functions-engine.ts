import { fail } from '../../xlsx/formula/values';
import { isCellError, type CellValue } from '../../xlsx/model';
import { FunctionInputs, scalar } from './excel-functions-args';
import { excelValue } from './excel-values';
import { VbaHostError } from './host-objects';
import type { VbaWireValue } from './wire';

// Worksheet functions the formula engine already implements. Excel spells a dotted name with an
// underscore (`Percentile_Inc` is PERCENTILE.INC). Anything that reads or writes outside the
// arguments (INDIRECT, OFFSET, HYPERLINK, web and cube functions) is not here.
const few = `Acos Asin Atan2 Ceiling Ceiling_Math Combin Degrees Even Fact Floor Floor_Math Ln Log
Log10 Mod MRound Odd Pi Power Quotient Radians Round RoundDown RoundUp Sign Sqrt Exp Large Small Rank
Rank_Eq Percentile Percentile_Inc Quartile Quartile_Inc Correl Covar Slope Intercept RSq Forecast
Text Trim Proper Substitute Replace Rept Clean Find Search Len IfError Transpose MMult Npv Irr Pmt
Fv Pv Rate Nper Ipmt Ppmt Days NetworkDays WorkDay EoMonth EDate YearFrac Roman Arabic Fisher
Norm_Dist Norm_S_Dist Norm_Inv Var_S StDev_S Mode_Sngl Standardize AverageIf AverageIfs MaxIfs
MinIfs CountBlank IsNumber IsText IsNA IsError IsLogical IsNonText IsEven IsOdd Weekday Choose`;
const many = 'SumProduct SumSq Gcd Lcm Concat TextJoin';
const manyNames = many.split(' ');
const names = [...few.split(/\s+/), ...manyNames];
const params = Array.from({ length: 30 }, (_, i) => `Arg${i + 1}`);
export const engineMembers = names.map((name) => ({
	name,
	get: true,
	params: params.slice(0, manyNames.includes(name) ? 30 : 8),
}));

function literal(arg: VbaWireValue, input: FunctionInputs): string {
	if (arg.t === 'missing') return '';
	if (arg.t === 'null') throw new VbaHostError(13);
	// A reference or array is read once under the budget every function call shares.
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
	evaluate: ((formula: string) => CellValue) | undefined,
): VbaWireValue {
	if (!evaluate) throw new VbaHostError(438);
	const formula = `${name.replace('_', '.').toUpperCase()}(${args.map((arg) => literal(arg, input)).join(',')})`;
	const value = evaluate(formula);
	if (isCellError(value)) fail(value);
	if (value === null) return excelValue(0);
	return excelValue(value);
}
