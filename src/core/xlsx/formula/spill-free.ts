// Whether a formula can ever fill more than its own cell, judged from its text alone. Two formulas
// whose spills would overlap are settled by which one is stored first, so the order they are
// computed in shows. A recalculation that was paused may only take in another edit when none of
// the formulas it still owes could take part in that; everything else gives the same value in any
// order that respects its precedents. Anything not known here counts as able to spill.
import type { FormulaAst } from './ast';
import { getFunction } from './functions/registry';
import { paramKind } from './functions/types';
import type { FormulaNode } from './graph';

const names = (text: string): ReadonlySet<string> => new Set(text.trim().split(/\s+/));

/** One value, whatever arrays the arguments that take ranges hold (see `FunctionSpec.params`). */
const REDUCING = names(`
	AND AVEDEV AVERAGE AVERAGEA AVERAGEIF AVERAGEIFS CONCAT CORREL COUNT COUNTA COUNTBLANK COUNTIF
	COUNTIFS COVAR COVARIANCE.P COVARIANCE.S DEVSQ GCD GEOMEAN HARMEAN HLOOKUP INTERCEPT IRR KURT
	LARGE LCM MATCH MAX MAXA MAXIFS MEDIAN MIN MINA MINIFS MIRR MODE MODE.SNGL NPV OR PEARSON
	PERCENTILE PERCENTILE.EXC PERCENTILE.INC PERCENTRANK PRODUCT QUARTILE QUARTILE.EXC QUARTILE.INC
	RANK RANK.AVG RANK.EQ RSQ SKEW SLOPE SMALL STDEV STDEV.P STDEV.S STDEVA STDEVP STDEVPA STEYX SUM
	SUMIF SUMIFS SUMPRODUCT SUMSQ SUMX2MY2 SUMX2PY2 SUMXMY2 TEXTJOIN VAR VAR.P VAR.S VARA VARP VARPA
	VLOOKUP XMATCH XNPV XOR
`);

/** One value as long as every argument is one value. */
const ELEMENTWISE = names(`
	ABS ACOS ASIN ATAN ATAN2 CEILING CEILING.MATH CHAR CHOOSE CLEAN CODE COS COSH DATE DATEDIF
	DATEVALUE DAY DAYS DEGREES EDATE EOMONTH EVEN EXACT EXP FACT FALSE FIND FLOOR FLOOR.MATH HOUR IF
	IFERROR IFNA IFS INT ISBLANK ISERR ISERROR ISEVEN ISLOGICAL ISNA ISNONTEXT ISNUMBER ISODD ISTEXT
	LEFT LEN LN LOG LOG10 LOWER MID MINUTE MOD MONTH MROUND N NA NETWORKDAYS NOT NOW ODD PI PMT POWER
	PROPER PV QUOTIENT RADIANS RAND RANDBETWEEN REPLACE REPT RIGHT ROUND ROUNDDOWN ROUNDUP SEARCH
	SECOND SIGN SIN SINH SQRT SUBSTITUTE SWITCH T TAN TANH TEXT TIME TIMEVALUE TODAY TRIM TRUE TRUNC
	UPPER VALUE WEEKDAY WEEKNUM WORKDAY YEAR YEARFRAC
`);

/** `INDEX(<one row or column>, n)` where `n` cannot be the 0 that means "all of it". */
function picksOneCell(args: readonly FormulaAst[]): boolean {
	const [from, at] = args;
	if (args.length !== 2 || from?.type !== 'ref' || !from.ref || from.prefix?.sheet2) return false;
	const { kind, start, end } = from.ref;
	const line =
		(kind !== 'rows' && start.col === end.col) || (kind !== 'cols' && start.row === end.row);
	if (!line || !at) return false;
	if (at.type === 'number') return at.value >= 1;
	return at.type === 'call' && (at.name === 'MATCH' || at.name === 'XMATCH') && !mayFill(at);
}

/** Whether the value of `ast` may be an array or a range of several cells. */
function mayFill(ast: FormulaAst): boolean {
	switch (ast.type) {
		case 'number':
		case 'string':
		case 'boolean':
		case 'error':
		case 'missing':
			return false;
		case 'ref':
			return !!ast.ref && (ast.ref.kind !== 'cell' || !!ast.spill || !!ast.prefix?.sheet2);
		case 'percent':
			return mayFill(ast.operand);
		case 'unary':
			return ast.op !== '@' && mayFill(ast.operand);
		case 'binary': {
			// Along the left spine, so a long chain of terms does not recurse once for each.
			let node: FormulaAst = ast;
			while (node.type === 'binary') {
				if (node.op === ':' || node.op === ' ' || node.op === ',' || mayFill(node.right))
					return true;
				node = node.left;
			}
			return mayFill(node);
		}
		case 'call': {
			if (ast.name === 'INDEX') return !picksOneCell(ast.args);
			const reducing = REDUCING.has(ast.name);
			if (!reducing && !ELEMENTWISE.has(ast.name)) return true;
			const spec = getFunction(ast.name);
			return (
				!spec ||
				ast.args.some((arg, i) => !(reducing && paramKind(spec, i) === 'any') && mayFill(arg))
			);
		}
		default:
			return true;
	}
}

/** Whether `node` can only ever fill its own cell (or the fixed range of an array formula). */
export const isSpillFree = (node: FormulaNode): boolean =>
	!!node.legacy || !!node.arrayRange || !node.ast || !mayFill(node.ast);
