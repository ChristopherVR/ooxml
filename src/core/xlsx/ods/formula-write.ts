// Excel formula text to OpenFormula. Names Excel added after 2007 take the `COM.MICROSOFT.` prefix
// as Excel's own .ods export writes them; a formula using syntax OpenFormula has no equal for
// (table references, field access, the spill operator) returns undefined so the cell is saved as
// its cached value.
import { FormulaError } from '../formula/ast';
import { tokenize, type Token } from '../formula/tokenizer';

const MICROSOFT_FUNCTIONS = new Set(
	(
		'CONCAT IFS MAXIFS MINIFS SWITCH TEXTJOIN XLOOKUP XMATCH FILTER SORT SORTBY UNIQUE SEQUENCE ' +
		'RANDARRAY LET LAMBDA TEXTBEFORE TEXTAFTER TEXTSPLIT VSTACK HSTACK TAKE DROP CHOOSEROWS ' +
		'CHOOSECOLS TOCOL TOROW WRAPROWS WRAPCOLS EXPAND ARRAYTOTEXT VALUETOTEXT BYROW BYCOL MAP ' +
		'REDUCE SCAN MAKEARRAY IMAGE ENCODEURL CEILING FLOOR'
	).split(' '),
);

/** Excel's newer names for functions OpenFormula knows by their older ones. */
const OLD_NAMES: Record<string, string> = {
	'STDEV.S': 'STDEV',
	'STDEV.P': 'STDEVP',
	'VAR.S': 'VAR',
	'VAR.P': 'VARP',
	'MODE.SNGL': 'MODE',
	'RANK.EQ': 'RANK',
	'PERCENTILE.INC': 'PERCENTILE',
	'QUARTILE.INC': 'QUARTILE',
};

const sheetRef = (sheet: string | undefined): string =>
	sheet === undefined
		? '.'
		: `${sheet.includes("'") || /[^A-Za-z0-9_]/.test(sheet) ? `'${sheet.replace(/'/g, "''")}'` : sheet}.`;

function reference(token: Token): string | undefined {
	const prefix = token.prefix;
	if (prefix?.book || prefix?.sheet2) return undefined;
	const text = token.text.slice(prefix?.text.length ?? 0);
	if (text.toUpperCase() === '#REF!') return '#REF!';
	if (token.spill || !token.ref) return undefined;
	const [a, b] = text.split(':');
	const first = `${sheetRef(prefix?.sheet)}${a}`;
	return b === undefined ? `[${first}]` : `[${first}:.${b}]`;
}

/** The OpenFormula text (without `of:=`) of an Excel formula, or undefined. */
export function excelToOpenFormula(formula: string): string | undefined {
	let tokens: Token[];
	try {
		tokens = tokenize(formula);
	} catch (error) {
		if (error instanceof FormulaError) return undefined;
		throw error;
	}
	let out = '';
	let array = 0;
	for (const token of tokens) {
		switch (token.kind) {
			case 'ref': {
				const ref = reference(token);
				if (ref === undefined) return undefined;
				out += ref;
				break;
			}
			case 'name':
				if (token.prefix) return undefined;
				out += `$$${token.text.replace(/^_xlpm\./, '')}`;
				break;
			case 'structured':
			case 'field':
				return undefined;
			case 'func': {
				const name = String(token.value);
				const upper = name.toUpperCase().replace(/^_XLFN\.(?:_XLWS\.)?/, '');
				const old = OLD_NAMES[upper];
				out += old ?? (MICROSOFT_FUNCTIONS.has(upper) ? `COM.MICROSOFT.${upper}` : name);
				break;
			}
			case 'comma':
				out += ';';
				break;
			case 'semicolon':
				out += array ? '|' : ';';
				break;
			case 'lbrace':
				array++;
				out += '{';
				break;
			case 'rbrace':
				array = Math.max(0, array - 1);
				out += '}';
				break;
			case 'ws':
				out += token.text === '=' ? '' : token.text;
				break;
			default:
				out += token.text;
		}
	}
	return out;
}
