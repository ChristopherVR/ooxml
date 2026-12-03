import { getCell } from '../cells';
import { FormulaError } from '../formula/ast';
import { parseFormula } from '../formula/parser';
import { tokenize } from '../formula/tokenizer';
import type { Cell, Workbook, Worksheet } from '../model';
import { toStoredSyntax } from '../read/formula-storage';

function formulaCaption({ formula, arrayRange, dynamicArray }: Cell): string | undefined {
	if (formula === undefined) return undefined;
	const stored = toStoredSyntax(formula);
	let inArrayConstant = false;
	const caption = tokenize(stored)
		.map((token) => {
			if (token.kind === 'lbrace') inArrayConstant = true;
			if (token.kind === 'rbrace') inArrayConstant = false;
			if (token.kind === 'bool' && !inArrayConstant) return `${token.text.toUpperCase()}()`;
			if (token.kind === 'func' && /^(?:SINGLE|ANCHORARRAY)$/iu.test(token.text))
				return `_xlfn.${token.text.toLowerCase()}`;
			return token.text;
		})
		.join('');
	return arrayRange || dynamicArray ? `{=${caption}}` : `=${caption}`;
}

/** Calc prints the imported formula syntax both in formula view and in FORMULATEXT results. */
export function calcFormulaCaption(
	workbook: Workbook,
	sheet: Worksheet,
	row: number,
	col: number,
): string | undefined {
	const cell = getCell(sheet, row, col);
	if (cell?.formula === undefined) return undefined;
	try {
		if (sheet.view.showFormulas) return formulaCaption(cell);
		if (typeof cell.value !== 'string' || !/^FORMULATEXT\s*\(/iu.test(cell.formula)) return;
		const call = parseFormula(cell.formula);
		if (call.type !== 'call' || call.args.length !== 1) return;
		const ref = call.args[0];
		if (ref?.type !== 'ref' || ref.ref?.kind !== 'cell' || ref.prefix?.book || ref.prefix?.sheet2)
			return;
		const targetSheet = ref.prefix
			? workbook.sheets.find(({ name }) => name.toLowerCase() === ref.prefix?.sheet.toLowerCase())
			: sheet;
		if (!targetSheet) return;
		const target = getCell(targetSheet, ref.ref.start.row, ref.ref.start.col);
		return target && formulaCaption(target);
	} catch (error) {
		if (!(error instanceof FormulaError)) throw error;
		return undefined;
	}
}
