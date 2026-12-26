import type { DefinedName } from './model';
import { FormulaError, type RefSpec, type SheetPrefix } from './formula/ast';
import { isNameStartCode, readPrefix, readReference } from './formula/lexemes';

/** A local name shadows the global one. Never use an ambiguous name as an edit target. */
export function uniqueDefinedName(
	names: readonly DefinedName[],
	sheet: number,
	name: string,
): DefinedName | undefined {
	const key = name.toLowerCase();
	const relevant = names.filter((entry) => entry.name.toLowerCase() === key);
	const local = relevant.filter((entry) => entry.localSheet === sheet);
	const matches = local.length ? local : relevant.filter((entry) => entry.localSheet === undefined);
	return matches.length === 1 ? matches[0] : undefined;
}

/** Only a fixed single-sheet range is independent of the calculation context.
 * Callers must also check whether the workbook qualifier belongs to their source. */
export function fixedTarget(formula: string): { prefix: SheetPrefix; ref: RefSpec } | undefined {
	if (formula.length > 8192) return;
	const source = formula.trim().replace(/^=/, '');
	const sheet = sheetPrefix(source);
	if (!sheet?.prefix.sheet || sheet.prefix.sheet2 !== undefined) return;
	const found = readReference(source, sheet.length);
	// Anything after it (a spill mark, an operator, a field) makes it another expression.
	if (!found || sheet.length + found.length !== source.length) return;
	const { start, end, kind } = found.ref;
	if (kind !== 'rows' && !(start.colAbs && end.colAbs)) return;
	if (kind !== 'cols' && !(start.rowAbs && end.rowAbs)) return;
	return { prefix: sheet.prefix, ref: found.ref };
}

function sheetPrefix(source: string) {
	// A name in quotes, a workbook index, or a name as the formula tokenizer starts one.
	if (!/^['[\d]/.test(source) && !isNameStartCode(source.charCodeAt(0))) return undefined;
	try {
		return readPrefix(source, 0);
	} catch (error) {
		if (error instanceof FormulaError) return undefined;
		throw error;
	}
}
