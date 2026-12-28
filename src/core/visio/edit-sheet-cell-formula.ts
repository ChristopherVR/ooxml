import type { InstanceScope } from './edit-instance-scope';
import { effectiveFormula, effectiveNode, type InstanceCell } from './edit-instance-sheet';
import { assertNoLoop } from './edit-sheet-cell-loop';
import { readScopeCell } from './edit-sheet-cells';
import {
	analyzeVisioFormula,
	evaluateVisioFormula,
	formulaFailure,
	parseVisioFormula,
	VisioFormulaError,
	type VisioFormulaAst,
	type VisioFormulaReference,
} from './formula';
import {
	evaluatePlainFormula,
	plainValueText,
	savedPlainValue,
	type VisioPlainValue,
} from './formula-plain';
import { hasHiddenUnit } from './formula-number-text';
import { fail } from './package-common';
import { attribute } from './sheet';

const isFlag = (reference: VisioFormulaReference) =>
	reference.shapeId === undefined && /^(true|false)$/i.test(reference.cell);

/** The text or colour another cell of the shape holds, for a formula typed into `cell`. */
function plainInput(scope: InstanceScope, cell: InstanceCell, reference: VisioFormulaReference) {
	const input = isFlag(reference)
		? undefined
		: scope.resolve(cell, reference.cell, reference.shapeId, true);
	return input && effectiveNode(input);
}

/** How a cell that holds text, a colour or TRUE reads inside a text; undefined for a number. */
export function sheetCellText(
	scope: InstanceScope,
	cell: InstanceCell,
	reference: VisioFormulaReference,
): string | undefined {
	const node = plainInput(scope, cell, reference);
	const value = savedPlainValue(node);
	if (value) return plainValueText(value);
	const unit = attribute(node, 'U');
	if (unit === 'BOOL') return Number(attribute(node, 'V')) ? 'TRUE' : 'FALSE';
	const read = unit === undefined && scope.resolve(cell, reference.cell, reference.shapeId, true);
	const source = read && effectiveFormula(read);
	if (!source) return undefined;
	// Saved here without its unit, which the text would show: `Width*Height`, `LineWeight*2`.
	const ast = parseVisioFormula(source);
	if (
		hasHiddenUnit(ast) ||
		evaluateVisioFormula(ast, (input) => readScopeCell(scope, read, input) ?? noNumber()).unit !==
			'scalar'
	)
		formulaFailure('unsupported', 'Text from a number with a unit of its own');
	return undefined;
}
const noNumber = () => formulaFailure('unsupported', 'No number');

/**
 * The text or colour that a formula typed into `cell` gives, or nothing for a number. It may read
 * cells of the same shape, and is refused with the reason when it cannot be worked out here.
 */
export function typedPlainValue(
	scope: InstanceScope,
	cell: InstanceCell,
	ast: VisioFormulaAst,
	source: string,
	/** The cell holds a colour, so a number is one of the palette. */
	color = false,
): VisioPlainValue | undefined {
	for (const reference of analyzeVisioFormula(ast).references)
		if (reference.shapeId !== undefined)
			fail('UNSUPPORTED_FORMULA', 'The formula may only read cells of the same shape.');
	let result: VisioPlainValue | undefined;
	try {
		result = evaluatePlainFormula(
			ast,
			(reference) =>
				readScopeCell(scope, cell, reference, true) ??
				fail('UNSUPPORTED_FORMULA', `The shape has no number in ${reference.cell}.`),
			(reference) => savedPlainValue(plainInput(scope, cell, reference)),
			{ cellText: (reference) => sheetCellText(scope, cell, reference) },
			color,
		);
	} catch (error) {
		if (!(error instanceof VisioFormulaError)) throw error;
		// `Width+User.Note`: the numeric writer says what is wrong with it.
		return fail('UNSUPPORTED_FORMULA', 'The formula cannot be calculated here.');
	}
	if (result) assertNoLoop(scope, cell, source);
	return result;
}
