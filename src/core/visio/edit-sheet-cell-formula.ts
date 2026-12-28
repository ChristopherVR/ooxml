import type { InstanceScope } from './edit-instance-scope';
import { effectiveNode, type InstanceCell } from './edit-instance-sheet';
import { assertNoLoop } from './edit-sheet-cell-loop';
import { readScopeCell } from './edit-sheet-cells';
import {
	analyzeVisioFormula,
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
	if (attribute(node, 'U') !== 'BOOL') return undefined;
	return Number(attribute(node, 'V')) ? 'TRUE' : 'FALSE';
}

/**
 * The text or colour that a formula typed into `cell` gives, or nothing for a number. It may read
 * cells of the same shape, and is refused with the reason when it cannot be worked out here.
 */
export function typedPlainValue(
	scope: InstanceScope,
	cell: InstanceCell,
	ast: VisioFormulaAst,
	source: string,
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
		);
	} catch (error) {
		if (!(error instanceof VisioFormulaError)) throw error;
		// `Width+User.Note`: the numeric writer says what is wrong with it.
		return fail('UNSUPPORTED_FORMULA', 'The formula cannot be calculated here.');
	}
	if (result) assertNoLoop(scope, cell, source);
	return result;
}
