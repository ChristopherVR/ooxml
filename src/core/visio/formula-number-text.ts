import { formulaFailure, type VisioFormulaAst } from './formula';
import { VISIO_CELL_PLACES } from './shape-sheet-names';

// How a ShapeSheet formula turns numbers into text and text into numbers, recorded from Visio 16
// with `scripts/office/visio/record-visio-sheet-values.ps1`.

/** A number joined to text: 14 digits, and an exponent from 1E14 up and below 0.0001. */
export function visioNumberText(value: number): string {
	if (!value) return '0';
	const [digits, power] = Math.abs(value).toExponential(13).split('e');
	const mantissa = digits!.replace(/\.?0+$/, '');
	const exponent = Number(power);
	const sign = value < 0 ? '-' : '';
	if (exponent >= 14 || exponent < -4) return `${sign}${mantissa}E${exponent}`;
	const decimals = (mantissa.split('.')[1]?.length ?? 0) - exponent;
	return sign + Number(`${mantissa}e${exponent}`).toFixed(Math.max(0, decimals));
}

const some = (node: VisioFormulaAst, test: (leaf: VisioFormulaAst) => boolean): boolean =>
	node.kind === 'unary'
		? some(node.operand, test)
		: node.kind === 'binary'
			? some(node.left, test) || some(node.right, test)
			: node.kind === 'call'
				? node.args.some((part) => some(part, test))
				: test(node);

/** Whether a percentage is part of a number: Visio keeps the sign in all that follows from one. */
export const hasPercent = (node: VisioFormulaAst): boolean =>
	some(node, (leaf) => leaf.kind === 'number' && leaf.percent === true);

/** Cells whose saved unit, or whose length, the evaluators know. */
const KNOWN_UNIT = /^((User|Prop|Scratch)\..+|Width|Height|(Loc)?Pin[XY]|TRUE|FALSE)$/i;
/**
 * Whether a number may read otherwise in a text than its value says: a percentage, or a cell that is
 * saved without the unit Visio gives it (`LineWeight` is `0.75PT.`, `FlipX` FALSE, `FillForegndTrans` 0%).
 */
export const hasHiddenUnit = (node: VisioFormulaAst): boolean =>
	hasPercent(node) ||
	some(node, (leaf) => leaf.kind === 'reference' && !KNOWN_UNIT.test(leaf.reference.cell));

/** Letters Visio 16 has no other case for, or another one than Unicode has today. */
const OTHER_CASE =
	/[\u019b\u023f-\u02af\u037f\u03f3\u0524-\u052f\p{Script=Georgian}\p{Script=Cherokee}\u1c89-\u1c8a\u1d8e\u1f80-\u1fff\u2c2f\u2c5f\u2c70\u2c7e-\u2c7f\u2ceb-\u2cf3\ua660-\ua661\ua698-\ua69b\ua78d-\ua7f6\uab53\u{104b0}-\u{1ebff}]/u;

/**
 * `UPPER` and `LOWER`, one letter for one: a letter whose other case is two letters, or leads back
 * to a third one (`\u00df`, `\u0131`, a final sigma), stays.
 */
export function visioLetterCase(text: string, upper: boolean): string {
	if (OTHER_CASE.test(text)) return formulaFailure('unsupported', 'Case of a rare letter');
	return Array.from(text, (letter) => {
		const other = upper ? letter.toUpperCase() : letter.toLowerCase();
		return (upper ? other.toLowerCase() : other.toUpperCase()) === letter ? other : letter;
	}).join('');
}

const CELLS = new Set([...VISIO_CELL_PLACES.keys()].map((name) => name.toLowerCase()));

/**
 * The number that `=`, `<` and the like compare text by. Visio works the text out as a formula,
 * and text that is none counts as 0, so `"New"="Done"` is TRUE.
 */
export function comparedTextNumber(source: string): number {
	const text = source.trim();
	if (!text) return 0;
	if (/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(text)) return Number(text);
	if (/^(true|false)$/i.test(text)) return Number(/^t/i.test(text));
	// Plain words name no cell, unless they are the name of one.
	if (/^\p{L}[\p{L}\p{N}_ ]*$/u.test(text) && !CELLS.has(text.toLowerCase())) return 0;
	return formulaFailure('unsupported', 'Text that may be a formula of its own');
}
