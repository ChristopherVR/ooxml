import { formulaFailure } from './formula';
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
	return (
		sign + Number(`${mantissa}e${exponent}`).toFixed(Math.max(0, mantissa.length - 2 - exponent))
	);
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
