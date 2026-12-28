import { evaluateVisioFormula, formulaFailure } from './formula';
import type {
	VisioFormulaAst,
	VisioFormulaLimits,
	VisioFormulaReference,
	VisioFormulaValue,
} from './formula';
import { evaluateFormulaText, isFormulaTextValue } from './formula-text-functions';
import { attribute } from './sheet';

/** What a cell holds that is not a number: text, or a colour as `#rrggbb` or its place in the palette. */
export interface VisioPlainValue {
	kind: 'text' | 'color';
	value: string;
}

/** Cells without a unit that hold nothing but text. */
const TEXT_CELL =
	/^(Prompt|Label|Format|SortKey|Menu|TagName|Description|Address|SubAddress|ExtraInfo|Frame|Comment|Copyright|HelpTopic)$/;
/** Cells that hold a colour, also when a number is saved in them. */
const COLOR_CELL = /^(Color|LineColor|(Fill|Shdw|Text)(Foregnd|Bkgnd)|\w+Color)$/;
const PALETTE = /^\d{1,3}$/;
const MAX_STEPS = 8192;
const MAX_REPEATED = 8192;
/** Characters a cell may hold after an edit. */
const MAX_CELL_TEXT = 1 << 16;
/** Characters the text and colour cells of one recalculation may hold together. */
export const MAX_PLAIN_TEXT = 1 << 24;

/** The text or colour a cell was saved with; `undefined` for a number. */
export function savedPlainValue(node: Element | undefined): VisioPlainValue | undefined {
	const value = attribute(node, 'V');
	if (value === undefined || node!.hasAttribute('E')) return undefined;
	const unit = attribute(node, 'U');
	if (unit === 'STR') return { kind: 'text', value };
	if (/^#[\da-f]{6}$/i.test(value)) return { kind: 'color', value };
	const name = attribute(node, 'N') ?? '';
	if (PALETTE.test(value) && (unit === 'COLOR' || (unit === undefined && COLOR_CELL.test(name))))
		return { kind: 'color', value };
	return unit === undefined && TEXT_CELL.test(name) ? { kind: 'text', value } : undefined;
}

/** How a cell reads inside a joined text: `Done`, `RGB(10, 20, 30)`, `4` for a colour of the palette. */
export const plainValueText = ({ kind, value }: VisioPlainValue): string =>
	kind === 'text' || PALETTE.test(value)
		? value
		: `RGB(${[1, 3, 5].map((at) => parseInt(value.slice(at, at + 2), 16)).join(', ')})`;

/** A colour channel as `RGB` takes it: the whole part, around the clock of 256 (recorded). */
const channel = (value: number) => (Math.trunc(value) & 255).toString(16).padStart(2, '0');

/**
 * The text or colour a formula gives, `undefined` when it gives a number. `plain` tells what a
 * cell holds that is not a number, `number` reads all others. A formula that cannot be worked out
 * here throws like `evaluateVisioFormula`. With `color`, a number is a colour of the palette.
 */
export function evaluatePlainFormula(
	ast: VisioFormulaAst,
	number: (reference: VisioFormulaReference) => VisioFormulaValue,
	plain: (reference: VisioFormulaReference) => VisioPlainValue | undefined,
	limits: VisioFormulaLimits,
	color = false,
): VisioPlainValue | undefined {
	const scalar = (node: VisioFormulaAst): number => {
		const result = evaluateVisioFormula(node, number, limits);
		return result.unit === 'scalar'
			? result.value
			: formulaFailure('unit', 'A plain number is required');
	};
	const palette = (node: VisioFormulaAst): VisioPlainValue | undefined => {
		if (!color) return undefined;
		const value = String(scalar(node));
		return PALETTE.test(value)
			? { kind: 'color', value }
			: formulaFailure('unsupported', 'No colour of the palette');
	};
	for (let node = ast; ;) {
		if (node.kind === 'reference') return plain(node.reference) ?? palette(node);
		if (isFormulaTextValue(node)) {
			let steps = 0,
				repeated = 0;
			const value = evaluateFormulaText(node, {
				number: (child) => evaluateVisioFormula(child, number, limits),
				...(limits.textOf ? { textOf: limits.textOf } : {}),
				...(limits.cellText ? { cellText: limits.cellText } : {}),
				tick: () => {
					limits.onStep?.();
					if (++steps > MAX_STEPS) formulaFailure('limit', 'Formula evaluation limit');
				},
				reserveRepeatedText: (units) => {
					if ((repeated += units) > MAX_REPEATED)
						formulaFailure('limit', 'Formula repeated text limit');
				},
			});
			if (value.length > MAX_CELL_TEXT) formulaFailure('limit', 'Formula text limit');
			return { kind: 'text', value };
		}
		if (node.kind !== 'call') return palette(node);
		if (node.name === 'RGB' && node.args.length === 3)
			return { kind: 'color', value: `#${node.args.map((arg) => channel(scalar(arg))).join('')}` };
		if (node.name === 'GUARD' && node.args.length === 1) node = node.args[0]!;
		else if (node.name === 'IF' && node.args.length === 3)
			node = node.args[scalar(node.args[0]!) ? 1 : 2]!;
		else return palette(node);
	}
}
