import { inertDoubleClickFormula } from './cell-formula';
import { parseActionSteps } from './action-formula';
import type { InstanceScope } from './edit-instance-scope';
import { effectiveNode, type InstanceCell } from './edit-instance-sheet';
import { canonicalShapeDataValue, shapeDataText } from './edit-shape-data-commands';
import { typedPlainValue } from './edit-sheet-cell-formula';
import { parseVisioFormula, type VisioFormulaAst } from './formula';
import type { VisioPlainValue } from './formula-plain';
import { fail } from './package-common';
import { attribute } from './sheet';

/** The text cells of a section (`''`: of the shape itself) that a quoted text may replace. */
const TEXT: Record<string, RegExp> = {
	'': /^(Copyright|HelpTopic)$/,
	User: /^(Value|Prompt)$/,
	Property: /^(Label|Prompt|Format|SortKey|Value)$/,
	Actions: /^(Menu|TagName|SortKey)$/,
	ActionTag: /^Description$/,
	Control: /^Prompt$/,
	Connection: /^Prompt$/,
	// An address is only text here: what a click may open is decided when the drawing is read.
	Hyperlink: /^(Description|Address|SubAddress|ExtraInfo|Frame|SortKey)$/,
};
const COLOR = /^(FillForegnd|FillBkgnd|LineColor|ShdwForegnd)$/;

/** What a cell without a number stores: text, a colour, a Shape Data value or a command. */
export interface PlainSheetCell {
	value: string;
	/** What the cell then holds when it is no number. */
	kind?: VisioPlainValue['kind'];
	unit?: 'STR' | 'BOOL' | 'COLOR';
	/** Kept with the value: `RGB(255,0,0)` or a command that only runs when it is asked for. */
	formula?: string;
}

const isColor = (cell: InstanceCell): boolean =>
	cell.section ? cell.section.name === 'Character' && cell.name === 'Color' : COLOR.test(cell.name);

/** A colour spelled out, whose channels are in range; Visio saves no formula for one in a data cell. */
const isColorConstant = (ast: VisioFormulaAst): boolean =>
	ast.kind === 'call' &&
	ast.name === 'RGB' &&
	ast.args.every(
		(part) =>
			part.kind === 'number' &&
			Number.isInteger(part.value) &&
			part.value >= 0 &&
			part.value <= 255,
	);

/** A Shape Data value as its row's Type cell stores it. */
function dataValue(
	scope: InstanceScope,
	cell: InstanceCell,
	ast: VisioFormulaAst,
	source: string,
): PlainSheetCell {
	const stored = (name: string) => {
		const found = scope.root.cells.find((item) => item.row === cell.row && item.name === name);
		return attribute(found && effectiveNode(found), 'V') ?? '';
	};
	const kind = Number(stored('Type') || '0');
	if (kind === 0 || kind === 1 || kind === 4) {
		const typed = typedPlainValue(scope, cell, ast, source);
		if (typed?.kind !== 'text')
			return fail('INVALID_FORMULA', 'Put text in quotes, such as "Cost".');
		// The Format cell of a fixed list holds its items, separated by semicolons.
		const list = kind === 1 ? stored('Format') : '';
		if (list && typed.value && !list.split(';').includes(typed.value))
			fail('INVALID_FORMULA', 'This Shape Data row takes only an item of its list.');
		return {
			value: shapeDataText(typed.value, 'The value'),
			kind: 'text',
			unit: 'STR',
			...(ast.kind === 'string' ? {} : { formula: source }),
		};
	}
	if (kind === 2) {
		if (!/^[+-]?[\d.]+(e[+-]?\d+)?$/i.test(source))
			fail('INVALID_FORMULA', 'This Shape Data row takes a plain number.');
		return { value: canonicalShapeDataValue('number', source) };
	}
	if (kind === 3) {
		if (!/^(true|false)$/i.test(source))
			fail('INVALID_FORMULA', 'This Shape Data row takes TRUE or FALSE.');
		return { value: /^true$/i.test(source) ? '1' : '0', unit: 'BOOL' };
	}
	return fail('UNSUPPORTED_SHEET_CELL', 'Change this value in the Shape Data window.');
}

/**
 * What typing `source` into a cell that holds text, a colour, a Shape Data value or a command
 * stores, as the native fixtures hold it; `undefined` when the numeric writer takes the cell.
 */
export function plainSheetCell(
	scope: InstanceScope,
	cell: InstanceCell,
	source: string,
): PlainSheetCell | undefined {
	const section = cell.section?.name ?? '';
	const command =
		(section === 'Actions' && cell.name === 'Action') ||
		(section === '' && /^Event(DblClick|Drop|MultiDrop)$/.test(cell.name));
	const text = !!TEXT[section]?.test(cell.name);
	if (!command && !text && !isColor(cell)) return undefined;
	let ast: VisioFormulaAst;
	try {
		ast = parseVisioFormula(source);
	} catch {
		return fail('INVALID_FORMULA', 'The formula is not valid.');
	}
	if (command) {
		if (ast.kind === 'number' && ast.value === 0) return { value: '0' };
		if (!inertDoubleClickFormula(cell.name, source))
			fail(
				'UNSUPPORTED_SHEET_CELL',
				'Only commands that change cells of this shape, or open its text, can be typed here.',
			);
		const parsed = parseActionSteps(source);
		for (const { target } of 'steps' in parsed ? parsed.steps : [])
			if (!scope.root.byName.has(target.toLowerCase()))
				fail('INVALID_FORMULA', `${target} is not a cell of this shape.`);
		return { value: '0', formula: source };
	}
	if (isColor(cell)) {
		const typed = typedPlainValue(scope, cell, ast, source, ast.kind === 'call');
		if (typed?.kind === 'color') return { ...typed, formula: source };
		// A number is an index into the colour table; the numeric writer stores it.
		if (!typed) return undefined;
		return fail('UNSUPPORTED_FORMULA', 'Type a colour as RGB(red, green, blue) or as an index.');
	}
	if (section === 'Property' && cell.name === 'Value') return dataValue(scope, cell, ast, source);
	const free = section === 'User' && cell.name === 'Value';
	const typed = typedPlainValue(scope, cell, ast, source);
	if (typed?.kind === 'text') {
		const value = shapeDataText(typed.value, 'The text');
		return {
			value,
			kind: 'text',
			// Visio tags the text of a value cell; the other cells hold nothing but text.
			...(cell.name === 'Value' ? { unit: 'STR' as const } : {}),
			...(ast.kind === 'string' ? {} : { formula: source }),
		};
	}
	if (free)
		return (
			typed && { ...typed, unit: 'COLOR', ...(isColorConstant(ast) ? {} : { formula: source }) }
		);
	return fail('INVALID_FORMULA', 'Put text in quotes, such as "Cost".');
}
