import { inertDoubleClickFormula } from './cell-formula';
import { parseActionSteps } from './action-formula';
import {
	assertNoCrossPageReaders,
	assertNoPageDependents,
	storedSheetsOf,
} from './edit-instance-checks';
import { assertOverridable } from './edit-instance-recalculate';
import type { InstanceScope } from './edit-instance-scope';
import {
	effectiveFormula,
	effectiveNode,
	writeInstanceCell,
	type InstanceCell,
	type InstanceSheet,
} from './edit-instance-sheet';
import { canonicalShapeDataValue, shapeDataText } from './edit-shape-data-commands';
import { parseVisioFormula, type VisioFormulaAst } from './formula';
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
	unit?: 'STR' | 'BOOL';
	/** Kept with the value: `RGB(255,0,0)` or a command that only runs when it is asked for. */
	formula?: string;
}

const isColor = (cell: InstanceCell): boolean =>
	cell.section ? cell.section.name === 'Character' && cell.name === 'Color' : COLOR.test(cell.name);

function rgb(ast: VisioFormulaAst): string | undefined {
	if (ast.kind !== 'call' || ast.name !== 'RGB' || ast.args.length !== 3) return undefined;
	const parts = ast.args.map((part) => (part.kind === 'number' ? part.value : NaN));
	return parts.every((part) => Number.isInteger(part) && part >= 0 && part <= 255)
		? `#${parts.map((part) => part.toString(16).padStart(2, '0')).join('')}`
		: undefined;
}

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
		if (ast.kind !== 'string') fail('INVALID_FORMULA', 'Put text in quotes, such as "Cost".');
		// The Format cell of a fixed list holds its items, separated by semicolons.
		const list = kind === 1 ? stored('Format') : '';
		if (list && ast.value && !list.split(';').includes(ast.value))
			fail('INVALID_FORMULA', 'This Shape Data row takes only an item of its list.');
		return { value: shapeDataText(ast.value, 'The value'), unit: 'STR' };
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
		(section === '' && cell.name === 'EventDblClick');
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
		const value = rgb(ast);
		if (value) return { value, formula: source };
		// A number is an index into the colour table; the numeric writer stores it.
		if (ast.kind === 'number') return undefined;
		return fail('UNSUPPORTED_FORMULA', 'Type a colour as RGB(red, green, blue) or as an index.');
	}
	if (section === 'Property' && cell.name === 'Value') return dataValue(scope, cell, ast, source);
	if (ast.kind === 'string') {
		const value = shapeDataText(ast.value, 'The text');
		// Visio tags the text of a value cell; the other cells hold nothing but text.
		return cell.name === 'Value' ? { value, unit: 'STR' } : { value };
	}
	if (section === 'User' && cell.name === 'Value') return undefined;
	return fail('INVALID_FORMULA', 'Put text in quotes, such as "Cost".');
}

/** Names a formula mentions, those inside its quoted text included. */
const mentioned = (source: string) => [
	...source.matchAll(/(?:\bSheet\.(\d+)!)?([A-Za-z_][A-Za-z_0-9.]*)/g),
];

/**
 * Store a value no number can be worked out from. What reads the cell is not recalculated, so a
 * cell with a reader (a text field, a colour that follows another) is refused.
 */
export function commitPlainSheetCell(
	roots: ReadonlyMap<string, Element>,
	pageId: string,
	/** `top`: the group on the page that holds the shape, when it is a member. */
	scope: InstanceScope & { top?: InstanceSheet },
	cell: InstanceCell,
	plain: PlainSheetCell,
	check: () => void,
): readonly string[] {
	const root = roots.get(pageId)!;
	const { instance } = scope.root;
	assertOverridable(cell, cell.names[0] ?? 'The cell', plain.formula);
	for (const other of scope.cells) {
		check();
		const source = other === cell ? undefined : effectiveFormula(other);
		if (!source || inertDoubleClickFormula(other.name, source)) continue;
		const own = attribute(other.local, 'F');
		const local = own !== undefined && own !== 'Inh';
		if (mentioned(source).some((name) => scope.resolve(other, name[2]!, name[1], local) === cell))
			fail(
				'EDIT_UNSUPPORTED_DEPENDENCY',
				'Another cell or a text field of the shape reads this cell; it cannot be recalculated here.',
			);
	}
	const changed = new Map([[attribute(instance, 'ID') ?? '', new Set(cell.names)]]);
	assertNoPageDependents(
		root,
		(scope.top ?? scope.root).instance,
		changed,
		check,
		storedSheetsOf(roots, pageId),
	);
	assertNoCrossPageReaders(roots, pageId, changed, check);
	writePlainSheetCell(scope.root, cell, plain);
	return [pageId];
}

/** Store the value on the sheet itself, over what it inherits. */
export function writePlainSheetCell(
	sheet: InstanceSheet,
	cell: InstanceCell,
	plain: PlainSheetCell,
): void {
	const node = writeInstanceCell(sheet, cell, plain.value);
	if (plain.unit) node.setAttribute('U', plain.unit);
	else node.removeAttribute('U');
	if (plain.formula) node.setAttribute('F', plain.formula);
}
