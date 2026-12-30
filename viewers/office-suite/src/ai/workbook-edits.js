/**
 * The assistant's `workbook` edits: which changes to rows, columns, sheets and formats a reply may
 * propose, how each reads in a card, and the core edit (`XlsxEdit` in ooxml-core/automation) it
 * stands for. Sheets are zero-based indexes, rows are numbered from 1 and columns are letters. An
 * edit runs on the workbook as the earlier edits of the reply left it.
 */
const MAX_ROWS = 1000;
const MAX_COLUMNS = 100;
/** Cells one edit may format, merge or clear, so a card never stands for a whole sheet. */
export const MAX_RANGE_CELLS = 10_000;

const plural = (n, one, many = `${one}s`) => `${n} ${n === 1 ? one : many}`;
const clip = (text) => (text.length > 40 ? `${text.slice(0, 40).trimEnd()}...` : text);
const isIndex = (value) => Number.isSafeInteger(value) && value >= 0;
const isCount = (value, max) => Number.isSafeInteger(value) && value >= 1 && value <= max;
const isColour = (value) => typeof value === 'string' && /^#[0-9a-f]{6}$/iu.test(value);
const isText = (value, max) => typeof value === 'string' && value.trim() && value.length <= max;
const isToggle = (value) => typeof value === 'boolean';
const isColumn = (value) => typeof value === 'string' && /^[A-Z]{1,3}$/iu.test(value);
const isRange = (value) =>
	typeof value === 'string' && /^[A-Z]{1,3}[1-9]\d{0,6}(?::[A-Z]{1,3}[1-9]\d{0,6})?$/iu.test(value);
/** Quoted text and brackets must close: Excel repairs a file with a number format that does not. */
const isNumberFormat = (value) =>
	isText(value, 100) &&
	/^(?:"[^"]*"|\\[^\n]|\[[^[\]"\n]*\]|[^"\\[\]\n])+$/u.test(value) &&
	value.replace(/"[^"]*"/gu, '').split(';').length <= 4;

const rgb = (colour) => ({ rgb: `FF${colour.slice(1).toUpperCase()}` });
const BORDERS = ['none', 'thin', 'medium', 'thick'];
const edges = (style) => {
	const edge = style === 'none' ? undefined : { style };
	return { left: edge, right: edge, top: edge, bottom: edge };
};

/** What `style` of a `format` edit may set: its check, its words in a card and its core patch. */
const STYLE = {
	bold: {
		ok: isToggle,
		words: (on) => (on ? 'bold' : 'not bold'),
		patch: (on) => ({ font: { bold: on } }),
	},
	italic: {
		ok: isToggle,
		words: (on) => (on ? 'italic' : 'not italic'),
		patch: (on) => ({ font: { italic: on } }),
	},
	underline: {
		ok: isToggle,
		words: (on) => (on ? 'underlined' : 'not underlined'),
		patch: (on) => ({ font: { underline: on ? 'single' : undefined } }),
	},
	size: {
		ok: (value) => typeof value === 'number' && value >= 1 && value <= 409,
		words: (value) => `size ${value}`,
		patch: (value) => ({ font: { size: value } }),
	},
	colour: {
		ok: isColour,
		words: (value) => `text colour ${value}`,
		patch: (value) => ({ font: { color: rgb(value) } }),
	},
	fill: {
		ok: (value) => value === 'none' || isColour(value),
		words: (value) => (value === 'none' ? 'no fill' : `fill ${value}`),
		patch: (value) => ({
			fill:
				value === 'none'
					? { type: 'pattern', pattern: 'none' }
					: { type: 'pattern', pattern: 'solid', fgColor: rgb(value) },
		}),
	},
	numberFormat: {
		ok: isNumberFormat,
		words: (value) => `number format ${value}`,
		patch: (value) => ({ numFmt: value }),
	},
	align: {
		ok: (value) => ['left', 'center', 'right'].includes(value),
		words: (value) => (value === 'center' ? 'centred' : `aligned ${value}`),
		patch: (value) => ({ alignment: { horizontal: value } }),
	},
	wrap: {
		ok: isToggle,
		words: (on) => (on ? 'wrapped text' : 'no text wrapping'),
		patch: (on) => ({ alignment: { wrapText: on } }),
	},
	border: {
		ok: (value) => BORDERS.includes(value),
		words: (value) => (value === 'none' ? 'no borders' : `${value} borders`),
		patch: (value) => ({ border: edges(value) }),
	},
};
/** Models write either spelling. */
const styleKey = (key) => (key === 'color' ? 'colour' : key);
const styleEntries = (style) =>
	Object.entries(style).map(([key, value]) => ({ rule: STYLE[styleKey(key)], value }));

function checkStyle(style) {
	if (!style || typeof style !== 'object' || Array.isArray(style) || !Object.keys(style).length)
		return 'it sets no formatting';
	const unknown = Object.keys(style).find((key) => !Object.hasOwn(STYLE, styleKey(key)));
	if (unknown) return `it sets ${unknown.slice(0, 40)}, which is not available`;
	const bad = Object.keys(style).find((key) => !STYLE[styleKey(key)].ok(style[key]));
	return bad && `its ${bad} is not valid`;
}
function stylePatch(style) {
	const patch = {};
	for (const { rule, value } of styleEntries(style))
		for (const [part, set] of Object.entries(rule.patch(value)))
			patch[part] = typeof set === 'string' ? set : { ...patch[part], ...set };
	return patch;
}

const rowsCheck = (c) =>
	!isCount(c.row, 1_048_576)
		? 'its row is not valid'
		: !isCount(c.count, MAX_ROWS) && `it must cover 1 to ${MAX_ROWS} rows`;
const columnsCheck = (c) =>
	!isColumn(c.column)
		? 'its column is not valid'
		: !isCount(c.count, MAX_COLUMNS) && `it must cover 1 to ${MAX_COLUMNS} columns`;
const rangeCheck = (c) => !isRange(c.range) && 'its range is not valid';
const nameCheck = (c) => !isText(c.name, 31) && 'a sheet name has 1 to 31 characters';
const area = (c) => c.range.toUpperCase();
const MERGES = {
	merge: (c) => `Merge ${area(c)} into one cell`,
	center: (c) => `Merge ${area(c)} into one cell and centre it`,
	across: (c) => `Merge each row of ${area(c)}`,
};
const band = (key) => (c) => ({ sheet: c.sheetIndex, [key]: c[key], count: c.count });
const ranged = (c) => ({ sheet: c.sheetIndex, range: c.range });

/** Each operation: what is wrong with a change (or nothing), its line in a card, its core edit. */
const OPS = {
	insertRows: {
		check: rowsCheck,
		title: (c) => `Insert ${plural(c.count, 'row')} above row ${c.row}`,
		edit: band('row'),
	},
	deleteRows: {
		check: rowsCheck,
		title: (c) =>
			c.count === 1 ? `Delete row ${c.row}` : `Delete rows ${c.row} to ${c.row + c.count - 1}`,
		edit: band('row'),
	},
	insertColumns: {
		check: columnsCheck,
		title: (c) => `Insert ${plural(c.count, 'column')} left of column ${c.column.toUpperCase()}`,
		edit: band('column'),
	},
	deleteColumns: {
		check: columnsCheck,
		title: (c) =>
			c.count === 1
				? `Delete column ${c.column.toUpperCase()}`
				: `Delete ${c.count} columns, from column ${c.column.toUpperCase()} to the right`,
		edit: band('column'),
	},
	format: {
		check: (c) => rangeCheck(c) || checkStyle(c.style),
		title: (c) =>
			`Format ${area(c)}: ${styleEntries(c.style)
				.map(({ rule, value }) => rule.words(value))
				.join(', ')}`,
		edit: (c) => ({ ...ranged(c), style: stylePatch(c.style) }),
	},
	merge: {
		check: (c) =>
			rangeCheck(c) ||
			(c.mode !== undefined && !Object.hasOwn(MERGES, c.mode) && 'its merge mode is not valid'),
		title: (c) => MERGES[c.mode ?? 'merge'](c),
		edit: (c) => ({ ...ranged(c), mode: c.mode ?? 'merge' }),
	},
	unmerge: {
		check: rangeCheck,
		title: (c) => `Split the merged cells in ${area(c)}`,
		edit: ranged,
	},
	clear: {
		check: (c) =>
			rangeCheck(c) ||
			(c.what !== undefined &&
				!['contents', 'formats'].includes(c.what) &&
				'it may clear only contents or formats'),
		title: (c) =>
			c.what === 'formats'
				? `Clear the formatting of ${area(c)}`
				: `Clear the contents of ${area(c)}`,
		edit: (c) => ({ ...ranged(c), what: c.what ?? 'contents' }),
	},
	addSheet: {
		check: nameCheck,
		title: (c) => `Add a sheet named ${c.name} at the end`,
		edit: (c) => ({ name: c.name }),
	},
	renameSheet: {
		check: nameCheck,
		title: (c) => `Rename the sheet to ${c.name}`,
		edit: (c) => ({ sheet: c.sheetIndex, name: c.name }),
	},
	setName: {
		check: (c) =>
			!isText(c.name, 255)
				? 'its name is not valid'
				: !isText(c.formula, 8192) && 'its formula is not valid',
		title: (c) => `Define the name ${c.name} as ${formulaText(c.formula)}`,
		edit: (c) => ({ name: c.name, formula: c.formula }),
	},
};
/** Operations about the workbook, which name no sheet by its index. */
const WHOLE_WORKBOOK = new Set(['addSheet', 'setName']);

export const formulaText = (formula) => (formula.startsWith('=') ? formula : `=${formula}`);

/** Throws, saying what is wrong, unless `change` is a workbook edit the assistant may propose. */
export function validateWorkbookEdit(change) {
	if (typeof change.op !== 'string' || !Object.hasOwn(OPS, change.op))
		throw new Error(
			change.op === 'deleteSheet'
				? 'The assistant cannot delete sheets. Delete the sheet in the workbook.'
				: 'The proposed workbook edit is not one the assistant can make.',
		);
	const problem =
		!WHOLE_WORKBOOK.has(change.op) && !isIndex(change.sheetIndex)
			? 'its sheet is not valid'
			: OPS[change.op].check(change);
	if (problem) throw new Error(`A proposed workbook edit was refused because ${problem}.`);
}

/** One plain line for a card, such as "Insert 2 rows above row 3". */
export const workbookTitle = (change) => OPS[change.op].title(change);

/** The core's edit for a `cells` or `workbook` change. */
export const toWorkbookEdit = (change) =>
	change.type === 'cells'
		? { op: 'setCells', sheet: change.sheetIndex, cells: change.cells }
		: { op: change.op, ...OPS[change.op].edit(change) };

/** The formulas a change writes, with where each goes; `named` ones are a defined name's. */
export function formulasOf(change) {
	if (change.type === 'cells')
		return change.cells.map(({ address, input }) => ({ where: address, input }));
	return change.type === 'workbook' && change.op === 'setName'
		? [{ where: `the name ${change.name}`, input: change.formula, named: true }]
		: [];
}

const heldText = ({ formula, text, value }) =>
	formula === undefined ? text || String(value ?? '') : `=${formula}`;
/** What the cells a `cells` change types into held, in order, from the core's review of it. */
export const cellsBefore = (step) => (step.cells ?? []).map(heldText);

const list = (names) => names.join(', ');
/** What else a person should know before approving a `workbook` change: above all, what is lost. */
export function stepNotes(change, step) {
	const notes = [];
	if (step.lostCount) {
		const named = step.lost.slice(0, 8).map((cell) => `${cell.address} "${clip(heldText(cell))}"`);
		const rest = step.lostCount - named.length;
		notes.push(
			`Removes ${plural(step.lostCount, 'filled cell')}: ${list(named)}${rest > 0 ? ` and ${rest} more` : ''}.`,
		);
	}
	if (step.lostComments) notes.push(`Removes ${plural(step.lostComments, 'comment')}.`);
	if (step.lostDrawings)
		notes.push(`Removes ${plural(step.lostDrawings, 'picture or chart', 'pictures or charts')}.`);
	if (step.lostTables.length)
		notes.push(
			`Removes the table${step.lostTables.length === 1 ? '' : 's'} ${list(step.lostTables)}.`,
		);
	if (step.brokenNames.length)
		notes.push(
			`Breaks ${plural(step.brokenNames.length, 'defined name')}: ${list(step.brokenNames)}.`,
		);
	if (change.op === 'setName' && step.previousFormula !== undefined)
		notes.push(`It is ${formulaText(step.previousFormula)} now.`);
	return notes;
}
