import { mergeFormattingRows, type FormattingRowSources } from './edit-formatting-rows';
import { dropReplacedParts } from './edit-instance-sheet';
import { effectiveFormattingRows, uniqueFormattingCells } from './edit-style-admission';
import type { MasterTemplate } from './edit-text-instance';
import { textTarget } from './edit-text-target';
import { fail, VisioPackageError } from './package-common';
import { afterSections, attribute, children, isVisioElement } from './sheet';
import {
	completeTextRow,
	OTHER_SHEET,
	ROW_CELLS,
	TEXT_ROW_MARKER,
	type TextRowSection,
} from './text-row-cells';
import { orderTextRows, replaceText, type TextRowMarker } from './text-row-order';

interface Run {
	at: number;
	index: string;
}
/** Which row formats which part of the text, and whether a marker starts it. */
function runsOf(text: Element, marker: TextRowMarker): { runs: Run[]; led: boolean } {
	const runs: Run[] = [{ at: 0, index: '0' }];
	let at = 0;
	let led = false;
	for (const node of text.childNodes) {
		const name = node.nodeType === 1 ? (node as Element).localName : undefined;
		if (name === undefined) at += (node.nodeValue ?? '').length;
		else if (name === 'fld') at += 1;
		else if (name === marker) {
			const index = attribute(node as Element, 'IX') ?? '0';
			led ||= at === 0;
			// A marker without text before the next one formats nothing.
			if (runs.at(-1)!.at === at) runs.pop();
			if (runs.at(-1)?.index !== index) runs.push({ at, index });
		}
	}
	if (runs.length > 1 && runs.at(-1)!.at === at) runs.pop();
	return { runs, led };
}

const ORDER = ['cp', 'pp', 'tp'];
/** Put a marker in front of each run and take the old ones out. */
function markRuns(text: Element, marker: TextRowMarker, runs: readonly Run[]): void {
	const output: Node[] = [];
	let next = 0;
	let at = 0;
	const insert = () => {
		const node = text.ownerDocument!.createElementNS(text.namespaceURI, marker);
		node.setAttribute('IX', String(next++));
		// Markers at one place stand as Visio writes them: characters, paragraphs, tabs.
		let place = output.length;
		while (place && ORDER.indexOf((output[place - 1] as Element).localName) > ORDER.indexOf(marker))
			place -= 1;
		output.splice(place, 0, node);
	};
	for (const node of text.childNodes) {
		const name = node.nodeType === 1 ? (node as Element).localName : undefined;
		if (name !== undefined && name !== 'fld') {
			// Another kind of marker: ours goes in front of the text after it, or before it.
			if (name !== marker) output.push(node);
			continue;
		}
		const value = name === 'fld' ? undefined : (node.nodeValue ?? '');
		const length = value?.length ?? 1;
		let start = 0;
		while (next < runs.length && runs[next]!.at < at + length) {
			const cut = runs[next]!.at - at;
			if (cut > start) {
				output.push(text.ownerDocument!.createTextNode(value!.slice(start, cut)));
				start = cut;
			}
			insert();
		}
		output.push(start ? text.ownerDocument!.createTextNode(value!.slice(start)) : node);
		at += length;
	}
	// A text without characters still names its first rows.
	if (!next) {
		const first = output.splice(0);
		insert();
		output.push(...first);
	}
	replaceText(text, output);
}

const same = (a: Element | undefined, b: Element): boolean =>
	!!a && ['V', 'U', 'F', 'E'].every((name) => attribute(a, name) === attribute(b, name));
/** Each run becomes a row of some 20 cells, whatever a small file says in its markers. */
const MAX_RUNS = 10_000;
const NUMBERED = /\b(?:char|para|tabs|character|paragraph)\.\w+\s*\[/i;

/** A shape whose text an edit changes, and the master shape it inherits from. */
export interface TextRowsTarget {
	shape: Element;
	template?: Element;
	/** The master shape it had before, when it changed: later rows keep what they took from there. */
	from?: Element;
}

/**
 * Make the text of `shapeId` ready for an edit: its markers go where Visio, and so the reader, has
 * them. `undefined` for a shape the edit itself refuses.
 */
export async function textRowsTarget(
	root: Element,
	shapeId: string,
	master: MasterTemplate,
	check: () => void,
): Promise<TextRowsTarget | undefined> {
	try {
		const { node: shape, masterId, masterShapeId } = textTarget(root, shapeId, check);
		// A shape added to a group on the page inherits from nothing.
		const template =
			masterId === undefined || !(shape.hasAttribute('Master') || masterShapeId !== undefined)
				? undefined
				: await master(masterId, masterShapeId);
		const text = children(shape, 'Text')[0];
		if (text) orderTextRows(text, template && children(template, 'Text')[0]);
		return { shape, ...(template ? { template } : {}) };
	} catch (error) {
		if (!(error instanceof VisioPackageError) || error.code.startsWith('LIMIT_')) throw error;
		return undefined;
	}
}

/**
 * Save the formats of the text of `shape` the way Visio 16 does, after an edit changed its markers or
 * rows: a row for every run, in the order of the text, each with all of its cells or, on a stencil
 * instance, with those that differ from the row of that number in the master; and rows of the master
 * past the last run deleted. Visio lays the rows out by their number and reads a cell that is not
 * there as zero, so anything else opens with its formats at other letters.
 */
export function saveTextRows(
	{ shape, template, from }: TextRowsTarget,
	document: Element,
	/** The pages, whose formulas may name a row by its number. */
	roots: ReadonlyMap<string, Element>,
	check: () => void,
): void {
	if (!children(shape, 'Text').length) return;
	/** A master shape as this one inherits it, without what the shape has of its own. */
	const inherited = (master: Element) => {
		const result = master.cloneNode(true) as Element;
		for (const part of children(result, 'Shapes')) result.removeChild(part);
		dropReplacedParts(shape, result);
		for (const name of ['LineStyle', 'FillStyle', 'TextStyle']) {
			const value = attribute(shape, name);
			if (value !== undefined) result.setAttribute(name, value);
		}
		return result;
	};
	const bare = template ? inherited(template) : (shape.cloneNode(false) as Element);
	const past = from && inherited(from);
	for (const section of ['Character', 'Paragraph', 'Tabs'] as const) {
		check();
		let base: FormattingRowSources;
		let rows: FormattingRowSources;
		try {
			base = effectiveFormattingRows(bare, document, section);
			rows = mergeFormattingRows(
				past ? effectiveFormattingRows(past, document, section) : base,
				shape,
				section,
				uniqueFormattingCells,
			);
		} catch (error) {
			// Rows this editor cannot read stay as they are; an edit of theirs has been refused.
			if (error instanceof VisioPackageError && !error.code.startsWith('LIMIT_')) continue;
			throw error;
		}
		saveSection(shape, section, { base, rows, stencil: !!template, moved: !!past }, roots);
	}
}

/** For more new or old rows than this the section is built again: each costs a walk over all rows. */
const FEW = 64;
const nextRow = (row: Element): Element | null => {
	let next = row.nextSibling;
	while (next && !(isVisioElement(next) && next.localName === 'Row')) next = next.nextSibling;
	return next as Element | null;
};
/** Whether a row is as Visio saves one after the first: with every cell, and none inherited. */
const whole = (row: Element, section: TextRowSection): boolean => {
	const cells = new Map(children(row, 'Cell').map((cell) => [attribute(cell, 'N'), cell]));
	return (
		ROW_CELLS[section].every(([name]) => cells.has(name)) &&
		[...cells.values()].every((cell) => attribute(cell, 'F') !== 'Inh')
	);
};

function saveSection(
	shape: Element,
	section: TextRowSection,
	sources: {
		base: FormattingRowSources;
		rows: FormattingRowSources;
		stencil: boolean;
		moved: boolean;
	},
	roots: ReadonlyMap<string, Element>,
): void {
	const { base, rows, stencil, moved } = sources;
	const marker = TEXT_ROW_MARKER[section];
	const text = children(shape, 'Text')[0]!;
	const { runs, led } = runsOf(text, marker);
	const old = children(shape, 'Section').find((node) => attribute(node, 'N') === section);
	const local = new Map(
		children(old, 'Row').map((row) => [attribute(row, 'IX') ?? '0', row] as const),
	);
	/** Whether the formula of a cell is one the shape itself has. */
	const own = (index: string, cell: Element) =>
		children(local.get(index), 'Cell').some(
			(item) => attribute(item, 'N') === attribute(cell, 'N') && attribute(item, 'F') !== 'Inh',
		);
	const live = [...rows.keys()];
	const complete = (index: string) =>
		index === '0' ||
		base.has(index) ||
		ROW_CELLS[section].every(([name]) => rows.get(index)?.has(name));
	const numbered = runs.every(({ index }, position) => index === String(position));
	const marked = numbered && (led || live.length < 2);
	if (
		!moved &&
		marked &&
		runs.every(({ index }) => complete(index)) &&
		live.every((index) => Number(index) < runs.length)
	)
		return;
	if (runs.length > MAX_RUNS)
		fail('UNSUPPORTED_TEXT_RANGE', 'The text has too many formats to edit.');
	const owner = shape.ownerDocument!;
	const create = (name: string, index?: number): Element => {
		const node = owner.createElementNS(shape.namespaceURI, name);
		if (index === undefined) node.setAttribute('N', section);
		else node.setAttribute('IX', String(index));
		return node;
	};
	/** The rows as they are to be, those that only change their number as they are. */
	const next: Element[] = [];
	const kept = new Map<Element, number>();
	let renumbered = false;
	for (const [position, { index }] of runs.entries()) {
		renumbered ||= position > 0 && index !== String(position);
		const mine = local.get(index);
		if (index === '0' && position === 0) {
			if (mine) {
				next.push(mine);
				kept.set(mine, 0);
			}
			continue;
		}
		const known = base.get(String(position));
		if (mine && position && !known && !base.has(index) && !kept.has(mine) && whole(mine, section)) {
			next.push(mine);
			kept.set(mine, position);
			continue;
		}
		const row = create('Row', position);
		// What the row of that number has without this shape. Row zero may leave out what it reads as
		// anyway; a later row that is new has every cell.
		const below = new Map(
			(position === 0 || known ? completeTextRow(shape, section, base, String(position)) : [])
				.map((cell) => [attribute(cell, 'N')!, cell] as const)
				.filter(([name]) => position === 0 || known?.has(name)),
		);
		for (const cell of completeTextRow(shape, section, rows, index)) {
			if (same(below.get(attribute(cell, 'N')!), cell)) continue;
			// The shapes of a stencil have other numbers on the page, so only the value stays.
			if (stencil && OTHER_SHEET.test(attribute(cell, 'F') ?? '') && !own(index, cell))
				cell.removeAttribute('F');
			row.appendChild(cell);
		}
		if (row.firstChild || (position > 0 && !known)) next.push(row);
	}
	for (const index of base.keys()) {
		if (Number(index) < runs.length) continue;
		const row = create('Row', Number(index));
		row.setAttribute('Del', '1');
		next.push(row);
	}
	// A formula that reads the format of the third run would read another one afterwards.
	if (renumbered || live.some((index) => Number(index) >= runs.length)) assertRowsUnnamed(roots);
	for (const [row, position] of kept) if (position) row.setAttribute('IX', String(position));
	if (old && Math.max(next.length, local.size) - kept.size <= FEW) {
		for (const row of children(old, 'Row')) if (!kept.has(row)) old.removeChild(row);
		let place: Element | null = children(old, 'Row')[0] ?? null;
		for (const row of next)
			if (row === place) place = nextRow(row);
			else old.insertBefore(row, place);
	} else {
		const all = create('Section');
		for (const cell of children(old, 'Cell')) all.appendChild(cell.cloneNode(true));
		for (const row of next) all.appendChild(kept.has(row) ? row.cloneNode(true) : row);
		if (old) shape.replaceChild(all, old);
		else shape.insertBefore(all, afterSections(shape));
	}
	const result = children(shape, 'Section').find((node) => attribute(node, 'N') === section);
	if (result && !result.firstChild) shape.removeChild(result);
	if (!marked) markRuns(text, marker, runs);
}

function assertRowsUnnamed(roots: ReadonlyMap<string, Element>): void {
	for (const root of roots.values())
		for (const node of Array.from(root.getElementsByTagName('*')))
			if (NUMBERED.test(attribute(node, 'F') ?? ''))
				fail(
					'EDIT_UNSUPPORTED_FORMAT_DEPENDENCY',
					'A formula reads the format of a numbered part of a text, which this edit moves.',
				);
}
