// The content of an item Word adds to a repeating section: a copy of the item beside it whose
// innermost controls are empty again. Text outside them stays, and so does the text of a control
// that holds another control. Measured in Word 16 (section-items.test.ts records the results): a
// text, list or date control shows its placeholder, a check box is cleared, a picture control shows
// the placeholder picture, whatever lock each has, and a nested section keeps its first item.
import { checkboxState, placeholderTextOf } from '../content-control-edit';
import type { ContentControl } from '../content-control-model';
import type { InlineImage } from '../inline-model';
import type { Block, Paragraph, Table, TableCell, TextRun } from '../model';
import { chainOf, groupAt } from './chains';
import { cellBlocks, forEachControl } from './controls';
import { asTable, fromTable, rowChain, type Row } from './rows';

const PLACEHOLDER_STYLE = 'PlaceholderText';
const EMPTIED: ReadonlySet<ContentControl['kind']> = new Set([
	'richText',
	'text',
	'checkbox',
	'dropDownList',
	'comboBox',
	'date',
]);

/** What the emptied content takes from outside the item. */
export interface ResetOptions {
	/** The picture an empty picture control shows; without one its picture stays. */
	placeholderPicture?: InlineImage;
	/** The controls left as they are: one that shows data the items share. */
	keep?(control: ContentControl): boolean;
}

const holdsControls = (blocks: readonly Block[], own: ReadonlySet<string>): boolean => {
	let found = false;
	forEachControl(blocks, (control) => {
		found ||= !own.has(control.id);
	});
	return found;
};

/** The emptied control and the run that shows it, formatted like `source` but for its style. */
function emptied(control: ContentControl, source: TextRun | undefined): TextRun {
	const keep: TextRun = { text: '' };
	if (source) {
		const { fontFamily, fontSize, bold, italic, language } = source;
		Object.assign(keep, {
			...(fontFamily && { fontFamily }),
			...(fontSize && { fontSize }),
			...(bold && { bold }),
			...(italic && { italic }),
			...(language && { language }),
		});
	}
	if (control.kind === 'checkbox') {
		const { text, font, control: next } = checkboxState(control, false);
		return { ...keep, text, ...(font && { fontFamily: font }), contentControl: next };
	}
	const { fullDate: _date, ...rest } = control;
	return {
		...keep,
		text: placeholderTextOf(control),
		style: PLACEHOLDER_STYLE,
		contentControl: { ...rest, showingPlaceholder: true },
	};
}

/** The runs of a paragraph with its innermost inline controls emptied. */
function resetRuns(paragraph: Paragraph, options: ResetOptions): TextRun[] {
	const around = new Set(
		paragraph.runs.flatMap((run) => (run.outerContentControls ?? []).map((control) => control.id)),
	);
	const done = new Set<string>();
	return paragraph.runs.flatMap((run): TextRun[] => {
		const control = run.contentControl;
		if (!control || around.has(control.id) || options.keep?.(control)) return [run];
		const outer = run.outerContentControls && { outerContentControls: run.outerContentControls };
		if (control.kind === 'picture') {
			if (control.showingPlaceholder || !run.image || !options.placeholderPicture) return [run];
			const contentControl = { ...control, showingPlaceholder: true };
			return [{ text: '', image: options.placeholderPicture, contentControl, ...outer }];
		}
		if (!EMPTIED.has(control.kind) || control.showingPlaceholder) return [run];
		if (done.has(control.id)) return [];
		done.add(control.id);
		return [{ ...emptied(control, run), ...outer }];
	});
}

/** One paragraph that shows a block or cell control empty, with the formatting of its first one. */
function emptiedParagraph(first: Paragraph, control: ContentControl): Paragraph {
	const { contentControl, ...run } = emptied(control, first.runs[0]);
	return {
		...first,
		runs: [run],
		...(first.contentControl?.id === control.id && contentControl && { contentControl }),
	};
}

function resetCell(cell: TableCell, options: ResetOptions): TableCell {
	const control = cell.contentControl;
	const blocks = cellBlocks(cell);
	const [first] = cell.paragraphs;
	const all = (items: readonly Block[]) => items.every((item) => item.type === 'paragraph');
	if (control && first && all(blocks) && !holdsControls(blocks, new Set())) {
		if (!EMPTIED.has(control.kind) || control.showingPlaceholder || options.keep?.(control))
			return cell;
		const { sourceBlocks: _blocks, ...rest } = cell;
		return {
			...rest,
			paragraphs: [emptiedParagraph(first, control)],
			contentControl: emptied(control, undefined).contentControl!,
		};
	}
	const next = resetBlocks(blocks, 0, options);
	return {
		...cell,
		paragraphs: next.filter((block): block is Paragraph => block.type === 'paragraph'),
		...(cell.sourceBlocks && { sourceBlocks: next }),
	};
}

function resetRows(rows: readonly Row[], depth: number, options: ResetOptions): Row[] {
	return groupAt(rows, depth, rowChain).flatMap((group) => {
		if (!group.control)
			return group.items.map((row) => ({
				...row,
				cells: row.cells.map((cell) => resetCell(cell, options)),
			}));
		const items = firstItem(group.control, group.items, depth, rowChain);
		return resetRows(items, depth + 1, options);
	});
}

/** A nested section keeps its first item; any other control keeps all it holds. */
function firstItem<T>(
	control: ContentControl,
	items: readonly T[],
	depth: number,
	chain: (item: T) => readonly ContentControl[],
): readonly T[] {
	if (control.kind !== 'repeatingSection') return items;
	const groups = groupAt(items, depth + 1, chain);
	return groups.find((group) => group.control?.kind === 'repeatingSectionItem')?.items ?? items;
}

/** `blocks`, one level of block controls at a time from `depth`, with their controls emptied. */
export function resetBlocks(
	blocks: readonly Block[],
	depth: number,
	options: ResetOptions,
): Block[] {
	return groupAt(blocks, depth, chainOf).flatMap((group): Block[] => {
		const { control, items } = group;
		if (!control)
			return items.map((block): Block => {
				if (block.type === 'paragraph') return { ...block, runs: resetRuns(block, options) };
				const table: Table = asTable(resetRows(fromTable(block), 0, options));
				return {
					...block,
					rows: table.rows,
					...(block.rowProperties && { rowProperties: table.rowProperties! }),
				};
			});
		const [first] = items;
		const own = new Set(
			chainOf(first)
				.slice(0, depth + 1)
				.map((item) => item.id),
		);
		if (
			EMPTIED.has(control.kind) &&
			first?.type === 'paragraph' &&
			items.every((item) => item.type === 'paragraph') &&
			!holdsControls(items, own)
		)
			return control.showingPlaceholder || options.keep?.(control)
				? [...items]
				: [emptiedParagraph(first, control)];
		return resetBlocks(firstItem(control, items, depth, chainOf), depth + 1, options);
	});
}

/** `resetBlocks` for rows, each handed in and out as a table of one row. */
export const resetRowUnits = (
	units: readonly Table[],
	depth: number,
	options: ResetOptions,
): Table[] => resetRows(units.flatMap(fromTable), depth, options).map((row) => asTable([row]));
