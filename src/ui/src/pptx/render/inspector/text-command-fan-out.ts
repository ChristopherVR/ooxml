/**
 * The Home tab's character and paragraph commands on a selection of several elements. The binding
 * formats the primary element as it does alone (its selected cells, its runs) and writes what
 * {@link planTextCommandFanOut} returns for the others with it, as one undo step.
 *
 * @module render/inspector/text-command-fan-out
 */
import type { PptxElement, TablePptxElement, TextStyle } from 'ooxml-core/pptx';
import type { TableCellRef } from 'ooxml-core/pptx/editor/render/table-cells-text-style';

import { INLINE_EDITOR_SELECTOR } from '../context-menu-target';
import { tableCellsTextStylePatch } from '../table-cells-format';
import type { TableCellsFontUpdate } from '../table-cells-format';
import { textFontSizePtToPx } from '../text-format-presets';
import type { ChangeCaseMode } from '../text-case-transform';
import { describeFormatPatch, formatChangeOf } from './format-change';
import { planFormatFanOut } from './format-fan-out';
import type { FormatFanOutEntry } from './format-fan-out';
import { caseRewrite, describeTextRewrite, listRewrite } from './text-rewrite';
import { keepFontSizeStep } from './text-step-change';

/** Whether text is being typed: a command is then about that text, not about the selection. */
export function isTextBeingEdited(): boolean {
	return typeof document !== 'undefined' && document.querySelector(INLINE_EDITOR_SELECTOR) !== null;
}

/** A change of table cells, whose sizes are points, as the change of a text box. */
function textChangeOfCells(update: TableCellsFontUpdate): Partial<TextStyle> {
	const { fontSize } = update;
	const change = {
		...update,
		...(typeof fontSize === 'number' ? { fontSize: textFontSizePtToPx(fontSize) } : {}),
	} as Partial<TextStyle>;
	return keepFontSizeStep(update, change);
}

/** `tableCellsTextStylePatch` for a Home tab command: the rest of the selection can follow it. */
export function tableCellsCommandPatch(
	element: TablePptxElement,
	cells: readonly TableCellRef[] | undefined,
	update: TableCellsFontUpdate,
): Partial<PptxElement> {
	const patch = tableCellsTextStylePatch(element, cells, update);
	return describeFormatPatch(patch, { textStyle: textChangeOfCells(update) });
}

/**
 * What `updates`, a command on `primary` (in points for a table, as its cells take it), does to
 * the rest of `selection`. Nothing while text is being typed. A list command makes a list of every
 * paragraph of the others; on a table, whose cells have none, it does nothing.
 */
export function planTextCommandFanOut(
	primary: PptxElement | null | undefined,
	updates: Partial<TextStyle>,
	selection: readonly PptxElement[],
): FormatFanOutEntry[] {
	if (!primary || selection.length < 2) {
		return [];
	}
	if (updates.listType !== undefined) {
		return primary.type === 'table'
			? []
			: planTextPatchFanOut(primary, describeTextRewrite({}, listRewrite(updates)), selection);
	}
	const textStyle =
		primary.type === 'table' ? textChangeOfCells(updates as TableCellsFontUpdate) : updates;
	return planTextPatchFanOut(primary, describeFormatPatch({}, { textStyle }), selection);
}

/** {@link planTextCommandFanOut} for a binding that has the described patch of the primary. */
export function planTextPatchFanOut(
	primary: PptxElement,
	patch: Partial<PptxElement>,
	selection: readonly PptxElement[],
): FormatFanOutEntry[] {
	return isTextBeingEdited() ? [] : planFormatFanOut(primary, patch, selection);
}

/** What Change Case on `primary` does to the rest of `selection`. */
export function planTextCaseFanOut(
	primary: PptxElement | null | undefined,
	mode: ChangeCaseMode,
	selection: readonly PptxElement[],
): FormatFanOutEntry[] {
	return primary
		? planTextPatchFanOut(primary, describeTextRewrite({}, caseRewrite(mode)), selection)
		: [];
}

/**
 * What a ribbon gallery pick that wrote `patch` on `primary` does to the rest of `selection`: the
 * Bullet and Numbering libraries follow, any other gallery formats the primary element alone.
 */
export function planGalleryFanOut(
	primary: PptxElement | null | undefined,
	patch: Partial<PptxElement>,
	selection: readonly PptxElement[],
): FormatFanOutEntry[] {
	return primary && formatChangeOf(patch)?.rewrite
		? planTextPatchFanOut(primary, patch, selection)
		: [];
}
