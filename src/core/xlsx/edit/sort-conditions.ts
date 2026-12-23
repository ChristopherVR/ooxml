// Sort levels as they are saved and as they are applied, for a sheet's sort and a sheet view's.
import { SOLID } from '../color-match';
import { shownConditionalFormats } from '../conditional-extensions';
import { colorFilterCriteria } from '../filter-menu';
import { createConditionalFormatEvaluator } from '../layout/cf-evaluator';
import { resolveColor } from '../layout/colors';
import type { SortCondition, Workbook } from '../model';
import { type EditContext, sheetAt } from './context';
import type { SortKey, SortOptions } from './sort-keys';

type Level = Omit<SortCondition, 'ref'>;

/** What a level is saved as, without the column or row it orders by. */
export function levelOfKey(key: SortKey): Level {
	const level: Level = {};
	if (key.descending) level.descending = true;
	if (key.sortOn && key.sortOn !== 'value') level.sortBy = key.sortOn;
	if (key.customList) level.customList = key.customList.join(',');
	if (key.sortOn === 'cellColor' || key.sortOn === 'fontColor') {
		const style = colorFilterCriteria(key.color, key.sortOn === 'cellColor').color?.style;
		if (style) level.style = style;
	}
	if (key.sortOn === 'icon' && key.icon) {
		level.iconSet = key.icon.set;
		if (key.icon.index !== undefined) level.iconId = key.icon.index;
	}
	return level;
}

/** The sort level a saved one stands for, on column (or row) `col`. */
export function keyOfLevel(workbook: Workbook, level: Level, col: number): SortKey {
	const { sortBy, style } = level;
	const key: SortKey = { col };
	if (level.descending) key.descending = true;
	if (sortBy && sortBy !== 'value') key.sortOn = sortBy;
	if (level.customList) key.customList = level.customList.split(',');
	if (sortBy === 'cellColor' || sortBy === 'fontColor') {
		const saved = sortBy === 'fontColor' ? style?.font?.color : SOLID(style?.fill);
		const color = resolveColor(saved, workbook.theme)?.toUpperCase();
		if (color) key.color = color;
	}
	if (sortBy === 'icon' && level.iconSet !== undefined)
		key.icon = {
			set: level.iconSet,
			...(level.iconId !== undefined ? { index: level.iconId } : {}),
		};
	return key;
}

/** Adds the workbook and, for colour and icon levels, the conditional-format output. */
export function resolveSortOptions(
	ctx: EditContext,
	s: number,
	keys: SortKey[],
	options: SortOptions,
): SortOptions {
	const sheet = sheetAt(ctx.workbook, s);
	const resolved: SortOptions = { ...options, workbook: ctx.workbook };
	const needsFormats = keys.some((k) => k.sortOn && k.sortOn !== 'value');
	if (needsFormats && shownConditionalFormats(sheet).length) {
		try {
			const cf = createConditionalFormatEvaluator(ctx.workbook, s, (formula, at) =>
				ctx.calc.evaluate(formula, at),
			);
			resolved.formatAt = (row, col) => cf.at(row, col);
		} catch {
			// Colour and icon levels then see the static formatting only.
		}
	}
	return resolved;
}
