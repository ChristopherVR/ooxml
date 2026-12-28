import { attribute, child, children } from './sheet';
import { preparePageCellChange } from './edit-page-dependencies';
import { uniqueFormattingCells } from './edit-style-admission';
import { executableCellFormula } from './cell-formula';
import { analyzeVisioFormula, evaluateVisioFormula, visioFormulaCachedValue } from './formula';
import { formulaTakesValue, replaceableCell } from './edit-geometry-admission';
import { loadOnDemand } from './load-on-demand';
import { setCell } from './edit-geometry-cells';
import { fail } from './package-common';
import type { VisioPackage } from './package';
import type { VisioPageSizeEdit } from './edit-commands';

/** Whether the value follows other cells, or a function that is not computed here. */
export function dependentPageSetting(node: Element | undefined): boolean {
	const formula = executableCellFormula(attribute(node, 'F'));
	if (!formula) return false;
	const analysis = analyzeVisioFormula(formula, { qualified: true });
	return analysis.dynamic || !!analysis.references.length || !!analysis.unsupportedFunctions.length;
}

/**
 * An explicit numeric page setting without inheritance or error. A setting that is only read must
 * be a proven constant. One the edit writes (`replaced`) may have a formula that reads other cells:
 * as in Visio, the new value replaces it unless `GUARD` holds it (`replaceableCell`).
 */
export function pageSettingConstant(
	node: Element | undefined,
	length: boolean,
	replaced = false,
): number {
	if (!node || node.hasAttribute('E') || attribute(node, 'F') === 'Inh')
		fail('EDIT_UNSUPPORTED_PAGE_SIZE', 'A valid explicit page size or mode cache is required.');
	const value = visioFormulaCachedValue(attribute(node, 'V') ?? '', attribute(node, 'U'));
	if (
		!Number.isFinite(value.value) ||
		!['scalar', ...(length ? ['length'] : [])].includes(value.unit)
	)
		fail('EDIT_UNSUPPORTED_PAGE_SIZE', 'Page size or mode has incompatible units.');
	if (replaced) {
		// `planPageSettings` writes into a formula that takes the value.
		if (formulaTakesValue(node)) return value.value;
		replaceableCell(node);
		if (dependentPageSetting(node)) return value.value;
	}
	const formula = executableCellFormula(attribute(node, 'F'));
	if (formula) {
		const analysis = analyzeVisioFormula(formula);
		if (
			analysis.guarded ||
			analysis.dynamic ||
			analysis.references.length ||
			analysis.unsupportedFunctions.length
		)
			fail('EDIT_PROTECTED_CELL', 'Protected or dependent page settings cannot be overwritten.');
		const result = evaluateVisioFormula(formula, () =>
			fail('EDIT_PROTECTED_CELL', 'Unsupported page dependency.'),
		);
		if (
			result.value !== value.value ||
			!['scalar', ...(length ? ['length'] : [])].includes(result.unit)
		)
			fail('EDIT_PROTECTED_CELL', 'Page setting formula cache cannot be proven.');
	}
	return value.value;
}

/**
 * How page settings are written: a plain value in the place of any formula, or into a `BOUND` or
 * `SETATREF` that takes it. `names` are the cells that change, which a redirect adds to.
 */
export async function planPageSettings(
	sheet: Element,
	cells: ReadonlyMap<string, Element>,
	settings: readonly (readonly [name: string, value: number, length: boolean])[],
): Promise<{
	names: string[];
	/** Writes the values and runs `refresh`, which reads them as constants. */
	write: (refresh: () => void, plain?: (name: string, length: boolean) => void) => void;
}> {
	const demand = settings.some(([name]) => formulaTakesValue(cells.get(name)))
		? await loadOnDemand()
		: undefined;
	const planned = settings.map(([name, value, length]) =>
		demand?.visioSettingWrites(sheet, name, cells.get(name), {
			value: String(value),
			unit: length ? 'IN' : undefined,
		}),
	);
	const settled = demand?.settleSettingWrites(planned.flatMap((plan) => (plan ? [plan] : [])));
	const plans = settings.map(([name, value, length], index) => ({
		name,
		value,
		length,
		taken: planned[index] && settled?.shift(),
	}));
	return {
		names: plans.flatMap(({ name, taken }) => taken?.map((write) => write.name) ?? [name]),
		write: (refresh, plain) => {
			for (const { name, value, length, taken } of plans)
				if (taken)
					demand!.applySettingWrites(
						taken.map((write) => ({ ...write, values: { ...write.values, F: null } })),
					);
				else {
					setCell(sheet, name, value);
					plain?.(name, length);
				}
			refresh();
			for (const { taken } of plans) if (taken) demand!.applySettingWrites(taken);
		},
	};
}

/** Set physical dimensions and explicit fixed/custom mode, preserving shapes and printer settings. */
export async function setVisioPageSize(
	pkg: VisioPackage,
	pagesPart: string,
	pages: Element,
	pagePaths: ReadonlyMap<string, string>,
	dirty: Map<string, Element>,
	command: VisioPageSizeEdit,
	check: () => void,
): Promise<void> {
	const page = children(pages, 'Page').find((node) => attribute(node, 'ID') === command.pageId);
	if (!page) fail('EDIT_TARGET_NOT_FOUND', 'Page does not exist.');
	if (children(page, 'PageSheet').length !== 1)
		fail('EDIT_UNSUPPORTED_PAGE_SIZE', 'One explicit PageSheet is required.');
	const sheet = child(page, 'PageSheet')!,
		cells = uniqueFormattingCells(sheet);
	for (const name of [
		'PageWidth',
		'PageHeight',
		'PageScale',
		'DrawingScale',
		'DrawingSizeType',
		'DrawingResizeType',
	])
		if (
			!cells.has(name) &&
			[...cells.keys()].some((key) => key.toLowerCase() === name.toLowerCase())
		)
			fail('EDIT_AMBIGUOUS_CELL', 'Page settings require canonical cell names.');
	const pageScale = pageSettingConstant(cells.get('PageScale'), true),
		drawingScale = pageSettingConstant(cells.get('DrawingScale'), true);
	if (pageScale <= 0 || drawingScale <= 0)
		fail('EDIT_UNSUPPORTED_PAGE_SIZE', 'Page and drawing scales must be positive.');
	const width = pageSettingConstant(cells.get('PageWidth'), true, true),
		height = pageSettingConstant(cells.get('PageHeight'), true, true);
	const size = pageSettingConstant(cells.get('DrawingSizeType'), false, true);
	const resize = cells.has('DrawingResizeType')
		? pageSettingConstant(cells.get('DrawingResizeType'), false, true)
		: undefined;
	if (
		width <= 0 ||
		height <= 0 ||
		![0, 1, 2, 3, 4].includes(size) ||
		(resize !== undefined && ![0, 1, 2].includes(resize))
	)
		fail('EDIT_UNSUPPORTED_PAGE_SIZE', 'Page dimensions or size modes are unsupported.');
	const targetWidth =
			command.width === width * (pageScale / drawingScale)
				? width
				: (command.width * drawingScale) / pageScale,
		targetHeight =
			command.height === height * (pageScale / drawingScale)
				? height
				: (command.height * drawingScale) / pageScale;
	if (
		![targetWidth, targetHeight].every(
			(value) => Number.isFinite(value) && value > 0 && value <= 1e6,
		)
	)
		fail('INVALID_PAGE_SIZE', 'Converted drawing-page dimensions exceed limits.');
	const values = new Map([
		['PageWidth', targetWidth],
		['PageHeight', targetHeight],
		['DrawingSizeType', 3],
		['DrawingResizeType', 0],
	]);
	const current = new Map([
		['PageWidth', width],
		['PageHeight', height],
		['DrawingSizeType', size],
		['DrawingResizeType', resize],
	]);
	// The command sets the size itself, so a setting that followed other cells stops doing so.
	const changed = [...values.keys()].filter(
		(name) => current.get(name) !== values.get(name) || dependentPageSetting(cells.get(name)),
	);
	if (!changed.length) return;
	const plan = await planPageSettings(
		sheet,
		cells,
		changed.map((name) => [name, values.get(name)!, name.startsWith('Page')]),
	);
	const refresh = await preparePageCellChange(
		pkg,
		pagesPart,
		pages,
		pagePaths,
		dirty,
		command.pageId,
		plan.names,
		check,
	);
	plan.write(refresh);
	dirty.set(pagesPart, pages);
}
