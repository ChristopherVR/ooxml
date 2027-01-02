import {
	visioDateCacheSerialForFormula,
	visioDateCacheText,
	visioIsoDateSerial,
} from './date-cache';
import { createVisioPlainCells, type VisioPlainCells } from './edit-recalculate-plain';
import { createVisioCellEvaluator, reportStaleFormula } from './edit-recalculate-values';
import { children, attribute } from './sheet';
import { fail } from './package-common';
import {
	analyzeVisioFormula,
	visioFormulaCachedValue,
	VisioFormulaError,
	type VisioFormulaValue,
} from './formula';
import { savedPlainValue } from './formula-plain';
import { plainShapeText } from './edit-recalculate-text';
import { VisioPackageError } from './package-common';
import { namesOtherSheet, visioRecalculationContext } from './edit-recalculate-context';
import type { VisioCellIndex } from './edit-cell-index';
import { reachableRoots } from './edit-recalculate-reach';
import {
	indexCells,
	key,
	parseKey,
	bound,
	sameMeasure,
	type VisioCellKey,
	type VisioRecalculationOptions,
} from './edit-recalculate-index';
export type { VisioCellKey, VisioRecalculationOptions } from './edit-recalculate-index';

/** The cells of every sheet an edit of `changed` can reach, and those it reads. */
export function indexReachedCells(
	roots: ReadonlyMap<string, Element>,
	changed: readonly VisioCellKey[],
	options: VisioRecalculationOptions,
) {
	// Cells depend only on cells of their own page (every key carries its page), so the
	// recalculation reads just the pages the edit touches; the other pages cannot be reached.
	const context = options.context ?? visioRecalculationContext(roots);
	const { roots: reached, loose } = reachableRoots(roots, changed, context, options.check);
	const cells = indexCells(reached, {
		scope: 'affected',
		storedSheets: true,
		follow: true,
		looseFormulas: loose,
		...(context ? { context } : {}),
		...options,
	});
	return { cells, context, loose };
}

/** `seeds` and every cell whose formula names one of them, directly or through other cells. */
export function dependentCells(
	cells: VisioCellIndex,
	seeds: Iterable<string>,
	options: VisioRecalculationOptions,
): Set<string> {
	const readers = cells.readers();
	const affected = new Set(seeds);
	const maxAffected = bound(options.maxAffectedCells, 100_000);
	// A set visits what is added to it while it is walked.
	for (const id of affected) {
		options.check?.();
		for (const reader of readers(id))
			if (!options.followers?.has(cells.get(reader)?.node as Element)) affected.add(reader);
		if (affected.size > maxAffected)
			fail('LIMIT_FORMULA_AFFECTED', 'Affected ShapeSheet cell limit exceeded.');
	}
	return affected;
}

/** Compute first, write caches only after the entire affected closure succeeds. F and U remain untouched. */
export function recalculateVisioCells(
	roots: ReadonlyMap<string, Element>,
	changed: readonly VisioCellKey[],
	options: VisioRecalculationOptions = {},
): readonly string[] {
	const { cells, context, loose } = indexReachedCells(roots, changed, options);
	const seeds = changed.map(key);
	// A formula that may read cells it does not name is reached by every edit on its page.
	const editedPages = new Set(changed.map((cell) => cell.pageId));
	for (const [id, item] of cells.reading())
		if (
			(item.opaque &&
				// A page that reads the edited set is treated like an edited page; a page that is only
				// read is reached only by a formula that names another page or the document.
				(!loose.has(item.pageId) ||
					editedPages.has(item.pageId) ||
					namesOtherSheet(item.node?.getAttribute('F') ?? null))) ||
			item.crossUnresolved
		)
			seeds.push(id);
	const affected = dependentCells(cells, seeds, options);
	const unproven = new Set<string>();
	let plain: VisioPlainCells | undefined;
	const settings: VisioRecalculationOptions = {
		follow: true,
		affected,
		unproven,
		textOf: (pageId, shapeId) => plainShapeText(roots.get(pageId), shapeId),
		cellText: (id) => plain?.text(id),
		...options,
	};
	const evaluate = createVisioCellEvaluator(cells, settings);
	plain = createVisioPlainCells(cells, evaluate, context, settings);
	const values = new Map<string, VisioFormulaValue>();
	/** New text and colours by cell. */
	const plains = new Map<string, string>();
	const dateCaches = new Map<string, string>();
	for (const id of affected) {
		// The edited text is an input, not a cell with a formula or a cache.
		if (!cells.has(id) && id.endsWith('\0thetext')) continue;
		const held = cells.get(id);
		if (held?.formula && !held.unsafe && savedPlainValue(held.node)) {
			try {
				plains.set(id, plain.value(id)!.value);
			} catch (error) {
				if (!(error instanceof VisioFormulaError)) throw error;
				if (!settings.follow)
					fail(
						'EDIT_UNSUPPORTED_DEPENDENCY',
						`Affected formula cannot be evaluated: ${error.message}`,
					);
				reportStaleFormula(held, settings);
			}
			continue;
		}
		// A cell whose formula cannot run keeps its cache; evaluating it only reports it.
		if (cells.get(id)?.keepCache && (options.follow ?? true)) {
			try {
				evaluate(id);
			} catch {
				// A cache that is not a number is left as it is.
			}
			continue;
		}
		try {
			const value = evaluate(id);
			values.set(id, value);
			const item = cells.get(id);
			const node = item?.node;
			if (item?.formula && node?.getAttribute('U')?.toUpperCase() === 'DATE') {
				const serial = visioDateCacheSerialForFormula(item.formula, value.value);
				const old = node.getAttribute('V');
				if (old !== null && visioIsoDateSerial(old) === serial) {
					dateCaches.set(id, old);
				} else {
					const cache = visioDateCacheText(serial);
					if (cache === undefined)
						fail('EDIT_FORMULA_VALUE', 'Affected DATE cache is outside the supported range.');
					dateCaches.set(id, cache);
				}
			}
		} catch (error) {
			if (
				options.cycles !== 'keep' ||
				!(error instanceof VisioPackageError) ||
				error.code !== 'EDIT_FORMULA_CYCLE'
			)
				throw error;
			const cyclic = cells.get(id)!;
			options.diagnostics?.push({
				code: 'FORMULA_CYCLE',
				message: `Kept the cached value of ${cyclic.cell} on shape ${cyclic.shapeId || 'page'} (page ${cyclic.pageId}): it is part of, or depends on, a dependency cycle.`,
			});
		}
	}
	for (const [id, expected] of options.expected ?? []) {
		const item = cells.get(id);
		const value = !item
			? 0
			: affected.has(id) || !item.node
				? evaluate(id).value
				: Number(attribute(item.node, 'V'));
		if (unproven.has(id) || (expected !== undefined && !sameMeasure(value, expected)))
			fail(
				'EDIT_UNSUPPORTED_DEPENDENCY',
				'Dependent formulas would violate the requested geometry, or cannot be proven to keep it.',
			);
	}
	if (options.retainFields)
		for (const [id, { value }] of values) {
			const item = cells.get(id);
			if (/^Field\./i.test(item?.cell ?? '') && Number(attribute(item!.node, 'V')) !== value)
				fail(
					'UNSUPPORTED_GEOMETRY_EDIT',
					'Affected text fields need native display-cache regeneration.',
				);
		}
	const pages = new Set<string>();
	for (const [id, value] of plains) {
		const item = cells.get(id)!;
		if (attribute(item.node, 'V') === value) continue;
		// The text on the drawing holds what its fields show, which is not written again.
		if (/^Field\./i.test(item.cell))
			fail(
				'UNSUPPORTED_GEOMETRY_EDIT',
				'Affected text fields need native display-cache regeneration.',
			);
		item.node!.setAttribute('V', value);
		if (item.stored) context?.dirtySheets.add(item.stored);
		else pages.add(item.pageId);
	}
	for (const id of affected) {
		const item = cells.get(id);
		if (item?.node && item.formula && values.has(id)) {
			const result = values.get(id)!.value;
			const old = item.node.getAttribute('V');
			const value = dateCaches.get(id) ?? String(result);

			if (item.stored) {
				// The page and document sheets are saved with their own parts, not as a page.
				if (old === value || (old !== null && old.trim() !== '' && Number(old) === result))
					continue;
				item.node.setAttribute('V', value);
				context?.dirtySheets.add(item.stored);
			} else if (old !== value) {
				item.node.setAttribute('V', value);
				pages.add(item.pageId);
			}
		}
	}
	return [...pages];
}

/**
 * Retained cells must not refer to a removed sheet. Selected owners disappear together. With
 * `freeze`, a retained cell that reads a removed sheet is instead returned to be frozen: Visio
 * replaces the formula of such a cell by its last result as a constant (`Sheet.2!Width*0.25`
 * becomes `0.5 in`; evidence/native-delete-error-2026-10-29.json) and does not recompute it.
 * Only a plain evaluable cell qualifies; a protected, error-valued or unanalysable one refuses.
 */
export function assertVisioShapesUnreferenced(
	roots: ReadonlyMap<string, Element>,
	removed: ReadonlyMap<string, ReadonlySet<string>>,
	options: VisioRecalculationOptions & { freeze?: boolean } = {},
): Element[] {
	const cells = indexCells(roots, { scope: 'affected', storedSheets: true, ...options });
	const frozen: Element[] = [];
	for (const cell of cells.reading().values()) {
		options.check?.();
		if (cell.opaque && removed.has(cell.pageId) && !removed.get(cell.pageId)!.has(cell.shapeId))
			fail(
				'EDIT_REFERENCED_DELETE',
				`${cell.cell} on shape ${cell.shapeId || 'page'} may read the removed shape through a dynamic dependency.`,
			);
		if (removed.get(cell.pageId)?.has(cell.shapeId)) continue;
		if (
			cell.dependencies.some((id) => {
				const [depPage, depShape] = parseKey(id);
				return removed.get(depPage)?.has(depShape) ?? false;
			})
		) {
			if (
				!options.freeze ||
				!cell.node ||
				!cell.formula ||
				cell.unsafe ||
				cell.node.hasAttribute('E') ||
				analyzeVisioFormula(cell.formula, { literalIndirect: true }).guarded ||
				!Number.isFinite(
					visioFormulaCachedValue(
						cell.node.getAttribute('V') ?? '',
						cell.node.getAttribute('U') ?? undefined,
					).value,
				)
			)
				fail('EDIT_REFERENCED_DELETE', 'Shape is referenced by a ShapeSheet formula.');
			frozen.push(cell.node);
		}
	}
	for (const [pageId, ids] of removed)
		for (const connections of children(roots.get(pageId), 'Connects'))
			for (const connection of children(connections, 'Connect')) {
				options.check?.();
				if (['FromSheet', 'ToSheet'].some((name) => ids.has(attribute(connection, name) ?? '')))
					fail('EDIT_REFERENCED_DELETE', 'Shape participates in a Connect record.');
			}
	return frozen;
}

/** Make the cells returned by `assertVisioShapesUnreferenced` constants holding their last result. */
export const freezeVisioCells = (nodes: readonly Element[]): void => {
	for (const node of nodes) node.removeAttribute('F');
};

/** Scalar deletion retains its existing reference policy. */
export function assertVisioShapeUnreferenced(
	roots: ReadonlyMap<string, Element>,
	pageId: string,
	shapeId: string,
	options: VisioRecalculationOptions & { freeze?: boolean } = {},
): Element[] {
	return assertVisioShapesUnreferenced(roots, new Map([[pageId, new Set([shapeId])]]), options);
}

/** Static transitive proof for admission of dimension-dependent absolute geometry. */
export function visioCellDependsOn(
	roots: ReadonlyMap<string, Element>,
	source: VisioCellKey,
	targets: readonly VisioCellKey[],
	options: VisioRecalculationOptions = {},
): boolean {
	return createVisioDependencyQuery(roots, options)(source, targets);
}

/** Whether a cell can be proven to read one of the targets, on an index that is built once. */
export interface VisioDependencyQuery {
	(source: VisioCellKey, targets: readonly VisioCellKey[]): boolean;
	/**
	 * The sheets (`pageId\0shapeId`) with a target or a cell that may read one: the answer for a
	 * cell of any other sheet is no.
	 */
	readingSheets(targets: readonly VisioCellKey[]): ReadonlySet<string>;
}

/** Reuse a bounded index for package admission instead of rebuilding it per reference. */
export function createVisioDependencyQuery(
	roots: ReadonlyMap<string, Element>,
	options: VisioRecalculationOptions = {},
	replaced = false,
): VisioDependencyQuery {
	const cells = indexCells(roots, { scope: 'affected', storedSheets: true, ...options });
	const maxSteps = bound(options.maxSteps, 100_000);
	let lastTargets: readonly VisioCellKey[] | undefined;
	let lastWanted: Set<string> | undefined;
	const readingSheets = (targets: readonly VisioCellKey[]): ReadonlySet<string> => {
		const readers = cells.readers();
		const reached = new Set(targets.map(key));
		const sheets = new Set<string>();
		// A set visits what is added to it while it is walked.
		for (const id of reached) {
			options.check?.();
			sheets.add(id.slice(0, id.lastIndexOf('\0')));
			for (const reader of readers(id)) reached.add(reader);
		}
		return sheets;
	};
	const depends = (source: VisioCellKey, targets: readonly VisioCellKey[]): boolean => {
		options.check?.();
		const startId = key(source);
		const startItem = cells.get(startId);
		if (!startItem || startItem.unsafe || startItem.node?.hasAttribute('E')) return false;
		if (!targets.length) return false;
		let wanted: Set<string>;
		if (targets === lastTargets && lastWanted) {
			wanted = lastWanted;
		} else {
			wanted = new Set(targets.map(key));
			lastTargets = targets;
			lastWanted = wanted;
		}
		if (
			startItem.formula &&
			analyzeVisioFormula(startItem.formula, { literalIndirect: true }).unsupportedFunctions.length
		)
			return false;
		if (wanted.has(startId)) return true;
		if (!startItem.dependencies.length) return false;
		const seen = new Set<string>([startId]);
		const pending = [...startItem.dependencies];
		let found = false;
		while (pending.length) {
			options.check?.();
			const id = pending.pop()!;
			if (seen.has(id)) continue;
			seen.add(id);
			if (seen.size > maxSteps) fail('LIMIT_FORMULA_STEPS', 'Dependency analysis limit exceeded.');
			const item = cells.get(id);
			// A cell the edit replaces counts as reached, whatever its formula is.
			if (replaced && wanted.has(id) && item?.formula && !item.node?.hasAttribute('E')) {
				found = true;
				continue;
			}
			if (!item || item.unsafe || item.node?.hasAttribute('E')) return false;
			if (
				item.formula &&
				analyzeVisioFormula(item.formula, { literalIndirect: true }).unsupportedFunctions.length
			)
				return false;
			if (wanted.has(id)) found = true;
			else pending.push(...item.dependencies);
		}
		return found;
	};
	return Object.assign(depends, { readingSheets });
}
