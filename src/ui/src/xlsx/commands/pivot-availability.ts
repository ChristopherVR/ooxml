import { pivotTableAt, pivotUnsharedReason, type SkippedPivot } from 'ooxml-core/xlsx';
import { editing, target, type EditorContext } from 'ooxml-core/xlsx/ui';

const UNSHARED = {
	size: 'This PivotTable is too large to share. Stop sharing to edit it.',
	dateFilters:
		'This PivotTable has a timeline and a date filter on one field, so it is not shared. Stop sharing to edit it.',
} as const;

/** The PivotTable under the active cell, when no drawing is selected. */
export function selectedPivot(ctx: EditorContext) {
	if (ctx.selection.get().drawing !== undefined) return;
	const t = target(ctx);
	const pivot = t ? pivotTableAt(t.ws, t.active) : undefined;
	return t && pivot ? { t, pivot } : undefined;
}

/**
 * PivotTables are shared in collaboration, except one whose definition and cache are over the
 * room's size limit or that other releases cannot save: it stays on this window, so its edits wait
 * until sharing ends.
 */
function unsharedPivot(ctx: EditorContext): string | undefined {
	if (!ctx.collaborationActive?.()) return undefined;
	const pivot = selectedPivot(ctx)?.pivot;
	const reason = pivot && pivotUnsharedReason(pivot);
	return reason && UNSHARED[reason];
}

/** The PivotTables a Refresh All left as they were, for a message. */
export function skippedPivotsMessage(
	ctx: EditorContext,
	skipped: readonly SkippedPivot[],
): string | undefined {
	const first = skipped[0];
	if (!first) return undefined;
	const names = skipped.slice(0, 3).map(({ name }) => name);
	return ctx.t('Not refreshed: {names}. {reason}', {
		names: names.join(', ') + (skipped.length > names.length ? ', ...' : ''),
		reason: ctx.t(first.reason),
	});
}

export function assertPivotEditingAvailable(ctx: EditorContext): void {
	const reason = unsharedPivot(ctx);
	if (reason) throw new Error(reason);
}

export function pivotEditing(
	command: Omit<Parameters<typeof editing>[0], 'unavailable'> & { unavailable?: string },
) {
	return editing({
		...command,
		enabled: (ctx) => !unsharedPivot(ctx) && (command.enabled?.(ctx) ?? true),
		unavailable: (ctx) => unsharedPivot(ctx) ?? command.unavailable,
	});
}
