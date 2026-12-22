import { pivotTableAt, pivotUnsharedMessage, type SkippedPivot } from 'ooxml-core/xlsx';
import { editing, target, type EditorContext } from 'ooxml-core/xlsx/ui';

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
	return pivot && pivotUnsharedMessage(pivot);
}

/** Why a timeline connected to `reports` cannot filter them now: one of them is not shared. */
export function unsharedReport(
	ctx: EditorContext,
	reports: readonly { tabId: number; name: string }[],
): string | undefined {
	if (!ctx.collaborationActive?.()) return undefined;
	for (const { tabId, name } of reports) {
		const sheet = ctx.workbook()?.sheets.find((entry) => entry.sheetId === tabId);
		const pivot = sheet?.pivotTables?.find((entry) => entry.name === name);
		const reason = pivot && pivotUnsharedMessage(pivot);
		if (reason) return reason;
	}
	return undefined;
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
