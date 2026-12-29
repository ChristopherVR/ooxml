/**
 * master-package-history.ts: a Slide Master view command as an undo step.
 *
 * Insert, Duplicate, Delete and Rename of a layout or master rebuild the package: the command
 * hands back another `PptxHandler` with the new parts, and the handler it replaces still holds the
 * old ones. So every binding records the handler it saves through (with the layout list built from
 * it) beside the masters in each undo step, and an undo or redo that crosses such a command takes
 * that handler, its masters and its layout list back. The next save then writes the parts the step
 * had, so a command that was already saved is written back too.
 *
 * @module render/master-package-history
 */
import type { PptxHandler, PptxLayoutOption, PptxSlideMaster } from 'ooxml-core/pptx';

/** The package an undo step was recorded on. */
export interface MasterPackage {
	readonly handler: PptxHandler;
	/** The Home > Layout list, for a binding that keeps it apart from the masters. */
	readonly layoutOptions?: PptxLayoutOption[] | undefined;
}

/** The part of an undo or redo step that says which layouts and masters exist. */
export interface MasterPackageStep {
	readonly masterPackage?: MasterPackage | undefined;
	readonly slideMasters?: readonly PptxSlideMaster[] | undefined;
}

/** What an undo step records of the package; nothing while no deck is open. */
export function historyPackage(
	handler: PptxHandler | null | undefined,
	layoutOptions?: PptxLayoutOption[],
): MasterPackage | undefined {
	return handler ? { handler, ...(layoutOptions ? { layoutOptions } : {}) } : undefined;
}

/**
 * The package, masters and layout list an undo or redo from `current` to `target` has to put back,
 * or `undefined` when both were recorded on the same package (the masters' shapes and backgrounds
 * are then restored by `restoreSlideMasters`).
 */
export function crossedMasterPackage(
	current: MasterPackageStep,
	target: MasterPackageStep,
): (MasterPackage & { readonly slideMasters: PptxSlideMaster[] }) | undefined {
	const from = current.masterPackage;
	const to = target.masterPackage;
	if (!from || !to || from.handler === to.handler || !target.slideMasters) {
		return undefined;
	}
	return { ...to, slideMasters: [...target.slideMasters] };
}

/**
 * `target` kept inside `masters`: an undo can take away the master or layout the Slide Master view
 * has selected. The same object when it is still there.
 */
export function clampMasterViewTarget<
	T extends { readonly masterIndex: number; readonly layoutIndex: number | null },
>(masters: readonly PptxSlideMaster[], target: T): T {
	const masterIndex = Math.max(0, Math.min(target.masterIndex, masters.length - 1));
	const layouts = masters[masterIndex]?.layouts?.length ?? 0;
	const layoutIndex =
		target.layoutIndex === null || layouts === 0 || masterIndex !== target.masterIndex
			? null
			: Math.min(target.layoutIndex, layouts - 1);
	return masterIndex === target.masterIndex && layoutIndex === target.layoutIndex
		? target
		: { ...target, masterIndex, layoutIndex };
}
