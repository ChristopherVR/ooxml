import { pendingSlidesIntact } from 'ooxml-ui/pptx';

import type { Store, ViewerState } from '../state';
import type { EditorOps } from './editor-operations';

export interface SlidePatchDeps {
	store: Store<ViewerState>;
	ops: Pick<EditorOps, 'pushHistory' | 'commitChange'>;
}

/**
 * Write a slide edit as one undo step; answers whether it landed. While a deck still parses the
 * store refuses an edit of a slide that is not there yet (and says so on screen). Such an edit is
 * no step, so Undo has nothing empty to take back and Redo stays.
 */
export function commitSlidePatch(
	{ store, ops }: SlidePatchDeps,
	patch: Partial<ViewerState>,
	label?: string,
): boolean {
	const lands = !patch.slides || pendingSlidesIntact(patch.slides);
	if (lands) {
		ops.pushHistory(label);
	}
	store.set(patch);
	if (lands) {
		ops.commitChange();
	}
	return lands;
}
