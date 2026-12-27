// What an edit does to a SmartArt graphic besides its change. Apart from `smart-art.ts`, whose
// diagram commands load on demand: a shared workbook applies a peer's edit without them.
import type { SmartArtObject } from '../model';
import { SMART_ART_NOTICES } from '../smart-art-notices';

/** Marks a diagram edited: its cached drawing is stale, so it is dropped (and on save). */
export function markEdited(object: SmartArtObject): void {
	delete object.diagram;
	delete object.cacheGenerated;
	if (!object.inserted) object.edited = true;
	object.notice = SMART_ART_NOTICES.edited;
	object.issues = object.issues.filter((issue) => !issue.code.startsWith('DIAGRAM_DRAWING'));
}
