/**
 * Speaker notes that are typed but not reported to the editor yet: the last words before a pause,
 * plain text until the field is left, and a word an input method is still composing. A save takes
 * them along without committing them, as it does for text typed in a text box.
 *
 * A field is found through the slide it shows, the very object in the editor's deck, so two viewers
 * on a page with the same presentation never mix.
 *
 * @module render/notes/pending-notes
 */
import { markSlideOrigin, slideOrigin } from 'ooxml-core/pptx';
import type { PptxSlide, TextSegment } from 'ooxml-core/pptx';

/** A notes field with what it holds for `slide` beyond that slide's own notes. */
export interface PendingNotesSource {
	pending(slide: PptxSlide): { text: string; segments: TextSegment[] } | undefined;
}

const sources = new WeakMap<PptxSlide, Set<PendingNotesSource>>();
const roomSlides = new WeakMap<object, Map<string, PptxSlide>>();

/** `source` shows the notes of `slide` now. */
export function showsNotesOf(slide: PptxSlide, source: PendingNotesSource): void {
	const known = sources.get(slide);
	if (known) {
		known.add(source);
	} else {
		sources.set(slide, new Set([source]));
	}
}

function hasPendingNotes(slide: PptxSlide): boolean {
	const shown = slideOrigin(slide) ?? slide;
	for (const source of sources.get(shown) ?? []) {
		if (source.pending(shown)) return true;
	}
	return false;
}

/** Remember the viewer slides associated with a collaboration `doc` so room write-back finds pending notes. */
export function rememberRoomSlides(doc: object, slides: readonly PptxSlide[]): void {
	let byId = roomSlides.get(doc);
	if (!byId) {
		byId = new Map();
		roomSlides.set(doc, byId);
	}
	for (const slide of slides) {
		const existing = byId.get(slide.id);
		if (existing && existing !== slide && hasPendingNotes(existing)) continue;
		byId.set(slide.id, slide);
	}
}

/** The slides to save, each with the notes still being typed on it; `slides` when there are none. */
export function withPendingNotes(slides: PptxSlide[], roomDoc?: object): PptxSlide[] {
	const byId = roomDoc ? roomSlides.get(roomDoc) : undefined;
	let changed = false;
	const next = slides.map((slide) => {
		const direct = slideOrigin(slide) ?? slide;
		const fallback = byId?.get(slide.id);
		const candidates =
			fallback && fallback !== direct ? [direct, slideOrigin(fallback) ?? fallback] : [direct];
		for (const shown of candidates) {
			for (const source of sources.get(shown) ?? []) {
				const edit = source.pending(shown);
				if (edit) {
					changed = true;
					const notesSegments = edit.segments.length > 0 ? edit.segments : undefined;
					return markSlideOrigin({ ...slide, notes: edit.text, notesSegments }, slide);
				}
			}
		}
		return slide;
	});
	return changed ? next : slides;
}
