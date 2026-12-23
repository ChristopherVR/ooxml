import { notesSegmentsToSpans, PRESENTER_RAIL_LABEL_KEYS } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';

import type { Translator } from '../i18n';

/**
 * Paint a slide's speaker notes into `body`: the rich segments with their run
 * styles, then the plain text, then the "no notes" placeholder. Shared by the
 * split-screen console's rail and the phone console.
 *
 * @module viewer/presenter/presenter-notes
 */
export function paintPresenterNotes(
	doc: Document,
	t: Translator,
	body: HTMLElement,
	slide: PptxSlide | undefined,
): void {
	body.replaceChildren();
	const segments = slide?.notesSegments;
	if (segments?.length) {
		for (const span of notesSegmentsToSpans(segments)) {
			if (span.kind === 'break') {
				body.append(doc.createElement('br'));
				continue;
			}
			const node = doc.createElement('span');
			if (span.mathMl) {
				// Sanitised MathML from the shared spec.
				node.innerHTML = span.mathMl;
			} else {
				node.textContent = span.text;
			}
			Object.assign(node.style, span.style);
			body.append(node);
		}
		return;
	}
	const plain = slide?.notes?.trim();
	if (plain) {
		body.textContent = plain;
		return;
	}
	const placeholder = doc.createElement('em');
	placeholder.className = 'pptxv-presenter-empty';
	placeholder.textContent = t(PRESENTER_RAIL_LABEL_KEYS.noNotes);
	body.append(placeholder);
}
