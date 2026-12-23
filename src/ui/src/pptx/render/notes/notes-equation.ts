/**
 * An equation as everything that shows the speaker notes draws it: its maths, in the run's place.
 * The rich notes editor shows it as one locked piece, which reads back as the segment it was
 * seeded from, so nothing of the equation is in the DOM.
 *
 * @module render/notes/notes-equation
 */
import type { PptxSlide, TextSegment } from 'ooxml-core/pptx';

import { runEquationMathMl } from '../text-run-meta';
import { escapeHtml, segmentsToPlainText } from './notes-utils';

/** An equation is replaced, never changed, so what it is drawn as is worked out once. */
const drawn = new WeakMap<object, string>();

/**
 * The equation's sanitised MathML; `''` when it converts to nothing a reader could see, so its
 * placeholder text is shown instead. It may come from the file or from a co-author.
 */
export function notesEquationMarkup({ equationXml: xml }: TextSegment): string {
	if (!xml) {
		return '';
	}
	let markup = drawn.get(xml);
	if (markup === undefined) {
		markup = mathMarkup(xml);
		drawn.set(xml, markup);
	}
	return markup;
}

function mathMarkup(xml: NonNullable<TextSegment['equationXml']>): string {
	try {
		const markup = runEquationMathMl({ xml });
		return /<math[\s>]/iu.test(markup) && />[^<\s]/u.test(markup) ? markup : '';
	} catch {
		// Nested too deeply to convert, or not an equation at all.
		return '';
	}
}

/** Notes text as HTML: escaped, with its equations drawn. */
export function notesRunsMarkup(segments: readonly TextSegment[]): string {
	return segments
		.map((segment) =>
			segment.isParagraphBreak ? '\n' : notesEquationMarkup(segment) || escapeHtml(segment.text),
		)
		.join('');
}

/** A slide's notes as a printed page shows them, for a block that keeps line breaks. */
export function notesTextMarkup(slide: Pick<PptxSlide, 'notes' | 'notesSegments'>): string {
	const { notes = '', notesSegments: segments = [] } = slide;
	// Notes changed as plain text only are no longer what their runs say.
	const inRuns =
		segments.some(({ equationXml }) => equationXml) &&
		segmentsToPlainText(segments).trim() === notes.trim();
	return (inRuns ? notesRunsMarkup(segments) : escapeHtml(notes)).trim();
}
