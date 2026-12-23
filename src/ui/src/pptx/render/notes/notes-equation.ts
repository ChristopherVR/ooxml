/**
 * An equation as the rich notes editor shows it: its maths, as one locked piece among the runs.
 * It reads back as the segment it was seeded from, so nothing of the equation is in the DOM.
 *
 * @module render/notes/notes-equation
 */
import type { TextSegment } from 'ooxml-core/pptx';

import { runEquationMathMl } from '../text-run-meta';

/**
 * The equation's sanitised MathML; `''` when it converts to nothing a reader could see, so the
 * editor shows its placeholder text instead. It may come from the file or from a co-author.
 */
export function notesEquationMarkup({ equationXml: xml }: TextSegment): string {
	if (!xml) {
		return '';
	}
	try {
		const markup = runEquationMathMl({ xml });
		return /<math[\s>]/iu.test(markup) && />[^<\s]/u.test(markup) ? markup : '';
	} catch {
		// Nested too deeply to convert, or not an equation at all.
		return '';
	}
}
