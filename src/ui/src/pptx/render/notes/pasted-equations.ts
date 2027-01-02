/**
 * Equations that reach a rich notes editor by a paste. The maths the editor shows is markup only,
 * so a piece copied from the notes of another slide, or before the editor was filled again, is
 * found by the random name it carries. The maths of a web page gets such a name when it is pasted
 * (`notes-equation-edit`); any other maths becomes text.
 *
 * @module render/notes/pasted-equations
 */
import type { TextSegment } from 'ooxml-core/pptx';
import { plainEquation } from 'ooxml-core/pptx';

/** How many shown equations can still be pasted; the oldest are forgotten first. */
const MAX_REMEMBERED = 64;

const shownEquations = new Map<string, TextSegment>();

/** Remember the equations among the `segments` an editor shows, which it names by `token`. */
export function rememberEquations(token: string, segments: readonly TextSegment[]): void {
	let added = 0;
	for (const [index, segment] of segments.entries()) {
		if (segment.equationXml) {
			shownEquations.set(`${token}:${index}`, segment);
			added += 1;
		}
	}
	for (const name of shownEquations.keys()) {
		// An editor can show more of them at once than are kept otherwise.
		if (shownEquations.size <= Math.max(MAX_REMEMBERED, added)) {
			return;
		}
		shownEquations.delete(name);
	}
}

/**
 * The equation a piece named `name` showed, without its format. Its markup goes to other notes,
 * perhaps those of another file, so it keeps only what is an equation: nothing that names a part.
 */
export function rememberedEquation(name: string | undefined): TextSegment | undefined {
	const shown = shownEquations.get(name ?? '');
	const equationXml = plainMarkup(shown?.equationXml);
	const equationSourceXml = plainMarkup(shown?.equationSourceXml);
	return shown && equationXml
		? { text: shown.text, style: {}, equationXml, ...(equationSourceXml && { equationSourceXml }) }
		: undefined;
}

const plainMarkup = (markup: TextSegment['equationXml']) =>
	plainEquation(markup) as typeof markup | undefined;

/** What a `<math>` element shows, as text: its numbers, names and operators with spaces between. */
export function mathText(math: Element): string {
	const pieces: string[] = [];
	const texts = math.ownerDocument.createTreeWalker(math, NodeFilter.SHOW_TEXT);
	while (texts.nextNode()) {
		const { parentElement, textContent } = texts.currentNode;
		if (parentElement?.closest('annotation, annotation-xml')) continue;
		const piece = textContent!.replace(/[\u2061-\u2064]/gu, '').trim();
		if (piece) pieces.push(piece);
	}
	return pieces.join(' ');
}

const isHidden = (node: Node): boolean =>
	node instanceof Element && node.getAttribute('aria-hidden') === 'true';

/**
 * The children of `parent` to read. A web page often holds a formula twice: as maths for a screen
 * reader, and beside it as the drawing one sees, which is hidden from it (KaTeX, MathJax). The
 * maths is read then, and not the drawing. A space between the two is part of neither, but one
 * between two formulas, or around the pair, stays.
 */
export function withoutDrawnMath(parent: Element): Node[] {
	const children = [...parent.childNodes];
	const read = children.filter((child) => !isHidden(child));
	const isMath = (child: Node) =>
		child instanceof Element
			? child.localName === 'math' || child.querySelector('math') !== null
			: !child.textContent?.trim();
	const formulas = read.filter((child) => child instanceof Element).length;
	const isDrawn = read.length < children.length && formulas > 0 && read.every(isMath);
	if (!isDrawn) return children;
	const isBetween = (child: Node) =>
		child instanceof Text && child.previousElementSibling && child.nextElementSibling;
	return formulas === 1 ? read.filter((child) => !isBetween(child)) : read;
}
