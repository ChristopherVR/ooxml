/**
 * Small caps in an editable DOM (the inline text and list editors), loaded on demand by
 * `small-caps-editor`: a small-caps run's span holds its text as nested part spans, each lowercase
 * part as capitals at PowerPoint's size, so editing shows the text as view mode draws it. The text
 * content stays the source text, which is what every editor reads back. Typing changes which
 * letters are lowercase, so an editor surface re-splits the runs it holds on input and puts the
 * caret back on the same character.
 *
 * It imports nothing at run time: what it draws with comes from the caller (`SmallCapsTools`),
 * so the view's text code stays in the view's chunk.
 *
 * @module render/small-caps-dom
 */
import type { TextSegment } from 'ooxml-core/pptx';

import type { SmallCapsTools } from './small-caps-editor';
import type { RunFontSpec } from './text-metric-tracking';
import type { RunStyle } from './text-run-style';

/** The parts of a run's current text, as view mode nests them (`nestSmallCaps`). */
type SmallCapsParts = (text: string) => { text: string; style?: RunStyle }[];

const cssName = (key: string) =>
	key.startsWith('--') ? key : key.replace(/[A-Z]/g, (char) => `-${char.toLowerCase()}`);

/** What each run span is drawn from, and the text it was last drawn with. */
const runs = new WeakMap<
	HTMLElement,
	{ parts: SmallCapsParts; partAttribute: string; text?: string }
>();

function render(span: HTMLElement): void {
	const run = runs.get(span)!;
	const text = span.textContent ?? '';
	const caret = caretOffset(span);
	span.replaceChildren(
		...run.parts(text).map((part) => {
			const element = span.ownerDocument.createElement('span');
			// Only a lowercase part has a size of its own.
			element.setAttribute(run.partAttribute, part.style?.fontSize ? 'small' : '');
			for (const [key, value] of Object.entries(part.style ?? {})) {
				element.style.setProperty(cssName(key), String(value));
			}
			element.textContent = part.text;
			return element;
		}),
	);
	run.text = text;
	if (caret !== undefined) {
		placeCaret(span, caret);
	}
}

/**
 * Draw an editor run `span` (styled as the run, holding its text) in small caps as view mode
 * nests it (its strike one line over the run, or on each part), and re-split it whenever
 * `surface` (else the span's editable ancestor) is typed into (not mid-composition).
 */
export function fillSmallCapsRun(
	span: HTMLElement,
	font: RunFontSpec,
	segmentStyle: TextSegment['style'],
	surface: HTMLElement | undefined,
	tools: SmallCapsTools,
	track: boolean,
): void {
	span.style.removeProperty('font-variant-caps');
	span.style.textDecoration = span.style.textDecoration.replace(/\s*line-through/, '');
	const double = segmentStyle?.strikeType === 'dblStrike' && !segmentStyle.underline;
	// The strike is one line over the run, as in view mode, when the cell or the font's metrics
	// allow (`strikeLayer`); else each part draws its own.
	const layer =
		segmentStyle?.strikethrough && !span.style.backgroundImage
			? tools.strikeLayer(font, double)
			: undefined;
	for (const [key, value] of Object.entries(layer ?? {})) {
		span.style.setProperty(cssName(key), String(value));
	}
	const strike: RunStyle | undefined =
		segmentStyle?.strikethrough && !span.style.backgroundImage
			? { textDecoration: 'line-through', ...(double ? { textDecorationStyle: 'double' } : {}) }
			: undefined;
	const authoredPx = tools.authoredLetterSpacingPx(segmentStyle);
	runs.set(span, {
		parts: (text) =>
			tools.nestSmallCaps([{ text }], font, authoredPx, segmentStyle?.baseline, strike, track),
		partAttribute: tools.partAttribute,
	});
	render(span);
	const host =
		surface ?? span.closest<HTMLElement>('[contenteditable="true"], [data-inline-editor]');
	if (host && !watched.has(host)) {
		watched.add(host);
		const resplit = () => resplitSmallCapsRuns(host);
		host.addEventListener('input', (event) => {
			if (!(event as InputEvent).isComposing) {
				resplit();
			}
		});
		host.addEventListener('compositionend', resplit);
	}
}

/** The caret's character offset within `span`, or `undefined` when it is elsewhere. */
function caretOffset(span: HTMLElement): number | undefined {
	const selection = span.ownerDocument.getSelection();
	const range = selection?.rangeCount ? selection.getRangeAt(0) : undefined;
	if (!range?.collapsed || !span.contains(range.startContainer)) {
		return undefined;
	}
	const before = span.ownerDocument.createRange();
	before.selectNodeContents(span);
	before.setEnd(range.startContainer, range.startOffset);
	return before.toString().length;
}

function placeCaret(span: HTMLElement, offset: number): void {
	const walker = span.ownerDocument.createTreeWalker(span, NodeFilter.SHOW_TEXT);
	let left = offset;
	for (let node = walker.nextNode(); node; node = walker.nextNode()) {
		const length = (node as Text).length;
		if (left <= length) {
			span.ownerDocument.getSelection()?.collapse(node, left);
			return;
		}
		left -= length;
	}
}

/** Re-split every small-caps run under `root` whose text changed since it was drawn. */
export function resplitSmallCapsRuns(root: ParentNode): void {
	for (const span of root.querySelectorAll<HTMLElement>('span')) {
		const run = runs.get(span);
		if (run && run.text !== span.textContent && !span.querySelector('br')) {
			render(span);
		}
	}
}

const watched = new WeakSet<HTMLElement>();
