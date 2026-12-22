import { withInlineListDecorationDefaults } from './inline-list-decoration';
import { bindInlineListParagraph, bindInlineListRun, inlineListSession } from './inline-list-seed';
import type { InlineListParagraph, InlineListRun, InlineListSeed } from './inline-list-types';
import { EMPTY_RUN_ATTRIBUTE } from './inline-text-extract';
import { applyInlineRunStyle } from './inline-text-seed';
import { fillEditorSmallCaps } from './small-caps-editor';

const initialized = new WeakSet<HTMLElement>();

/**
 * Whether an empty run is drawn as a line break, to give an empty paragraph or the empty last line
 * of one its height. Next to text the break would show as a line of its own.
 */
export function isInlineListPlaceholder(
	paragraph: InlineListParagraph,
	run: InlineListRun,
): boolean {
	const { runs } = paragraph;
	const index = runs.indexOf(run);
	return (
		runs.slice(index).every(({ text }) => text === '') &&
		(index === 0 || runs[index - 1]!.text.endsWith('\n'))
	);
}

/**
 * One-time native list seed for DOM-based bindings. Existing shared run styling
 * is reused; the controller paints markers and paragraph spacing externally.
 * Refuses an occupied root or previously bound seed, never replacing live DOM.
 */
export function initializeInlineListDom(root: HTMLElement, seed: InlineListSeed): boolean {
	const session = inlineListSession(seed);
	if (
		!session ||
		initialized.has(root) ||
		root.childNodes.length > 0 ||
		session.boundParagraphs.size > 0
	) {
		return false;
	}
	const textStyle = 'textStyle' in session.element ? session.element.textStyle : undefined;
	for (const paragraph of seed.paragraphs) {
		const block = root.ownerDocument.createElement('div');
		block.dataset.pptxListParagraph = paragraph.token;
		for (const run of paragraph.runs) {
			const span = root.ownerDocument.createElement('span');
			span.dataset.pptxListRun = run.token;
			const source = session.segments[run.segmentIndex];
			const projected = {
				...source,
				style: withInlineListDecorationDefaults(source.style, textStyle),
			};
			const font = applyInlineRunStyle(span, projected, textStyle);
			const isPlaceholder = isInlineListPlaceholder(paragraph, run);
			if (isPlaceholder && run !== paragraph.runs[0]) {
				// The break before it is the paragraph's text; this one is not.
				span.setAttribute(EMPTY_RUN_ATTRIBUTE, '');
			}
			if (run.isLineBreak || isPlaceholder) {
				span.append(root.ownerDocument.createElement('br'));
			} else if (projected.style?.textCaps === 'small' && !run.text.includes('\n')) {
				// Small caps: drawn as view mode does and re-split as it is typed into.
				fillEditorSmallCaps(span, run.text, font, projected.style, root);
			} else {
				// A legacy run can carry embedded soft breaks rather than separate segments.
				for (const [index, line] of run.text.split('\n').entries()) {
					if (index > 0) {
						span.append(root.ownerDocument.createElement('br'));
					}
					span.append(root.ownerDocument.createTextNode(line));
				}
			}
			block.append(span);
			bindInlineListRun(seed, span, run.segmentIndex);
		}
		root.append(block);
		bindInlineListParagraph(seed, block, paragraph.sourceIndex);
	}
	initialized.add(root);
	return true;
}
