/**
 * What the Paragraph controls show: the format of the paragraph that holds the caret, of the
 * selected ones, or of the whole text box while it is not being edited. A property on which those
 * paragraphs disagree is marked mixed ({@link withOtherTargets}), so a field shows no value.
 *
 * @module render/live-paragraph-state
 */
import type { PptxElement, TextStyle } from 'ooxml-core/pptx';
import { hasTextProperties } from 'ooxml-core/pptx';

import { getActiveInlineListSelection } from './inline-list-controller';
import { elementWithDraft } from './inline-list-draft';
import { activeInlineListParagraphs } from './inline-paragraph-range';
import { otherTargetsOf, withOtherTargets } from './inspector/mixed-target';
import { readLivePlainText } from './live-text-format';
import { indentStepUpdate } from './paragraph-indent-step';
import { paragraphStyleEntries } from './paragraph-styles';
import type { ParagraphHomeInput } from './ribbon-home-state';
import { paragraphHomeAlign } from './ribbon-home-state';

/** The styles of the paragraphs a paragraph format given now would change. */
function liveParagraphStyles(element: PptxElement): TextStyle[] {
	const list = getActiveInlineListSelection();
	if (list) {
		if (list.kind !== 'supported' || list.snapshot.elementId !== element.id) {
			return [];
		}
		const draft = elementWithDraft(element, list.snapshot);
		const range = activeInlineListParagraphs(draft);
		return range ? paragraphStyleEntries(draft, range).map(({ style }) => style) : [];
	}
	const live = readLivePlainText(element);
	return paragraphStyleEntries(live?.element ?? element, live?.paragraphs).map(
		({ style }) => style,
	);
}

/**
 * The style of the first paragraph a paragraph format given now would change, with the others'
 * beside it: the body's with what that paragraph declares. For reading only.
 */
export function paragraphStyleAtLiveSelection(element: PptxElement): TextStyle | undefined {
	if (!hasTextProperties(element)) {
		return undefined;
	}
	const [first, ...others] = liveParagraphStyles(element);
	return first ? withOtherTargets(first, others) : element.textStyle;
}

/**
 * The change Increase or Decrease Indent makes, `delta` pixels from the indent of the paragraph
 * being edited; several paragraphs each move from their own. `shown` is the style to step from
 * where `element` has no text of its own (a table).
 */
export function steppedParagraphIndent(
	element: PptxElement | null | undefined,
	delta: number,
	shown?: Partial<TextStyle>,
): Partial<TextStyle> {
	const current = (element && paragraphStyleAtLiveSelection(element)) ?? shown;
	return indentStepUpdate(current?.paragraphMarginLeft, delta);
}

/** {@link paragraphStyleAtLiveSelection} for one control, with word of its changes. */
export interface LiveParagraphs {
	/** The style now: the same object until the format changes. Undefined for no text element. */
	style(element: PptxElement | null | undefined): TextStyle | undefined;
	/**
	 * Calls `onChange` when the caret or the typing changes what {@link style} last returned. With a
	 * `host` it stops by itself once that node has left the page.
	 */
	subscribe(onChange: () => void, host?: Node): () => void;
}

function listen(check: () => void): () => void {
	document.addEventListener('selectionchange', check);
	document.addEventListener('input', check);
	return () => {
		document.removeEventListener('selectionchange', check);
		document.removeEventListener('input', check);
	};
}

/** The checks of each host, which live as long as it does. */
const hostChecks = new WeakMap<Node, Set<() => void>>();

/**
 * {@link listen} until `host` has left the page. The document holds neither `host` nor `check`,
 * so a closed viewer can be freed before the next caret move.
 */
function listenWhileAlive(host: Node, check: () => void): () => void {
	const checks = hostChecks.get(host) ?? new Set();
	hostChecks.set(host, checks.add(check));
	const stop = listenWeakly(new WeakRef(host), new WeakRef(check));
	return () => {
		stop();
		checks.delete(check);
	};
}

/** Apart from {@link listenWhileAlive}, whose variables a listener made there would keep. */
function listenWeakly(host: WeakRef<Node>, check: WeakRef<() => void>): () => void {
	const stop = listen(() => {
		if (host.deref()?.isConnected) {
			check.deref()?.();
		} else {
			stop();
		}
	});
	return stop;
}

export function createLiveParagraphs(): LiveParagraphs {
	let element: PptxElement | null | undefined;
	let key = '';
	let value: TextStyle | undefined;
	const read = (): TextStyle | undefined => {
		const next = element ? paragraphStyleAtLiveSelection(element) : undefined;
		const nextKey = JSON.stringify([element?.id, next, otherTargetsOf(next)]);
		if (nextKey !== key) {
			key = nextKey;
			value = next;
		}
		return value;
	};
	return {
		style: (shown) => {
			element = shown;
			return read();
		},
		subscribe: (onChange, host) => {
			if (typeof document === 'undefined') {
				return () => {};
			}
			const check = () => {
				const before = value;
				if (read() !== before) {
					onChange();
				}
			};
			return host ? listenWhileAlive(host, check) : listen(check);
		},
	};
}

/** The parts of the Paragraph group's state that come from `style`; blank where it is mixed. */
export function paragraphHomeFormat(
	style: Partial<TextStyle> | undefined,
): Pick<ParagraphHomeInput, 'align' | 'lineSpacing' | 'columns' | 'textDirection'> {
	const styles = [style, ...otherTargetsOf(style)];
	const agree = (read: (style: Partial<TextStyle> | undefined) => unknown) =>
		new Set(styles.map(read)).size === 1;
	return {
		align: agree((one) => one?.align ?? 'left') ? paragraphHomeAlign(style?.align) : undefined,
		lineSpacing: agree((one) => one?.lineSpacingExactPt ?? `x${one?.lineSpacing ?? 1}`)
			? style?.lineSpacing
			: 'mixed',
		columns: style?.columnCount,
		textDirection: style?.textDirection,
	};
}
