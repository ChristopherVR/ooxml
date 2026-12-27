/**
 * Double-click, Enter or Edit Object on an embedded Office file. Only the decision is here: the
 * code that opens the file (`web-components/ribbon-local-object.ts`) loads with the first object.
 *
 * @module object-opening
 */
import type { OlePptxElement, PptxElement } from 'ooxml-core/pptx';

import { loadForCommand, loadOnDemand } from './on-demand-loader';

/** What the binding knows of the slide being edited. Read when they are called, not before. */
export interface SlideObjectPorts {
	/** The element on the slide now, also inside a group. */
	find(id: string): PptxElement | undefined;
	/** Changes the element, as one undo step. */
	update(id: string, patch: Partial<PptxElement>): void;
	translate: (key: string) => string | undefined;
}

/** Whether the element embeds a file that one of the editors can open. A link holds no file. */
export const isOpenableObject = (
	element: PptxElement | null | undefined,
): element is OlePptxElement =>
	element?.type === 'ole' &&
	!element.isLinked &&
	Boolean(element.oleEmbeddedData) &&
	/^(?:docx|xlsx|pptx|vsdx)$/iu.test(element.oleFileExtension ?? '');

/** One double press can arrive twice: from the selection frame and as the `dblclick` after it. */
const SAME_PRESS_MS = 600;
let lastOpened: { id: string; at: number } | undefined;

/** Opens the file in `element`; false when it holds none, so that the press does something else. */
export function openSlideObject(
	from: EventTarget | null,
	element: PptxElement | null | undefined,
	ports: SlideObjectPorts,
): boolean {
	if (!(from instanceof HTMLElement) || !isOpenableObject(element)) return false;
	const { id } = element;
	const at = Date.now();
	if (lastOpened?.id === id && at - lastOpened.at < SAME_PRESS_MS) return true;
	lastOpened = { id, at };
	const host = from.closest<HTMLElement>('[data-pptx-editor-chrome]') ?? from;
	const title = ports.translate('pptx.insert.object') ?? '';
	void loadForCommand(loadOnDemand, { host, title, translate: ports.translate }).then((code) =>
		code?.openEmbeddedObject(host, element, ports),
	);
	return true;
}
