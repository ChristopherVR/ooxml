/**
 * Carry the live camera of a Cameo across a redraw of its slide.
 *
 * The Vanilla viewer draws the whole stage anew on every store change, and a drag changes the store
 * on every pointer move. A new `<pptx-ui-cameo-preview>` each time turned the camera off and put the
 * poster back. The element of the outgoing stage moves into the new one instead, and keeps its
 * stream because it is out of the page within one task only.
 *
 * @module cameo-reuse
 */
import type { PptxElement } from 'ooxml-core/pptx';

import { cameoView } from '../../render/cameo-view';
import type { ElementRenderContext } from '../types';

/** Which slide a live Cameo was drawn on: a copy of a slide can have the ids of the original. */
const slides = new WeakMap<Element, string>();
let outgoing: readonly Element[] = [];

/** Run `render`, which may take the live Cameos out of `stage`. */
export function withReusableCameos<T>(stage: ParentNode, render: () => T): T {
	const before = outgoing;
	outgoing = [...stage.querySelectorAll('pptx-ui-cameo-preview')];
	try {
		return render();
	} finally {
		outgoing = before;
	}
}

/** The camera of a Cameo, or its last picture where the slide is not live. */
export function renderCameo(
	element: PptxElement,
	context: ElementRenderContext,
): HTMLElement | undefined {
	const view = cameoView(element, Boolean(context.interactive || context.presenting), context.t);
	if (!view) return undefined;
	const slide = context.slide?.id ?? '';
	const cameo =
		outgoing.find(
			(old) =>
				old.localName === view.tag &&
				old.getAttribute('cameo-id') === element.id &&
				slides.get(old) === slide,
		) ?? context.document.createElement(view.tag);
	slides.set(cameo, slide);
	for (const [name, value] of Object.entries(view.attributes)) cameo.setAttribute(name, value);
	return cameo as HTMLElement;
}
