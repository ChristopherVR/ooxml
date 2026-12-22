import { sharedWeakMap } from '../../../opc/shared-state';
import type { PptxElement, PptxSlide } from '../types';

// The editor codec and the package writer ship in separate bundles. Track identities without
// adding fields to frozen editor state or to the wire format. Include the subtrees that survive
// immutable updates, so a new slide object can still be recognized before its next sync.
const shared = sharedWeakMap<object, true | ValueOrigins>('pptx.sharedModel.v2');

/** Who put a value into a shared session, for the values `acting-content` has facts for. */
export interface ValueOrigins {
	/** Whether the person at this page made the value; false also when that cannot be told. */
	isLocal: (fact: string) => boolean;
}

/** `origins`: the session the model belongs to. Sharing it again without keeps the one it has. */
export function shareModel<T extends PptxElement | PptxSlide>(model: T, origins?: ValueOrigins): T {
	const mark = (object: object): void => {
		if (origins || !shared.has(object)) shared.set(object, origins ?? true);
	};
	mark(model);
	if (model.rawXml && typeof model.rawXml === 'object') mark(model.rawXml);
	if ('elements' in model && Array.isArray(model.elements)) {
		mark(model.elements);
		if (origins) for (const element of model.elements) shareModel(element, origins);
	}
	if ('type' in model && model.type === 'group' && Array.isArray(model.children)) {
		mark(model.children);
	}
	return model;
}

/** The session `slides` came from, also when they were edited since. */
export function originsOf(slides: readonly PptxSlide[]): ValueOrigins | undefined {
	for (const slide of slides) {
		const elements = slide.elements.flatMap((element) => [element, element.rawXml]);
		for (const object of [slide, slide.elements, slide.rawXml, ...elements]) {
			const known = object && shared.get(object);
			if (known && known !== true) return known;
		}
	}
	return undefined;
}

const received = sharedWeakMap<object, true>('pptx.receivedElement.v1');

/** Note that `element` was read from a room, as opposed to written to one from here. */
export function markReceived(element: PptxElement): PptxElement {
	received.set(element, true);
	if (element.rawXml && typeof element.rawXml === 'object') received.set(element.rawXml, true);
	return element;
}

/** Whether `element` was read from a room, also when it was edited here since. */
export const isReceived = (element: PptxElement): boolean =>
	received.has(element) || !!(element.rawXml && received.has(element.rawXml));

function sharedElement(element: PptxElement): boolean {
	return (
		shared.has(element) ||
		!!(element.rawXml && shared.has(element.rawXml)) ||
		(element.type === 'group' &&
			(shared.has(element.children) || element.children.some(sharedElement)))
	);
}

/** Whether `slide` came from a shared document, including an edited copy of such a slide. */
export function isSharedSlide(slide: PptxSlide): boolean {
	return (
		shared.has(slide) ||
		shared.has(slide.elements) ||
		!!(slide.rawXml && shared.has(slide.rawXml)) ||
		slide.elements.some(sharedElement)
	);
}

export function containsSharedModel(slides: readonly PptxSlide[]): boolean {
	return slides.some(isSharedSlide);
}
