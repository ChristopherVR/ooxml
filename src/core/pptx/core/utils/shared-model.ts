import { sharedWeakMap } from '../../../opc/shared-state';
import type { PptxElement, PptxSlide } from '../types';

// The editor codec and the package writer ship in separate bundles. Track identities without
// adding fields to frozen editor state or to the wire format. Include the subtrees that survive
// immutable updates, so a new slide object can still be recognized before its next sync.
const shared = sharedWeakMap<object, true>('pptx.sharedModel.v1');

export function shareModel<T extends PptxElement | PptxSlide>(model: T): T {
	shared.set(model, true);
	if (model.rawXml && typeof model.rawXml === 'object') shared.set(model.rawXml, true);
	if ('elements' in model && Array.isArray(model.elements)) shared.set(model.elements, true);
	if ('type' in model && model.type === 'group' && Array.isArray(model.children)) {
		shared.set(model.children, true);
	}
	return model;
}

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
