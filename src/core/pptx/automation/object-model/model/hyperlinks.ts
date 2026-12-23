/** The links of a slide: those of its shapes and those in their text, as a script finds them. */
import type { PptxAction, PptxElement, PptxElementWithText } from '../../../index';
import { mapLinkToAction, mapLinkToRunStyle } from '../../../core/builders/sdk/link-input';
import { MAX_LINK_TIP, linkAddressRefusal } from '../../tools/link-address';
import { invalid } from '../errors';
import { textValue } from '../runtime/values';
import {
	findShape,
	shapeId,
	shapesOf,
	textElement,
	type ShapeModel,
	type ShapeOwner,
} from './shapes';
import {
	changeTextLinks,
	linkOf,
	linkText,
	textLinks,
	unlinkText,
	type Link,
	type TextLink,
} from './text-links';
import type { Span } from './text-pieces';

export interface LinkModel {
	shape: ShapeModel;
	link: Link;
	/** Where the text of the link is; absent for the link of the shape itself. */
	text?: { element: PptxElementWithText; span: TextLink['span'] };
}

/** What a collection of links remembers of each. */
export interface LinkKey {
	shapeId: string;
	/** Where its text starts. */
	start?: number;
}

const shapeLink = ({ actionClick }: PptxElement) =>
	actionClick && linkOf(actionClick.url, actionClick.action, actionClick.tooltip);

/** The links of shapes and of all they hold, in stacking order. */
export function linkKeys(owner: ShapeOwner): LinkKey[] {
	const keys: LinkKey[] = [];
	const visit = (elements: readonly PptxElement[]) => {
		for (const element of elements) {
			const id = shapeId({ element });
			if (shapeLink(element)) keys.push({ shapeId: id });
			const text = textElement(element);
			if (text)
				keys.push(...textLinks(text).map(({ span }) => ({ shapeId: id, start: span.start })));
			if (element.type === 'group') visit(element.children);
		}
	};
	visit(shapesOf(owner));
	return keys;
}

export function findLink(owner: ShapeOwner, { shapeId: id, start }: LinkKey): LinkModel | null {
	const shape = findShape(owner, id);
	if (!shape) return null;
	if (start === undefined) {
		const link = shapeLink(shape.element);
		return link ? { shape, link } : null;
	}
	const element = textElement(shape.element);
	const found =
		element && textLinks(element).find(({ span }) => span.start <= start && start < span.end);
	return found ? { shape, link: found.link, text: { element, span: found.span } } : null;
}

function addressValue(value: unknown): string {
	const address = textValue(value);
	const refused = linkAddressRefusal(address);
	if (refused) throw invalid(refused);
	return address.trim();
}

function tipValue(value: unknown): string {
	const tip = textValue(value);
	if (tip.length > MAX_LINK_TIP)
		throw invalid(`The screen tip is longer than ${MAX_LINK_TIP} characters`);
	return tip;
}

/** The options of a new link, checked. */
function linkOptions(value: unknown): { url: string; tooltip?: string } {
	const options = value ?? {};
	if (typeof options !== 'object' || Array.isArray(options))
		throw invalid('Expected an options object');
	const { address, screenTip = '', ...others } = options as Record<string, unknown>;
	const [other] = Object.keys(others);
	if (other !== undefined) throw invalid(`There is no option "${other.slice(0, 100)}"`);
	const tooltip = tipValue(screenTip);
	return { url: addressValue(address), ...(tooltip && { tooltip }) };
}

export function addShapeLink(shape: ShapeModel, options: unknown): LinkKey {
	const action = mapLinkToAction(linkOptions(options));
	if (action) shape.element.actionClick = action;
	return { shapeId: shapeId(shape) };
}

export function addTextLink(
	{ shape, element }: { shape: ShapeModel; element: PptxElementWithText },
	span: Span,
	options: unknown,
): LinkKey {
	const start = linkText(element, span, mapLinkToRunStyle(linkOptions(options)));
	return { shapeId: shapeId(shape), start };
}

export function setLinkAddress({ shape: { element }, text }: LinkModel, value: unknown): void {
	const address = addressValue(value);
	if (text)
		changeTextLinks(text.element, text.span, (style) => {
			for (const key of [
				'hyperlinkRId',
				'hyperlinkAction',
				'hyperlinkTargetSlideIndex',
				'hyperlinkInvalidUrl',
			] as const)
				delete style[key];
			style.hyperlink = address;
		});
	else {
		const action: PptxAction = { ...element.actionClick, url: address };
		for (const key of ['rId', 'action', 'targetSlideIndex'] as const) delete action[key];
		element.actionClick = action;
	}
}

export function setLinkTip({ shape: { element }, text }: LinkModel, value: unknown): void {
	const tip = tipValue(value);
	if (text)
		changeTextLinks(text.element, text.span, (style) => {
			delete style.hyperlinkTooltip;
			if (tip) style.hyperlinkTooltip = tip;
		});
	else {
		const { tooltip: _old, ...action } = element.actionClick ?? {};
		element.actionClick = { ...action, ...(tip && { tooltip: tip }) };
	}
}

export function removeLink({ shape, text }: LinkModel): void {
	if (text) unlinkText(text.element, text.span);
	else delete shape.element.actionClick;
}
