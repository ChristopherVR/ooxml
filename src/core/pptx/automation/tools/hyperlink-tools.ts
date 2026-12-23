import {
	elementActionToPptxAction,
	hasTextProperties,
	type ElementAction,
	type PptxAction,
	type PptxElement,
	type PptxElementWithText,
	type PptxSlide,
	type TextStyle,
} from '../../index';
import { mapLinkToRunStyle } from '../../core/builders/sdk/link-input';
import { linkText, textLinks, unlinkText } from '../object-model/model/text-links';
import { plainText, type Span } from '../object-model/model/text-pieces';

import type { ToolContext, ToolResult } from '../types';
import { validateSlideIndex } from './helpers';
import { linkAddressRefusal } from './link-address';
import { at } from '../../../geometry/indexed';

// ── manageHyperlinks ─────────────────────────────────────────────────────────

export interface ManageHyperlinksParams {
	slideIndex: number;
	action: 'list' | 'set' | 'remove';
	elementId?: string | undefined;
	trigger?: 'click' | 'hover' | undefined;
	/** Words in the text of the element: they are the link, not the element. */
	text?: string | undefined;
	url?: string | undefined;
	tooltip?: string | undefined;
	targetSlideIndex?: number | undefined;
	actionType?:
		| 'url'
		| 'slide'
		| 'nextSlide'
		| 'prevSlide'
		| 'firstSlide'
		| 'lastSlide'
		| 'endShow'
		| undefined;
}

export interface HyperlinkInfo {
	elementId: string;
	trigger: 'click' | 'hover';
	/** The words that are the link; absent for a link of the element. */
	text?: string | undefined;
	url?: string | undefined;
	tooltip?: string | undefined;
	targetSlideIndex?: number | undefined;
	actionType?: string | undefined;
}

export interface ManageHyperlinksResult {
	action: string;
	hyperlinks?: HyperlinkInfo[] | undefined;
	elementId?: string | undefined;
}

function listLinks({ elements }: PptxSlide): HyperlinkInfo[] {
	return elements.flatMap((element) => {
		const { id: elementId, actionClick, actionHover } = element;
		const ofElement = (trigger: 'click' | 'hover', action: PptxAction | undefined) =>
			action
				? [
						{
							elementId,
							trigger,
							url: action.url,
							tooltip: action.tooltip,
							targetSlideIndex: action.targetSlideIndex,
							actionType: action.action,
						},
					]
				: [];
		return [
			...ofElement('click', actionClick),
			...ofElement('hover', actionHover),
			...(hasTextProperties(element) ? listTextLinks(element) : []),
		];
	});
}

const listTextLinks = (element: PptxElementWithText): HyperlinkInfo[] => {
	const text = plainText(element);
	return textLinks(element).map(({ span: { start, end }, link, style }) => ({
		elementId: element.id,
		trigger: 'click',
		text: text.slice(start, end),
		url: link.address || undefined,
		tooltip: link.screenTip || undefined,
		targetSlideIndex: style?.hyperlinkTargetSlideIndex,
		actionType: style?.hyperlinkAction,
	}));
};

/** The action the parameters describe, checked; undefined when they name no target. */
function actionOf(params: ManageHyperlinksParams, slides: number): PptxAction | undefined {
	const { url, targetSlideIndex, tooltip } = params;
	const type =
		params.actionType ??
		(targetSlideIndex !== undefined ? 'slide' : url !== undefined ? 'url' : undefined);
	if (!type) return undefined;
	const action: ElementAction = { trigger: params.trigger ?? 'click', type };
	if (type === 'url') {
		const refused = linkAddressRefusal(url ?? '');
		if (refused) throw new Error(`${refused}.`);
		action.url = url?.trim() ?? '';
	}
	if (type === 'slide') {
		const missing =
			targetSlideIndex === undefined
				? 'A link to a slide needs targetSlideIndex.'
				: validateSlideIndex(targetSlideIndex, slides);
		if (missing) throw new Error(missing);
		action.slideIndex = targetSlideIndex ?? 0;
	}
	const made = elementActionToPptxAction(action);
	return made && { ...made, ...(tooltip && { tooltip }) };
}

/** The first place of the words. */
function spanOf(element: PptxElement, text: string): { element: PptxElementWithText; span: Span } {
	if (!hasTextProperties(element)) throw new Error(`Element '${element.id}' has no text.`);
	const start = text === '' ? -1 : plainText(element).indexOf(text);
	if (start < 0) throw new Error(`The text of element '${element.id}' does not have these words.`);
	return { element, span: { start, end: start + text.length } };
}

/** Words get an address or a slide; the other actions belong to elements. */
function runStyle({ url, targetSlideIndex, tooltip }: PptxAction): Partial<TextStyle> {
	const tip = tooltip === undefined ? {} : { tooltip };
	if (targetSlideIndex !== undefined)
		return mapLinkToRunStyle({ slideIndex: targetSlideIndex, ...tip });
	if (url === undefined) throw new Error('Words can link to an address or a slide.');
	return mapLinkToRunStyle({ url, ...tip });
}

function setLink(element: PptxElement, params: ManageHyperlinksParams, slides: number): void {
	const key = params.trigger === 'hover' ? 'actionHover' : 'actionClick';
	const action = actionOf(params, slides);
	if (params.text !== undefined) {
		if (key === 'actionHover') throw new Error('Words can only be linked for a click.');
		if (!action) throw new Error('Give a url, a targetSlideIndex or an actionType.');
		const place = spanOf(element, params.text);
		linkText(place.element, place.span, runStyle(action));
		return;
	}
	// A tip by itself goes to the link that is there.
	const next = action ?? (params.tooltip !== undefined && element[key]);
	if (!next) throw new Error('Give a url, a targetSlideIndex or an actionType.');
	element[key] = { ...next, ...(params.tooltip !== undefined && { tooltip: params.tooltip }) };
}

function removeLink(element: PptxElement, { trigger, text }: ManageHyperlinksParams): void {
	if (text !== undefined) {
		const place = spanOf(element, text);
		unlinkText(place.element, place.span);
	} else if (trigger === 'hover') element.actionHover = undefined;
	else element.actionClick = undefined;
}

export function manageHyperlinks(
	ctx: ToolContext,
	params: ManageHyperlinksParams,
): ToolResult<ManageHyperlinksResult> {
	const { pptxData } = ctx;
	const { slideIndex, action, elementId } = params;
	const err = validateSlideIndex(slideIndex, pptxData.slides.length);
	if (err) {
		throw new Error(err);
	}
	const slide = at(pptxData.slides, slideIndex);
	if (action === 'list')
		return { pptxData, dirty: false, result: { action, hyperlinks: listLinks(slide) } };
	if (action !== 'set' && action !== 'remove')
		throw new Error(`Unknown hyperlink action: ${String(action)}`);
	if (!elementId) {
		throw new Error(`elementId is required for ${action} action.`);
	}
	const element = slide.elements.find(({ id }) => id === elementId);
	if (!element) {
		throw new Error(`Element '${elementId}' not found on slide ${slideIndex}.`);
	}
	if (action === 'set') setLink(element, params, pptxData.slides.length);
	else removeLink(element, params);
	return { pptxData, dirty: true, result: { action, elementId } };
}
