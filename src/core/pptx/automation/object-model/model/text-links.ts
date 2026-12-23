/** Links in text: one per stretch of runs with the same target in a paragraph. */
import type { PptxElementWithText, TextSegment, TextStyle } from '../../../index';
import { TEXT_LINK_KEYS } from '../../../core/utils/custom-show-text-links';
import { invalid } from '../errors';
import { piecesOf, segmentsOf, splitAt, storeSegments, type Span } from './text-pieces';

export interface Link {
	/** Empty for a link to a slide of the presentation. */
	readonly address: string;
	readonly screenTip: string;
}

export interface TextLink {
	readonly span: Readonly<Span>;
	readonly link: Link;
	/** The style of its first run. */
	readonly style: TextStyle | undefined;
}

const FILE = /^ppaction:\/\/hlink(?:file|pres)/iu;
const LINK = /^ppaction:\/\/(?:hlink|customshow)/iu;

/** The link an address and an action make. Playing a sound or starting a program is none. */
export function linkOf(target?: string, action?: string, tip?: string): Link | undefined {
	const verb = action || (target?.startsWith('ppaction:') ? target : undefined);
	if (verb ? !LINK.test(verb) : !target) return undefined;
	const address = verb && !FILE.test(verb) ? '' : (target ?? '');
	return { address: address === verb ? '' : address, screenTip: tip ?? '' };
}

/** Two runs are one link when they say the same about it, where they lead included. */
const sameLink = (one: TextStyle | undefined, other: TextStyle | undefined) =>
	(
		['hyperlink', 'hyperlinkAction', 'hyperlinkTooltip', 'hyperlinkTargetSlideIndex'] as const
	).every((key) => (one?.[key] ?? '') === (other?.[key] ?? ''));

/** The links of texts whose runs are as they were: each link of a long text is looked up by itself. */
const known = new WeakMap<readonly TextSegment[], readonly TextLink[]>();

/** The links in the text of a shape, in order. */
export function textLinks(element: PptxElementWithText): readonly TextLink[] {
	const segments = element.textSegments;
	if (!segments?.length) return linksIn(segmentsOf(element), element.textStyle);
	let links = known.get(segments);
	if (!links) known.set(segments, (links = linksIn(segments)));
	return links;
}

/** `whole` is the style of a text that has no runs of its own. */
function linksIn(segments: readonly TextSegment[], whole?: TextStyle): TextLink[] {
	const links: { span: Span; link: Link; style: TextStyle | undefined }[] = [];
	// Where a run still carries on the last link: after it, line breaks included.
	let reach = -1;
	for (const { segment, kind, start, end } of piecesOf(segments)) {
		if (kind === 'line' && reach === start) reach = end;
		if (kind !== 'text' || start === end) continue;
		const style = whole ?? segment.style;
		const link = linkOf(style?.hyperlink, style?.hyperlinkAction, style?.hyperlinkTooltip);
		if (!link) continue;
		const last = links.at(-1);
		if (last && reach === start && sameLink(last.style, style)) last.span.end = end;
		else links.push({ span: { start, end }, link, style });
		reach = end;
	}
	return links;
}

/** Changes the links of the runs in a span: `change` gets a copy of each style. */
export function changeTextLinks(
	element: PptxElementWithText,
	span: Readonly<Span>,
	change: (style: TextStyle) => void,
): void {
	const whole = element.textSegments?.length ? undefined : element.textStyle;
	const segments = splitAt(splitAt(segmentsOf(element), span.start), span.end);
	const styles: TextStyle[] = [];
	const next = piecesOf(segments).map(({ segment, kind, start, end }) => {
		if (kind !== 'text' || start === end) return segment;
		const style: TextStyle = { ...segment.style };
		for (const key of TEXT_LINK_KEYS)
			if (whole?.[key] !== undefined) Object.assign(style, { [key]: whole[key] });
		if (start >= span.start && end <= span.end && !segment.equationXml) change(style);
		styles.push(style);
		return { ...segment, style };
	});
	storeSegments(element, next);
	// Text whose runs all look alike is saved with the style of the whole text.
	const [first] = styles;
	const shared = first && styles.every((style) => sameLink(first, style)) ? first : undefined;
	const textStyle: TextStyle = { ...element.textStyle };
	for (const key of TEXT_LINK_KEYS) {
		delete textStyle[key];
		if (shared?.[key] !== undefined) Object.assign(textStyle, { [key]: shared[key] });
	}
	element.textStyle = textStyle;
}

const unlink = (style: TextStyle) => {
	for (const key of TEXT_LINK_KEYS) delete style[key];
};

export const unlinkText = (element: PptxElementWithText, span: Readonly<Span>): void =>
	changeTextLinks(element, span, unlink);

/**
 * Links a span of text and returns where the link starts. Links the span had are gone; one that
 * reaches further keeps the rest.
 */
export function linkText(
	element: PptxElementWithText,
	span: Readonly<Span>,
	link: Partial<TextStyle>,
): number {
	let linked = 0;
	changeTextLinks(element, span, (style) => {
		unlink(style);
		Object.assign(style, link);
		linked++;
	});
	const first = textLinks(element).find(({ span: { end } }) => end > span.start);
	if (linked === 0 || !first) throw invalid('There is no text to link');
	return Math.max(first.span.start, span.start);
}
