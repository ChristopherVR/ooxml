/**
 * List commands author first-segment bulletInfo, which render and save consume.
 * Bindings apply these patches through their existing update/history operations.
 */
import type { BulletInfo, PptxElement, TextSegment, TextStyle } from 'ooxml-core/pptx';
import {
	breakAutoNumberRun,
	createAutoNumberSequence,
	nextAutoNumber,
} from '../../core/core/runtime/auto-number-sequence';
import { hasTextProperties } from '../../core/types/type-guards';

import { formatAutoNumber } from './bullet-autonum';
import { resolveParagraphBullet } from './bullet-list';
import { isParagraphSeparatorSegment } from './text-segment-paragraph-break';
import { at } from '../../../geometry/indexed';

export type ParagraphBulletKind = 'bullet' | 'numbered' | 'none';

/** The list state of several paragraphs: `'mixed'` when they disagree. */
export type ElementBulletKind = ParagraphBulletKind | 'mixed';
export const DEFAULT_BULLET_CHAR = '•';
export const DEFAULT_AUTONUM_TYPE = 'arabicPeriod';

export function bulletInfoForKind(kind: ParagraphBulletKind, ordinal = 0): BulletInfo {
	if (kind === 'none') {
		return { none: true };
	}
	if (kind === 'bullet') {
		return { char: DEFAULT_BULLET_CHAR };
	}
	return { autoNumType: DEFAULT_AUTONUM_TYPE, autoNumStartAt: 1, paragraphIndex: ordinal };
}

/** Matches core's synthetic prefix, including picture and suppressed markers. */
export function isBulletMarkerSegment(
	segment: Pick<TextSegment, 'bulletInfo' | 'text' | 'fieldType' | 'isLineBreak'>,
): boolean {
	const info = segment.bulletInfo;
	if (!info || info.none || segment.fieldType || segment.isLineBreak) {
		return false;
	}
	if (
		!info.char &&
		!info.autoNumType &&
		!info.imageRelId &&
		!info.imageDataUrl &&
		!info.imageBlipFillXml
	) {
		return false;
	}
	if (info.autoNumType) {
		// Without this runtime field, a literal "1." is authored content (PR 204).
		if (info.paragraphIndex === undefined) {
			return false;
		}
		const marker = markerText(info);
		return segment.text === marker || segment.text === `${marker} `;
	}
	return segment.text === markerText(info);
}

/** One paragraph's segments, split into its display bullet marker and its runs. */
export interface ParagraphGroup {
	/** The core-inserted display marker segment, when the paragraph has one. */
	marker?: TextSegment;
	/** Everything else: the paragraph's actual runs. */
	content: TextSegment[];
}

/**
 * Whether a segment is the display-only bullet marker core inserts on load.
 *
 * Mirrors the save writer's own `isRenderedBulletMarker`: the marker is not
 * authored text, it is a rendering convenience, and letting it into an outline
 * row would show "• Item" in the editable line and then write the glyph back
 * into the deck as literal characters on the next keystroke.
 */
function isDisplayMarker(segment: TextSegment): boolean {
	const bullet = segment.bulletInfo;
	if (!bullet) {
		return false;
	}
	if (bullet.autoNumType) {
		return bullet.paragraphIndex !== undefined && isBulletMarkerSegment(segment);
	}
	const marker = bullet.char
		? `${bullet.char} `
		: bullet.imageRelId || bullet.imageDataUrl
			? '\u{1F4CE} '
			: '• ';
	return segment.text === marker;
}

/** Split segments into paragraphs, each with its marker apart from its runs. */
export function groupSegmentParagraphs(segments: readonly TextSegment[]): ParagraphGroup[] {
	const groups: ParagraphGroup[] = [{ content: [] }];
	for (const segment of segments) {
		if (isParagraphSeparatorSegment(segment)) {
			groups.push({ content: [] });
			continue;
		}
		const current = groups[groups.length - 1];
		if (current.content.length === 0 && current.marker === undefined && isDisplayMarker(segment)) {
			current.marker = segment;
			continue;
		}
		current.content.push(segment);
	}
	return groups;
}

export function paragraphBulletKind(paragraph: readonly TextSegment[]): ParagraphBulletKind {
	const resolved = resolveParagraphBullet(paragraph[0]);
	return resolved ? (resolved.isNumbered ? 'numbered' : 'bullet') : 'none';
}

/** Copy of `style` without the inert `listType` flag. */
export function withoutListType(style: TextStyle | undefined): TextStyle {
	const next = { ...style };
	delete next.listType;
	return next;
}

function markerText(info: BulletInfo): string {
	if (info.imageRelId || info.imageDataUrl || info.imageBlipFillXml) {
		return '📎 ';
	}
	if (info.autoNumType) {
		return formatAutoNumber(
			info.autoNumType,
			Math.max(1, (info.autoNumStartAt ?? 1) + (info.paragraphIndex ?? 0)),
		);
	}
	return `${info.char ?? DEFAULT_BULLET_CHAR} `;
}

function infoForParagraph(
	previous: BulletInfo | undefined,
	kind: ParagraphBulletKind,
	ordinal?: number,
): BulletInfo {
	if (kind === 'none') {
		return { ...previous, none: true };
	}
	const sameKind =
		previous &&
		(kind === 'numbered'
			? Boolean(previous.autoNumType)
			: Boolean(
					previous.char ||
					previous.imageRelId ||
					previous.imageDataUrl ||
					previous.imageBlipFillXml,
				) && !previous.autoNumType);
	const info = sameKind ? { ...previous } : bulletInfoForKind(kind, ordinal);
	delete info.none;
	if (kind === 'numbered' && ordinal !== undefined) {
		info.paragraphIndex = ordinal;
	}
	return info;
}

/** Explicit set, despite the historical name. Only the leading marker is removed. */
export function toggleParagraphBullet(
	paragraph: readonly TextSegment[],
	kind: ParagraphBulletKind,
	ordinal?: number,
): TextSegment[] {
	const source = paragraph[0];
	if (!source) {
		return [];
	}
	if (
		paragraph.length === 1 &&
		source.paragraphInsertionStyle &&
		(source.text === '' || isBulletMarkerSegment(source))
	) {
		const info = infoForParagraph(source.bulletInfo, kind, ordinal);
		const picture = info.imageRelId || info.imageDataUrl || info.imageBlipFillXml;
		return [
			{
				...source,
				text: kind === 'none' || picture ? '' : markerText(info),
				style: withoutListType(source.style),
				bulletInfo: info,
			},
		];
	}
	const content = isBulletMarkerSegment(source) ? paragraph.slice(1) : [...paragraph];
	const first = content[0] ?? { text: '', style: source.style };
	const meta = {
		...(source.paragraphLevel !== undefined ? { paragraphLevel: source.paragraphLevel } : {}),
		...(source.paragraphProperties ? { paragraphProperties: source.paragraphProperties } : {}),
		...(source.endParaRunProperties ? { endParaRunProperties: source.endParaRunProperties } : {}),
		...(source.paragraphInsertionStyle
			? { paragraphInsertionStyle: source.paragraphInsertionStyle }
			: {}),
	};
	const info = infoForParagraph(source.bulletInfo, kind, ordinal);
	const body = { ...first, ...meta, style: withoutListType(first.style) };
	const rest = content.slice(1).map((segment) => {
		if (!segment.bulletInfo) {
			return segment;
		}
		const run = { ...segment };
		delete run.bulletInfo;
		return run;
	});
	// Picture markers render separately; never insert their textual fallback as body.
	if (kind === 'none' || info.imageRelId || info.imageDataUrl || info.imageBlipFillXml) {
		return [{ ...body, bulletInfo: info }, ...rest];
	}
	delete body.bulletInfo;
	delete body.paragraphInsertionStyle;
	const markerStyle =
		isBulletMarkerSegment(source) && paragraphBulletKind([source]) === kind
			? source.style
			: first.style;
	return [
		{ text: markerText(info), style: withoutListType(markerStyle), ...meta, bulletInfo: info },
		body,
		...rest,
	];
}

/** Inclusive paragraph indices; omitted means the entire text element. */
export interface BulletParagraphRange {
	startParagraph: number;
	endParagraph: number;
}

/** Only text properties change; unsupported elements return an empty patch. */
export interface ElementBulletPatch {
	textSegments?: TextSegment[] | undefined;
	textStyle?: TextStyle | undefined;
}

function elementSegments(element: PptxElement): TextSegment[] {
	if (!hasTextProperties(element)) {
		return [];
	}
	if (element.textSegments?.length) {
		return element.textSegments;
	}
	return (element.text ?? '')
		.split('\n')
		.flatMap((text, index) => [
			...(index ? [{ text: '\n', style: { ...element.textStyle }, isParagraphBreak: true }] : []),
			{ text, style: { ...element.textStyle } },
		]);
}

/** One paragraph of a segment list, with each segment's index in the source. */
export interface BulletParagraph {
	segments: TextSegment[];
	indices: number[];
	terminator?: TextSegment | undefined;
}

/** Split a segment list into paragraphs, keeping each paragraph's terminator. */
export function splitBulletParagraphs(segments: readonly TextSegment[]): BulletParagraph[] {
	const paragraphs: BulletParagraph[] = [{ segments: [], indices: [] }];
	for (const [index, segment] of segments.entries()) {
		if (isParagraphSeparatorSegment(segment)) {
			at(paragraphs, paragraphs.length - 1).terminator = segment;
			paragraphs.push({ segments: [], indices: [] });
		} else {
			at(paragraphs, paragraphs.length - 1).segments.push(segment);
			at(paragraphs, paragraphs.length - 1).indices.push(index);
		}
	}
	return paragraphs;
}

/** The segments a list operation acts on, optionally from a live inline edit. */
export function resolveBulletSegments(
	element: PptxElement,
	override?: readonly TextSegment[],
): TextSegment[] {
	if (override?.length) {
		return [...override];
	}
	return elementSegments(element);
}

/** The common list state of non-empty paragraphs, or `'mixed'`. */
export function paragraphsBulletKind(paragraphs: readonly BulletParagraph[]): ElementBulletKind {
	let kind: ElementBulletKind | undefined;
	for (const paragraph of paragraphs) {
		if (paragraph.segments.length === 0) {
			continue;
		}
		const current = paragraphBulletKind(paragraph.segments);
		if (kind !== undefined && kind !== current) {
			return 'mixed';
		}
		kind = current;
	}
	return kind ?? 'none';
}

/** The list state an element's ribbon buttons should show. */
export function elementBulletKind(element: PptxElement): ElementBulletKind {
	return paragraphsBulletKind(splitBulletParagraphs(resolveBulletSegments(element)));
}

/**
 * A paragraph with the number that follows those before it. List membership changes also renumber
 * the following items: only this derived ordinal changes outside the paragraphs someone edited.
 */
function continueNumbering(
	sequence: ReturnType<typeof createAutoNumberSequence>,
	{ segments, terminator }: BulletParagraph,
): TextSegment[] {
	const first = segments[0] ?? terminator;
	const info = first?.bulletInfo;
	const level = first?.paragraphLevel ?? 0;
	if (!info?.autoNumType || paragraphBulletKind(segments) !== 'numbered') {
		breakAutoNumberRun(sequence, level);
		return segments;
	}
	const startAt = info.autoNumStartAt ?? 1;
	const ordinal = nextAutoNumber(sequence, level, info.autoNumType, startAt) - startAt;
	if (info.paragraphIndex === ordinal) {
		return segments;
	}
	const [marker, ...rest] = toggleParagraphBullet(segments, 'numbered', ordinal);
	const spaced = isBulletMarkerSegment(first!) && first!.text.endsWith(' ');
	return marker && spaced && !marker.text.endsWith(' ')
		? [{ ...marker, text: `${marker.text} ` }, ...rest]
		: [marker!, ...rest];
}

/**
 * Explicitly set the touched paragraphs. Existing same-kind definitions survive;
 * defaults are only for new lists. Retained buNone metadata supports live off/on,
 * not restoration of a deleted definition after a save/reload.
 */
export function setElementBullets(
	element: PptxElement,
	kind: ParagraphBulletKind,
	range?: BulletParagraphRange,
): ElementBulletPatch {
	if (!hasTextProperties(element)) {
		return {};
	}
	if (
		range &&
		(!Number.isInteger(range.startParagraph) ||
			!Number.isInteger(range.endParagraph) ||
			range.startParagraph < 0 ||
			range.endParagraph < range.startParagraph)
	) {
		return {};
	}
	const paragraphs = splitBulletParagraphs(elementSegments(element));
	if (range && range.startParagraph >= paragraphs.length) {
		return {};
	}
	const next: TextSegment[] = [];
	const sequence = createAutoNumberSequence();
	for (const [index, paragraph] of paragraphs.entries()) {
		const selected = !range || (index >= range.startParagraph && index <= range.endParagraph);
		let segments = paragraph.segments;
		if (selected) {
			const empty = {
				...paragraph.terminator,
				text: '',
				style: { ...paragraph.terminator?.style },
			};
			delete empty.isParagraphBreak;
			delete empty.isLineBreak;
			segments = toggleParagraphBullet(segments.length ? segments : [empty], kind);
		}
		next.push(...continueNumbering(sequence, { ...paragraph, segments }));
		if (paragraph.terminator) {
			next.push(paragraph.terminator);
		}
	}
	return {
		textSegments: next,
		textStyle: withoutListType(element.textStyle),
	};
}

/** `segments` with the numbers of their automatic lists counted again, after paragraphs came or went. */
export function renumberAutoLists(segments: TextSegment[]): TextSegment[] {
	if (!segments.some((segment) => segment.bulletInfo?.autoNumType)) {
		return segments;
	}
	const sequence = createAutoNumberSequence();
	return splitBulletParagraphs(segments).flatMap((paragraph) => [
		...continueNumbering(sequence, paragraph),
		...(paragraph.terminator ? [paragraph.terminator] : []),
	]);
}

/** Button intent, unlike the explicit style setter above. */
export function toggleElementBullets(
	element: PptxElement,
	kind: Exclude<ParagraphBulletKind, 'none'>,
): ElementBulletPatch {
	return setElementBullets(element, elementBulletKind(element) === kind ? 'none' : kind);
}
