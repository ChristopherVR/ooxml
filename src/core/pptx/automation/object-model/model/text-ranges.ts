/** Changes to a part of the text of a shape: its characters, their format and their paragraphs. */
import type { PptxElementWithText, TextSegment, TextStyle } from '../../../index';
import {
	applyToSelectedParagraphs,
	reconcileDecorationFlags,
} from '../../../editor/render/text-style-scope';
import { setElementBullets, paragraphBulletKind } from '../../../editor/render/bullet-toggle';
import { restoreParagraphMetadata } from '../../../editor/render/remap-paragraph-sources';
import { continueListParagraph } from '../../../editor/render/remap-text-bullets';
import { TEXT_DECORATION_FLAGS } from '../../../editor/render/text-content-style';
import { textRunsStylePatch } from '../../../editor/render/text-runs-style-patch';
import { updateTextSegmentStyle } from '../../../editor/render/update-text-segment-style';
import { isParagraphSeparatorSegment } from '../../../core/utils/text-segment-paragraph-break';
import {
	isObject,
	paragraphBreak,
	piecesOf,
	plainText,
	segmentsOf,
	splitAt,
	storeSegments,
	withoutParagraph,
	type Piece,
	type Span,
} from './text-pieces';

const within = ({ start, end }: Piece, span: Span) => start >= span.start && end <= span.end;

/** The runs of typed text: its paragraphs, each with `\v` as line breaks. */
function typedParagraphs(text: string, donor: TextSegment | undefined): TextSegment[][] {
	const style = { ...donor?.style };
	return text
		.split(/\r\n|\r|\n/u)
		.map((paragraph) =>
			paragraph
				.split('\v')
				.flatMap((line, index) => [
					...(index > 0 ? [{ text: '\n', style: { ...style }, isLineBreak: true as const }] : []),
					...(line === '' ? [] : [{ text: line, style: { ...style } }]),
				]),
		);
}

/**
 * Replaces a part of the text, or all of it without `part`. New text takes the format of the first
 * run it replaces, or of the one before.
 */
export function replaceSpan(
	element: PptxElementWithText,
	part: Span | undefined,
	text: string,
): void {
	const span = part ?? { start: 0, end: plainText(element).length };
	const segments = splitAt(splitAt(segmentsOf(element), span.start), span.end);
	const pieces = piecesOf(segments);
	const before: Piece[] = [];
	const replaced: Piece[] = [];
	const after: Piece[] = [];
	for (const piece of pieces) {
		// An empty field at an end of a part is beside it, not in it, even where the part ends the text.
		const beside =
			part !== undefined &&
			piece.end === piece.start &&
			isObject(piece.segment) &&
			(piece.start === span.start || piece.end === span.end);
		const goes =
			piece.kind === 'text' ? !beside : piece.kind !== 'marker' && piece.end > piece.start;
		if (goes && within(piece, span)) replaced.push(piece);
		else if (piece.end <= span.start) before.push(piece);
		// The marker of a paragraph that is joined to the one before goes with its break.
		else if (piece.kind !== 'marker' || piece.start > span.end) after.push(piece);
	}
	// The paragraph the span starts in: what stays of it, and what says how it is formatted.
	const lastBreak = before.map((piece) => piece.kind).lastIndexOf('paragraph');
	const opening = pieces[lastBreak + 1]?.segment;
	const head = before.slice(lastBreak + 1);
	const marker = head[0]?.kind === 'marker' ? head[0].segment : undefined;
	const donor =
		replaced.find((piece) => piece.kind === 'text')?.segment ??
		head.filter((piece) => piece.kind === 'text').at(-1)?.segment ??
		after.find((piece) => piece.kind !== 'marker')?.segment;

	const next = before.map((piece) => piece.segment);
	let list = marker ? [marker] : opening ? [opening] : [];
	for (const [index, runs] of typedParagraphs(text, donor).entries()) {
		if (index === 0) {
			next.push(...runs);
			continue;
		}
		const content = runs.length > 0 ? runs : [emptyRun(donor)];
		const opened = restoreParagraphMetadata(
			opening,
			(marker ? [{ ...marker }, ...content] : content).map((run) => ({ ...run })),
		);
		const continued = continueListParagraph(opened, list);
		list = continued.slice(0, 1);
		next.push(paragraphBreak(), ...continued);
	}
	const tail = after.map((piece) => piece.segment);
	// What follows the span now belongs to the paragraph the new text ends in.
	if (tail[0] && !isParagraphSeparatorSegment(tail[0])) tail[0] = withoutParagraph(tail[0]);
	storeSegments(element, withOpening(next.concat(tail), lastBreak + 1, opening, donor));
}

const emptyRun = (donor: TextSegment | undefined): TextSegment => ({
	text: '',
	style: { ...donor?.style },
});

/** Makes sure the paragraph at `index` still opens with a run, carrying the paragraph's format. */
function withOpening(
	segments: TextSegment[],
	index: number,
	opening: TextSegment | undefined,
	donor: TextSegment | undefined,
): TextSegment[] {
	const first = segments[index];
	if (first === opening && first !== undefined && !isParagraphSeparatorSegment(first))
		return segments;
	const empty = first === undefined || isParagraphSeparatorSegment(first);
	const source = opening && !isParagraphSeparatorSegment(opening) ? opening : undefined;
	const [restored] = restoreParagraphMetadata(source, [empty ? emptyRun(donor) : first]);
	const run: TextSegment = { ...(restored ?? emptyRun(donor)) };
	if (source?.bulletInfo) run.bulletInfo = source.bulletInfo;
	return [...segments.slice(0, index), run, ...segments.slice(index + (empty ? 0 : 1))];
}

/** The styles a span shows: each run's own over the shape's. An empty span shows the next run's. */
export function stylesIn(element: PptxElementWithText, span: Span): TextStyle[] {
	const text = piecesOf(segmentsOf(element)).filter(
		(piece) => piece.kind === 'text' && piece.segment.text.length > 0,
	);
	const touched = text.filter((piece) => piece.end > span.start && piece.start < span.end);
	const shown =
		touched.length > 0 ? touched : text.filter((piece) => piece.end >= span.start).slice(0, 1);
	return shown.length > 0
		? shown.map(({ segment }) => ({ ...element.textStyle, ...definedOnly(segment.style) }))
		: [{ ...element.textStyle }];
}

const definedOnly = (style: TextStyle | undefined): TextStyle =>
	Object.fromEntries(Object.entries(style ?? {}).filter(([, value]) => value !== undefined));

/** Formats the characters of a span. */
export function styleSpan(
	element: PptxElementWithText,
	span: Span,
	updates: Partial<TextStyle>,
): void {
	const length = plainText(element).length;
	if (span.start === 0 && span.end >= length) {
		Object.assign(element, textRunsStylePatch(element, updates));
		return;
	}
	const segments = splitAt(splitAt(segmentsOf(element), span.start), span.end);
	const styled = piecesOf(segments).map((piece) =>
		piece.end > piece.start && piece.kind !== 'paragraph' && within(piece, span)
			? updateTextSegmentStyle(piece.segment, updates, { inherited: element.textStyle })
			: piece.segment,
	);
	const flags = TEXT_DECORATION_FLAGS.filter((flag) => flag in updates);
	const { textStyle, textSegments } = reconcileDecorationFlags(styled, element.textStyle, flags);
	element.textStyle = textStyle;
	storeSegments(element, textSegments);
}

/** The indexes of the paragraphs a span touches, and their segments. */
function paragraphsIn(element: PptxElementWithText, span: Span) {
	const paragraphs: { index: number; pieces: (Piece & { at: number })[] }[] = [
		{ index: 0, pieces: [] },
	];
	for (const [at, piece] of piecesOf(segmentsOf(element)).entries()) {
		paragraphs.at(-1)?.pieces.push({ ...piece, at });
		if (piece.kind === 'paragraph') paragraphs.push({ index: paragraphs.length, pieces: [] });
	}
	return paragraphs.filter(({ pieces }, index) => {
		const start = pieces[0]?.start ?? 0;
		const end = pieces.at(-1)?.end ?? start;
		const last = index === paragraphs.length - 1;
		return (
			(span.start < end && span.end > start) ||
			(span.start === span.end && span.start >= start && (span.start < end || last))
		);
	});
}

export function alignmentsIn(element: PptxElementWithText, span: Span): string[] {
	return paragraphsIn(element, span).map(({ pieces }) => {
		const first = pieces[0]?.segment;
		return (
			first?.paragraphProperties?.align ??
			(first && !isParagraphSeparatorSegment(first) ? first.style?.align : undefined) ??
			element.textStyle?.align ??
			'left'
		);
	});
}

export function alignSpan(
	element: PptxElementWithText,
	span: Span,
	align: NonNullable<TextStyle['align']>,
): void {
	const touched = paragraphsIn(element, span).flatMap(({ pieces }) => pieces);
	const [first, last] = [touched[0], touched.at(-1)];
	if (first && last)
		storeSegments(
			element,
			applyToSelectedParagraphs(
				segmentsOf(element),
				first.at,
				last.at,
				{ align },
				element.textStyle,
			),
		);
	if (span.start === 0 && span.end >= plainText(element).length)
		element.textStyle = { ...element.textStyle, align };
}

export function bulletsIn(element: PptxElementWithText, span: Span): boolean[] {
	return paragraphsIn(element, span).map(
		({ pieces }) => paragraphBulletKind(pieces.map((piece) => piece.segment)) !== 'none',
	);
}

export function setBullets(element: PptxElementWithText, span: Span, visible: boolean): void {
	const paragraphs = paragraphsIn(element, span);
	const [first, last] = [paragraphs[0], paragraphs.at(-1)];
	if (!first || !last) return;
	const patch = setElementBullets(element, visible ? 'bullet' : 'none', {
		startParagraph: first.index,
		endParagraph: last.index,
	});
	Object.assign(element, patch);
	element.text = (element.textSegments ?? []).map((segment) => segment.text).join('');
}
