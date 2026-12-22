/**
 * The text of a shape as a script counts it, over the runs that hold it: paragraphs end in `\n`,
 * line breaks are `\v`, and the drawn list markers are not part of the text.
 */
import type { PptxElementWithText, TextSegment, TextStyle } from '../../../index';
import {
	applyToSelectedParagraphs,
	reconcileDecorationFlags,
} from '../../../editor/render/text-style-scope';
import { setElementBullets, paragraphBulletKind } from '../../../editor/render/bullet-toggle';
import { restoreParagraphMetadata } from '../../../editor/render/remap-paragraph-sources';
import {
	continueListParagraph,
	dedicatedBulletMarker,
	renumberRemappedParagraphs,
} from '../../../editor/render/remap-text-bullets';
import { TEXT_DECORATION_FLAGS } from '../../../editor/render/text-content-style';
import { textRunsStylePatch } from '../../../editor/render/text-runs-style-patch';
import { updateTextSegmentStyle } from '../../../editor/render/update-text-segment-style';
import { isParagraphSeparatorSegment } from '../../../core/utils/text-segment-paragraph-break';
import { invalid } from '../errors';

interface Piece {
	segment: TextSegment;
	kind: 'text' | 'line' | 'paragraph' | 'marker';
	start: number;
	end: number;
}

export interface Span {
	start: number;
	end: number;
}

export function segmentsOf(element: PptxElementWithText): TextSegment[] {
	if (element.textSegments?.length) return element.textSegments;
	return (element.text ?? '')
		.split('\n')
		.flatMap((text, index) => [...(index > 0 ? [paragraphBreak()] : []), { text, style: {} }]);
}

const paragraphBreak = (): TextSegment => ({ text: '\n', style: {}, isParagraphBreak: true });

function piecesOf(segments: readonly TextSegment[]): Piece[] {
	const pieces: Piece[] = [];
	let offset = 0;
	let opens = true;
	for (const segment of segments) {
		const kind: Piece['kind'] = isParagraphSeparatorSegment(segment)
			? 'paragraph'
			: segment.isLineBreak
				? 'line'
				: opens && dedicatedBulletMarker([segment])
					? 'marker'
					: 'text';
		const length = kind === 'text' ? segment.text.length : kind === 'marker' ? 0 : 1;
		pieces.push({ segment, kind, start: offset, end: offset + length });
		offset += length;
		opens = kind === 'paragraph';
	}
	return pieces;
}

export function plainText(element: PptxElementWithText): string {
	return piecesOf(segmentsOf(element))
		.map(({ segment, kind }) =>
			kind === 'text' ? segment.text : kind === 'line' ? '\v' : kind === 'paragraph' ? '\n' : '',
		)
		.join('');
}

/** A segment without what only the first one of a paragraph carries. */
function withoutParagraph(segment: TextSegment): TextSegment {
	const [bare] = restoreParagraphMetadata(undefined, [segment]);
	const next = { ...(bare ?? segment) };
	delete next.bulletInfo;
	return next;
}

/** A run that stands for something else than its text, which may be empty. */
const isObject = ({ fieldType, fieldGuid, equationXml }: TextSegment) =>
	Boolean(fieldType || fieldGuid || equationXml);

/** The segments with a boundary at `offset`. */
function splitAt(segments: readonly TextSegment[], offset: number): TextSegment[] {
	return piecesOf(segments).flatMap(({ segment, kind, start, end }) => {
		if (kind !== 'text' || offset <= start || offset >= end) return [segment];
		if (isObject(segment) || segment.rubyText)
			throw invalid('The range splits a field, an equation or text with a phonetic guide');
		return [
			{ ...segment, text: segment.text.slice(0, offset - start) },
			{ ...withoutParagraph(segment), text: segment.text.slice(offset - start) },
		];
	});
}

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
	store(element, withOpening(next.concat(tail), lastBreak + 1, opening, donor));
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

function store(element: PptxElementWithText, segments: TextSegment[]): void {
	element.textSegments = renumberRemappedParagraphs(segments);
	element.text = element.textSegments.map((segment) => segment.text).join('');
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
	store(element, textSegments);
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
		store(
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
