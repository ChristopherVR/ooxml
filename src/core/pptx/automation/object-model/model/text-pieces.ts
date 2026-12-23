/**
 * The text of a shape as a script counts it, over the runs that hold it: paragraphs end in `\n`,
 * line breaks are `\v`, and the drawn list markers are not part of the text.
 */
import type { PptxElementWithText, TextSegment } from '../../../index';
import { isParagraphSeparatorSegment } from '../../../core/utils/text-segment-paragraph-break';
import { restoreParagraphMetadata } from '../../../editor/render/remap-paragraph-sources';
import {
	dedicatedBulletMarker,
	renumberRemappedParagraphs,
} from '../../../editor/render/remap-text-bullets';
import { invalid } from '../errors';

export interface Piece {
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

export const paragraphBreak = (): TextSegment => ({
	text: '\n',
	style: {},
	isParagraphBreak: true,
});

export function piecesOf(segments: readonly TextSegment[]): Piece[] {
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
export function withoutParagraph(segment: TextSegment): TextSegment {
	const [bare] = restoreParagraphMetadata(undefined, [segment]);
	const next = { ...(bare ?? segment) };
	delete next.bulletInfo;
	return next;
}

/** A run that stands for something else than its text, which may be empty. */
export const isObject = ({ fieldType, fieldGuid, equationXml }: TextSegment) =>
	Boolean(fieldType || fieldGuid || equationXml);

/** The segments with a boundary at `offset`. */
export function splitAt(segments: readonly TextSegment[], offset: number): TextSegment[] {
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

export function storeSegments(element: PptxElementWithText, segments: TextSegment[]): void {
	element.textSegments = renumberRemappedParagraphs(segments);
	element.text = element.textSegments.map((segment) => segment.text).join('');
}
