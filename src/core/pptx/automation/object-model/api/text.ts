/** Text frames, text ranges and their formatting. */
import type { PptxElementWithText, ShapeStyle, TextStyle } from '../../../index';
import { invalid } from '../errors';
import { FONT_PROPERTIES, type FontTarget } from '../model/font';
import {
	FILL_PROPERTIES,
	LINE_PROPERTIES,
	type FillTarget,
	type StyleHolder,
} from '../model/paint';
import { shapeId, type ShapeModel } from '../model/shapes';
import {
	alignSpan,
	alignmentsIn,
	bulletsIn,
	replaceSpan,
	setBullets,
	styleSpan,
	stylesIn,
} from '../model/text-ranges';
import { plainText, type Span } from '../model/text-pieces';
import { ClientObject } from '../runtime/client-object';
import { queueCall, queueItem } from '../runtime/calls';
import type { ObjectMembers, PropertyMember } from '../runtime/object-types';
import { hasNonXml } from '../../../../xml/lite-node';
import { EnumMap, booleanValue, common, numberValue } from '../runtime/values';
import {
	HyperlinkScopedCollection,
	linkOfText,
	type Hyperlink,
	type HyperlinkAddOptions,
} from './hyperlinks';
import { TextFrame, type FrameModel } from './text-frame';

export class ShapeFont extends ClientObject {
	declare bold: boolean | null;
	declare italic: boolean | null;
	declare strikethrough: boolean | null;
	/** `#RRGGBB`; an HTML colour name can be set too. */
	declare color: string | null;
	declare name: string | null;
	/** Points. */
	declare size: number | null;
	/** A `ShapeFontUnderlineStyle`. */
	declare underline: string | null;

	static readonly members: ObjectMembers<FontTarget> = { properties: FONT_PROPERTIES };
}

export class ShapeFill extends ClientObject {
	declare foregroundColor: string;
	declare transparency: number | null;
	/** A `ShapeFillType`. */
	declare readonly type: string;

	static readonly members: ObjectMembers<FillTarget> = { properties: FILL_PROPERTIES };

	clear(): void {
		queueCall<FillTarget>(this, 'clear', [], (fill) => fill.clear());
	}

	setSolidColor(color: string): void {
		queueCall<FillTarget>(this, 'setSolidColor', [color], (fill, [value], transaction) =>
			FILL_PROPERTIES['foregroundColor']?.set?.(fill, value, transaction),
		);
	}
}

export class ShapeLineFormat extends ClientObject {
	declare color: string;
	/** A `ShapeLineDashStyle`. */
	declare dashStyle: string | null;
	/** A `ShapeLineStyle`. */
	declare style: string | null;
	declare transparency: number | null;
	declare visible: boolean;
	/** Points. */
	declare weight: number | null;

	static readonly members: ObjectMembers<StyleHolder<ShapeStyle>> = { properties: LINE_PROPERTIES };
}

const ALIGNMENTS = new EnumMap<NonNullable<TextStyle['align']>>({
	Left: 'left',
	Center: 'center',
	Right: 'right',
	Justify: 'justify',
	JustifyLow: 'justLow',
	Distributed: 'dist',
	ThaiDistributed: 'thaiDist',
});

/** A horizontal alignment, read from and written to paragraphs of any kind. */
export const alignmentProperty = <M>(
	read: (model: M) => readonly string[],
	write: (model: M, align: NonNullable<TextStyle['align']>) => void,
): PropertyMember<M> => ({
	get: (model) => {
		const align = common(read(model));
		return align === null ? null : ALIGNMENTS.name(align);
	},
	set: (model, value) => write(model, ALIGNMENTS.stored(value)),
});

export interface RangeModel {
	shape: ShapeModel;
	element: PptxElementWithText;
	/** Where the range is; the object keeps it, so a change of its text moves its end. */
	extent: Span | undefined;
	move(extent: Span): void;
}

export const spanOf = ({ element, extent }: RangeModel): Span => {
	const { length } = plainText(element);
	return extent
		? { start: Math.min(extent.start, length), end: Math.min(extent.end, length) }
		: { start: 0, end: length };
};

export class BulletFormat extends ClientObject {
	declare visible: boolean | null;

	static readonly members: ObjectMembers<RangeModel> = {
		properties: {
			visible: {
				get: (range) => common(bulletsIn(range.element, spanOf(range))),
				set: (range, value) => setBullets(range.element, spanOf(range), booleanValue(value)),
			},
		},
	};
}

export class ParagraphFormat extends ClientObject {
	/** A `ParagraphHorizontalAlignment`. */
	declare horizontalAlignment: string | null;
	declare readonly bulletFormat: BulletFormat;

	static readonly members: ObjectMembers<RangeModel> = {
		properties: {
			horizontalAlignment: alignmentProperty(
				(range) => alignmentsIn(range.element, spanOf(range)),
				(range, align) => alignSpan(range.element, spanOf(range), align),
			),
		},
		navigation: { bulletFormat: { type: () => BulletFormat, get: (range) => range } },
	};
}

const setText = (range: RangeModel, value: unknown) => {
	if (typeof value !== 'string') throw invalid('Expected a string');
	// A line break is `\v`, which XML itself cannot hold; the runs keep it as `a:br`.
	if (hasNonXml(value.replaceAll('\v', '')))
		throw invalid('The text has characters a presentation cannot store');
	const span = spanOf(range);
	replaceSpan(range.element, range.extent && span, value);
	const { length } = value.replace(/\r\n?/gu, '\n');
	range.move({ start: span.start, end: span.start + length });
};

const setExtent = (range: RangeModel, start: number, length: number) => {
	const total = plainText(range.element).length;
	if (![start, length].every(Number.isInteger) || start < 0 || length < 0 || start + length > total)
		throw invalid(`The range is outside the text, which has ${total} characters`);
	range.move({ start, end: start + length });
};

export class TextRange extends ClientObject {
	/** Paragraphs are separated by `\n`, line breaks are `\v`. */
	declare text: string;
	/** The position in the text frame. */
	declare start: number;
	declare length: number;
	declare readonly font: ShapeFont;
	declare readonly paragraphFormat: ParagraphFormat;
	declare readonly hyperlinks: HyperlinkScopedCollection;

	static readonly members: ObjectMembers<RangeModel> = {
		properties: {
			text: {
				get: (range) => {
					const { start, end } = spanOf(range);
					return plainText(range.element).slice(start, end);
				},
				set: setText,
			},
			start: {
				get: (range) => spanOf(range).start,
				set: (range, value) => {
					const { end } = spanOf(range);
					const start = numberValue(value, 0, Number.MAX_SAFE_INTEGER);
					setExtent(range, start, Math.max(0, end - start));
				},
			},
			length: {
				get: (range) => spanOf(range).end - spanOf(range).start,
				set: (range, value) =>
					setExtent(range, spanOf(range).start, numberValue(value, 0, Number.MAX_SAFE_INTEGER)),
			},
		},
		navigation: {
			font: {
				type: () => ShapeFont,
				get: (range): FontTarget => ({
					styles: () => stylesIn(range.element, spanOf(range)),
					apply: (updates) => styleSpan(range.element, spanOf(range), updates),
				}),
			},
			paragraphFormat: { type: () => ParagraphFormat, get: (range) => range },
			hyperlinks: { type: () => HyperlinkScopedCollection, get: (range) => range },
		},
	};

	/** Makes the text of the range a link, in place of the links it has. */
	setHyperlink(options: HyperlinkAddOptions): Hyperlink {
		return linkOfText(this, options);
	}

	/** Part of the range: `length` characters from `start`, or all that follow. */
	getSubstring(start: number, length?: number): TextRange {
		return queueItem<RangeModel, { extent: Span }, TextRange>(
			this,
			TextRange,
			'getSubstring',
			length === undefined ? [start] : [start, length],
			{
				pick: (range, args) => {
					const own = spanOf(range);
					const size = own.end - own.start;
					const from = numberValue(args[0], 0, size);
					const count = args[1] === undefined ? size - from : numberValue(args[1], 0, size - from);
					if (!Number.isInteger(from) || !Number.isInteger(count))
						throw invalid('Expected whole numbers');
					return { extent: { start: own.start + from, end: own.start + from + count } };
				},
				find: (range, key, transaction): RangeModel => ({
					shape: range.shape,
					element: range.element,
					extent: key.extent,
					move: (extent) => {
						const before = key.extent;
						transaction.onFailure(() => {
							key.extent = before;
						});
						key.extent = extent;
					},
				}),
			},
		);
	}

	getParentTextFrame(): TextFrame {
		return queueItem<RangeModel, string, TextFrame>(this, TextFrame, 'getParentTextFrame', [], {
			pick: ({ shape }) => shapeId(shape),
			find: ({ shape, element }): FrameModel => ({ shape, element }),
		});
	}
}
