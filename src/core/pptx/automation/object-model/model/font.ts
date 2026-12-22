/** What `ShapeFont` reads and writes, for the text of a shape and of a table cell alike. */
import type { TextStyle, UnderlineStyle } from '../../../index';
import { pixelsToPoints, pointsToPixels } from '../../tools/point-units';
import type { PropertyMember } from '../runtime/object-types';
import {
	EnumMap,
	booleanValue,
	colorValue,
	common,
	numberValue,
	textValue,
} from '../runtime/values';
import { invalid } from '../errors';

export interface FontTarget {
	/** The styles of its runs, in `TextStyle` units (sizes in pixels). */
	styles(): TextStyle[];
	apply(updates: Partial<TextStyle>): void;
}

const UNDERLINES = new EnumMap<UnderlineStyle>({
	None: 'none',
	Single: 'sng',
	Double: 'dbl',
	Heavy: 'heavy',
	Dotted: 'dotted',
	DottedHeavy: 'dottedHeavy',
	Dash: 'dash',
	DashHeavy: 'dashHeavy',
	DashLong: 'dashLong',
	DashLongHeavy: 'dashLongHeavy',
	DotDash: 'dotDash',
	DotDashHeavy: 'dotDashHeavy',
	DotDotDash: 'dotDotDash',
	DotDotDashHeavy: 'dotDotDashHeavy',
	Wavy: 'wavy',
	WavyHeavy: 'wavyHeavy',
	WavyDouble: 'wavyDbl',
});

const flag = (key: 'bold' | 'italic' | 'strikethrough'): PropertyMember<FontTarget> => ({
	get: (font) => common(font.styles().map((style) => style[key] ?? false)),
	set: (font, value) => font.apply({ [key]: booleanValue(value) }),
});

/** `a:rPr/@sz` when nothing sets one, in points. */
const DEFAULT_SIZE = 18;

/** A colour a script sets replaces a theme colour and any other paint of the text. */
const plainColor = (color: string): Partial<TextStyle> => ({
	color,
	colorRef: undefined,
	colorXml: undefined,
	textFillNone: undefined,
	textFillGradient: undefined,
	textFillGradientStops: undefined,
	textFillPattern: undefined,
	textFillBlipXml: undefined,
	textFillBlipUrl: undefined,
});

export const FONT_PROPERTIES: Record<string, PropertyMember<FontTarget>> = {
	bold: flag('bold'),
	italic: flag('italic'),
	strikethrough: flag('strikethrough'),
	color: {
		get: (font) => common(font.styles().map((style) => style.color ?? '')),
		set: (font, value) => font.apply(plainColor(colorValue(value))),
	},
	name: {
		get: (font) => common(font.styles().map((style) => style.fontFamily ?? '')),
		set: (font, value) => {
			const name = textValue(value).trim();
			if (!name || name.length > 255) throw invalid('Expected a font name');
			font.apply({ fontFamily: name });
		},
	},
	size: {
		get: (font) =>
			common(
				font
					.styles()
					.map(({ fontSize }) =>
						fontSize === undefined
							? DEFAULT_SIZE
							: Math.round(pixelsToPoints(fontSize) * 100) / 100,
					),
			),
		set: (font, value) => font.apply({ fontSize: pointsToPixels(numberValue(value, 1, 4000)) }),
	},
	underline: {
		get: (font) =>
			common(
				font
					.styles()
					.map((style) =>
						style.underline ? UNDERLINES.name(style.underlineStyle ?? 'sng') : 'None',
					),
			),
		set: (font, value) => {
			const underlineStyle = UNDERLINES.stored(value);
			font.apply(
				underlineStyle === 'none'
					? { underline: false, underlineStyle: undefined }
					: { underline: true, underlineStyle },
			);
		},
	},
};
