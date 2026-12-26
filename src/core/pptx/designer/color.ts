/**
 * Text that stays readable on what an idea puts behind it. New colours are theme references, so
 * they follow a later change of theme.
 *
 * @module pptx/designer/color
 */
import { contrastRatio } from '../../color/contrast';
import { resolveThemeColorRef } from '../core/color/theme-color-ref';
import type { PptxElement, PptxThemeColorRef } from '../core/types';
import { isTextElement, paragraphsOf } from './text';
import type { DesignBox, DesignDecoration, DesignInput } from './types';

/** WCAG 2.1 AA for text of any size. */
export const MIN_CONTRAST = 4.5;

const TEXT_COLORS: readonly PptxThemeColorRef[] = [
	{ scheme: 'bg1' },
	{ scheme: 'tx1' },
	{ scheme: 'bg2' },
	{ scheme: 'tx2' },
];

/** The slide's own colour, or `undefined` when it is a picture, pattern or gradient. */
function slideColor({ slide, themeColorMap }: DesignInput): string | undefined {
	if (slide.backgroundImage || slide.backgroundGradient || slide.backgroundPattern)
		return undefined;
	const own = slide.backgroundColor;
	if (own?.startsWith('#')) return own;
	return own ? undefined : resolveThemeColorRef({ scheme: 'bg1' }, themeColorMap);
}

function sharedArea(a: DesignBox, b: DesignBox): number {
	const width = Math.min(a.x + a.width, b.x + b.width) - Math.max(a.x, b.x);
	const height = Math.min(a.y + a.height, b.y + b.height) - Math.max(a.y, b.y);
	return width > 0 && height > 0 ? width * height : 0;
}

/** The colours `box` lies on, or `undefined` when it touches one that is not known. */
export function colorsBehind(
	box: DesignBox,
	decorations: readonly DesignDecoration[],
	input: DesignInput,
): string[] | undefined {
	const colors: string[] = [];
	const area = Math.max(1, box.width * box.height);
	for (const decoration of [...decorations].reverse()) {
		const share = sharedArea(box, decoration) / area;
		if (share < 0.005) continue;
		const color = resolveThemeColorRef(decoration.fill, input.themeColorMap);
		if (!color) return undefined;
		colors.push(color);
		if (share > 0.995) return colors;
	}
	const under = slideColor(input);
	if (!under) return undefined;
	return [...colors, under];
}

const isReadable = (color: string | undefined, behind: readonly string[]): boolean =>
	color !== undefined && behind.every((back) => (contrastRatio(color, back) ?? 0) >= MIN_CONTRAST);

/**
 * The element with every piece of its text readable on `behind`: a colour that already is stays,
 * the others get the theme's best text colour. `undefined` when no theme colour is readable there.
 */
export function readableText(
	element: PptxElement,
	behind: readonly string[],
	input: DesignInput,
): PptxElement | undefined {
	if (!isTextElement(element) || paragraphsOf(element).length === 0) return element;
	const plain = resolveThemeColorRef({ scheme: 'tx1' }, input.themeColorMap);
	const box = element.textStyle?.color ?? plain;
	const segments = element.textSegments ?? [];
	const isFine = (color: string | undefined): boolean => isReadable(color ?? box, behind);
	if (
		segments.length > 0 ? segments.every(({ style }) => isFine(style.color)) : isFine(undefined)
	) {
		return element;
	}
	const colorRef = TEXT_COLORS.find((ref) =>
		isReadable(resolveThemeColorRef(ref, input.themeColorMap), behind),
	);
	if (!colorRef) return undefined;
	const color = resolveThemeColorRef(colorRef, input.themeColorMap);
	return {
		...element,
		textStyle: { ...element.textStyle, color, colorRef },
		...(element.textSegments && {
			textSegments: segments.map((segment) => {
				if (isFine(segment.style.color)) return segment;
				const { colorXml: _replaced, ...style } = segment.style;
				return { ...segment, style: { ...style, color, colorRef } };
			}),
		}),
	};
}
