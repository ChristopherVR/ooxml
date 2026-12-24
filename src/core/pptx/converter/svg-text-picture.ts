import type { TextStyle } from '../core/types/text';
import { svgBackgroundTilePattern } from './svg-background-tile';
import { svgAttributes as attrs } from './svg-xml';

/** The paints of the pictures that already fill text on a slide, by address. */
export type SvgTextPictures = Record<'stretch' | 'tile', Map<string, string>>;

/** Whether the run's picture fill is one the file carries, and not a path or a web address. */
export const hasTextPicture = ({ textFillBlipUrl }: TextStyle): boolean =>
	/^(?:data:image\/|blob:)/iu.test(textFillBlipUrl ?? '');

/**
 * The paint of a run filled with a picture (`a:rPr/a:blipFill`), as a reference to a pattern that
 * runs with the same picture share. A stretched picture covers the box a reader takes for the
 * text, which is its whole line and not the run alone; a tiled one repeats at its own size from
 * the corner of the text's shape. `undefined` when there is no picture that can be drawn.
 */
export function svgTextPicture(
	style: TextStyle,
	drawn: SvgTextPictures,
	/** Adds a definition and gives its id. */
	define: (markup: (id: string) => string) => string,
): string | undefined {
	const url = style.textFillBlipUrl;
	if (!url || !hasTextPicture(style)) return undefined;
	const mode = style.textFillBlipMode === 'tile' ? 'tile' : 'stretch';
	const known = drawn[mode].get(url);
	if (known) return known;
	const image = (width: number, height: number) =>
		`<image${attrs({ width, height, preserveAspectRatio: 'none', href: url })} />`;
	const id = define(
		(id) =>
			// Tiles need the size of the picture, which cannot be read from every format.
			(mode === 'tile' &&
				svgBackgroundTilePattern(
					id,
					{ width: 1, height: 1, tileScaleX: 1, tileScaleY: 1 },
					url,
					image,
				)) ||
			`<pattern${attrs({
				id,
				width: 1,
				height: 1,
				viewBox: '0 0 100 100',
				preserveAspectRatio: 'none',
			})}>${image(100, 100)}</pattern>`,
	);
	const paint = `url(#${id})`;
	drawn[mode].set(url, paint);
	return paint;
}
