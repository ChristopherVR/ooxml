// Print Layout equations: Office Math drawn as SVG by the shared math box model, so the size the
// engine reserves on the line is the size that is painted.
import { drawEquation } from '../../math/omml-svg';
import { cssHex } from './adapt-table';
import type { LayoutObject } from './input';

const cache = new Map<string, LayoutObject | null>();
const CACHE_LIMIT = 256;

/**
 * The inline object for an equation at `sizePx`, empty arguments drawn as placeholders as Word
 * shows them; undefined when its markup cannot be read or holds nothing that
 * can be drawn (the caller then shows a marker).
 */
export function equationObject(
	omml: string,
	sizePx: number,
	display = false,
	color?: string,
): LayoutObject | undefined {
	const ink = cssHex(color);
	const key = `${sizePx}|${display}|${ink ?? ''}|${omml}`;
	const hit = cache.get(key);
	if (hit !== undefined) return hit ?? undefined;
	const drawing = drawEquation(omml, sizePx, 'Equation', { display, placeholders: true });
	const object: LayoutObject | null = drawing
		? {
				partName: '',
				contentType: '',
				widthPx: drawing.widthPx,
				heightPx: drawing.heightPx,
				descentPx: drawing.descentPx,
				chart: {
					svg: ink ? drawing.svg.replace('<svg ', `<svg color="${ink}" `) : drawing.svg,
					label: 'Equation',
					equation: true,
				},
			}
		: null;
	if (cache.size >= CACHE_LIMIT) cache.delete(cache.keys().next().value as string);
	cache.set(key, object);
	return object ?? undefined;
}
