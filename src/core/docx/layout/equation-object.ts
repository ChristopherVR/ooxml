// Print Layout equations: Office Math drawn as SVG by the shared math box model, so the size the
// engine reserves on the line is the size that is painted.
import { drawEquation } from '../../math/omml-svg';
import { cssHex } from './adapt-table';
import { equationTextFont, hasNormalText, type EquationFonts } from './equation-text-font';
import type { LayoutObject } from './input';

const cache = new Map<string, LayoutObject | null>();
const CACHE_LIMIT = 256;

/** Names the theme or measurer a cached drawing was made with, which never change in place. */
const identities = new WeakMap<object, number>();
let lastIdentity = 0;
function identity(value: object | undefined): number {
	if (!value) return 0;
	const known = identities.get(value);
	if (known) return known;
	identities.set(value, ++lastIdentity);
	return lastIdentity;
}

const fontsKey = ({ latin, hAnsi, eastAsia, theme, fallbacks, measurer }: EquationFonts) =>
	[latin, hAnsi, eastAsia, identity(theme), identity(fallbacks), identity(measurer)].join('\u0001');

/**
 * The inline object for an equation at `sizePx`, empty arguments drawn as placeholders as Word
 * shows them; undefined when its markup cannot be read or holds nothing that
 * can be drawn (the caller then shows a marker). `fonts` are those its normal text is drawn in.
 */
export function equationObject(
	omml: string,
	sizePx: number,
	display = false,
	color?: string,
	fonts?: EquationFonts,
): LayoutObject | undefined {
	const ink = cssHex(color);
	const text = fonts && hasNormalText(omml) ? fonts : undefined;
	const key = `${sizePx}|${display}|${ink ?? ''}|${text ? fontsKey(text) : ''}|${omml}`;
	const hit = cache.get(key);
	if (hit !== undefined) return hit ?? undefined;
	const drawing = drawEquation(omml, sizePx, 'Equation', {
		display,
		placeholders: true,
		...(text && { text: equationTextFont(text) }),
	});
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
