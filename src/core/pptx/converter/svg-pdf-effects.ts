// Its own module: the PDF export loads it with the first object that has more than a plain shadow.
import { composeAffine, type AffineMatrix } from '../../geometry/affine';
import { SOFT_EDGE_BLUR_FACTOR, SOFT_EDGE_ERODE_FACTOR } from '../editor/render/effect-profile';
import { blurred, filtered, positive, type EffectPainter } from './svg-object-effects';
import { svgObjects } from './svg-objects';
import { svgAttributes as attrs } from './svg-xml';

/**
 * The effects of an object as the filter chain the PDF writer paints (`readShapeEffects` in
 * `pdf/write/pdf-svg-effects.ts`): the object's own first, and what lies lowest last. Each step
 * holds what the writer reads; browsers get other filters (`paintForBrowser`).
 */
export const paintForPdf: EffectPainter = (body, size, effects, outset, { define }) => {
	const { softEdge, blur, inner, cast, glow } = effects;
	const steps: string[] = [];
	if (positive(softEdge))
		steps.push(
			`<feMorphology operator="erode"${attrs({ radius: softEdge * SOFT_EDGE_ERODE_FACTOR })}/>` +
				`<feGaussianBlur${attrs({ stdDeviation: softEdge * SOFT_EDGE_BLUR_FACTOR })}/><feComposite/>`,
		);
	if (inner)
		steps.push(
			// The writer moves the hole; the shadow lies on the side its offset points to.
			`<feOffset${attrs({ dx: -inner.offsetX, dy: -inner.offsetY })}/>` +
				`<feGaussianBlur${attrs({ stdDeviation: inner.blur / 2 })}/><feComposite/>` +
				`<feFlood${paint(inner)}/><feComposite/><feComposite/>`,
		);
	for (const shadow of cast ? [cast] : effects.shadows) {
		const matrix = softened(
			cast?.matrix ?? [1, 0, 0, 1, shadow.offsetX, shadow.offsetY],
			size,
			softEdge,
		);
		steps.push(
			`<feDropShadow${attrs({
				dx: shadow.offsetX,
				dy: shadow.offsetY,
				stdDeviation: Math.hypot(
					shadow.blur / 2,
					positive(softEdge) ? softEdge * SOFT_EDGE_BLUR_FACTOR : 0,
				),
				'data-matrix': cast || positive(softEdge) ? matrix.join(' ') : undefined,
			})}${paint(shadow)}/>`,
		);
	}
	if (glow)
		steps.push(
			`<feMorphology operator="dilate"${attrs({ radius: glow.spread })}/>` +
				`<feGaussianBlur${attrs({ stdDeviation: glow.blur / 2 })}/><feFlood${paint(glow)}/><feComposite/><feMerge/>`,
		);
	const own = positive(blur) ? blurred(body, size, blur, outset, define) : body;
	return steps.length
		? filtered(own, define, (id) => `<filter${attrs({ id })}>${steps.join('')}</filter>`)
		: own;
};

/**
 * A shadow is cast by the softened object. The writer casts the whole outline, so this draws it
 * smaller by what the soft edge takes away.
 */
function softened(
	matrix: AffineMatrix,
	{ width, height }: { width: number; height: number },
	softEdge = 0,
): AffineMatrix {
	const kept = (side: number) =>
		side > 0 && softEdge > 0 ? Math.max(0, 1 - (2 * softEdge * SOFT_EDGE_ERODE_FACTOR) / side) : 1;
	const [x, y] = [kept(width), kept(height)];
	return composeAffine(matrix, [x, 0, 0, y, ((1 - x) * width) / 2, ((1 - y) * height) / 2]);
}

const paint = ({ color, opacity }: { color: string; opacity: number }) =>
	attrs({ 'flood-color': color, 'flood-opacity': opacity });

/** The effects of whole objects for one PDF page; `report` receives what is left out. */
export const pdfObjects = (
	data: Parameters<typeof svgObjects>[0],
	report: (what: string) => void,
) => svgObjects(data, paintForPdf, report);
