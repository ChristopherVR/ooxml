import {
	bevelFilter,
	isTurned,
	projectionMatrix,
	turnMatrix,
	type SolidRender,
	type VisioMatrix,
	type VisioShape,
} from 'ooxml-core/visio';
import { composeVisioTransform } from 'ooxml-core/visio/ui';
import { svgElement } from './render-svg';

let bevelId = 0;

/**
 * Bevel: the shape's filled geometry becomes a height field and is lit by the filter `bevelFilter`
 * works out, over the shape's own fill.
 *
 * Straight edges follow the profile; corners are rounded by the blur where Visio mitres them. See
 * `bevel-shading.ts` for what was measured.
 */
export function renderBevel(
	shape: VisioShape,
	paths: readonly SVGPathElement[],
	defs: SVGDefsElement,
	world: VisioMatrix,
	solid?: SolidRender,
): SVGGElement | undefined {
	const filled = paths.filter((path) => path.getAttribute('fill') !== 'none');
	const plan =
		filled.length &&
		bevelFilter(
			shape,
			!solid && isTurned(shape) ? composeVisioTransform(world, turnMatrix(shape)) : world,
			solid?.bounds ?? { x: 0, y: 0, width: shape.width, height: shape.height },
			solid &&
				composeVisioTransform(world, projectionMatrix(solid.projection, shape.width, shape.height)),
		);
	if (!plan) return undefined;
	const add = (
		parent: Element,
		name: keyof SVGElementTagNameMap,
		attributes: Record<string, string | number>,
	) => {
		const node = svgElement(name);
		for (const [key, value] of Object.entries(attributes)) node.setAttribute(key, String(value));
		parent.append(node);
		return node;
	};
	const id = `visio-bevel-${++bevelId}`;
	const filter = add(defs, 'filter', {
		id,
		filterUnits: 'userSpaceOnUse',
		'color-interpolation-filters': 'sRGB',
		...plan.region,
	});
	const merge: string[] = [];
	const { lift, shading } = plan;
	if (lift > 0) {
		add(filter, 'feFlood', { 'flood-color': '#ffffff', 'flood-opacity': lift, result: 'lift' });
		merge.push('lift');
	}
	if (shading) {
		add(filter, 'feGaussianBlur', {
			in: 'SourceAlpha',
			stdDeviation: shading.blur,
			result: 'blurred',
		});
		add(add(filter, 'feComponentTransfer', { in: 'blurred', result: 'height' }), 'feFuncA', {
			type: 'table',
			tableValues: shading.table.join(' '),
		});
		const { surfaceScale, azimuth, elevation, smooth, shade, highlight } = shading;
		const lit = add(filter, 'feDiffuseLighting', {
			in: 'height',
			surfaceScale,
			diffuseConstant: 1,
			'lighting-color': '#ffffff',
			result: 'lit',
		});
		add(lit, 'feDistantLight', { azimuth, elevation });
		if (smooth) add(filter, 'feGaussianBlur', { in: 'lit', stdDeviation: smooth, result: 'lit' });
		for (const [color, { k, k0 }] of [shade, highlight].entries()) {
			const result = `side${color}`;
			add(filter, 'feColorMatrix', {
				in: 'lit',
				type: 'matrix',
				values: `${`0 0 0 0 ${color} `.repeat(3)} ${k} 0 0 0 ${k0}`,
				result,
			});
			merge.push(result);
		}
	}
	const all = add(filter, 'feMerge', { result: 'both' });
	for (const name of merge) add(all, 'feMergeNode', { in: name });
	add(filter, 'feComposite', { in: 'both', in2: 'SourceAlpha', operator: 'in' });
	const group = svgElement('g');
	group.dataset.bevel = '';
	group.dataset.bevelType = String(shape.style.bevel!.type);
	group.setAttribute('pointer-events', 'none');
	group.setAttribute('aria-hidden', 'true');
	group.setAttribute('filter', `url(#${id})`);
	group.setAttribute('transform', `matrix(${plan.inverse.join(' ')} 0 0)`);
	// Light and shade cover the fill, so they are as see-through as it is.
	if (shape.style.fillOpacity < 1) group.setAttribute('opacity', String(shape.style.fillOpacity));
	for (const source of filled)
		add(group, 'path', {
			d: source.getAttribute('d') ?? '',
			transform: `matrix(${plan.matrix.join(' ')} 0 0)`,
			// Only the alpha is read. A viewer without these filters shows the plain fill, not black.
			fill: shape.style.fill === 'none' ? '#808080' : shape.style.fill,
			stroke: 'none',
		});
	return group;
}

/**
 * 3-D rotation: a parallel projection of the flat shape about its centre, as a matrix on a wrapper
 * group. A shape drawn through `solidRender` has its outline projected point by point instead, and
 * only its text and pictures take a matrix, see `flatContent`. Visio's own SVG export ignores the
 * rotation, its raster export draws it.
 */
export function rotation3dWrapper(
	shape: VisioShape,
	solid: SolidRender | undefined,
): SVGGElement | undefined {
	if (!solid && !isTurned(shape)) return undefined;
	const wrapper = svgElement('g');
	wrapper.dataset.rotation3d = '';
	// Marks what a PDF simplifies: a flat member under a parallel projection is exact.
	if (solid && (solid.projection.perspective || shape.style.extrusion))
		wrapper.dataset.solid3d = '';
	if (!solid) wrapper.setAttribute('transform', `matrix(${turnMatrix(shape).join(' ')})`);
	return wrapper;
}
/**
 * The container for text and pictures of a shape drawn from projected paths: the pinhole
 * projection of the shape's box fitted by one affine matrix (`projectionMatrix`), so the content
 * follows the perspective's overall foreshortening and shear but not its convergence.
 */
export function flatContent(shape: VisioShape, solid: SolidRender): SVGGElement {
	const wrapper = svgElement('g');
	wrapper.dataset.solidFlat = '';
	wrapper.setAttribute(
		'transform',
		`matrix(${projectionMatrix(solid.projection, shape.width, shape.height).join(' ')})`,
	);
	return wrapper;
}
