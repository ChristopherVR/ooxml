import { projectionMatrix, type Point2, type VisioMatrix, type VisioShape } from 'ooxml-core/visio';
import { isTurned, turnMatrix, type SolidRender } from 'ooxml-core/visio/ui';
import { svgElement } from './render-svg';

/**
 * 3-D rotation: a parallel projection of the flat shape about its centre, as a matrix on a wrapper
 * group. A shape drawn through `solidRender` has its outline projected point by point instead, and
 * only its text and pictures take a matrix, see `flatContent`. Visio's own SVG export ignores the
 * rotation, its raster export draws it.
 */
export function rotation3dWrapper(
	shape: VisioShape,
	solid: SolidRender | undefined,
	world: VisioMatrix,
	centre?: Point2,
): SVGGElement | undefined {
	if (!solid && !isTurned(shape)) return undefined;
	const wrapper = svgElement('g');
	wrapper.dataset.rotation3d = '';
	if (!solid)
		wrapper.setAttribute('transform', `matrix(${turnMatrix(shape, world, centre).join(' ')})`);
	return wrapper;
}
/**
 * The container for text and pictures of a shape drawn from projected paths: the pinhole
 * projection of the shape's box fitted by one affine matrix (`projectionMatrix`), so the content
 * follows the perspective's overall foreshortening and shear. `converge` adds its convergence.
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
