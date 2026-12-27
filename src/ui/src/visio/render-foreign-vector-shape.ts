import type { VisioShape } from 'ooxml-core/visio';
import type { ForeignVectorBudget, VisioLineContext } from 'ooxml-core/visio/ui';
import { renderForeignVector } from './render-foreign-vector';
import { clipPicture } from './render-picture-clip';

/** Core supplies shape-local placement; converter coordinates have a downward Y axis. */
export function renderForeignVectorShape(
	shape: VisioShape,
	budget: ForeignVectorBudget,
	context: VisioLineContext,
): SVGGElement | undefined {
	const foreign = shape.foreignVector;
	if (!foreign) return undefined;
	const node = renderForeignVector(foreign.vector, document, budget, {
		width: foreign.width,
		height: foreign.height,
		context,
	});
	node.setAttribute('width', String(foreign.width));
	node.setAttribute('height', String(foreign.height));
	node.setAttribute(
		'transform',
		`translate(${foreign.x} ${foreign.y + foreign.height}) scale(1 -1)`,
	);
	node.setAttribute('opacity', String(foreign.opacity));
	return clipPicture(shape, node, 'visio-vector-frame');
}
