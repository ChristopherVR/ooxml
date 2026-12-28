import { effectiveCells, stencilTemplate } from './edit-stencil-connector';
import { isStencilLine } from './edit-stencil-line';
import { stencilPath } from './edit-stencil-path';
import { attribute, children } from './sheet';

/**
 * Routable connector masters (ObjType 2) with a transform of their own: a pin at
 * `BeginX+Width/2`, a box turned along its run, a flipped box. Visio routes any such shape and
 * stores the bends as local rows of the instance, in whatever frame the master's formulas give it.
 *
 * So nothing is assumed about the formulas: the transform is recalculated from them for the new
 * ends, and the routed vertices are carried back through it into the shape's coordinates. The path
 * is then on the page where it was routed, whichever way the box lies.
 * https://learn.microsoft.com/en-us/office/client-developer/visio/objtype-cell-miscellaneous-section
 */
export function isRoutedStencilLine(shape: Element | undefined): boolean {
	if (!shape || !isStencilLine(shape)) return false;
	const template = stencilTemplate(shape)!;
	if (Number(attribute(effectiveCells(shape).get('ObjType'), 'V')) !== 2) return false;
	const sections = (source: Element) =>
		children(source, 'Section').filter((node) => attribute(node, 'N') === 'Geometry');
	if (sections(template).length !== 1 || !stencilPath(shape)) return false;
	const rows = children(sections(template)[0], 'Row');
	if (
		rows.some(
			(row, index) =>
				attribute(row, 'IX') !== String(index + 1) ||
				!(index ? /^(Rel)?LineTo$/ : /^(Rel)?MoveTo$/).test(attribute(row, 'T') ?? ''),
		)
	)
		return false;
	// A path whose points all follow the box is drawn by the master itself (`layoutStencilLine`).
	// A point saved as a plain number is a bend, or an end, that a route put there.
	return [template, shape].some((source) =>
		children(sections(source)[0], 'Row').some(
			(row) =>
				!/^Rel/.test(attribute(row, 'T') ?? '') &&
				children(row, 'Cell').some(
					(cell) =>
						['X', 'Y'].includes(attribute(cell, 'N') ?? '') &&
						!cell.hasAttribute('F') &&
						(source === shape || Number(attribute(cell, 'V')) !== 0),
				),
		),
	);
}
