import type { VisioOwnPaint, VisioShape } from '../model';

/** A copy without what a layer paints, of which the own cells may say nothing. */
function plain<T extends Partial<VisioOwnPaint['text']>>(text: T): T {
	const copy = { ...text };
	delete copy.opacity;
	delete copy.backgroundColor;
	delete copy.backgroundOpacity;
	return copy;
}

/**
 * The shape with the paint of its own cells in `style` and `text`, where the color of its layer
 * paints it. Read formatting from this: what is read from the painted shape would be saved as the
 * shape's own. Any other shape is returned as it is.
 */
export function visioOwnPaint(shape: VisioShape): VisioShape {
	const { ownPaint, ...rest } = shape;
	if (!ownPaint) return shape;
	const text = plain(shape.text);
	return {
		...rest,
		style: ownPaint.style,
		text: {
			...text,
			...ownPaint.text,
			runs: text.runs.map((run, index) => ({ ...plain(run), ...ownPaint.runs[index] })),
		},
	};
}
