import type { VisioMatrix, VisioShape } from '../model';
import type { SolidRender } from '../scene-3d';
import { composeVisioTransform } from './fill-pattern-transform';
import { moveVisioBox, padVisioBox, type VisioBox } from './path-box';

/** Room for text that runs over its block: about as tall as its lines are. */
export function visioTextRoom({ text }: VisioShape, world: VisioMatrix): VisioBox | undefined {
	if (text.hidden || !text.plainText) return undefined;
	const size = Math.max(text.fontSize, ...text.runs.map((run) => run.fontSize));
	const lines =
		text.plainText.split('\n').length +
		(text.plainText.length * size) / Math.max(text.vertical ? text.height : text.width, size);
	const room = Math.min(lines * size * 1.5, 50);
	const [across, down] = text.vertical ? [room, size] : [size, room];
	return moveVisioBox(
		padVisioBox([0, 0, text.width, text.height], across, down),
		composeVisioTransform(world, text.transform),
	);
}

/** A shape's own box in its own inches, or where its projected outline reaches. */
export const shapeBox = (
	{ width, height }: VisioShape,
	bounds?: SolidRender['bounds'] | undefined,
): VisioBox =>
	bounds
		? [bounds.x, bounds.y, bounds.x + bounds.width, bounds.y + bounds.height]
		: [Math.min(0, width), Math.min(0, height), Math.max(0, width), Math.max(0, height)];

export const visioBoxPath = ([left, bottom, right, top]: VisioBox): string =>
	`M ${left} ${bottom} H ${right} V ${top} H ${left} Z`;

/** A `transform` attribute as the renderer writes it: with spaces and without rotations. */
export function readVisioTransform(value: string | null): VisioMatrix {
	let result: VisioMatrix = [1, 0, 0, 1, 0, 0];
	for (const [, name, values] of value?.matchAll(/(matrix|scale|translate)\(([^()]*)\)/g) ?? []) {
		const [a = 0, b = 0, c = 0, d = 0, e = 0, f = 0] = values!.split(' ').map(Number);
		result = composeVisioTransform(
			result,
			name === 'matrix'
				? [a, b, c, d, e, f]
				: name === 'scale'
					? [a, 0, 0, b, 0, 0]
					: [1, 0, 0, 1, a, b],
		);
	}
	return result;
}
