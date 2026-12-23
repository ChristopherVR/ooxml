/** The options of the calls that add shapes. */
import { pointsToPixels } from '../../tools/point-units';
import { invalid, unsupported } from '../errors';
import { numberValue } from '../runtime/values';

/** Where a new shape goes, in points. */
export interface ShapeAddOptions {
	left?: number;
	top?: number;
	width?: number;
	height?: number;
}

export interface TableAddOptions extends ShapeAddOptions {
	/** The text of every cell, by row. */
	values?: string[][];
}

/** The options of an `add...` call. One this model does not know is refused, not dropped. */
export function optionsOf(value: unknown, known: readonly string[]): Record<string, unknown> {
	if (value === undefined || value === null) return {};
	if (typeof value !== 'object' || Array.isArray(value))
		throw invalid('Expected an options object');
	const options = value as Record<string, unknown>;
	for (const name of Object.keys(options))
		if (!known.includes(name)) throw unsupported(`The option "${name}" is not supported`);
	return options;
}

export const PLACE = ['left', 'top', 'width', 'height'] as const;

export function placeOf(options: Record<string, unknown>) {
	const pixels = (name: (typeof PLACE)[number], min?: number) =>
		options[name] === undefined ? undefined : pointsToPixels(numberValue(options[name], min));
	const place = {
		x: pixels('left'),
		y: pixels('top'),
		width: pixels('width', 0),
		height: pixels('height', 0),
	};
	return Object.fromEntries(Object.entries(place).filter(([, value]) => value !== undefined)) as {
		x?: number;
		y?: number;
		width?: number;
		height?: number;
	};
}
