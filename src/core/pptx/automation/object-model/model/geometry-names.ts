import { ST_SHAPE_TYPE_VALUES } from '../../../../geometry/preset-geometry-names';
import { EnumMap } from '../runtime/values';

/** Where the public name of a geometry is not its preset name in capitals. */
const RENAMED: Readonly<Record<string, string>> = {
	diagStripe: 'DiagonalStripe',
	lineInv: 'LineInverse',
	rect: 'Rectangle',
	rtTriangle: 'RightTriangle',
	round1Rect: 'Round1Rectangle',
	round2DiagRect: 'Round2DiagonalRectangle',
	round2SameRect: 'Round2SameRectangle',
	roundRect: 'RoundRectangle',
	snip1Rect: 'Snip1Rectangle',
	snip2DiagRect: 'Snip2DiagonalRectangle',
	snip2SameRect: 'Snip2SameRectangle',
	snipRoundRect: 'SnipRoundRectangle',
	wedgeRoundRectCallout: 'WedgeRRectCallout',
};

/** `GeometricShapeType` names by preset. Lines and connectors are added with `addLine`. */
export const GEOMETRY_NAMES: Readonly<Record<string, string>> = Object.fromEntries(
	ST_SHAPE_TYPE_VALUES.filter((preset) => preset !== 'line' && !/Connector\d$/u.test(preset)).map(
		(preset) => [RENAMED[preset] ?? preset.charAt(0).toUpperCase() + preset.slice(1), preset],
	),
);

export const GEOMETRIES = new EnumMap(GEOMETRY_NAMES);
