/** The enumerations scripts name, with the values this object model takes and returns. */
import { GEOMETRY_NAMES } from './model/geometry-names';

type Members<Name extends string> = { readonly [K in Name as Uncapitalize<K>]: K };

/** `{ straight: 'Straight' }` from `'Straight'`. */
const members = <Name extends string>(...names: Name[]) =>
	Object.freeze(
		Object.fromEntries(names.map((name) => [name.charAt(0).toLowerCase() + name.slice(1), name])),
	) as Members<Name>;

export const ConnectorType = members('Curve', 'Elbow', 'Straight');
export const GeometricShapeType: Readonly<Record<string, string>> = members(
	...Object.keys(GEOMETRY_NAMES),
);
export const HyperlinkType = members('Shape', 'TextRange');
export const InsertSlideFormatting = members('KeepSourceFormatting', 'UseDestinationTheme');
export const ParagraphHorizontalAlignment = members(
	'Center',
	'Distributed',
	'Justify',
	'JustifyLow',
	'Left',
	'Right',
	'ThaiDistributed',
);
export const ShapeAutoSize = members(
	'AutoSizeNone',
	'AutoSizeShapeToFitText',
	'AutoSizeTextToFitShape',
);
export const ShapeFillType = members(
	'Gradient',
	'NoFill',
	'Pattern',
	'PictureAndTexture',
	'SlideBackground',
	'Solid',
);
export const ShapeFontUnderlineStyle = members(
	'Dash',
	'DashHeavy',
	'DashLong',
	'DashLongHeavy',
	'DotDash',
	'DotDashHeavy',
	'DotDotDash',
	'DotDotDashHeavy',
	'Dotted',
	'DottedHeavy',
	'Double',
	'Heavy',
	'None',
	'Single',
	'Wavy',
	'WavyDouble',
	'WavyHeavy',
);
export const ShapeLineDashStyle = members(
	'Dash',
	'DashDot',
	'DashDotDot',
	'LongDash',
	'LongDashDot',
	'LongDashDotDot',
	'RoundDot',
	'Solid',
	'SquareDot',
	'SystemDash',
	'SystemDashDot',
	'SystemDot',
);
export const ShapeLineStyle = members(
	'Single',
	'ThickBetweenThin',
	'ThickThin',
	'ThinThick',
	'ThinThin',
);
export const ShapeType = members(
	'Chart',
	'Freeform',
	'GeometricShape',
	'Group',
	'Image',
	'Ink',
	'Line',
	'Media',
	'Model3D',
	'Ole',
	'Placeholder',
	'SmartArt',
	'Table',
	'TextBox',
	'Unsupported',
);
export const ShapeZOrder = members('BringForward', 'BringToFront', 'SendBackward', 'SendToBack');
export const TextVerticalAlignment = members(
	'Bottom',
	'BottomCentered',
	'Middle',
	'MiddleCentered',
	'Top',
	'TopCentered',
);
