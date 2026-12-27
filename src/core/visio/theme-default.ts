/**
 * The formats Visio 16 uses for a colour scheme that is chosen alone: EffectSchemeIndex (for a
 * connector ConnectorSchemeIndex) is 0, which names no theme part. Each is one DrawingML transform
 * of the Quick Style colour, fitted to the cells Visio gave nine colours, without a difference
 * (`theme-paint-native.test.ts`). What they do not say is the root style's.
 */
import { resolveDrawingColor } from '../drawingml/index';

type Tone = readonly ['tint' | 'shade', number] | 'lt1' | undefined;
interface DefaultFormats {
	fills: readonly Tone[];
	background: Tone;
	lines: readonly Tone[];
	/** In points, like the lines by matrix. */
	weights: readonly number[];
	fonts: readonly Tone[];
}
const line: Tone = ['shade', 66];
const text: Tone = ['shade', 38];
const SHAPES: DefaultFormats = {
	fills: ['lt1', ['tint', 16], ['tint', 82], ['tint', 89], undefined, ['shade', 83]],
	background: ['tint', 46],
	lines: [line, line, line, line, line, line],
	weights: [1.25, 1.25, 1.25, 1.25, 1.25, 1.25],
	fonts: [text, text, ['shade', 30], 'lt1', 'lt1', 'lt1'],
};
const CONNECTORS: DefaultFormats = {
	fills: ['lt1', 'lt1', 'lt1'],
	background: 'lt1',
	lines: [line, ['shade', 90], line],
	weights: [1, 1, 1.5],
	fonts: [text, text, text],
};

function toned(tone: Tone, base: string | undefined, light: string | undefined) {
	if (tone === 'lt1') return light;
	if (!tone || !base) return base;
	const [name, percent] = tone;
	return resolveDrawingColor(
		{
			kind: 'srgb',
			value: base.slice(1),
			transforms: [{ name, value: String(percent * 1000) }],
		},
		undefined,
		{ transformOrder: 'document' },
	)?.hex.toLowerCase();
}

/** The colours and the line weight (inches) of `matrix`, 1-6 for a shape and 1-3 for a connector. */
export function defaultFormat(connector: boolean, matrix: number) {
	const formats = connector ? CONNECTORS : SHAPES;
	const at = matrix - 1;
	return {
		weight: formats.weights[at]! / 72,
		fill: (base: string | undefined, light: string | undefined) => ({
			color: toned(formats.fills[at], base, light),
			background: toned(formats.background, base, light),
		}),
		line: (base: string | undefined) => toned(formats.lines[at], base, undefined),
		font: (base: string | undefined, light: string | undefined) =>
			toned(formats.fonts[at], base, light),
	};
}
