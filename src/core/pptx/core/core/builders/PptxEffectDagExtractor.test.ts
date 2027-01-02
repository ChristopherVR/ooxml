import { describe, it, expect } from 'vitest';

import type { XmlObject } from '../../types';
import { PptxEffectDagExtractor } from './PptxEffectDagExtractor';
import type { PptxEffectDagExtractorContext } from './PptxEffectDagExtractor';

/**
 * Minimal context whose `parseColor`/`extractColorOpacity` understand a colour
 * *container* node (e.g. `a:solidFill` or a gradient stop) the same way the
 * real codec does: they look inside for an `a:srgbClr` child.
 */
function makeContext(
	overrides: Partial<PptxEffectDagExtractorContext> = {},
): PptxEffectDagExtractorContext {
	return {
		emuPerPx: 9525,
		parseColor: (node: XmlObject | undefined): string | undefined => {
			const clr = node?.['a:srgbClr'] as XmlObject | undefined;
			const val = clr?.['@_val'] ?? node?.['@_val'];
			return val ? `#${String(val)}` : undefined;
		},
		extractColorOpacity: (node: XmlObject | undefined): number | undefined => {
			const clr = node?.['a:srgbClr'] as XmlObject | undefined;
			const alpha = (clr?.['a:alpha'] as XmlObject | undefined)?.['@_val'];
			return alpha === undefined ? undefined : parseInt(String(alpha), 10) / 100000;
		},
		ensureArray: (value: unknown): XmlObject[] => {
			if (Array.isArray(value)) {
				return value as XmlObject[];
			}
			return value === undefined || value === null ? [] : [value as XmlObject];
		},
		...overrides,
	};
}

function dagWith(fillOverlay: XmlObject): XmlObject {
	return { 'a:effectDag': { 'a:fillOverlay': fillOverlay } };
}

describe('extractEffectDagStyle fill-overlay colour', () => {
	it('parses a solidFill overlay colour, opacity and blend mode', () => {
		const extractor = new PptxEffectDagExtractor(makeContext());
		const style = extractor.extractEffectDagStyle(
			dagWith({
				'@_blend': 'mult',
				'a:solidFill': { 'a:srgbClr': { '@_val': 'FF0000', 'a:alpha': { '@_val': '50000' } } },
			}),
		);
		expect(style.dagFillOverlayColor).toBe('#FF0000');
		expect(style.dagFillOverlayOpacity).toBe(0.5);
		expect(style.dagFillOverlayBlend).toBe('mult');
	});

	it('parses the first gradient stop colour for a gradFill overlay', () => {
		const extractor = new PptxEffectDagExtractor(makeContext());
		const style = extractor.extractEffectDagStyle(
			dagWith({
				'@_blend': 'screen',
				'a:gradFill': {
					'a:gsLst': {
						'a:gs': [
							{ 'a:srgbClr': { '@_val': '00FF00' } },
							{ 'a:srgbClr': { '@_val': '0000FF' } },
						],
					},
				},
			}),
		);
		expect(style.dagFillOverlayColor).toBe('#00FF00');
		expect(style.dagFillOverlayBlend).toBe('screen');
	});

	it('leaves the colour unset when the overlay carries no fill child', () => {
		const extractor = new PptxEffectDagExtractor(makeContext());
		const style = extractor.extractEffectDagStyle(dagWith({ '@_blend': 'over' }));
		expect(style.dagFillOverlayColor).toBeUndefined();
		expect(style.dagFillOverlayOpacity).toBeUndefined();
		expect(style.dagFillOverlayBlend).toBe('over');
	});

	it('does not set overlay colour when there is no fillOverlay at all', () => {
		const extractor = new PptxEffectDagExtractor(makeContext());
		const style = extractor.extractEffectDagStyle({ 'a:effectDag': { 'a:grayscl': {} } });
		expect(style.dagFillOverlayColor).toBeUndefined();
		expect(style.dagGrayscale).toBeTruthy();
	});
});

describe('extractEffectDagStyle through the shared DAG interpretation', () => {
	it('finds list effects and colour operations inside nested containers', () => {
		const extractor = new PptxEffectDagExtractor(makeContext());
		const style = extractor.extractEffectDagStyle({
			'a:effectDag': {
				'@_type': 'tree',
				'a:cont': {
					'@_type': 'tree',
					'a:outerShdw': {
						'@_blurRad': '38100',
						'@_dist': '19050',
						'@_dir': '5400000',
						'a:srgbClr': { '@_val': '000000' },
					},
					'a:grayscl': '',
				},
				'a:alphaModFix': { '@_amt': '40000' },
				'a:hsl': { '@_hue': '10800000', '@_sat': '25000' },
			},
		});
		expect(style.shadowColor).toBe('#000000');
		expect(style.shadowBlur).toBe(4);
		expect(style.shadowOffsetX).toBe(0);
		expect(style.shadowOffsetY).toBe(2);
		expect(style.dagGrayscale).toBe(true);
		expect(style.dagAlphaModFix).toBeCloseTo(40);
		expect(style.dagHslHue).toBe(180);
		expect(style.dagHslSaturation).toBeCloseTo(125);
		expect(style.effectDagApproximations).toBeUndefined();
		expect(style.effectDagXml).toBeDefined();
	});

	it('maps each colour operation with the schema defaults, the first of a kind winning', () => {
		const extractor = new PptxEffectDagExtractor(makeContext());
		const style = extractor.extractEffectDagStyle({
			'a:effectDag': {
				'@_type': 'tree',
				'a:biLevel': { '@_thresh': '75000' },
				'a:lum': { '@_bright': '-20000' },
				'a:tint': [
					{ '@_hue': '3600000', '@_amt': '50000' },
					{ '@_hue': '0', '@_amt': '0' },
				],
				'a:duotone': { 'a:srgbClr': [{ '@_val': '112233' }, { '@_val': 'AABBCC' }] },
				'a:alphaModFix': [{ '@_amt': '50000' }, { '@_amt': '50000' }],
			},
		});
		expect(style.dagBiLevel).toBe(75);
		expect(style.dagLumBrightness).toBeCloseTo(-20);
		expect(style.dagLumContrast).toBe(0);
		expect(style.dagTintHue).toBe(60);
		expect(style.dagTintAmount).toBe(50);
		expect(style.dagDuotone).toEqual({ color1: '#112233', color2: '#AABBCC' });
		expect(style.dagAlphaModFix).toBeCloseTo(25);
		expect(style.dagHslSaturation).toBeUndefined();
	});

	it('keeps an hsl without @sat at unchanged saturation', () => {
		const extractor = new PptxEffectDagExtractor(makeContext());
		const style = extractor.extractEffectDagStyle({
			'a:effectDag': { 'a:hsl': { '@_hue': '600000' } },
		});
		expect(style.dagHslHue).toBe(10);
		expect(style.dagHslSaturation).toBe(100);
		expect(style.dagHslLuminance).toBe(0);
	});

	it('replaces every colour by one, and names the colour operations it does not paint', () => {
		const extractor = new PptxEffectDagExtractor(makeContext());
		const style = extractor.extractEffectDagStyle({
			'a:effectDag': {
				'@_type': 'tree',
				'a:clrRepl': { 'a:srgbClr': { '@_val': '00FF00' } },
				'a:clrChange': {
					'a:clrFrom': { 'a:srgbClr': { '@_val': '000000' } },
					'a:clrTo': { 'a:srgbClr': { '@_val': 'FFFFFF' } },
				},
				'a:alphaFloor': {},
			},
		});
		expect(style.dagDuotone).toEqual({ color1: '#00FF00', color2: '#00FF00' });
		expect(style.effectDagApproximations).toEqual([
			'colorChange not applied',
			'alphaFloor not applied',
		]);
	});

	it('makes a graph of siblings and blends, next to the one list of effects', () => {
		const extractor = new PptxEffectDagExtractor(makeContext());
		const style = extractor.extractEffectDagStyle({
			'a:effectDag': {
				'a:effect': { '@_ref': 'fillLine' },
				'a:blend': {
					'@_blend': 'screen',
					'a:cont': { 'a:glow': { '@_rad': '9525', 'a:srgbClr': { '@_val': 'FF0000' } } },
				},
			},
		});
		expect(style.glowRadius).toBe(1);
		expect(style.effectDagApproximations).toBeUndefined();
		const graph = style.effectDagPaint?.graph;
		expect(graph?.steps.map((step) => step.kind)).toEqual([
			'source',
			'grow',
			'matrix',
			'blur',
			'composite',
		]);
		expect(graph?.steps.at(-1)).toEqual({
			kind: 'composite',
			layers: [{ image: 3, blend: 'screen' }, { image: 0 }],
		});
		// The glow is its colour in the alpha of the grown shape.
		expect(graph?.steps[2]).toEqual({
			kind: 'matrix',
			input: 1,
			values: [0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0],
		});
	});

	it('makes no graph of what one list of effects paints', () => {
		const extractor = new PptxEffectDagExtractor(makeContext());
		const style = extractor.extractEffectDagStyle({
			'a:effectDag': { 'a:glow': { '@_rad': '9525', 'a:srgbClr': { '@_val': 'FF0000' } } },
		});
		expect(style.glowRadius).toBe(1);
		expect(style.effectDagPaint).toEqual({ loaded: {} });
		expect(style.effectDagApproximations).toBeUndefined();
	});

	it('names what the graph leaves out', () => {
		const extractor = new PptxEffectDagExtractor(makeContext());
		const style = extractor.extractEffectDagStyle({
			'a:effectDag': {
				'a:effect': { '@_ref': 'line' },
				'a:xfrm': { '@_sx': '50000', '@_tx': '9525' },
				'a:fill': { 'a:noFill': '' },
				'a:prstShdw': { '@_prst': 'shdw1' },
			},
		});
		expect(style.effectDagPaint?.graph).toBeDefined();
		expect([...(style.effectDagApproximations ?? [])].sort()).toEqual([
			'fill effect not applied',
			'presetShadow not applied',
			'reference to line painted as the whole shape',
			'xfrm scale not applied',
		]);
	});

	it('paints one list of effects when the graph would be too large', () => {
		const extractor = new PptxEffectDagExtractor(makeContext());
		const glow = { '@_rad': '9525', 'a:srgbClr': { '@_val': 'FF0000' } };
		for (const count of [9, 500]) {
			const style = extractor.extractEffectDagStyle({
				'a:effectDag': { 'a:glow': Array.from({ length: count }, () => glow) },
			});
			expect(style.glowRadius).toBe(1);
			expect(style.effectDagPaint?.graph).toBeUndefined();
			expect(style.effectDagApproximations).toContain(
				'effect graph too large, painted as one list of effects',
			);
		}
	});

	it('refuses a graph by the size of the shape, and when glows feed glows', () => {
		const extractor = new PptxEffectDagExtractor(makeContext());
		const glow = { '@_rad': '95250', 'a:srgbClr': { '@_val': 'FF0000' } };
		const blurred = { 'a:blur': { '@_rad': '952500' }, 'a:glow': glow };
		const paints = (effectDag: XmlObject, px: number) =>
			extractor.extractEffectDagStyle({
				'a:xfrm': { 'a:ext': { '@_cx': String(px * 9525), '@_cy': String(px * 9525) } },
				'a:effectDag': effectDag,
			}).effectDagPaint?.graph !== undefined;
		expect(paints(blurred, 100)).toBe(true);
		expect(paints(blurred, 2000)).toBe(false);
		expect(paints({ 'a:glow': [glow, glow, glow] }, 100)).toBe(true);
		expect(paints({ '@_type': 'tree', 'a:glow': [glow, glow, glow] }, 100)).toBe(false);
	});

	it('keeps the graph of a line or a 3-D shape but names it as not painted', () => {
		const extractor = new PptxEffectDagExtractor(makeContext());
		const effectDag = {
			'a:glow': { '@_rad': '9525', 'a:srgbClr': { '@_val': 'FF0000' } },
			'a:outerShdw': { '@_dist': '9525', 'a:srgbClr': { '@_val': '0000FF' } },
		};
		const list = { 'a:effectLst': { 'a:glow': { '@_rad': '9525' } } };
		for (const [properties, name] of [
			[{ 'a:prstGeom': { '@_prst': 'bentConnector3' } }, 'a line'],
			[{ 'a:sp3d': {} }, 'a 3-D shape'],
			[{ 'a:ln': list }, 'a line with effects'],
		] as const) {
			const style = extractor.extractEffectDagStyle({ ...properties, 'a:effectDag': effectDag });
			expect(style.effectDagPaint?.graph).toBeDefined();
			expect(style.effectDagApproximations).toEqual([
				`effect graph not painted on ${name}, painted as one list of effects`,
				'sibling outputs composited as one paint',
			]);
		}
	});

	it('states the schema defaults beside a graph, for the list an edit turns it into', () => {
		const style = new PptxEffectDagExtractor(makeContext()).extractEffectDagStyle({
			'a:effectDag': {
				'a:glow': { '@_rad': '9525', 'a:srgbClr': { '@_val': 'FF0000' } },
				'a:outerShdw': { '@_dist': '9525', 'a:srgbClr': { '@_val': '0000FF' } },
			},
		});
		expect(style).toMatchObject({ shadowOpacity: 1, shadowBlur: 0, glowOpacity: 1 });
	});

	it('reads the colours of a duotone in document order, whatever their kind', () => {
		const parseColor = (node: XmlObject | undefined) => {
			const [element, color] = Object.entries(node ?? {})[0] ?? [];
			return `${element}:${(color as XmlObject | undefined)?.['@_val']}`;
		};
		const extractor = new PptxEffectDagExtractor(makeContext({ parseColor }));
		const pairs: XmlObject[] = [
			{ 'a:prstClr': { '@_val': 'black' }, 'a:schemeClr': { '@_val': 'accent1' } },
			{ 'a:sysClr': { '@_val': 'windowText' }, 'a:srgbClr': { '@_val': 'FF0000' } },
			{ 'a:hslClr': { '@_val': 'x' }, 'a:scrgbClr': { '@_val': 'y' } },
		];
		for (const duotone of pairs) {
			const [color1, color2] = Object.entries(duotone).map(
				([element, color]) => `${element}:${(color as XmlObject)['@_val']}`,
			);
			expect(
				extractor.extractEffectDagStyle({ 'a:effectDag': { 'a:duotone': duotone } }).dagDuotone,
			).toEqual({ color1, color2 });
		}
	});
});
