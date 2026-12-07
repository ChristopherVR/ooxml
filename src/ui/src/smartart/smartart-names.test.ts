import type { DiagramDrawingShape } from 'ooxml-core/diagram';
import type { DrawingColor, DrawingFill } from 'ooxml-core/drawingml';
import { describe, expect, it } from 'vitest';

import { diagramEffects } from './smartart-effects';
import { diagramFill } from './smartart-paint';
import { colorToCss, renderDiagramDrawing, type SmartArtRenderReport } from './smartart-svg';
import { smartArtLayoutTileSvg } from './tiles';

// Names read from a SmartArt drawing (scheme colours, picture relationship
// ids) and layout family names are looked up in tables; a name that is only a member of
// Object.prototype is an unknown name.
const NAMES = ['constructor', '__proto__', 'toString', 'valueOf', 'hasOwnProperty'];
const scheme = { accent1: '#112233' };
const named = (value: string): DrawingColor => ({ kind: 'scheme', value, transforms: [] });
const NS = 'http://www.w3.org/2000/svg';
const E = 9525;

const newReport = (): SmartArtRenderReport => ({
	shapeCount: 0,
	approximatedGeometries: [],
	flattened3d: 0,
	approximatedFills: [],
});

function shape(over: Partial<DiagramDrawingShape>): DiagramDrawingShape {
	return {
		modelId: 'm1',
		frame: { x: 0, y: 0, width: 100 * E, height: 50 * E },
		geometry: 'rect',
		has3d: false,
		...over,
	};
}

describe('SmartArt scheme colour names', () => {
	for (const name of NAMES) {
		it(`colour ${name} reads like an unknown scheme colour`, () => {
			expect(colorToCss(named('accent1'), scheme)).toBe('#112233');
			expect(colorToCss(named(name), scheme)).toBe(colorToCss(named('notAName'), scheme));
		});

		it(`shape fill, line and text colour ${name} render like an unknown name`, () => {
			const render = (colorName: string) => {
				const color = named(colorName);
				const { svg } = renderDiagramDrawing(
					document,
					{
						shapes: [
							shape({
								fill: { kind: 'solid', color },
								line: { color, widthEmu: E } as never,
							}),
						],
						issues: [],
					},
					scheme,
				);
				return svg.outerHTML;
			};
			expect(render(name)).toBe(render('notAName'));
		});

		it(`gradient stop ${name} paints like an unknown scheme colour`, () => {
			const paint = (colorName: string) => {
				const defs = document.createElementNS(NS, 'defs');
				const fill: DrawingFill = {
					kind: 'gradient',
					path: 'rect',
					stops: [
						{ position: 0, color: named(colorName) },
						{ position: 100, color: named('accent1') },
					],
				};
				const value = diagramFill(document, defs, fill, scheme, newReport());
				return (
					defs.innerHTML.replace(/office-smartart-paint-\d+/gu, 'id') + value.replace(/\d+/gu, '')
				);
			};
			expect(paint(name)).toBe(paint('notAName'));
		});

		it(`shadow colour ${name} is applied like an unknown scheme colour`, () => {
			const apply = (colorName: string) => {
				const defs = document.createElementNS(NS, 'defs');
				const body = document.createElementNS(NS, 'g');
				const report = newReport();
				diagramEffects(
					document,
					defs,
					body,
					shape({
						effects: {
							effects: [
								{ kind: 'outerShadow', blurRadiusEmu: E, distanceEmu: E, color: named(colorName) },
							],
						} as never,
					}),
					scheme,
					report,
				);
				return { defs: defs.innerHTML.replace(/-\d+/gu, ''), report };
			};
			expect(apply(name)).toEqual(apply('notAName'));
		});

		it(`picture relationship id ${name} resolves like an unknown id`, () => {
			const seen: unknown[] = [];
			const paint = (relId: string) => {
				const report = newReport();
				diagramFill(
					document,
					document.createElementNS(NS, 'defs'),
					{ kind: 'picture', relId },
					scheme,
					report,
					{ rId1: 'media/image1.png' },
					(part) => {
						seen.push(part);
						return undefined;
					},
				);
				return report;
			};
			expect(paint(name)).toEqual(paint('notAName'));
			expect(seen).toEqual([]);
		});

		it(`layout family ${name} draws the default tile`, () => {
			const size = { width: 56, height: 40 };
			expect(smartArtLayoutTileSvg(name, '#112233', size)).toBe(
				smartArtLayoutTileSvg('notAName', '#112233', size),
			);
		});
	}
});
