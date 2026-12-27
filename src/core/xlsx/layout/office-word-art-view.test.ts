import { beforeAll, describe, expect, it } from 'vitest';
import type { DrawingFill, DrawingLine } from '../../drawingml/types';
import type { OfficeWordArt, ShapeNode } from '../model-shapes';
import { loadXlsxShapePaintEngine } from './shape-paint-engine';
import { shapeSvg } from './shape-view';

beforeAll(() => loadXlsxShapePaintEngine());

const srgb = (value: string) => ({ kind: 'srgb' as const, value, transforms: [] });
const line: DrawingLine = { fill: { kind: 'solid', color: srgb('112233') }, widthEmu: 19050 };

function draw(look: Partial<OfficeWordArt>, text = 'Sales') {
	const node = {
		...{ preset: 'rect', name: 'WordArt 1' },
		...{ fill: { kind: 'none' }, line: { fill: { kind: 'none' } } },
		text: { text, paragraphs: [{ runs: [{ text, sizePt: 40, typeface: 'Impact' }] }] },
		wordArt: { fill: '1769A5' },
		officeWordArt: { fill: { kind: 'solid', color: srgb('1769A5') }, ...look },
		wrapText: false,
	} as unknown as ShapeNode;
	return shapeSvg(node, 300, 90, { theme: undefined, idPrefix: 'w' } as never);
}

describe('WordArt made in Excel on a sheet', () => {
	it('draws its outline over the letters, at its own width', () => {
		const svg = draw({ line });
		expect(svg).toContain('data-letters="" fill="#1769A5"');
		expect(svg).toContain('stroke="#112233" stroke-width="2" stroke-linejoin="round"');
		expect(svg).toContain('Impact');
	});

	it('draws a gradient along a path with a transparent stop', () => {
		const fill = {
			kind: 'gradient',
			...{ path: 'circle', fillToRect: { l: 0.5, t: 0.5, r: 0.5, b: 0.5 } },
			stops: [
				{ position: 0, color: srgb('FF0000') },
				{
					position: 100,
					color: { ...srgb('0000FF'), transforms: [{ name: 'alpha', value: '25000' }] },
				},
			],
		} as DrawingFill;
		const svg = draw({ fill });
		expect(svg).toContain('<radialGradient');
		expect(svg).toContain('stop-opacity="0.25"');
		expect(svg).toMatch(/fill="url\(#\S+fill\)"/u);
	});

	it('leaves letters without a fill hollow and shows capitals', () => {
		const svg = draw({ fill: { kind: 'none' }, line, caps: 'all' });
		expect(svg).toContain('fill-opacity="0"');
		expect(svg).toContain('SALES');
	});
});
