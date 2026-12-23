import { describe, expect, it } from 'vitest';
import type { DrawingContext } from './drawing';
import { appendSvg, createSvg } from '../drawingml/svg-elements';
import { buildXml } from '../xml/index';
import { appendGroupPicture } from './group-picture-svg';
import type { GroupPicture } from './shape-model';
import { parseVmlTextBox } from './vml-text-box';
import { parseXml } from './xml';

const picture = { relId: 'rId1', partName: 'word/media/a.png', contentType: 'image/png' };
const frameFill = (shape: string) => {
	const node = parseXml(
		`<w:pict xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${shape.replace('FILL', '<v:fill type="frame" r:id="rId1"/>')}</w:pict>`,
	).documentElement;
	const image = parseVmlTextBox(node, {} as DrawingContext, () => picture);
	return image?.shape?.groupChildren?.[0]?.picture;
};

describe('a VML picture fill', () => {
	it('is cut to the path of its shape, without the paths that take no fill', () => {
		const filled = frameFill(
			'<v:shape style="width:75pt;height:75pt" coordsize="100,100" path="m50,0l100,100,0,100xem0,0l100,100nfe">FILL</v:shape>',
		);
		expect(filled?.fillPaths).toHaveLength(1);
		expect(filled?.fillPaths?.[0]?.commands).toHaveLength(4);
		expect(filled?.geometry).toBeUndefined();
	});

	it('is not drawn where no path takes a fill', () => {
		expect(
			frameFill(
				'<v:shape style="width:75pt;height:75pt" coordsize="100,100" path="m50,0l100,100,0,100xnfe">FILL</v:shape>',
			),
		).toBeUndefined();
	});

	it('leaves the hole of a ring open, and survives paths a co-author made up', () => {
		const drawn = (fillPaths: unknown) => {
			const svg = createSvg();
			const defs = appendSvg(svg, 'defs', {});
			const own = { ...picture, fillPaths } as unknown as GroupPicture;
			appendGroupPicture(svg, own, 100, 100, defs, 'x', undefined);
			return buildXml(svg);
		};
		const square = (at: number, size: number) => [
			{ op: 'M', x: at, y: at },
			{ op: 'L', x: at + size, y: at },
			{ op: 'L', x: at + size, y: at + size },
			{ op: 'L', x: at, y: at + size },
			{ op: 'Z' },
		];
		const path = (commands: unknown) => ({ width: 100, height: 100, commands });
		const ring = drawn([path([...square(0, 100), ...square(25, 50)]), path(square(0, 10))]);
		expect(ring.match(/<path/g)).toHaveLength(2);
		expect(ring.match(/clip-rule="evenodd"/g)).toHaveLength(2);
		expect(ring.match(/<clipPath/g)).toHaveLength(2);
		expect(ring.match(/<image/g)).toHaveLength(2);
		expect(ring).toContain('url(#x-clip-1)');
		for (const broken of [
			'x',
			[null],
			[path('x')],
			[path([{ op: 'M', x: 'a', y: 1 }])],
			[path(square(0, 1e300))],
		])
			expect(drawn(broken)).toContain('d="M0 0H100V100H0Z"');
	});

	it('is cut to a preset outline, and fills a rectangle', () => {
		const shape = (name: string) =>
			frameFill(`<v:${name} style="width:75pt;height:75pt">FILL</v:${name}>`);
		expect(shape('roundrect')?.geometry).toEqual({
			preset: 'roundRect',
			adjustments: { adj: 20_000 },
		});
		expect(shape('oval')?.geometry).toEqual({ preset: 'ellipse' });
		expect(shape('rect')).toEqual(picture);
	});
});
