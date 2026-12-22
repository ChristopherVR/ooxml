import { describe, expect, it } from 'vitest';
import type { DrawingContext } from './drawing';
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

	it('is cut to a preset outline, and fills a rectangle', () => {
		const shape = (name: string) =>
			frameFill(`<v:${name} style="width:75pt;height:75pt">FILL</v:${name}>`);
		expect(shape('roundrect')?.geometry).toEqual({ preset: 'roundRect' });
		expect(shape('oval')?.geometry).toEqual({ preset: 'ellipse' });
		expect(shape('rect')).toEqual(picture);
	});
});
