import JSZip from 'jszip';

import { PptxHandler } from '../../../pptx/core/PptxHandler';
import type { ShapeStyle } from '../../../pptx/core/types';
import type { SecurityCase } from '../case';

export const cases: readonly SecurityCase[] = [
	{
		name: 'an unrecognized PowerPoint scheme color leaves a neighboring shape intact',
		limits: { ms: 3_000, heapMb: 96 },
		async run() {
			const { handler, createSlide } = await PptxHandler.create();
			const slide = createSlide('Blank')
				.addShape('rect', { fill: { type: 'solid', color: '#AAAAAA' } })
				.addShape('rect', { fill: { type: 'solid', color: '#123456' } })
				.build();
			const zip = await JSZip.loadAsync(await handler.save([slide]));
			const path = 'ppt/slides/slide1.xml';
			const xml = await zip.file(path)!.async('string');
			const withUnknownSlot = xml.replace(
				/<a:srgbClr val="AAAAAA">.*?<\/a:srgbClr>/su,
				'<a:schemeClr val="futureThemeSlot"/>',
			);
			if (withUnknownSlot === xml) throw new Error('Generated slide is missing its fill');
			zip.file(path, withUnknownSlot);
			const loaded = await new PptxHandler().load(await zip.generateAsync({ type: 'arraybuffer' }));
			const fills = loaded.slides[0]?.elements.map(
				(element) => (element as { shapeStyle?: ShapeStyle }).shapeStyle?.fillColor ?? null,
			);
			return { fills, count: loaded.slides[0]?.elements.length };
		},
		expected: { fills: [null, '#123456'], count: 2 },
	},
];
