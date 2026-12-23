import { setChartTargetPicture } from '../../../chart/edit/picture';
import { columnChart } from '../../../chart/edit/test-support/column-chart';
import { readChartFormatting } from '../../../chart/read-formatting';
import { renderChartSpaceSvg } from '../../../chart/render/render-space';
import { writeChartSpace } from '../../../chart/write-space';
import { inkSvg } from '../../../drawingml/inkml/svg';
import { renderSvgPreview } from '../../../drawingml/svg-preview';
import { renderWordArtSvg } from '../../../drawingml/word-art-svg';
import { parseXml } from '../../../xml/index';
import type { SecurityCase } from '../case';

export const cases: readonly SecurityCase[] = [
	{
		name: 'WordArt rejects a dimension supplied as text by a JavaScript caller',
		limits: { ms: 1_000, heapMb: 64 },
		run() {
			return Reflect.apply(renderWordArtSvg, undefined, [
				{
					id: 'preview',
					style: { fill: '26374A' },
					lines: ['Sample'],
					width: '160',
					height: 80,
					fontPx: 32,
				},
			]);
		},
		expected: '',
	},
	{
		name: 'gallery SVG previews reject links and styles outside the static preview subset',
		limits: { ms: 1_000, heapMb: 64 },
		run() {
			return {
				link: renderSvgPreview(32, 20, '', '<a><text>Details</text></a>'),
				style: renderSvgPreview(32, 20, '', '<rect style="filter:var(--preview)"/>'),
			};
		},
		expected: { link: '', style: '' },
	},
	{
		name: 'ink strokes print only the path and colour text that passed the check',
		limits: { ms: 1_000, heapMb: 64 },
		run() {
			let reads = 0;
			const path = { toString: () => (reads++ === 0 ? 'M 1 1 L 2 2' : '"/><p>x</p><path d="') };
			const svg = Reflect.apply(inkSvg, undefined, [
				[{ path, color: '#ff0000', width: 1, opacity: 1 }],
				'10" data-x="',
				10,
			]) as string;
			return { markup: svg.includes('<p>'), attribute: svg.includes('data-x') };
		},
		expected: { markup: false, attribute: false },
	},
	{
		name: 'a chart paints the pictures of its model and asks no other host for one',
		limits: { ms: 2_000, heapMb: 128 },
		run() {
			const own = 'data:image/gif;base64,R0lGODlhAQABAAAAACwAAAAAAQABAAA=';
			const space = setChartTargetPicture(columnChart(), { kind: 'chartArea' }, { src: own });
			const [id = ''] = Object.keys(space.pictureSources ?? {});
			const formatting = readChartFormatting(parseXml(writeChartSpace(space)).documentElement!)!;
			const paints = (url: string) =>
				renderChartSpaceSvg(
					{ ...space, pictureSources: { [id]: url } },
					{ width: 200, height: 100, formatting },
				).includes('<image');
			return { own: paints(own), linked: paints('https://pictures.test/a.png') };
		},
		expected: { own: true, linked: false },
	},
];
