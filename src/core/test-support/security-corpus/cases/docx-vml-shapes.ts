import { parseDrawing, type DrawingContext } from '../../../docx/drawing';
import { drawingShapeSvg } from '../../../docx/shape-svg';
import { MAX_TILED_PICTURES, readTiledPictureSizes } from '../../../docx/vml-tile';
import { MAX_TEXT_PATH_CHARS } from '../../../docx/shape-limits';
import { parseXml } from '../../../docx/xml';
import type { SecurityCase } from '../case';

const NAMESPACES =
	'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const contextOf = (count: number): DrawingContext => {
	const parts = Array.from({ length: count }, (_, i) => `word/media/${i}.png`);
	return {
		rels: new Map(
			parts.map((_part, i) => [
				`r${i}`,
				{ id: `r${i}`, type: 'image', target: `media/${i}.png`, mode: 'Internal' as const },
			]),
		),
		contentTypes: { defaults: new Map([['png', 'image/png']]), overrides: new Map() },
		mediaParts: new Set(parts),
		pictureSizes: new Map(),
	};
};

export const cases: readonly SecurityCase[] = [
	{
		// Each tiled fill names a picture to inflate, and a tag that never ends hides the next one.
		name: 'VML tiled fills read the size of a fixed number of pictures',
		limits: { ms: 10_000, heapMb: 512 },
		async run() {
			const context = contextOf(5_000);
			let read = 0;
			const file = {
				async: async () => {
					read++;
					return new Uint8Array(24);
				},
			};
			const zip = { file: () => file } as unknown as Parameters<typeof readTiledPictureSizes>[0];
			const fills = Array.from(
				{ length: 5_000 },
				(_, i) => `<v:fill r:id="r${i}" type="tile"/>`,
			).join('');
			await readTiledPictureSizes(zip, fills + '<v:fill '.repeat(100_000), context);
			return { read };
		},
		expected: { read: MAX_TILED_PICTURES },
	},
	{
		// A tile far below a pixel would be painted millions of times over one shape.
		name: 'a VML tile below a pixel is not painted',
		limits: { ms: 5_000, heapMb: 256 },
		async run() {
			const image = parseDrawing(
				parseXml(
					`<w:pict ${NAMESPACES}><v:rect style="position:absolute;width:900pt;height:900pt"><v:fill r:id="r0" type="tile" size=".00001pt,.00001pt"/></v:rect></w:pict>`,
				).documentElement,
				contextOf(1),
			);
			return { pattern: drawingShapeSvg(image)?.includes('<pattern') };
		},
		expected: { pattern: false },
	},
	{
		name: 'legacy WordArt of a very long text is not drawn',
		limits: { ms: 5_000, heapMb: 256 },
		async run() {
			const image = parseDrawing(
				parseXml(
					`<w:pict ${NAMESPACES}><v:shape style="width:90pt;height:90pt" coordsize="1,1" path="m0,0l1,0m0,1l1,1e"><v:textpath on="t" fitshape="t" string="${'x&#10;'.repeat(MAX_TEXT_PATH_CHARS * 50)}"/></v:shape></w:pict>`,
				).documentElement,
				contextOf(0),
			);
			return { drawn: !!image.shape };
		},
		expected: { drawn: false },
	},
];
