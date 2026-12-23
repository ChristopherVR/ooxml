import { shapePaint } from '../../../docx/layout/shape-paint';
import { shapeOf, textBoxOf } from '../../../docx/ui/drawing-attributes';
import { checkedBlocks } from '../../../docx/ui/story-data';
import type { Block, Paragraph } from '../../../docx/model';
import type { SecurityCase } from '../case';

const FRAME = '"xPx":0,"yPx":0,"widthPx":10,"heightPx":10';
/** Converting it to text or to a number throws. */
const ODD = '{"toString":1,"valueOf":1}';
const RED = '{"kind":"srgb","value":"FF0000","transforms":[]}';
const shape = (fields: string) => `{"preset":"rect",${fields}}`;

/** What a view draws of the attributes of a drawing's node. */
function draw(json: string, textBox?: string): string {
	try {
		const spec = shapeOf(json);
		const content = textBoxOf(textBox);
		const { chart } = shapePaint({
			widthPx: 300,
			heightPx: 200,
			...(spec && { shape: spec }),
			...(content && { textBoxContent: content }),
		});
		if (!chart?.svg) return 'nothing';
		return /NaN|Infinity|\[object/.test(chart.svg) ? 'bad' : 'drawn';
	} catch {
		return 'throws';
	}
}

const effect = (fields: string) => shape(`"effects":{"effects":[null,{"color":${RED},${fields}}]}`);
const malformed: readonly string[] = [
	shape('"textPath":{}'),
	shape(`"textPath":{"lines":["a"],"fontFamily":${ODD}}`),
	shape('"customGeometryXml":"<a"'),
	shape('"vmlPaths":[{"commands":[{"op":"L","x":1e809}]},null]'),
	shape('"fill":{"kind":"gradient","stops":[{"position":1}]}'),
	shape('"line":{"fill":{"kind":"solid","color":{"kind":"srgb","value":"FF0000"}}}'),
	shape(`"line":{"fill":{"kind":"solid","color":${RED}},"widthEmu":${ODD},"dash":${ODD}}`),
	shape('"effects":{}'),
	effect('"kind":"outerShadow","sourceXml":"<a"'),
	effect(`"kind":"reflection","scaleY":${ODD}`),
	shape(`"text":[${ODD}],"textColor":${ODD},"rotation":${ODD}`),
	shape(`"groupChildren":[null,{${FRAME}},{${FRAME},"shape":{}}]`),
	shape(`"groupChildren":[{${FRAME},"picture":{"partName":${ODD},"outline":{"fill":null}}}]`),
];

// A room lets a co-author put any value into the shape of a drawing, which every view then draws.
export const cases: readonly SecurityCase[] = [
	{
		name: 'a malformed shape of a shared document is drawn without what is wrong in it',
		limits: { ms: 5_000, heapMb: 128 },
		run: () => [
			...new Set(malformed.map((json) => draw(json))),
			draw('{}'),
			draw(shape('"text":["a"]'), '{}'),
			draw(shape('"text":["a"]'), `{"blocks":[null,5],"wordArt":{"outline":${ODD}}}`),
		],
		expected: ['drawn', 'nothing', 'drawn', 'drawn'],
	},
	{
		// Every line was measured by itself, and their widths were spread over one call.
		name: 'legacy WordArt of a shared document has no more lines than a file can give it',
		limits: { ms: 5_000, heapMb: 256 },
		run: () => draw(shape(`"textPath":{"lines":[${'"a",'.repeat(2_000_000)}"a"]}`)),
		expected: 'drawn',
	},
	{
		name: 'groups in groups of a shared document end before the stack does',
		limits: { ms: 5_000, heapMb: 256 },
		run() {
			const depth = 100_000;
			const json = `${`{"preset":"rect","groupChildren":[{${FRAME},"shape":`.repeat(depth)}{"preset":"rect"}${'}]}'.repeat(depth)}`;
			const image = { relId: '', partName: '', contentType: '', widthPx: 1, heightPx: 1 };
			const block = {
				type: 'paragraph',
				id: 'p',
				runs: [{ text: 'kept', image: { ...image, shape: JSON.parse(json) } }],
			} as unknown as Block;
			const [run] = (checkedBlocks([block])[0] as Paragraph).runs;
			return [draw(json), run?.text, run?.image ?? null];
		},
		expected: ['nothing', 'kept', null],
	},
	{
		// Each group scales what is in it, so few of them go past the largest number.
		name: 'groups of a shared document cannot scale a member past all numbers',
		limits: { ms: 5_000, heapMb: 128 },
		run() {
			const extent = '"groupExtent":{"xPx":0,"yPx":0,"widthPx":1e-80,"heightPx":1e-80}';
			const open = `{"preset":"rect",${extent},"groupChildren":[{"xPx":1e80,"yPx":0,"widthPx":1e80,"heightPx":1e80,"shape":`;
			return draw(`${open.repeat(20)}{"preset":"rect"}${'}]}'.repeat(20)}`);
		},
		expected: 'drawn',
	},
];
