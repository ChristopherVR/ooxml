import { readdirSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import type { PptxElement, PptxSlide } from '../../index';
import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';

import { PptxHandler } from '../../core/PptxHandler';
import { reconcileSlidesInYDoc } from './collaboration-reconcile';
import { REMOTE_VALUE_REJECTED } from './collaboration-remote-values';
import type { YDocLike, YjsFactories } from './collaboration-sync';
import { readSlidesFromYDoc, writeSlidesToYDoc } from './collaboration-sync';

const factories: YjsFactories = {
	createMap: () => new Y.Map() as unknown as ReturnType<YjsFactories['createMap']>,
	createArray: () => new Y.Array() as unknown as ReturnType<YjsFactories['createArray']>,
	createText: () => new Y.Text() as unknown as ReturnType<YjsFactories['createText']>,
};
const asDoc = (doc: Y.Doc): YDocLike => doc as unknown as YDocLike;

/** What a second participant reads after `slides` was written by a first one. */
function receive(slides: PptxSlide[]): { doc: Y.Doc; slides: PptxSlide[] } {
	const sender = new Y.Doc();
	writeSlidesToYDoc(slides, asDoc(sender), factories);
	const doc = new Y.Doc();
	Y.applyUpdate(doc, Y.encodeStateAsUpdate(sender));
	return { doc, slides: readSlidesFromYDoc(asDoc(doc)) };
}

const slideWith = (...elements: Record<string, unknown>[]): PptxSlide =>
	({ id: 'ppt/slides/slide1.xml', rId: 'rId2', slideNumber: 1, elements }) as unknown as PptxSlide;

const ole = (fields: Record<string, unknown>): Record<string, unknown> => ({
	id: 'ppt/slides/slide1.xml-ole-0',
	type: 'ole',
	x: 0,
	y: 0,
	width: 100,
	height: 100,
	...fields,
});

const cell = (style: Record<string, unknown>) => ({ text: 'x', style });
const table = (...styles: Record<string, unknown>[]) => ({
	...ole({}),
	id: 't',
	type: 'table',
	tableData: {
		columnWidths: styles.map(() => 1),
		rows: [{ height: 10, cells: styles.map(cell) }],
	},
});

const rejections = (slide: PptxSlide | undefined) =>
	(slide?.warnings ?? []).filter((warning) => warning.code === REMOTE_VALUE_REJECTED);

describe('remote values at the collaboration boundary', () => {
	it('drops script and markup payloads a peer puts in an embedded object and warns', () => {
		for (const [payload, kept] of [
			['data:text/html,<script>localStorage.x=1</script>', true],
			['javascript:localStorage.x=1', false],
			['vbscript:example', false],
		] as const) {
			const { slides } = receive([
				slideWith(ole({ oleEmbeddedData: payload, oleEmbeddedMimeType: 'text/plain' })),
			]);
			const element = slides[0]?.elements[0] as Record<string, unknown> | undefined;
			// A markup file stays downloadable, but its claimed type cannot disagree with it.
			expect(element?.oleEmbeddedData).toBe(kept ? payload : undefined);
			if (kept) expect(element?.oleEmbeddedMimeType).toBeUndefined();
			expect(rejections(slides[0]).length).toBeGreaterThan(0);
			expect(rejections(slides[0])[0]?.elementId).toBe('ppt/slides/slide1.xml-ole-0');
		}
	});

	it('puts a hostile element id in safe token form', () => {
		const hostile = 'x</style><img src=x onerror=alert(1)>';
		const { slides } = receive([slideWith(ole({ id: hostile }))]);
		const id = slides[0]?.elements[0]?.id ?? '';
		expect(id).toMatch(/^[A-Za-z0-9\-._~/%]+$/u);
		expect(id).not.toBe(hostile);
	});

	it('checks group children and notes shapes too', () => {
		const group = {
			id: 'g',
			type: 'group',
			x: 0,
			y: 0,
			width: 1,
			height: 1,
			children: [
				ole({ id: 'child "1"', oleEmbeddedData: 'javascript:alert(1)' }),
				{ type: 'shape', x: 0, y: 0, width: 1, height: 1 },
			],
		};
		const slide = {
			...slideWith(group),
			notesShapes: [{ id: 'n1', type: 'image', imageData: 'vbscript:x' }],
		} as unknown as PptxSlide;
		const { slides } = receive([slide]);
		const [first] = slides;
		if (!first) throw new Error('no slide');
		const children = (first.elements[0] as { children: PptxElement[] }).children;
		expect(children).toHaveLength(1);
		expect(children[0]?.id).toBe('child%20%221%22');
		expect((children[0] as Record<string, unknown>).oleEmbeddedData).toBeUndefined();
		expect(
			(first.notesShapes?.[0] as Record<string, unknown> | undefined)?.imageData,
		).toBeUndefined();
		expect(rejections(slides[0]).map((warning) => warning.elementId)).toEqual([
			'child%20%221%22',
			undefined,
			'n1',
		]);
	});

	it('drops resources of the wrong kind and malformed content types', () => {
		const { slides } = receive([
			{
				...slideWith(
					{ id: 'p', type: 'image', imageData: 'data:text/html,<b>x</b>' },
					{
						id: 'm',
						type: 'media',
						mediaData: 'file:///etc/passwd',
						mediaMimeType: 'video/mp4"><b>',
					},
				),
				backgroundImage: 'javascript:alert(1)',
			} as unknown as PptxSlide,
		]);
		const [picture, media] = (slides[0]?.elements ?? []) as Record<string, unknown>[];
		expect(picture?.imageData).toBeUndefined();
		expect(media?.mediaData).toBeUndefined();
		expect(media?.mediaMimeType).toBeUndefined();
		expect(slides[0]?.backgroundImage).toBeUndefined();
		expect(rejections(slides[0])).toHaveLength(4);
	});

	it('keeps the values a real deck holds', () => {
		const png = 'data:image/png;base64,iVBORw0KGgo=';
		const { slides } = receive([
			slideWith(
				ole({
					oleEmbeddedData: 'data:application/pdf;base64,JVBERi0=',
					oleEmbeddedMimeType: 'application/pdf',
					previewImageData: png,
				}),
				{ id: 'p', type: 'image', imageData: 'https://example.com/a.png', svgData: png },
				{
					id: 'm',
					type: 'media',
					mediaData: 'data:video/mp4;base64,AAAA',
					mediaMimeType: 'video/mp4',
				},
			),
		]);
		expect(rejections(slides[0])).toHaveLength(0);
		const [embedded, picture, media] = (slides[0]?.elements ?? []) as Record<string, unknown>[];
		expect(embedded?.oleEmbeddedMimeType).toBe('application/pdf');
		expect(picture?.imageData).toBe('https://example.com/a.png');
		expect(media?.mediaData).toBe('data:video/mp4;base64,AAAA');
	});

	it('never writes its own rejection warnings back into the shared document', () => {
		const { doc, slides } = receive([slideWith(ole({ oleEmbeddedData: 'javascript:x' }))]);
		expect(rejections(slides[0]).length).toBeGreaterThan(0);
		reconcileSlidesInYDoc(slides, asDoc(doc), factories);
		const peer = new Y.Doc();
		Y.applyUpdate(peer, Y.encodeStateAsUpdate(doc));
		const shared = (peer.getArray('pptx:slides').get(0) as Y.Map<unknown>).get('_wa');
		expect(shared).toBeUndefined();
		// The rejected value is gone from the room once this client writes its view back.
		expect(rejections(readSlidesFromYDoc(asDoc(peer))[0])).toHaveLength(0);
	});
});

describe('remote values inside tables, fills and text', () => {
	const ADDED = 'data:image/png;base64,AAAA"), url("https://example.test/b.png';
	const PNG = 'data:image/png;base64,AAAA';
	const cellStyles = (slide: PptxSlide | undefined) => {
		const element = slide?.elements[0] as unknown as {
			tableData: { rows: { cells: { style: Record<string, unknown> }[] }[] };
		};
		return element.tableData.rows[0]!.cells.map((each) => each.style);
	};

	it('drops a cell picture and a cell gradient that are not one, and keeps the others', () => {
		const good = {
			fillMode: 'image',
			backgroundImageFillData: PNG,
			backgroundImageFillPath: 'ppt/media/image1.png',
			gradientFillCss: 'linear-gradient(90deg, #ff0000 0%, rgba(0,0,0,0.5) 100%)',
			backgroundColor: '#112233',
		};
		const { slides } = receive([
			slideWith(
				table(good, {
					fillMode: 'image',
					backgroundImageFillData: ADDED,
					gradientFillCss: 'linear-gradient(red, blue), url(https://example.test/a.png)',
					backgroundColor: 'red;color:blue',
				}),
			),
		]);
		expect(cellStyles(slides[0])).toEqual([good, { fillMode: 'image' }]);
		expect(rejections(slides[0]).map((warning) => warning.elementId)).toEqual(['t', 't', 't']);
	});

	it('leaves the value in the room as it is, for a client that knows more', () => {
		const { doc, slides } = receive([slideWith(table({ backgroundImageFillData: ADDED }))]);
		expect(cellStyles(slides[0])).toEqual([{}]);
		expect(rejections(readSlidesFromYDoc(asDoc(doc))[0])).toHaveLength(1);
	});

	it('checks the picture and the gradient of a shape and of its text', () => {
		const shape = {
			...ole({}),
			id: 's',
			type: 'shape',
			shapeStyle: { fillMode: 'image', fillImageUrl: ADDED, fillGradient: 'url(//example.test)' },
			textSegments: [
				{ text: 'a', style: { color: '#ff0000', textFillBlipUrl: ADDED } },
				{ text: 'data:not a picture', style: { fontFamily: 'Arial' } },
			],
		};
		const element = receive([slideWith(shape)]).slides[0]?.elements[0] as unknown as typeof shape;
		expect(element.shapeStyle).toEqual({ fillMode: 'image' });
		expect(element.textSegments).toEqual([
			{ text: 'a', style: { color: '#ff0000' } },
			{ text: 'data:not a picture', style: { fontFamily: 'Arial' } },
		]);
	});

	it('checks each picture of a diagram, whatever part it is filed under', () => {
		const diagram = {
			...ole({}),
			id: 'd',
			type: 'smartArt',
			smartArtData: {
				nodes: [{ id: 'n', text: 'a' }],
				pictureUrls: {
					'ppt/media/image1.png': PNG,
					'ppt/media/image2.png': 'https://pictures.test/a.png',
					'customXml/a.xml': '//pictures.test/a.png',
					rawXml: 'data:text/html,a',
				},
			},
		};
		const { slides } = receive([slideWith(diagram)]);
		const element = slides[0]?.elements[0] as unknown as typeof diagram;
		expect(element.smartArtData.pictureUrls).toEqual({ 'ppt/media/image1.png': PNG });
		expect(element.smartArtData.nodes).toEqual(diagram.smartArtData.nodes);
		expect(rejections(slides[0])).toHaveLength(1);
	});

	it('takes a colour as versions before this one read it from VML', () => {
		const shape = {
			...ole({}),
			id: 's',
			type: 'shape',
			shapeStyle: { fillColor: '#4472c4 [3204]', strokeColor: 'black [3213]' },
		};
		const { slides } = receive([slideWith(shape)]);
		const element = slides[0]?.elements[0] as unknown as typeof shape;
		expect(element.shapeStyle).toEqual({ fillColor: '#4472c4', strokeColor: 'black' });
		expect(rejections(slides[0])).toEqual([]);
	});

	it('checks the gradient of a slide background', () => {
		const slide = {
			...slideWith(),
			backgroundGradient: 'url(https://example.test/a.png)',
			backgroundColor: '#112233',
		};
		const [read] = receive([slide]).slides;
		expect(read?.backgroundGradient).toBeUndefined();
		expect(read?.backgroundColor).toBe('#112233');
		expect(rejections(read)).toHaveLength(1);
	});
});

describe('remote values that are not plain data', () => {
	const shape = {
		...ole({}),
		id: 's',
		type: 'shape',
		name: 'Logo',
		textSegments: [{ text: 'kept', style: {} }],
	};
	/** What is read after a peer changed the shared map of the slide or of its first element. */
	const readAfter = (
		element: Record<string, unknown>,
		change: (map: Y.Map<unknown>, slide: Y.Map<unknown>) => void,
	) => {
		const { doc } = receive([slideWith(element)]);
		const slide = doc.getArray<Y.Map<unknown>>('pptx:slides').get(0);
		change((slide.get('elements') as Y.Array<Y.Map<unknown>>).get(0), slide);
		const [read] = readSlidesFromYDoc(asDoc(doc));
		return { slide: read, element: read?.elements[0] as unknown as Record<string, unknown> };
	};

	it('leaves out a shared type and bytes, and keeps the shape and its text', () => {
		const { slide, element } = readAfter(shape, (map, slideMap) => {
			const inner = new Y.Map<unknown>();
			inner.set('list', new Y.Array());
			map.set('altText', inner);
			map.set('pathData', new Uint8Array(8));
			map.set('fromLater', new Y.Text('x'));
			slideMap.set('backgroundColor', new Y.Map());
		});
		expect(element.name).toBe('Logo');
		expect(element.textSegments).toEqual([{ text: 'kept', style: {} }]);
		for (const field of ['altText', 'pathData', 'fromLater']) {
			expect(element).not.toHaveProperty(field);
		}
		expect(slide?.backgroundColor).toBeUndefined();
		// A field this version does not know is not reported: a later version may read it.
		expect(rejections(slide).map((warning) => warning.elementId)).toEqual([undefined, 's', 's']);
	});

	it('keeps lists and records that are plain data', () => {
		const inkPaths = ['M0 0', 'M1 1'];
		const { slide, element } = readAfter({ ...shape, inkPaths }, (map) =>
			map.set('fromLater', { name: 'a.xlsx', list: [1, null, true] }),
		);
		expect(element.inkPaths).toEqual(inkPaths);
		expect(element.fromLater).toEqual({ name: 'a.xlsx', list: [1, null, true] });
		expect(rejections(slide)).toEqual([]);
	});

	it('never lets a key change what a value inherits', () => {
		const { element } = readAfter(table({}), (map) => {
			map.set('__proto__', { opacity: 0.5 });
			map.set('_td', '{"rows":[],"__proto__":{"columnWidths":[1]}}');
		});
		expect(element.opacity).toBeUndefined();
		expect(Object.getPrototypeOf(element)).toBe(Object.prototype);
		const data = element.tableData as Record<string, unknown>;
		expect(Object.getPrototypeOf(data)).toBe(Object.prototype);
		expect(Object.keys(data)).toEqual(['rows']);
		expect(data.columnWidths).toBeUndefined();
	});
});

describe('remote formatting that is nested without end', () => {
	it('leaves a text its words, and is taken out by the next write', () => {
		const textSegments = [{ text: 'One', style: { bold: true } }];
		const text = { ...ole({}), id: 's', type: 'text', text: 'One', textSegments };
		const { doc } = receive([slideWith(text, { ...text, id: 'o' })]);
		const body = () =>
			(
				doc.getArray<Y.Map<unknown>>('pptx:slides').get(0).get('elements') as Y.Array<
					Y.Map<unknown>
				>
			)
				.get(0)
				.get('textBody') as Y.Text | undefined;
		const deep = `{"a":${'['.repeat(200_000)}${']'.repeat(200_000)}}`;
		body()!.format(0, 3, { s: deep });
		const [slide] = readSlidesFromYDoc(asDoc(doc));
		const [first, other] = slide!.elements as unknown as (typeof text)[];
		expect(first!.text).toBe('One');
		expect(first!.textSegments ?? []).not.toEqual(textSegments);
		expect(other!.textSegments).toEqual(textSegments);
		reconcileSlidesInYDoc([slide!], asDoc(doc), factories);
		expect(JSON.stringify(body()?.toDelta() ?? '')).not.toContain('[[[');
	});
});

describe('remote values in fields of numbers', () => {
	const TWO_VALUES = '0deg);color:red';

	it('draws a box from finite numbers, in groups too', () => {
		const child = { ...ole({}), id: 'c', type: 'shape', x: TWO_VALUES, y: 7 };
		const group = {
			...ole({ x: 5, width: '40', height: TWO_VALUES, rotation: TWO_VALUES, opacity: TWO_VALUES }),
			id: 'g',
			type: 'group',
			children: [child],
		};
		const { slides } = receive([slideWith(group)]);
		const read = slides[0]?.elements[0] as unknown as typeof group;
		expect(read).toMatchObject({ x: 5, y: 0, width: 40, height: 0 });
		expect(read).not.toHaveProperty('rotation');
		expect(read).not.toHaveProperty('opacity');
		expect(read.children[0]).toMatchObject({ x: 0, y: 7, width: 100 });
		expect(rejections(slides[0]).map((warning) => warning.elementId)).toEqual(
			expect.arrayContaining(['g', 'c']),
		);
	});

	it('leaves other text out of a size, an angle or a time and keeps the words they take', () => {
		const shape = {
			...ole({}),
			id: 's',
			type: 'shape',
			shapeStyle: {
				strokeWidth: TWO_VALUES,
				shadowBlur: 4,
				connectorEndArrow: 'triangle',
				connectorEndArrowWidth: 'lg',
			},
			textSegments: [{ text: TWO_VALUES, style: { fontSize: TWO_VALUES, bold: true } }],
		};
		const slide = {
			...slideWith(shape),
			nativeAnimations: [{ targetId: 's', durationMs: TWO_VALUES, delayMs: 20 }],
		} as unknown as PptxSlide;
		const [read] = receive([slide]).slides;
		const element = read?.elements[0] as unknown as typeof shape;
		expect(element.shapeStyle).toEqual({
			shadowBlur: 4,
			connectorEndArrow: 'triangle',
			connectorEndArrowWidth: 'lg',
		});
		expect(element.textSegments).toEqual([{ text: TWO_VALUES, style: { bold: true } }]);
		expect(read?.nativeAnimations).toEqual([{ targetId: 's', delayMs: 20 }]);
	});
});

describe('numbers from a peer', () => {
	it('leaves out what no file could state and warns, whatever else the element holds', () => {
		const text = {
			...ole({}),
			type: 'text',
			width: 1e30,
			rotation: 1e12,
			shapeStyle: { strokeWidth: 1e300, fillColor: '#112233' },
			textStyle: { fontSize: 1e9, color: '#445566' },
			textSegments: [
				{
					text: 'a. ',
					style: {},
					bulletInfo: { autoNumType: 'alphaLcPeriod', autoNumStartAt: 2e9, paragraphIndex: 0 },
				},
			],
		};
		const { slides } = receive([slideWith(text)]);
		const element = slides[0]?.elements[0] as Record<string, unknown> | undefined;
		expect(element?.width).toBe(0);
		expect(element).not.toHaveProperty('rotation');
		expect(element?.shapeStyle).toEqual({ fillColor: '#112233' });
		expect(element?.textStyle).toEqual({ color: '#445566' });
		expect(element?.textSegments).toEqual([
			{ text: 'a. ', style: {}, bulletInfo: { autoNumType: 'alphaLcPeriod', paragraphIndex: 0 } },
		]);
		expect(rejections(slides[0]).length).toBeGreaterThan(0);
	});

	it('keeps the values of a chart, whatever their size', () => {
		const chartData = {
			chartType: 'bubble',
			categories: ['A', 'B'],
			series: [{ name: 'S', values: [1e300, -1e300], bubbleSizes: [1e200, 1] }],
		};
		const { slides } = receive([slideWith({ ...ole({}), type: 'chart', chartData })]);
		expect(slides[0]?.elements[0]).toHaveProperty('chartData', chartData);
		expect(rejections(slides[0])).toEqual([]);
	});

	it('leaves the refused number of an element in the room when somebody changes another', () => {
		const { doc, slides } = receive([slideWith(ole({ shapeStyle: { strokeWidth: 1e300 } }))]);
		const [slide] = slides as [PptxSlide];
		const moved = { ...slide, elements: slide.elements.map((el) => ({ ...el, x: 7 })) };
		reconcileSlidesInYDoc([moved as PptxSlide], asDoc(doc), factories);
		expect(JSON.stringify(doc.getArray('pptx:slides').toJSON())).toContain('1e+300');
		expect(readSlidesFromYDoc(asDoc(doc))[0]?.elements[0]?.x).toBe(7);
	});
});

describe('remote values from real decks', () => {
	const fixtures = resolve(__dirname, '../../__tests__/fixtures');
	const decks = [
		...readdirSync(fixtures).map((name) => resolve(fixtures, name)),
		...readdirSync(resolve(fixtures, 'e2e')).map((name) => resolve(fixtures, 'e2e', name)),
	].filter((path) => path.endsWith('.pptx'));

	it('passes every value of every fixture deck unchanged', { timeout: 240_000 }, async () => {
		const failures: string[] = [];
		let elements = 0;
		for (const path of decks) {
			let loaded: PptxSlide[];
			try {
				const bytes = readFileSync(path);
				const data = await new PptxHandler().load(
					bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer,
				);
				loaded = data.slides;
			} catch {
				continue; // encrypted or deliberately broken fixtures
			}
			const { slides } = receive(loaded);
			for (const slide of slides) {
				elements += slide.elements.length;
				for (const warning of rejections(slide)) {
					failures.push(`${path}: ${warning.elementId ?? slide.id} ${warning.message}`);
				}
			}
			const sent = loaded.flatMap((slide) => slide.elements.map((element) => element.id));
			const read = slides.flatMap((slide) => slide.elements.map((element) => element.id));
			expect(read, path).toEqual(sent);
		}
		expect(failures).toEqual([]);
		expect(elements).toBeGreaterThan(500);
	});
});
