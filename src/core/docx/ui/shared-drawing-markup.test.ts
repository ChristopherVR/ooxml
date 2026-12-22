// What a save of a shared document writes for drawings and themes that lost some of their markup.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { saveDocx } from '../index';
import { createDocument, type Block, type DocumentModel, type InlineImage } from '../model';
import { setChartTargetPicture } from '../../chart/edit/picture';
import { columnChart } from '../../chart/edit/test-support/column-chart';
import { ownMarkup, withOwnMarkup } from './shared-markup';

const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
/** Markup with a link and an element of nobody's. */
const foreign = (tag: string) =>
	`<a:${tag} ${A} ${R}><a:blip r:link="rId77"/><v:x xmlns:v="urn:vendor"/></a:${tag}>`;

const blockOf = (image: object): Block => ({
	type: 'paragraph',
	id: 'p1',
	runs: [{ text: 'before' }, { text: '', image: image as InlineImage }],
});
const having = (image: object): DocumentModel => ({
	...createDocument(),
	blocks: [blockOf(image)],
});
const shape = (spec: object) => ({
	relId: '',
	partName: '',
	contentType: '',
	widthPx: 10,
	heightPx: 10,
	unsupported: 'Shape',
	altText: 'shape',
	shape: { preset: 'rect', editable: true, ...spec },
});
const imageOf = (model: DocumentModel) =>
	(model.blocks[0] as { runs: { text: string; image?: InlineImage }[] }).runs[1]!;

/** The parts of the file that saving gives, as one text. */
async function saved(model: DocumentModel): Promise<string> {
	const zip = await JSZip.loadAsync(await saveDocx(model));
	const parts = Object.values(zip.files).filter((file) => !file.dir && /xml|rels/.test(file.name));
	return (await Promise.all(parts.map((file) => file.async('string')))).join('\n');
}

describe('a save after markup of a drawing was left out', () => {
	const line = foreign('ln');
	const effect = (value: object) => ({ effects: { effects: [value] } });
	it.each<[string, object]>([
		['an outline', { line: { widthEmu: 1, sourceXml: line } }],
		[
			'an outline of a picture',
			{ line: { fill: { kind: 'picture', relId: 'x' }, sourceXml: line } },
		],
		[
			'an outline without a readable fill',
			{ line: { fill: { kind: 'unsupported', element: 'x' }, sourceXml: line } },
		],
		['an effect nobody reads', effect({ kind: 'unsupported', sourceXml: foreign('glow') })],
		[
			'an overlay without a readable fill',
			effect({
				kind: 'fillOverlay',
				fill: { kind: 'unsupported', element: 'x' },
				sourceXml: foreign('fillOverlay'),
			}),
		],
		['a gradient', { fill: { kind: 'gradient', stops: [], sourceXml: foreign('gradFill') } }],
		['a pattern', { fill: { kind: 'pattern', sourceXml: foreign('pattFill') } }],
		['a picture fill', { fill: { kind: 'picture', sourceXml: foreign('blipFill') } }],
		['a geometry', { preset: 'custom', customGeometryXml: foreign('custGeom') }],
		[
			'a chart in a group',
			{
				groupChildren: [
					{ xPx: 0, yPx: 0, widthPx: 1, heightPx: 1, chart: { relId: 'rId77' }, graphicUri: 'x' },
				],
			},
		],
	])('writes %s', async (_name, spec) => {
		const checked = withOwnMarkup(having(shape(spec)), ownMarkup());
		const file = await saved(checked);
		expect(file).toContain('before');
		expect(file).not.toMatch(/rId77|urn:vendor/);
		expect(imageOf(checked).image?.shape).toBeDefined();
	});

	it('leaves out the effects of a picture that only markup describes', () => {
		const effects = [
			{ kind: 'unsupported', name: 'clrRepl', sourceXml: foreign('clrRepl') },
			{ kind: 'artistic', name: 'artisticBlur', baked: true, sourceXml: foreign('extLst') },
			{ kind: 'grayscale' },
		];
		const picture = {
			...shape({}),
			shape: undefined,
			unsupported: undefined,
			partName: 'word/media/image1.png',
			pictureFill: { kind: 'picture', relId: 'rId1', effects },
			picture3d: { scene: { sourceXml: foreign('scene3d') } },
		};
		const { image } = imageOf(withOwnMarkup(having(picture), ownMarkup()));
		expect(image!.pictureFill).toEqual({ kind: 'picture', effects: [{ kind: 'grayscale' }] });
		expect(image).not.toHaveProperty('picture3d');
	});

	it('writes the text of a new diagram whose parts are left out, and of a group with a picture', () => {
		const diagram = { inserted: true, layoutSource: { layoutXml: foreign('x') } };
		const image = { ...shape({}), shape: undefined, chart: { chartSpace: {} }, diagram };
		expect(imageOf(withOwnMarkup(having(image), ownMarkup()))).toEqual({ text: 'shape' });
		const group = shape({ editable: false, groupChildren: [{ picture: { partName: 'a' } }] });
		const copied = { ...group, sourceXml: '<w:r/>' };
		expect(imageOf(withOwnMarkup(having(copied), ownMarkup()))).toEqual({ text: 'shape' });
	});

	it('leaves out the pictures of a diagram whose fill has no markup left', () => {
		const pictures = [
			{ nodeId: '1', fill: { kind: 'picture', sourceXml: foreign('blipFill') } },
			{ nodeId: '2', fill: { kind: 'picture', sourceXml: `<a:blipFill ${A}/>` } },
		];
		const image = { ...shape({}), diagram: { layoutSource: { pictures } } };
		const checked = imageOf(withOwnMarkup(having(image), ownMarkup())).image!;
		expect(checked.diagram!.layoutSource!.pictures).toEqual([pictures[1]]);
	});
});

const blipFill = (id: string) =>
	`<a:blipFill ${A} ${R}><a:blip r:embed="${id}"/><a:stretch/></a:blipFill>`;

describe('the pictures that a drawing names', () => {
	const own = {
		...having(shape({ fill: { kind: 'picture', relId: 'rId5', sourceXml: blipFill('rId5') } })),
	};

	it.each(['the id of a link', 'the id of an embedded object', 'an id that is missing'])(
		'are only those the own document has, not %s',
		(_name) => {
			const fill = { kind: 'picture', relId: 'rId9', sourceXml: blipFill('rId9') };
			const checked = withOwnMarkup(having(shape({ fill })), ownMarkup(own));
			expect(imageOf(checked).image!.shape!.fill).toEqual({ kind: 'none' });
		},
	);

	it('stay when the own document has them, also in other markup', () => {
		const sourceXml = blipFill('rId5').replace('<a:stretch/>', '<a:tile/>');
		const next = having(shape({ fill: { kind: 'picture', relId: 'rId5', sourceXml } }));
		expect(withOwnMarkup(next, ownMarkup(own))).toBe(next);
	});

	it('are linked only where the own document links them', () => {
		const linked = having(shape({ fill: { kind: 'picture', linkRelId: 'rId7' } }));
		const both = { kind: 'picture', relId: 'rId5', linkRelId: 'rId7' };
		expect(imageOf(withOwnMarkup(linked, ownMarkup(own))).image!.shape!.fill).toEqual({
			kind: 'none',
		});
		expect(
			imageOf(withOwnMarkup(having(shape({ fill: both })), ownMarkup(own))).image!.shape!.fill,
		).toEqual({ kind: 'picture', relId: 'rId5' });
		expect(withOwnMarkup(linked, ownMarkup(linked))).toBe(linked);
	});

	it('keeps the pictures of an own diagram whose nodes changed', () => {
		const diagram = (text: string) =>
			having({
				...shape({}),
				diagram: {
					nodes: [{ text }],
					layoutSource: {
						pictures: [
							{
								nodeId: '1',
								fill: { kind: 'picture', relId: 'rId3', sourceXml: blipFill('rId3') },
							},
						],
					},
				},
			});
		const next = diagram('after');
		expect(withOwnMarkup(next, ownMarkup(diagram('before')))).toBe(next);
	});
});

describe('markup that does not go with the fields beside it', () => {
	const own = having(
		shape({ fill: { kind: 'picture', relId: 'rId5', sourceXml: blipFill('rId5') } }),
	);
	const checkedShape = (spec: object) =>
		imageOf(withOwnMarkup(having(shape(spec)), ownMarkup(own))).image!.shape!;

	it.each<[string, object, object]>([
		['a picture', { kind: 'picture', sourceXml: `<a:solidFill ${A}/>` }, { kind: 'none' }],
		[
			'a known picture',
			{ kind: 'picture', relId: 'rId5', sourceXml: `<a:solidFill ${A}/>` },
			{ kind: 'picture', relId: 'rId5' },
		],
		[
			'a gradient',
			{ kind: 'gradient', stops: [], sourceXml: `<a:ln ${A}/>` },
			{ kind: 'gradient', stops: [] },
		],
		['a pattern', { kind: 'pattern', sourceXml: `<a:ln ${A}/>` }, { kind: 'none' }],
		['a value that is no text', { kind: 'picture', sourceXml: { toString: 1 } }, { kind: 'none' }],
	])('is left out of the fill of %s', async (_name, fill, expected) => {
		expect(checkedShape({ fill }).fill).toEqual(expected);
		expect(await saved(withOwnMarkup(having(shape({ fill })), ownMarkup(own)))).toContain('before');
	});

	it('takes no empty id of a picture', async () => {
		const fill = { kind: 'picture', relId: '', linkRelId: '', sourceXml: blipFill('rId5') };
		expect(checkedShape({ fill }).fill).toEqual({ kind: 'picture', sourceXml: blipFill('rId5') });
		expect(await saved(withOwnMarkup(having(shape({ fill })), ownMarkup(own)))).toContain('before');
	});

	it('keeps an outline with a picture only as the own document has it', async () => {
		const fill = { kind: 'picture', relId: 'rId5' };
		const line = { sourceXml: `<a:ln ${A}/>`, fill };
		expect(checkedShape({ line }).line).toEqual({ ...line, fill: { kind: 'none' } });
		expect(await saved(withOwnMarkup(having(shape({ line })), ownMarkup(own)))).toContain('before');
		const outlined = having(
			shape({ line: { fill, sourceXml: `<a:ln ${A} ${R}>${blipFill('rId5')}</a:ln>` } }),
		);
		expect(withOwnMarkup(outlined, ownMarkup(outlined))).toBe(outlined);
	});

	it('leaves out an outline that is another element', () => {
		const line = { widthEmu: 1, sourceXml: `<a:gradFill ${A}/>` };
		expect(checkedShape({ line }).line).toEqual({ widthEmu: 1 });
	});
});

describe('the theme of a shared document', () => {
	const theme = (style: object) =>
		({
			...createDocument(),
			theme: {
				colors: {},
				colorMapping: {},
				fonts: { major: {}, minor: {} },
				formatScheme: {
					fillStyles: [style],
					lineStyles: [],
					effectStyles: [],
					backgroundFillStyles: [],
				},
			},
		}) as unknown as DocumentModel;
	const picture = { fill: { kind: 'picture', relId: 'rId1' }, sourceXml: blipFill('rId1') };

	it('keeps the pictures that it brings', () => {
		const media = { contentType: 'image/png', data: 'AAAA' };
		const next = theme({ ...picture, media });
		expect(withOwnMarkup(next, ownMarkup())).toBe(next);
	});

	it.each<[string, object]>([
		['a picture that it does not bring', picture],
		[
			'a fill nobody reads',
			{ fill: { kind: 'unsupported', element: 'x' }, sourceXml: foreign('x') },
		],
	])('has no fill for %s', async (_name, style) => {
		const checked = withOwnMarkup(theme(style), ownMarkup());
		expect(checked.theme!.formatScheme!.fillStyles).toEqual([{ fill: { kind: 'none' } }]);
		expect(await saved(checked)).not.toMatch(/urn:vendor|r:embed/);
	});
});

describe('pictures that name no relationship of the document', () => {
	const PNG =
		'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=';
	const chart = (chartSpace: object) => having({ ...shape({}), chart: { chartSpace } });
	const fillOf = (model: DocumentModel) =>
		(imageOf(model).image!.chart!.chartSpace as { spPr?: { fill?: unknown } }).spPr!.fill;

	it.each([true, false])('keeps the picture of the page (tiled: %s)', (tile) => {
		const model: DocumentModel = {
			...createDocument(),
			pageFill: {
				kind: 'picture',
				partName: 'word/media/image1.png',
				contentType: 'image/png',
				tile,
			},
		};
		expect(withOwnMarkup(model, ownMarkup(model))).toBe(model);
		expect(withOwnMarkup(model, ownMarkup())).toBe(model);
	});

	it('keeps a new picture of a chart that the chart brings, also in markup', () => {
		const set = setChartTargetPicture(columnChart(), { kind: 'chartArea' }, { src: PNG });
		const next = chart(set);
		expect(withOwnMarkup(next, ownMarkup())).toBe(next);
		const id = 'chartPicturePending1';
		const fill = { kind: 'picture', relId: id, sourceXml: blipFill(id) };
		const inMarkup = chart({ spPr: { fill }, pictureSources: { [id]: PNG } });
		expect(withOwnMarkup(inMarkup, ownMarkup())).toBe(inMarkup);
	});

	it.each<[string, object]>([
		['no pictures', {}],
		['another picture', { pictureSources: { chartPicturePending2: PNG } }],
		['no image', { pictureSources: { chartPicturePending1: 'https://example.com/a.png' } }],
		['no text', { pictureSources: { chartPicturePending1: { length: 1 } } }],
	])('leaves out a new picture of a chart with %s', (_name, rest) => {
		const id = 'chartPicturePending1';
		const next = chart({
			spPr: { fill: { kind: 'picture', relId: id, sourceXml: blipFill(id) } },
			...rest,
		});
		expect(fillOf(withOwnMarkup(next, ownMarkup()))).toEqual({ kind: 'none' });
		// An own chart with that id brings nothing to another one.
		const own = chart({
			spPr: { fill: { kind: 'picture', relId: id } },
			pictureSources: { [id]: PNG },
		});
		expect(fillOf(withOwnMarkup(next, ownMarkup(own)))).toEqual({ kind: 'none' });
	});

	it('knows the prefixes that a chart part declares for the markup in it', () => {
		const sourceXml = '<a:blipFill><a:blip r:embed="rId5"/></a:blipFill><a:ln w="1"/>';
		const next = chart({ spPr: { sourceXml } });
		const own = ownMarkup(having(shape({ fill: { kind: 'picture', relId: 'rId5' } })));
		expect(withOwnMarkup(next, own)).toBe(next);
		const linked = chart({ spPr: { sourceXml: sourceXml.replace('embed', 'link') } });
		expect(imageOf(withOwnMarkup(linked, own)).image!.chart!.chartSpace).toEqual({ spPr: {} });
	});

	it('keeps the pictures of a diagram whose parts it names', () => {
		const id = 'ooxmlDiagramPicture1';
		const pictures = [
			{ nodeId: '1', fill: { kind: 'picture', relId: id, sourceXml: blipFill(id) } },
		];
		const diagram = (part: string) =>
			having({
				...shape({}),
				diagram: { layoutSource: { pictures, pictureParts: { [id]: part } } },
			});
		const next = diagram('word/media/image1.png');
		expect(withOwnMarkup(next, ownMarkup())).toBe(next);
		const checked = withOwnMarkup(diagram('word/document.xml'), ownMarkup());
		expect(imageOf(checked).image!.diagram!.layoutSource!.pictures).toEqual([]);
	});

	it('keeps a known picture fill beside other markup that is left out', () => {
		const fill = { kind: 'picture', relId: 'rId5', sourceXml: blipFill('rId5') };
		const own = ownMarkup(having(shape({ fill })));
		const next = having(shape({ fill, customGeometryXml: foreign('custGeom') }));
		const checked = imageOf(withOwnMarkup(next, own)).image!.shape!;
		expect(checked.fill).toEqual(fill);
		expect(checked.customGeometryXml).not.toContain('urn:vendor');
	});

	it('leaves out a picture bullet and an item of chart text with other markup', () => {
		const paragraph = (xml: string) => ({
			properties: { level: 1, bullet: { kind: 'picture', xml } },
			items: [{ kind: 'unknown', xml }, { kind: 'text' }],
		});
		const next = chart({ title: { paragraphs: [paragraph(foreign('buBlip'))] } });
		expect(imageOf(withOwnMarkup(next, ownMarkup())).image!.chart!.chartSpace).toEqual({
			title: { paragraphs: [{ properties: { level: 1 }, items: [{ kind: 'text' }] }] },
		});
		expect(withOwnMarkup(next, ownMarkup(next))).toBe(next);
	});
});

describe('values of another kind than the model has', () => {
	const odd = { toString: 1, valueOf: 1 };

	it('are no ids', () => {
		const fill = { kind: 'picture', relId: odd, linkRelId: odd };
		const checked = withOwnMarkup(having(shape({ fill })), ownMarkup(having(shape({ fill }))));
		expect(imageOf(checked).image!.shape!.fill).toEqual({ kind: 'none' });
	});

	it('are no text and no group', () => {
		const copied = { sourceXml: '<w:r/>', altText: undefined, unsupported: 'Text box' };
		for (const image of [
			{ ...copied, textBoxText: {} },
			{ ...copied, textBoxText: [odd] },
			{ ...copied, altText: odd },
			{ ...copied, shape: { groupChildren: {} } },
			{ ...copied, shape: { groupChildren: [null] } },
		])
			expect(imageOf(withOwnMarkup(having(image), ownMarkup()))).toEqual({ text: '' });
	});

	it('are left out where they are nested deeper than any document', () => {
		const nest = (depth: number, wrap: (inner: object) => object) => {
			let value: object = {};
			for (let level = 0; level < depth; level++) value = wrap(value);
			return value;
		};
		const objects = nest(20_000, (inner) => ({ inner }));
		const groups = nest(20_000, (shape) => ({ groupChildren: [{ shape }] }));
		for (const image of [shape(objects), shape(groups), { sourceXml: '<w:r/>', shape: groups }]) {
			const checked = withOwnMarkup(having(image), ownMarkup(having(image)));
			expect(() => JSON.stringify(checked)).not.toThrow();
			expect(checked.blocks[0]).toMatchObject({ runs: [{ text: 'before' }, {}] });
		}
	});
});
