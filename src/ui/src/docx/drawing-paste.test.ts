// @vitest-environment jsdom
// Shapes, groups, text boxes and charts copied in the editor and pasted as themselves.
import {
	newChartImage,
	newDocxChart,
	type Block,
	type InlineImage,
	type Paragraph,
} from 'ooxml-core/docx';
import { NodeSelection, TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { describe, expect, it, vi } from 'vitest';
import {
	externalRel,
	imageRel,
	NS,
	noisePng,
	openPackage,
	packageOf,
	paragraph,
	picturesIn,
	relationship,
	setUpEditors,
	textRun,
} from './__fixtures__/picture-stories';
import { prepareCopy } from './paste-tools';

setUpEditors();

const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const WPG = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const SIZE = 'cx="1828800" cy="914400"';
const FLOATING = `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>914400</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>457200</wp:posOffset></wp:positionV><wp:extent ${SIZE}/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapSquare wrapText="bothSides"/>`;

const drawing = (uri: string, graphic: string, floating = false) =>
	`<w:r><w:drawing>${
		floating
			? `<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">${FLOATING}`
			: `<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent ${SIZE}/>`
	}<wp:docPr id="70" name="Object 70" descr="described"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="${uri}">${graphic}</a:graphicData></a:graphic></wp:${floating ? 'anchor' : 'inline'}></w:drawing></w:r>`;

const style = (fill: number, font: string) =>
	`<wps:style><a:lnRef idx="${fill ? 2 : 0}"><a:schemeClr val="accent2"/></a:lnRef><a:fillRef idx="${fill}"><a:schemeClr val="accent2"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent2"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="${font}"/></a:fontRef></wps:style>`;
const XFRM = `<a:xfrm><a:off x="0" y="0"/><a:ext ${SIZE}/></a:xfrm>`;
const wsp = (look: string, text = '', { box = false, styled = '' } = {}) =>
	`<wps:wsp xmlns:wps="${WPS}"><wps:cNvSpPr${box ? ' txBox="1"' : ''}/><wps:spPr>${XFRM}<a:prstGeom prst="${box ? 'rect' : 'ellipse'}"><a:avLst/></a:prstGeom>${look}</wps:spPr>${styled}${text && `<wps:txbx><w:txbxContent>${text}</w:txbxContent></wps:txbx>`}<wps:bodyPr lIns="0"/></wps:wsp>`;
const PAINT =
	'<a:solidFill><a:srgbClr val="FFCC00"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="112233"/></a:solidFill></a:ln>';
const bold = (text: string) => paragraph(`<w:r><w:rPr><w:b/></w:rPr><w:t>${text}</w:t></w:r>`);
const group = (members: string) =>
	`<wpg:wgp xmlns:wpg="${WPG}"><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext ${SIZE}/><a:chOff x="0" y="0"/><a:chExt ${SIZE}/></a:xfrm></wpg:grpSpPr>${members}</wpg:wgp>`;

const DGM = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';
const DATA = `<dgm:dataModel xmlns:dgm="${DGM}" ${NS}><dgm:ptLst><dgm:pt modelId="1" type="doc"><dgm:prSet/><dgm:spPr/></dgm:pt><dgm:pt modelId="2"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:p><a:r><a:t>One</a:t></a:r></a:p></dgm:t></dgm:pt></dgm:ptLst><dgm:cxnLst><dgm:cxn modelId="3" srcId="1" destId="2" srcOrd="0" destOrd="0"/></dgm:cxnLst></dgm:dataModel>`;

const dgm = (root: string, content = '') =>
	`<dgm:${root} xmlns:dgm="${DGM}" ${NS} uniqueId="urn:test/${root}">${content}</dgm:${root}>`;
const DIAGRAM_PARTS: [id: string, type: string, name: string, xml: string][] = [
	['a', 'diagramData', 'data1', DATA],
	['b', 'diagramLayout', 'layout1', dgm('layoutDef', '<dgm:layoutNode name="root"/>')],
	['c', 'diagramQuickStyle', 'quickStyle1', dgm('styleDef')],
	['d', 'diagramColors', 'colors1', dgm('colorsDef')],
];

const holding = (object: string) =>
	packageOf({
		body: paragraph(textRun('before ') + object) + paragraph(textRun('End')),
		bodyRels:
			imageRel('rId1', 'media/image1.png') +
			DIAGRAM_PARTS.map(([id, type, name]) => relationship(id, type, `diagrams/${name}.xml`)).join(
				'',
			),
		parts: {
			'word/media/image1.png': noisePng(40, 20),
			...Object.fromEntries(
				DIAGRAM_PARTS.map(([, , name, xml]) => [`word/diagrams/${name}.xml`, xml]),
			),
		},
	});

const drawings = (view: EditorView) => {
	const found: { pos: number; attrs: Record<string, unknown> }[] = [];
	view.state.doc.descendants((node, pos) => {
		if (node.type.name === 'image') found.push({ pos, attrs: node.attrs });
	});
	return found;
};
function copy(view: EditorView, cut = false): string {
	const { pos } = drawings(view)[0]!;
	view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, pos)));
	const html = view.serializeForClipboard(view.state.selection.content()).dom.innerHTML;
	if (cut) view.dispatch(view.state.tr.deleteSelection().setMeta('uiEvent', 'cut'));
	return html;
}
function pasteAtEnd(view: EditorView, html: string) {
	const end = view.state.doc.content.size - 1;
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, end)));
	view.pasteHTML(html);
}
const imagesOf = (blocks: readonly Block[]): InlineImage[] =>
	(blocks as Paragraph[]).flatMap(({ runs }) => runs.flatMap(({ image }) => image ?? []));
/** What is the same in a drawing and its copy. */
const look = ({ shape, textBoxContent, ...image }: InlineImage) => ({
	unsupported: image.unsupported,
	size: [image.widthPx, image.heightPx],
	altText: image.altText,
	lines: image.textBoxText,
	editable: image.textBoxEditable,
	...looksOf({ shape, textBoxContent }),
});
type Frame = { [K in 'shape' | 'textBoxContent']?: InlineImage[K] | undefined };
const looksOf = ({ shape, textBoxContent }: Frame) => ({
	shape: [shape!.preset, shape!.fill, shape!.fillRef, shape!.line?.widthEmu, shape!.editable],
	runs: textBoxContent?.blocks.map((block) => 'runs' in block && block.runs),
	insetLeftEmu: textBoxContent?.insetLeftEmu,
	members: shape!.groupChildren?.map((member): unknown => looksOf(member as Frame)),
});

describe('a drawing that is copied and pasted', () => {
	it.each([
		['a shape', drawing(WPS, wsp(PAINT))],
		['a shape with a theme style', drawing(WPS, wsp('', '', { styled: style(3, 'lt1') }))],
		['a shape with rich text', drawing(WPS, wsp(PAINT, bold('rich')))],
		['a simple text box', drawing(WPS, wsp(PAINT, paragraph(textRun('in')), { box: true }))],
		[
			"Word's text box",
			drawing(WPS, wsp(PAINT, bold('box') + bold('two'), { box: true, styled: style(0, 'dk1') })),
		],
		['a group', drawing(WPG, group(wsp(PAINT, bold('one')) + wsp(PAINT)))],
	])('%s is saved as itself', async (_name, object) => {
		const opened = await openPackage(await holding(object));
		pasteAtEnd(opened.view, copy(opened.view));
		const { model } = await opened.save();
		const [first, second, ...others] = imagesOf(model.blocks);
		expect(others).toEqual([]);
		expect(look(second!)).toEqual(look(first!));

		expect(opened.errors).toEqual([]);
	});

	it('keeps black text of a shape without a style', async () => {
		const opened = await openPackage(await holding(drawing(WPS, wsp(PAINT, bold('dark')))));
		pasteAtEnd(opened.view, copy(opened.view));
		const { zip } = await opened.save();
		const xml = await zip.file('word/document.xml')!.async('string');
		expect(xml.match(/<wps:wsp/g)).toHaveLength(2);
		expect(xml).not.toContain('fontRef');
		const ids = [...xml.matchAll(/<wp:docPr id="(\d+)"/g)].map(([, id]) => id);
		expect(new Set(ids).size).toBe(2);
	});

	it('floats beside its original, selected, and undoes in one step', async () => {
		const opened = await openPackage(await holding(drawing(WPS, wsp(PAINT), true)));
		const { view } = opened;
		// Into the paragraph it is in, where it would cover the original.
		const html = copy(view);
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 2)));
		view.pasteHTML(html);
		const spots = drawings(view).map(({ attrs }) => JSON.parse(String(attrs.placement)).offsetXPx);
		expect(new Set(spots)).toEqual(new Set([96, 108]));
		expect(view.state.selection).toBeInstanceOf(NodeSelection);
		const { model } = await opened.save();
		expect(imagesOf(model.blocks).map(({ anchored }) => anchored)).toEqual([true, true]);
	});

	it('is moved by cutting it, with its bookmark', async () => {
		const text = `<w:p><w:bookmarkStart w:id="1" w:name="Inside"/>${textRun('x')}<w:bookmarkEnd w:id="1"/></w:p>`;
		const opened = await openPackage(
			await holding(drawing(WPS, wsp(PAINT, text, { box: true }), true)),
		);
		pasteAtEnd(opened.view, copy(opened.view, true));
		const { model } = await opened.save();
		const [only, ...others] = imagesOf(model.blocks);
		expect(others).toEqual([]);
		expect(only).toMatchObject({ unsupported: 'Text box', anchored: true, altText: 'described' });
		expect(only!.textBoxContent!.blocks[0]).toMatchObject({ bookmarks: ['Inside'] });
	});

	it('brings its pictures into another document, and not its list', async () => {
		const picture = `<w:r><w:drawing><wp:inline><wp:extent cx="381000" cy="190500"/><wp:docPr id="5" name="P"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
		const text = `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="9"/></w:numPr></w:pPr>${picture}</w:p>`;
		const from = await openPackage(await holding(drawing(WPS, wsp(PAINT, text, { box: true }))));
		const to = await openPackage(
			await packageOf({ body: paragraph(textRun('Other')), bodyRels: '' }),
		);
		pasteAtEnd(to.view, copy(from.view));
		const { model, loaded } = await to.save();
		const [held] = picturesIn(model.blocks);
		expect(loaded.media!.get(held!.partName)).toEqual(noisePng(40, 20));
		const [box] = imagesOf(model.blocks);
		expect(box!.textBoxContent!.blocks[0]).not.toHaveProperty('numbering');
		expect(to.errors).toEqual([]);
	});

	it('brings the styles of its text, with those they are based on', async () => {
		const styled = `<w:p><w:pPr><w:pStyle w:val="Pull"/></w:pPr>${textRun('styled')}</w:p>`;
		const styles = `<w:styles ${NS}><w:style w:type="paragraph" w:styleId="Base"><w:name w:val="Base"/></w:style><w:style w:type="paragraph" w:styleId="Pull"><w:name w:val="Pull"/><w:basedOn w:val="Base"/></w:style></w:styles>`;
		const from = await openPackage(
			await packageOf({
				body: paragraph(drawing(WPS, wsp(PAINT, styled, { box: true }))),
				bodyRels: relationship('rId2', 'styles', 'styles.xml'),
				parts: { 'word/styles.xml': styles },
			}),
		);
		const to = await openPackage(
			await packageOf({ body: paragraph(textRun('Other')), bodyRels: '' }),
		);
		pasteAtEnd(to.view, copy(from.view));
		const { model } = await to.save();
		const [box] = imagesOf(model.blocks);
		expect(box!.textBoxContent!.blocks[0]).toMatchObject({ style: 'Pull' });
		expect(model.paragraphStyles!.styles).toMatchObject({ Pull: { basedOn: 'Base' }, Base: {} });
	});

	it.each([[false], [true]])(
		'is a chart with parts of its own (floating: %s)',
		async (floating) => {
			const opened = await openPackage(await holding(textRun('here')));
			const { view } = opened;
			const image = newChartImage(newDocxChart());
			const placement = {
				wrap: 'square',
				relativeFrom: 'column',
				offsetXPx: 40,
				relativeFromV: 'paragraph',
				offsetYPx: 20,
			};
			view.dispatch(
				view.state.tr.insert(
					1,
					view.state.schema.nodes.image!.create({
						unsupported: image.unsupported,
						widthPx: image.widthPx,
						heightPx: image.heightPx,
						chart: JSON.stringify(image.chart),
						anchored: floating,
						placement: floating ? JSON.stringify(placement) : null,
					}),
				),
			);
			const reopened = await openPackage((await opened.save()).bytes);
			pasteAtEnd(reopened.view, copy(reopened.view));

			const { model } = await reopened.save();
			const [first, second] = imagesOf(model.blocks);
			expect(second!.chart!.partName).toBeTruthy();
			expect(second!.chart!.partName).not.toBe(first!.chart!.partName);
			expect(second!.chart!.workbookPartName).not.toBe(first!.chart!.workbookPartName);
			expect(second!.chart!.chartSpace!.plotArea).toEqual(first!.chart!.chartSpace!.plotArea);
			expect([first!.anchored, second!.anchored]).toEqual(
				floating ? [true, true] : [undefined, undefined],
			);
			expect(reopened.errors).toEqual([]);
		},
	);
});

describe('a drawing that only its markup describes', () => {
	const gradient =
		'<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FFFFFF"/></a:gs><a:gs pos="100000"><a:srgbClr val="000000"/></a:gs></a:gsLst></a:gradFill><a:effectLst><a:outerShdw blurRad="5"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst>';
	const member =
		'<pic:pic><pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill><pic:spPr/></pic:pic>';
	const smartArt = drawing(
		DGM,
		`<dgm:relIds xmlns:dgm="${DGM}" r:dm="a" r:lo="b" r:qs="c" r:cs="d"/>`,
	);
	const unread: [string, string] = [
		'a member that is not read',
		drawing(WPG, group(`${wsp(PAINT)}<wpg:contentPart/>`), true),
	];
	const described: [string, string][] = [
		['effects the writer does not know', drawing(WPS, wsp(gradient), true)],
		['a picture in a group', drawing(WPG, group(wsp(PAINT) + member), true)],
	];
	const inFile = [...described, unread];
	const other = async () =>
		openPackage(await packageOf({ body: paragraph(textRun('Other')), bodyRels: '' }));
	/** When what the copy brings has been prepared, as both paste routes wait for it. */
	const ready = (view: EditorView, html: string) => prepareCopy(view, html, undefined, () => true);

	it(`says so for ${unread[0]}`, async () => {
		const from = await openPackage(await holding(unread[1]));
		const to = await other();
		const html = copy(from.view);
		await ready(to.view, html);
		pasteAtEnd(to.view, html);
		expect(drawings(to.view)).toHaveLength(0);
		expect(to.errors).toEqual([expect.stringContaining('complete copy')]);
		await to.save();
	});

	it.each([...described, ['SmartArt', smartArt]])(
		'%s is pasted in another document, with its parts',
		async (_name, object) => {
			const from = await openPackage(await holding(object));
			const to = await other();
			const html = copy(from.view);
			await ready(to.view, html);
			pasteAtEnd(to.view, html);
			pasteAtEnd(to.view, html);
			expect(to.errors).toEqual([]);
			const { zip } = await to.save();
			const xml = await zip.file('word/document.xml')!.async('string');
			expect(xml.match(/<a:graphic[ >]/g)).toHaveLength(2);
			const ids = [...xml.matchAll(/ r:(?:embed|dm|lo|qs|cs)="([^"]*)"/g)].map(([, id]) => id!);
			expect(new Set(ids).size).toBe(ids.length);
			const rels = await zip.file('word/_rels/document.xml.rels')!.async('string');
			for (const id of ids) {
				const target = new RegExp(`Id="${id}"[^>]*Target="([^"]+)"`).exec(rels)![1]!;
				expect(zip.file(`word/${target}`), target).not.toBeNull();
			}
		},
	);

	it.each(inFile)('%s is pasted in its own document, as its file has it', async (_name, object) => {
		const opened = await openPackage(await holding(object));
		pasteAtEnd(opened.view, copy(opened.view));
		expect(drawings(opened.view)).toHaveLength(2);
		expect(opened.errors).toEqual([]);
		const { zip } = await opened.save();
		const xml = await zip.file('word/document.xml')!.async('string');
		// The copy declares what the drawing names on the drawing itself.
		const bare = xml.replaceAll(/ xmlns:\w+="[^"]*"/g, '');
		const [first, second] = [...bare.matchAll(/<a:graphic>.*?<\/a:graphic>/gs)].map(([it]) => it);
		expect(first).toBeDefined();
		expect(second).toBe(first);
		expect(new Set(xml.match(/<wp:docPr id="\d+"/g)).size).toBe(2);
	});

	it('a second SmartArt in one document has parts of its own', async () => {
		const opened = await openPackage(await holding(smartArt));
		const html = copy(opened.view);
		await ready(opened.view, html);
		pasteAtEnd(opened.view, html);
		expect(drawings(opened.view)).toHaveLength(2);
		expect(opened.errors).toEqual([]);
		const { zip } = await opened.save();
		const xml = await zip.file('word/document.xml')!.async('string');
		expect(new Set(xml.match(/r:dm="[^"]+"/g)).size).toBe(2);
		expect(zip.file(/^word\/diagrams\/data/)).toHaveLength(2);
	});

	it('SmartArt that was cut goes back with the parts it has', async () => {
		const opened = await openPackage(await holding(smartArt));
		const cut = copy(opened.view, true);
		expect(drawings(opened.view)).toHaveLength(0);
		await ready(opened.view, cut);
		pasteAtEnd(opened.view, cut);
		expect(drawings(opened.view)).toHaveLength(1);
		expect(opened.errors).toEqual([]);
		const { zip } = await opened.save();
		const xml = await zip.file('word/document.xml')!.async('string');
		expect(xml.match(/<dgm:relIds/g)).toHaveLength(1);
		expect(zip.file(/^word\/diagrams\/data/).map(({ name }) => name)).toEqual([
			'word/diagrams/data1.xml',
		]);
	});

	it('a bookmark in a box stays with the box that was copied, or goes with the one cut', async () => {
		const marked = `<w:p><w:bookmarkStart w:id="5" w:name="Inside"/>${textRun('text')}<w:bookmarkEnd w:id="5"/></w:p>`;
		const object = drawing(WPS, wsp(gradient, marked), true);
		const count = async (cut: boolean) => {
			const opened = await openPackage(await holding(object));
			pasteAtEnd(opened.view, copy(opened.view, cut));
			expect(drawings(opened.view)).toHaveLength(cut ? 1 : 2);
			const { zip } = await opened.save();
			const xml = await zip.file('word/document.xml')!.async('string');
			return xml.split('w:name="Inside"').length - 1;
		};
		expect(await count(false)).toBe(1);
		expect(await count(true)).toBe(1);
	});

	it('a paste right after the copy waits for the parts', async () => {
		const from = await openPackage(await holding(smartArt));
		const to = await other();
		const html = copy(from.view);
		const data: Record<string, string> = { 'text/html': html };
		const event = new Event('paste', { bubbles: true, cancelable: true });
		Object.defineProperty(event, 'clipboardData', {
			value: { getData: (type: string) => data[type] ?? '', types: ['text/html'], files: [] },
		});
		to.view.dom.dispatchEvent(event);
		expect(event.defaultPrevented).toBe(true);
		await vi.waitFor(() => expect(drawings(to.view)).toHaveLength(1));
		expect(to.errors).toEqual([]);
	});

	it('is not made from a name another page wrote', async () => {
		const opened = await openPackage(await holding(textRun('here')));
		pasteAtEnd(
			opened.view,
			'<p>a<span data-docx-image-placeholder="1" data-rel-id="drawing#1-1">x</span>b</p>',
		);
		expect(drawings(opened.view)).toEqual([]);
		expect(opened.view.state.doc.lastChild!.textContent).toBe('Endab');
		expect(opened.errors).toHaveLength(1);
	});

	const LINK = `<pic:pic xmlns:pic="${PIC}"><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:link="rId7"/><a:srcRect l="25000"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr>${XFRM}<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>${PAINT.slice(PAINT.indexOf('<a:ln'))}</pic:spPr></pic:pic>`;
	const linked = (target: string) =>
		packageOf({
			body: paragraph(textRun('before ') + drawing(PIC, LINK, true)) + paragraph(textRun('End')),
			bodyRels: externalRel('rId7', 'image', target),
		});
	const ADDRESS = 'https://pictures.example/logo.png';

	it.each([false, true])('a linked picture stays that link (cut: %s)', async (cut) => {
		const opened = await openPackage(await linked(ADDRESS));
		pasteAtEnd(opened.view, copy(opened.view, cut));
		const { model } = await opened.save();
		const images = imagesOf(model.blocks);
		expect(images).toHaveLength(cut ? 1 : 2);
		expect(images.at(-1)).toMatchObject({
			altText: 'described',
			anchored: true,
			linkedPicture: { url: ADDRESS, crop: { cropLeft: 0.25 } },
			geometry: { preset: 'ellipse' },
			outline: { widthEmu: 19050 },
		});
		// A copy does not land exactly on its original.
		if (!cut) expect(images[1]!.placement!.offsetXPx).toBe(images[0]!.placement!.offsetXPx! + 12);
		expect(opened.errors).toEqual([]);
	});

	it('a linked picture of another page is not taken from its markup', async () => {
		const opened = await openPackage(await linked(ADDRESS));
		const html = copy(opened.view).replace(/drawing#[\w-]+/, 'drawing#1-1-1');
		expect(html).not.toContain('pictures.example');
		pasteAtEnd(opened.view, html);
		expect(drawings(opened.view)).toHaveLength(1);
		expect(opened.errors).toHaveLength(1);
	});
});
