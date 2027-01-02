// Drawings that only their markup describes, taken to a document they do not come from.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { Allowance, carryDrawings, type CarriedDrawing } from './carried-drawings';
import { createDocument, loadDocx, saveDocx } from './index';
import { drawingTexts } from './drawing-stories';
import type { InlineImage } from './inline-model';
import type { Block, Paragraph } from './model';

const MAIN = 'http://schemas.openxmlformats.org/';
const OFFICE = 'http://schemas.microsoft.com/office/';
const R = `${MAIN}officeDocument/2006/relationships`;
const A = `${MAIN}drawingml/2006`;
const ROOT = [
	`xmlns:w="${MAIN}wordprocessingml/2006/main" xmlns:r="${R}" xmlns:a="${A}/main"`,
	`xmlns:wp="${A}/wordprocessingDrawing" xmlns:pic="${A}/picture" xmlns:c="${A}/chart"`,
	`xmlns:dgm="${A}/diagram" xmlns:wps="${OFFICE}word/2010/wordprocessingShape"`,
	`xmlns:wpg="${OFFICE}word/2010/wordprocessingGroup"`,
].join(' ');
const PNG = Uint8Array.from(
	atob(
		'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
	),
	(char) => char.charCodeAt(0),
);
const SIZE = 'cx="914400" cy="457200"';
const XFRM = `<a:xfrm><a:off x="0" y="0"/><a:ext ${SIZE}/></a:xfrm>`;
const SHADOW =
	'<a:effectLst><a:outerShdw blurRad="5"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst>';
const TEXT =
	'<wps:txbx id="4"><w:txbxContent><w:p><w:bookmarkStart w:id="1" w:name="Mark"/><w:r><w:t>In the box</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p></w:txbxContent></wps:txbx>';

const frame = (uri: string, graphic: string) =>
	`<w:drawing><wp:inline><wp:extent ${SIZE}/><wp:docPr id="7" name="D"><a:hlinkClick r:id="rLink"/></wp:docPr><a:graphic><a:graphicData uri="${uri}">${graphic}</a:graphicData></a:graphic></wp:inline></w:drawing>`;
const shape = (look = SHADOW, text = TEXT, more = '') =>
	`<wps:wsp${more}><wps:cNvSpPr/><wps:spPr>${XFRM}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${look}</wps:spPr>${text}<wps:bodyPr/></wps:wsp>`;
const box = (look?: string, text?: string, more?: string) =>
	frame(`${OFFICE}word/2010/wordprocessingShape`, shape(look, text, more));
const group = (member: string) =>
	frame(
		`${OFFICE}word/2010/wordprocessingGroup`,
		`<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext ${SIZE}/><a:chOff x="0" y="0"/><a:chExt ${SIZE}/></a:xfrm></wpg:grpSpPr>${shape()}${member}</wpg:wgp>`,
	);
const picture = (attribute = 'r:embed="rPicture"') =>
	`<pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip ${attribute}/><a:stretch/></pic:blipFill><pic:spPr>${XFRM}</pic:spPr></pic:pic>`;
const chart = `<wpg:graphicFrame><wpg:cNvPr id="2" name="c"/><wpg:cNvFrPr/><wpg:xfrm><a:off x="0" y="0"/><a:ext ${SIZE}/></wpg:xfrm><a:graphic><a:graphicData uri="${A}/chart"><c:chart r:id="rChart"/></a:graphicData></a:graphic></wpg:graphicFrame>`;
const smartArt = frame(
	`${A}/diagram`,
	'<dgm:relIds r:dm="rData" r:lo="rLayout" r:qs="rStyle" r:cs="rColors"/>',
);

const relationships = (entries: readonly (readonly [string, string, string])[]) =>
	`<Relationships xmlns="${MAIN}package/2006/relationships">${entries
		.map(
			([id, type, target]) =>
				`<Relationship Id="${id}" Type="${type.includes(':') ? type : `${R}/${type}`}" Target="${target}"${/^\w+:/.test(target) ? ' TargetMode="External"' : ''}/>`,
		)
		.join('')}</Relationships>`;

const CHART = `<c:chartSpace ${ROOT}><c:chart><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>Sheet1!$A$1</c:f><c:numCache><c:ptCount val="1"/><c:pt idx="0"><c:v>5</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart></c:plotArea></c:chart><c:externalData r:id="rBook"/></c:chartSpace>`;
const DATA = `<dgm:dataModel ${ROOT}><dgm:ptLst><dgm:pt modelId="1" type="doc"><dgm:prSet/><dgm:spPr/></dgm:pt><dgm:pt modelId="2"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:p><a:r><a:t>One</a:t></a:r></a:p></dgm:t></dgm:pt></dgm:ptLst><dgm:cxnLst><dgm:cxn modelId="3" srcId="1" destId="2" srcOrd="0" destOrd="0"/></dgm:cxnLst></dgm:dataModel>`;

async function workbook(parts: Record<string, string> = {}): Promise<Uint8Array> {
	const zip = new JSZip();
	const all = {
		'[Content_Types].xml': `<Types xmlns="${MAIN}package/2006/content-types"/>`,
		'xl/workbook.xml': `<workbook xmlns="${MAIN}spreadsheetml/2006/main"><sheets/></workbook>`,
		...parts,
	};
	for (const [name, content] of Object.entries(all)) zip.file(name, content);
	return zip.generateAsync({ type: 'uint8array' });
}

type Parts = Record<string, string | Uint8Array>;
/** A document with each of `drawings` in a paragraph, and the parts that any of them can name. */
async function holding(drawings: readonly string[], parts: Parts = {}): Promise<Uint8Array> {
	const zip = new JSZip();
	const dgm = (root: string) => `<dgm:${root} ${ROOT} uniqueId="urn:test/${root}"/>`;
	const all: Parts = {
		'_rels/.rels': relationships([['rId1', 'officeDocument', 'word/document.xml']]),
		'word/document.xml': `<w:document ${ROOT}><w:body>${drawings.map((each) => `<w:p><w:r>${each}</w:r></w:p>`).join('')}</w:body></w:document>`,
		'word/_rels/document.xml.rels': relationships([
			['rPicture', 'image', 'media/p.png'],
			['rSvg', 'image', 'media/p.svg'],
			['rFar', 'image', 'https://pictures.test/p.png'],
			['rLink', 'hyperlink', 'https://links.test/'],
			['rChart', 'chart', 'charts/chart1.xml'],
			['rData', 'diagramData', 'diagrams/data1.xml'],
			['rLayout', 'diagramLayout', 'diagrams/layout1.xml'],
			['rStyle', 'diagramQuickStyle', 'diagrams/quickStyle1.xml'],
			['rColors', 'diagramColors', 'diagrams/colors1.xml'],
		]),
		'word/media/p.png': PNG,
		'word/charts/chart1.xml': CHART,
		'word/charts/_rels/chart1.xml.rels': relationships([
			['rBook', 'package', '../embeddings/book.xlsx'],
			['rStyle', `${OFFICE}2011/relationships/chartStyle`, 'style1.xml'],
		]),
		'word/embeddings/book.xlsx': await workbook(),
		'word/diagrams/data1.xml': DATA,
		'word/diagrams/layout1.xml': `<dgm:layoutDef ${ROOT} uniqueId="urn:test/layout"><dgm:layoutNode name="root"/></dgm:layoutDef>`,
		'word/diagrams/quickStyle1.xml': dgm('styleDef'),
		'word/diagrams/colors1.xml': dgm('colorsDef'),
		...parts,
	};
	for (const [name, content] of Object.entries(all)) zip.file(name, content);
	return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

let serial = 0;
const newName = () => `1-2-${++serial}`;
const carry = async (drawing: string, parts?: Parts, received?: Allowance) =>
	(await carryDrawings(await holding([drawing], parts), newName, loadDocx, received))[0];

const paragraphs = (texts: readonly string[]): Block[] =>
	texts.map((text, at) => ({ type: 'paragraph', id: `t${at}`, runs: [{ text }] }));
const imagesOf = (blocks: readonly Block[]): InlineImage[] =>
	(blocks as Paragraph[]).flatMap(({ runs }) => runs.flatMap(({ image }) => image ?? []));

const textOf = (blocks: readonly Block[]) =>
	(blocks as Paragraph[]).map(({ runs }) => runs.map(({ text }) => text).join('')).join('|');

/** A new document with `count` copies of what `drawing` is in another one. */
async function paste(drawing: string, parts?: Parts, count = 1) {
	const original = imagesOf((await loadDocx(await holding([drawing], parts))).model.blocks)[0]!;
	const carried = await carry(drawing, parts);
	const media = new Map();
	const blocks = Array.from({ length: count }, (_, at): Block => {
		const copy = carried!.copy(original, newName(), () => paragraphs([`Text ${at}`]))!;
		for (const [name, part] of copy.media) media.set(name, part);
		return { type: 'paragraph', id: `p${at}`, runs: [{ text: '', image: copy.image }] };
	});
	const file = await saveDocx({ ...createDocument(), blocks }, media);
	const zip = await JSZip.loadAsync(file);
	const names = Object.keys(zip.files);
	const text = async (name: string) => (await zip.file(name)?.async('string')) ?? '';
	return {
		names,
		text,
		xml: await text('word/document.xml'),
		images: imagesOf((await loadDocx(file)).model.blocks),
		like: (pattern: RegExp) => names.filter((name) => pattern.test(name)),
	};
}

describe('a drawing that is carried to another document', () => {
	it('keeps its effects and gets its text, without the link and the chain of boxes', async () => {
		const { xml, images, text } = await paste(box(), undefined, 2);
		expect(xml.match(/<a:outerShdw/g)).toHaveLength(2);
		expect(images.map((image) => drawingTexts(image).map(textOf))).toEqual([
			['Text 0'],
			['Text 1'],
		]);
		expect(xml).not.toMatch(/hlinkClick|txbx id=|In the box|Mark/);
		expect(new Set(xml.match(/<wp:docPr id="\d+"/g)).size).toBe(2);
		expect(await text('word/_rels/document.xml.rels')).not.toContain('links.test');
	});

	it('brings the picture of a group and of a fill once for each copy', async () => {
		const grouped = await paste(group(picture()), undefined, 2);
		expect(grouped.like(/^word\/media\//)).toHaveLength(2);
		expect(grouped.images[0]!.shape!.groupChildren).toHaveLength(2);
		const filled = await paste(
			box(
				'<a:blipFill><a:blip r:embed="rPicture"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>',
			),
		);
		const id = /<a:blip [^>]*r:embed="([^"]+)"/.exec(filled.xml)![1]!;
		expect(await filled.text('word/_rels/document.xml.rels')).toContain(`Id="${id}"`);
		expect(filled.like(/^word\/media\//)).toHaveLength(1);
	});

	it('brings a chart in a group with its workbook', async () => {
		const { like, text } = await paste(group(chart), undefined, 2);
		const charts = like(/^word\/charts\/[^/]+\.xml$/);
		expect(charts).toHaveLength(2);
		expect(like(/^word\/embeddings\/.*\.xlsx$/)).toHaveLength(2);
		const rels = await text(charts[0]!.replace('charts/', 'charts/_rels/') + '.rels');
		const id = /<c:externalData r:id="([^"]+)"/.exec(await text(charts[0]!))![1]!;
		expect(rels).toContain(`Id="${id}"`);
		// The style it names is not in the file: no empty part stands in for it.
		expect(rels).not.toContain('chartStyle');
		expect(await text('[Content_Types].xml')).toContain(`PartName="/${charts[0]}"`);
	});

	it('brings the parts of SmartArt, its own for each copy', async () => {
		const { like, images } = await paste(smartArt, undefined, 2);
		for (const part of ['data', 'layout', 'quickStyle', 'colors'])
			expect(like(new RegExp(`^word/diagrams/${part}`))).toHaveLength(2);
		expect(images.map(({ diagram }) => diagram?.nodes.map(({ text }) => text))).toEqual([
			['One'],
			['One'],
		]);
	});

	it.each([
		['SmartArt', smartArt, /<dgm:relIds /g],
		['a group with a chart', group(chart), /<c:chart /g],
	])(
		'is written once when a model has one copy of %s in two places',
		async (_name, drawing, mark) => {
			const [original] = imagesOf((await loadDocx(await holding([drawing]))).model.blocks);
			const { image, media } = (await carry(drawing))!.copy(
				original!,
				newName(),
				(blocks) => blocks,
			)!;
			const blocks = ['a', 'b'].map((id): Block => ({
				...{ type: 'paragraph', id, runs: [{ text: '', image }] },
			}));
			const zip = await JSZip.loadAsync(await saveDocx({ ...createDocument(), blocks }, media));
			// Word does not open a file where two drawings share such parts.
			expect((await zip.file('word/document.xml')!.async('string')).match(mark)).toHaveLength(1);
		},
	);

	it('is not made with other boxes than it has, or when the text cannot be copied', async () => {
		const carried = (await carry(box()))!;
		const [original] = imagesOf((await loadDocx(await holding([box()]))).model.blocks);
		expect(carried.withTexts([])).toBeUndefined();
		expect(carried.withTexts([[], []])).toBeUndefined();
		expect(carried.copy(original!, newName(), () => undefined)).toBeUndefined();
	});

	it('takes the others when one cannot be taken', async () => {
		const file = await holding([box(), group('<wpg:contentPart r:id="rPicture"/>'), smartArt]);
		const found = await carryDrawings(file, newName, loadDocx);
		expect(found.map(Boolean)).toEqual([true, false, true]);
	});
});

describe('what a carried drawing does not bring', () => {
	const svg = (content: string): Parts => ({
		'word/media/p.svg': `<svg xmlns="http://www.w3.org/2000/svg">${content}</svg>`,
	});
	const svgGroup = group(picture('r:embed="rSvg"'));
	const SCRIPT = '<svg xmlns="http://www.w3.org/2000/svg"><script/></svg>';
	const refused: [string, string, Parts?][] = [
		['a picture on the web', group(picture('r:embed="rFar"'))],
		['a link to a picture', group(picture('r:link="rFar"'))],
		['a part of another kind', group(picture('r:embed="rChart"'))],
		['a part that is not there', group(picture('r:embed="rNone"'))],
		['an embedded object', frame(`${MAIN}presentationml/2006/ole`, '<a:graphic/>')],
		['markup nobody knows', box(`${SHADOW}<x:y xmlns:x="urn:x"/>`)],
		['a picture with a script', svgGroup, svg('<script/>')],
		['a picture with an event', svgGroup, svg('<rect onclick="x"/>')],
		[
			'a picture with a script in another encoding',
			svgGroup,
			{ 'word/media/p.svg': Uint8Array.from([...SCRIPT].flatMap((c) => [c.charCodeAt(0), 0])) },
		],
		['a picture that loads another', svgGroup, svg('<image href="https://pictures.test/p"/>')],
		['a part that is not what it is called', smartArt, { 'word/diagrams/data1.xml': CHART }],
		['a picture that is too large', group(picture()), { 'word/media/p.png': new Uint8Array(17e6) }],
	];
	it.each(refused)('%s', async (_name, drawing, parts) => {
		expect(await carry(drawing, parts)).toBeUndefined();
	});

	it('a macro of a shape', async () => {
		const { xml } = await paste(box(SHADOW, TEXT, ' macro="[0]!Run"'));
		expect(xml).toContain('<wps:wsp');
		expect(xml).not.toContain('macro');
	});

	it.each<[string, Record<string, string>]>([
		['macros', { 'xl/vbaProject.bin': 'x' }],
		[
			'macros under another name',
			{
				'xl/_rels/workbook.xml.rels': relationships([
					['r1', `${OFFICE}2006/relationships/xlMacrosheet`, 'a.xml'],
				]),
			},
		],
		[
			'a picture on the web',
			{
				'xl/drawings/_rels/d.xml.rels': relationships([['r1', 'image', 'https://pictures.test/p']]),
			},
		],
		['another workbook', { 'xl/externalLinks/externalLink1.xml': '<x/>' }],
	])('the workbook of a chart with %s', async (_name, parts) => {
		const { like, text } = await paste(group(chart), {
			'word/embeddings/book.xlsx': await workbook(parts),
		});
		const [name] = like(/^word\/charts\/[^/]+\.xml$/);
		expect(like(/embeddings/)).toEqual([]);
		expect(await text(name!)).not.toContain('externalData');
	});

	it('an extension with what it may not have, and the parts of that', async () => {
		const ext = `<a:extLst><a:ext uri="{1}"><x:y xmlns:x="urn:x"/></a:ext></a:extLst>`;
		const { xml } = await paste(
			box(`<a:blipFill><a:blip r:embed="rPicture">${ext}</a:blip><a:stretch/></a:blipFill>`),
		);
		expect(xml).toContain('<a:blip ');
		expect(xml).not.toContain('urn:x');
	});
});

describe('a drawing from another window', () => {
	const received = () => new Allowance(true);
	const isTaken = (drawing: CarriedDrawing | undefined) => Boolean(drawing?.file);

	it('is read from the file that was made of it', async () => {
		const sent = (await carry(group(picture())))!.file!;
		const [got] = await carryDrawings(sent, newName, loadDocx, received());
		expect(isTaken(got)).toBe(true);
	});

	it('names no place on a device', async () => {
		const named = box(`${SHADOW}`, TEXT).replace('name="D"', 'name="C:\\Users\\ann\\plan.docx"');
		// It stays on the page it was copied on.
		const here = await carry(named);
		expect(here).toBeDefined();
		expect(isTaken(here)).toBe(false);
		expect(await carry(named, undefined, received())).toBeUndefined();
	});

	it('is not read when it unpacks to more than a drawing has', async () => {
		const file = await holding([box()], { 'word/media/p.png': new Uint8Array(60e6) });
		await expect(carryDrawings(file, newName, loadDocx, received())).rejects.toThrow();
	});

	it('is the only one in its file', async () => {
		const file = await holding([box(), box()]);
		expect(await carryDrawings(file, newName, loadDocx)).toHaveLength(2);
		await expect(carryDrawings(file, newName, loadDocx, received())).rejects.toThrow(/one/);
	});

	it('leaves less for the others of the paste', async () => {
		// A PNG whose pixels are zeros: it is some bytes as long as it is packed.
		const length = 15e6;
		const png = new Uint8Array(length + 32);
		png.set(PNG.subarray(0, 8));
		const view = new DataView(png.buffer);
		view.setUint32(8, length);
		png.set(
			[...'IDAT'].map((char) => char.charCodeAt(0)),
			12,
		);
		png.set(
			[...'IEND'].map((char) => char.charCodeAt(0)),
			length + 24,
		);
		const sent = await holding([group(picture())], { 'word/media/p.png': png });
		const allowance = received();
		const taken: boolean[] = [];
		for (let at = 0; at < 5; at++)
			taken.push(isTaken((await carryDrawings(sent, newName, loadDocx, allowance))[0]));
		expect(taken).toEqual([true, true, true, false, false]);
	});

	it.each<[string, string, Parts?]>([
		['comments', box(`${SHADOW}${'<!---->'.repeat(20_000)}`)],
		['sounds', box(`${SHADOW}${'<a:snd/>'.repeat(20_000)}`)],
		[
			'attributes',
			box(SHADOW, TEXT, Array.from({ length: 500 }, (_, at) => ` a${at}=""`).join('')),
		],
	])('is not read when it has too many %s', async (_name, drawing) => {
		const file = await holding([drawing]);
		const [got] = await carryDrawings(file, newName, loadDocx, received()).catch(() => []);
		expect(got).toBeUndefined();
	});

	it.each([
		['tags', '<a b="c">', 100_000],
		['escapes', '&amp;', 200_000],
		['text', 'some text', 1_500_000],
		['namespaces', 'xmlns:a=""', 6000],
	])('has a limit for the %s of all its parts together', (_name, text, count) => {
		const allowance = received();
		allowance.countMarks(text.repeat(count));
		expect(() => allowance.countMarks(text.repeat(count))).toThrow(/too much/);
		// A copy made here is not in a hurry.
		if (text !== 'xmlns:a=""') new Allowance().countMarks(text.repeat(2 * count));
	});

	it('leaves room for dozens of SmartArt drawings', () => {
		const allowance = received();
		for (let at = 0; at < 30; at++)
			allowance.countMarks('<a b="c">'.repeat(3000) + 'x'.repeat(5e4));
	});

	const choices = (requires: string, declared = '') =>
		box(
			`${SHADOW}<a:extLst><a:ext uri="{1}"${declared}><mc:AlternateContent xmlns:mc="${MAIN}markup-compatibility/2006"><mc:Choice Requires="${requires}"/></mc:AlternateContent></a:ext></a:extLst>`,
		);

	it('declares once what is named often, and not too many', async () => {
		const many = Array.from({ length: 60 }, (_, at) => `p${at}`);
		const declared = many.map((prefix) => ` xmlns:${prefix}="urn:${prefix}"`).join('');
		const taken = async (requires: string) =>
			isTaken(
				(
					await carryDrawings(
						await holding([choices(requires, declared)]),
						newName,
						loadDocx,
						received(),
					)
				)[0],
			);
		expect(await taken('p1 p2 p1 p1')).toBe(true);
		expect(await taken(many.join(' '))).toBe(false);
		expect(await taken('p1 '.repeat(30_000))).toBe(false);
		expect(await taken('unknown')).toBe(false);
		expect(await taken('xmlns')).toBe(false);
	});

	it('has one relationship for each id', async () => {
		const zip = await JSZip.loadAsync(await holding([group(picture())]));
		const name = 'word/_rels/document.xml.rels';
		const text = await zip.file(name)!.async('string');
		const far = `<Relationship Id="rPicture" Type="${R}/image" Target="https://p.test/p.png" TargetMode="External"/>`;
		zip.file(name, text.replace('<Relationship ', `${far}<Relationship `));
		const file = await zip.generateAsync({ type: 'uint8array' });
		await expect(carryDrawings(file, newName, loadDocx, received())).rejects.toThrow();
	});

	const series = async (reference: string) => {
		const parts = { 'word/charts/chart1.xml': CHART.replace('Sheet1!$A$1', reference) };
		const got = await carry(group(chart), parts, received());
		if (!isTaken(got)) return undefined;
		const zip = await JSZip.loadAsync(got!.file!);
		const [part] = zip.file(/^word\/charts\/chart[^/]*\.xml$/);
		return /<c:f>([^<]*)</.exec(await part!.async('string'))![1];
	};

	it.each([
		['[Book1]Sheet1!$A$1', 'Sheet1!$A$1'],
		["'[Book 1.xlsx]Sheet 1'!$A$1", "'Sheet 1'!$A$1"],
		["('https://h.test/[a]S'!$A$1,[a]S!$A$2)", "('S'!$A$1,S!$A$2)"],
		["'a|b'!$A$1", undefined],
		["zz|'t'!i", undefined],
		["'https://h.test/a'!Name", undefined],
		['_xlfn.IMAGE(A1)', undefined],
	])('has the cells of a chart in its own workbook: %s', async (reference, own) => {
		expect(await series(reference)).toBe(own);
	});

	it('brings a chart without a workbook that takes too much', async () => {
		const folders = '<absPath/>'.repeat(2000);
		const book = await workbook({ 'xl/workbook.xml': `<workbook>${folders}</workbook>` });
		const sent = await holding([group(chart)], { 'word/embeddings/book.xlsx': book });
		const [got] = await carryDrawings(sent, newName, loadDocx, received());
		expect(isTaken(got)).toBe(true);
		const zip = await JSZip.loadAsync(got!.file!);
		expect(Object.keys(zip.files).filter((name) => name.endsWith('.xlsx'))).toEqual([]);
	});
});
