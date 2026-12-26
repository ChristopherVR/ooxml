import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import JSZip from 'jszip';
import { afterEach, describe, expect, it } from 'vitest';
import {
	buildRelationshipsXml,
	parseRelationships,
	relationshipsPartFor,
	resolvePartPath,
} from '../../../../opc/relationships';
import { ensureContentTypeOverride } from '../../../../opc/package';
import type { PptxData } from '../../../index';
import { PptxHandler } from '../../PptxHandler';
import {
	createSlideClipboardPackage,
	importSlidePackage,
	type ImportSlidePackageOptions,
} from './import-slide-package';
import { PresentationBuilder } from './PresentationBuilder';

const fixture = (name: string) =>
	new Uint8Array(
		readFileSync(fileURLToPath(new URL(`../../../__tests__/fixtures/${name}`, import.meta.url))),
	);
const handlers: PptxHandler[] = [];
afterEach(() => {
	for (const handler of handlers.splice(0)) handler.dispose();
});
async function load(bytes: Uint8Array): Promise<{ handler: PptxHandler; data: PptxData }> {
	const handler = new PptxHandler();
	handlers.push(handler);
	return { handler, data: await handler.load(bytes.slice().buffer) };
}
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const PRESENTATION = 'ppt/presentation.xml';

async function blank(text = 'Slide', conformance: 'strict' | 'transitional' = 'transitional') {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	handlers.push(handler);
	data.slides = [createSlide('Blank').addText(text).build()];
	return handler.save(data.slides, { conformance });
}
/** Change the parts of a deck, and relate new ones to `owner`. */
class Deck {
	private constructor(readonly zip: JSZip) {}
	static async open(bytes: Uint8Array): Promise<Deck> {
		return new Deck(await JSZip.loadAsync(bytes));
	}
	text = (part: string) => this.zip.file(part)!.async('string');
	async edit(part: string, change: (xml: string) => string): Promise<void> {
		this.zip.file(part, change(await this.text(part)));
	}
	async relate(owner: string, id: string, type: string, target: string, content?: string) {
		const name = relationshipsPartFor(owner);
		const relationships = parseRelationships(await this.zip.file(name)?.async('string'));
		relationships.set(id, {
			id,
			type: type.includes(':') ? type : `${REL}/${type}`,
			target,
			mode: 'Internal',
		});
		this.zip.file(name, buildRelationshipsXml(relationships));
		if (content) await ensureContentTypeOverride(this.zip, resolvePartPath(owner, target), content);
	}
	async targets(owner: string, type: string): Promise<string[]> {
		const xml = await this.zip.file(relationshipsPartFor(owner))?.async('string');
		return [...parseRelationships(xml).values()]
			.filter((entry) => entry.type.endsWith(`/${type}`))
			.map(({ target }) => resolvePartPath(owner, target));
	}
	save = () => this.zip.generateAsync({ type: 'uint8array' });
}
async function importInto(
	destination: Uint8Array,
	source: Uint8Array,
	options?: ImportSlidePackageOptions,
) {
	const result = await importSlidePackage(destination, source, options);
	return { ...result, deck: await Deck.open(result.bytes) };
}

const STYLE = '{11111111-2222-3333-4444-555555555555}';
const fillStyle = (id: string, color: string, extra = '') =>
	`<a:tblStyle styleId="${id}" styleName="Brand"><a:wholeTbl><a:tcTxStyle/><a:tcStyle><a:tcBdr/>` +
	`${extra || `<a:fill><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></a:fill>`}</a:tcStyle></a:wholeTbl></a:tblStyle>`;
const styleList = (styles: string) =>
	`<a:tblStyleLst xmlns:a="${A}" xmlns:r="${REL}" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}">${styles}</a:tblStyleLst>`;
const table = (id: string) =>
	`<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="90" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr><a:tableStyleId>${id}</a:tableStyleId></a:tblPr><a:tblGrid><a:gridCol w="914400"/></a:tblGrid><a:tr h="914400"><a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>Cell</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;

async function styled(styles: string, tableId = STYLE, more?: (deck: Deck) => Promise<void>) {
	const deck = await Deck.open(await blank('Styled'));
	await deck.edit('ppt/slides/slide1.xml', (xml) =>
		xml.replace('</p:spTree>', `${table(tableId)}</p:spTree>`),
	);
	const [part] = await deck.targets(PRESENTATION, 'tableStyles');
	if (!part) await deck.relate(PRESENTATION, 'styles', 'tableStyles', 'tableStyles.xml');
	deck.zip.file(part ?? 'ppt/tableStyles.xml', styleList(styles));
	await more?.(deck);
	return deck.save();
}
const styleIdOf = async (deck: Deck, part: string) =>
	/tableStyleId>([^<]+)</u.exec(await deck.text(part))![1]!;

describe('table styles of imported slides', () => {
	it('adds the styles the slides use and nothing else', async () => {
		const other = '{99999999-2222-3333-4444-555555555555}';
		const source = await styled(fillStyle(STYLE, 'AA0000') + fillStyle(other, '00AA00'));
		const { deck, slidePaths, added, leftOut, bytes } = await importInto(await blank(), source);
		const xml = await deck.text('ppt/tableStyles.xml');
		expect(xml).toContain('AA0000');
		expect(xml).not.toContain('00AA00');
		expect(await styleIdOf(deck, slidePaths[0]!)).toBe(STYLE);
		expect(added.tableStyles).toBe(true);
		expect(leftOut).toEqual([]);
		expect(await deck.targets(PRESENTATION, 'tableStyles')).toEqual(['ppt/tableStyles.xml']);

		const { handler, data } = await load(bytes);
		expect(data.tableStyleMap?.[STYLE]?.wholeTblFill?.color?.toUpperCase()).toBe('#AA0000');
		const saved = await Deck.open(await handler.save(data.slides));
		expect(await saved.text('ppt/tableStyles.xml')).toContain('AA0000');
	});

	it('keeps the style of the deck and gives another one of the same id its own', async () => {
		const destination = await styled(fillStyle(STYLE, '0000BB'));
		const source = await styled(fillStyle(STYLE, 'AA0000'));
		const first = await importInto(destination, source);
		const id = await styleIdOf(first.deck, first.slidePaths[0]!);
		expect(id).not.toBe(STYLE);
		expect(await styleIdOf(first.deck, 'ppt/slides/slide1.xml')).toBe(STYLE);
		const { data } = await load(first.bytes);
		expect(data.tableStyleMap?.[STYLE]?.wholeTblFill?.color?.toUpperCase()).toBe('#0000BB');
		expect(data.tableStyleMap?.[id]?.wholeTblFill?.color?.toUpperCase()).toBe('#AA0000');

		// The same slides once more find the style that was brought before.
		const again = await importInto(first.bytes, source);
		expect(await styleIdOf(again.deck, again.slidePaths[0]!)).toBe(id);
		expect((await again.deck.text('ppt/tableStyles.xml')).match(/<a:tblStyle /gu)).toHaveLength(2);
	});

	it('shares an equal style and, with the theme of the deck, uses that of the deck', async () => {
		const source = await styled(fillStyle(STYLE, 'AA0000'));
		const same = await importInto(source, source);
		expect(same.added.tableStyles).toBe(false);
		expect(await styleIdOf(same.deck, same.slidePaths[0]!)).toBe(STYLE);

		const destination = await styled(fillStyle(STYLE, '0000BB'));
		const themed = await importInto(destination, source, { useDestinationTheme: true });
		expect(await styleIdOf(themed.deck, themed.slidePaths[0]!)).toBe(STYLE);
		expect(await themed.deck.text('ppt/tableStyles.xml')).not.toContain('AA0000');
	});

	it('brings the picture of a style', async () => {
		const picture =
			'<a:fill><a:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></a:fill>';
		const source = await styled(fillStyle(STYLE, '', picture), STYLE, async (deck) => {
			deck.zip.file('ppt/media/image1.png', new Uint8Array([1, 2, 3]));
			const part = 'ppt/tableStyles.xml';
			await deck.relate(part, 'rId1', 'image', 'media/image1.png', 'image/png');
		});
		const destination = await Deck.open(await blank());
		destination.zip.file('ppt/media/image1.png', new Uint8Array([9]));
		const { deck } = await importInto(await destination.save(), source);
		const [picturePart] = await deck.targets('ppt/tableStyles.xml', 'image');
		expect(picturePart).not.toBe('ppt/media/image1.png');
		expect(await deck.zip.file(picturePart!)!.async('uint8array')).toEqual(
			new Uint8Array([1, 2, 3]),
		);
	});

	it('takes the conformance class of the deck', async () => {
		const source = await styled(fillStyle(STYLE, 'AA0000'));
		const { deck } = await importInto(await blank('Strict', 'strict'), source);
		const xml = await deck.text('ppt/tableStyles.xml');
		expect(xml).toContain('AA0000');
		expect(xml).not.toContain('schemas.openxmlformats.org');
	});
});

const comments = (items: string) =>
	`<p:cmLst xmlns:p="${P}" xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main">${items}</p:cmLst>`;
const comment = (author: number, index: number, text: string, extra = '') =>
	`<p:cm authorId="${author}" dt="2026-01-01T00:00:00.000" idx="${index}"><p:pos x="10" y="10"/><p:text>${text}</p:text>${extra}</p:cm>`;
const reply = (author: number, index: number) =>
	`<p:extLst><p:ext uri="{C676402C-5697-4E1C-873F-D02D1690AC5C}"><p15:threadingInfo timeZoneBias="0"><p15:parentCm authorId="${author}" idx="${index}"/></p15:threadingInfo></p:ext></p:extLst>`;
const authorList = (...names: string[]) =>
	`<p:cmAuthorLst xmlns:p="${P}">${names.map((name, id) => `<p:cmAuthor id="${id}" name="${name}" initials="${name[0]}" lastIdx="4" clrIdx="${id}"/>`).join('')}</p:cmAuthorLst>`;

async function commented(authors: string | undefined, items: string) {
	const deck = await Deck.open(await blank('Commented'));
	const type = 'application/vnd.openxmlformats-officedocument.presentationml';
	if (authors) {
		deck.zip.file('ppt/commentAuthors.xml', authors);
		await deck.relate(
			PRESENTATION,
			'people',
			'commentAuthors',
			'commentAuthors.xml',
			`${type}.commentAuthors+xml`,
		);
	}
	deck.zip.file('ppt/comments/comment1.xml', comments(items));
	await deck.relate(
		'ppt/slides/slide1.xml',
		'notes1',
		'comments',
		'../comments/comment1.xml',
		`${type}.comments+xml`,
	);
	return deck.save();
}

describe('comments of imported slides', () => {
	it('brings them with their authors and replies, and leaves those of the deck', async () => {
		const destination = await commented(authorList('Ann', 'Bob'), comment(1, 4, 'Own'));
		const source = await commented(
			authorList('Bob', 'Cid', 'Unused'),
			comment(0, 4, 'From Bob') + comment(1, 1, 'From Cid', reply(0, 4)),
		);
		const { deck, bytes } = await importInto(destination, source, { insertAt: 0 });
		const people = await deck.text('ppt/commentAuthors.xml');
		expect(people).not.toContain('Unused');
		expect(people.match(/name="Bob"/gu)).toHaveLength(1);
		const { handler, data } = await load(bytes);
		const said = (slides: PptxData['slides']) =>
			slides.map((slide) =>
				slide.comments?.map(({ author, text, replies }) => [
					author,
					text,
					replies?.map((answer) => [answer.author, answer.text]),
				]),
			);
		const expected = [[['Bob', 'From Bob', [['Cid', 'From Cid']]]], [['Bob', 'Own', undefined]]];
		expect(said(data.slides)).toEqual(expected);
		const numbers = [...people.matchAll(/ id="(\d+)"[^>]*lastIdx="(\d+)"/gu)].map((match) =>
			match.slice(1),
		);
		expect(numbers).toEqual([
			['0', '4'],
			['1', '5'],
			['2', '1'],
		]);
		const saved = await load(await handler.save(data.slides));
		expect(said(saved.data.slides)).toEqual(expected);
	});

	it('takes no id of two authors with one name', async () => {
		const list = authorList('Ann', 'Ann').replace(
			/id="([01])"/gu,
			(_, id) => `id="${1 - Number(id)}"`,
		);
		const source = await commented(authorList('Cid'), comment(0, 1, 'New'));
		const { deck } = await importInto(await commented(list, comment(1, 1, 'Own')), source);
		const people = await deck.text('ppt/commentAuthors.xml');
		expect([...people.matchAll(/ id="(\d+)"/gu)].map(([, id]) => id)).toEqual(['1', '0', '2']);
	});

	it('names an author the list of the source does not have, not one of the deck', async () => {
		const destination = await commented(authorList('Ann'), comment(0, 1, 'Own'));
		const { bytes } = await importInto(
			destination,
			await commented(undefined, comment(0, 1, 'Hi')),
		);
		const { data } = await load(bytes);
		expect(data.slides.map((slide) => slide.comments?.[0]?.author)).toEqual(['Ann', 'Author 0']);
	});

	it('brings threaded comments, their mentions and people, once per person', async () => {
		const source = fixture('e2e/comment-mentions.pptx');
		const original = (await load(source)).data.slides[0]!.comments!;
		const first = await importInto(await blank(), source, { slideIndices: [0] });
		const second = await importInto(first.bytes, source, { slideIndices: [0] });
		const { handler, data } = await load(second.bytes);
		const view = (list = data.slides[1]!.comments!): unknown =>
			list.map(({ author, text, mentions, replies }) => [
				author,
				text,
				mentions?.map(({ authorName, startIndex, length }) => [authorName, startIndex, length]),
				replies?.map((answer) => [answer.author, answer.text]),
			]);
		expect(view(data.slides[1]!.comments)).toEqual(view(original));
		expect(view(data.slides[2]!.comments)).toEqual(view(original));
		const ids = data.slides.flatMap((slide) => slide.comments?.map(({ id }) => id) ?? []);
		expect(new Set(ids).size).toBe(ids.length);

		const people = await second.deck.text('ppt/authors.xml');
		const sourcePeople = await (await Deck.open(source)).text('ppt/authors.xml');
		const count = (xml: string) => xml.match(/<(?:\w+:)?author /gu)?.length;
		expect(count(people)).toBeLessThanOrEqual(count(sourcePeople)!);

		// The anchor names the slide by its number in this deck.
		const [part] = await second.deck.targets(second.slidePaths[0]!, 'comments');
		const slideIds = [
			...(await second.deck.text(PRESENTATION)).matchAll(/<p:sldId [^>]*\bid="(\d+)"/gu),
		].map((match) => match[1]);
		expect(/sldMk [^>]*sldId="(\d+)"/u.exec(await second.deck.text(part!))![1]).toBe(slideIds[2]);
		const saved = await load(await handler.save(data.slides));
		expect(view(saved.data.slides[2]!.comments)).toEqual(view(original));
	});
});

/** A font file of `size` bytes with an OS/2 table that says `fsType`. */
function font(fsType: number, size = 64, fill = 0): Uint8Array {
	const bytes = new Uint8Array(size).fill(fill, 44);
	const view = new DataView(bytes.buffer);
	view.setUint32(0, 0x00010000);
	view.setUint16(4, 1);
	bytes.set(new TextEncoder().encode('OS/2'), 12);
	view.setUint32(20, 28);
	view.setUint32(24, 16);
	view.setUint16(36, fsType);
	return bytes;
}
interface Face {
	name: string;
	kind?: string;
	data?: Uint8Array;
	part?: string;
}
async function withFonts(faces: Face[], text = 'Brand Sans') {
	const deck = await Deck.open(await blank('Fonts'));
	const xml: string[] = [];
	for (const [index, { name, kind = 'regular', data, part = `font${index + 1}.fntdata` }] of [
		...faces.entries(),
	]) {
		if (data) deck.zip.file(`ppt/fonts/${part}`, data);
		await deck.relate(
			PRESENTATION,
			`font${index}`,
			'font',
			`fonts/${part}`,
			'application/x-fontdata',
		);
		xml.push(
			`<p:embeddedFont><p:font typeface="${name}"/><p:${kind} r:id="font${index}"/></p:embeddedFont>`,
		);
	}
	await deck.edit(PRESENTATION, (markup) =>
		markup.replace(
			/(<p:notesSz [^>]*(?:\/>|><\/p:notesSz>))/u,
			`$1<p:embeddedFontLst>${xml.join('')}</p:embeddedFontLst>`,
		),
	);
	await deck.edit('ppt/slides/slide1.xml', (markup) =>
		markup
			.replace('<p:cSld', `<!-- --><p:cSld`)
			.replace(
				/<\/p:spTree>/u,
				`<p:sp><p:nvSpPr><p:cNvPr id="91" name="T"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:rPr><a:latin typeface="${text}"/></a:rPr><a:t>x</a:t></a:r></a:p></p:txBody></p:sp></p:spTree>`,
			),
	);
	return deck.save();
}
const fontsOf = async (deck: Deck) =>
	[...(await deck.text(PRESENTATION)).matchAll(/<p:font typeface="([^"]*)"/gu)].map(
		(match) => match[1],
	);

describe('embedded fonts of imported slides', () => {
	it('adds the fonts the slides name, in their place, and keeps them over a save', async () => {
		const guid = '{0A1B2C3D-1111-2222-3333-444455556666}.fntdata';
		const source = await withFonts([
			{ name: 'Brand Sans', data: font(0), part: guid },
			{ name: 'Not Used', data: font(0) },
		]);
		const { deck, added, leftOut, bytes } = await importInto(await blank(), source);
		expect(leftOut).toEqual([]);
		expect(added.fonts).toBe(true);
		expect(await fontsOf(deck)).toEqual(['Brand Sans']);
		expect(await deck.targets(PRESENTATION, 'font')).toEqual([`ppt/fonts/${guid}`]);
		const presentation = await deck.text(PRESENTATION);
		expect(presentation).toMatch(/<p:presentation [^>]*embedTrueTypeFonts="1"/u);
		expect(presentation.indexOf('embeddedFontLst')).toBeGreaterThan(
			presentation.indexOf('notesSz'),
		);
		expect(presentation.indexOf('embeddedFontLst')).toBeLessThan(
			presentation.indexOf('defaultTextStyle'),
		);
		const { handler, data } = await load(bytes);
		const saved = await Deck.open(await handler.save(data.slides));
		expect(await fontsOf(saved)).toEqual(['Brand Sans']);
		// A second deck with the same part name keeps its data, and the key in the name.
		const other = await withFonts([{ name: 'Other', data: font(0, 64, 7), part: guid }], 'Other');
		const again = await importInto(other, source);
		const [own, copy] = await again.deck.targets(PRESENTATION, 'font');
		expect(own).toBe(`ppt/fonts/${guid}`);
		expect(copy).toBe(`ppt/fonts/font1-${guid}`);
	});

	it('reports a face that may not be embedded again, is missing or differs from the own one', async () => {
		const source = await withFonts([
			{ name: 'Brand Sans', data: font(0) },
			{ name: 'Brand Sans', kind: 'bold', data: font(0x0002) },
			{ name: 'Brand Sans', kind: 'italic' },
		]);
		const { leftOut, deck } = await importInto(await blank(), source);
		expect(leftOut).toEqual([
			{ reason: 'fontLicence', font: 'Brand Sans' },
			{ reason: 'fontMissing', font: 'Brand Sans' },
		]);
		expect(await deck.targets(PRESENTATION, 'font')).toHaveLength(1);

		const same = await importInto(source, source);
		expect(same.leftOut.map(({ reason }) => reason)).toEqual(['fontMissing']);
		const destination = await withFonts([{ name: 'brand sans', data: font(0, 64, 5) }]);
		const kept = await importInto(destination, source);
		expect(kept.leftOut).toContainEqual({ reason: 'fontKept', font: 'Brand Sans' });
		expect(await fontsOf(kept.deck)).toEqual(['brand sans']);
	});

	it('is told what a copy of slides leaves behind', async () => {
		const source = await withFonts([{ name: 'Brand Sans', data: font(0x0004) }]);
		const told: unknown[] = [];
		await createSlideClipboardPackage(source, [0], (leftOut) => told.push(...leftOut));
		expect(told).toEqual([{ reason: 'fontLicence', font: 'Brand Sans' }]);
	});

	it('stops at the size limit', async () => {
		const { importEmbeddedFonts } = await import('./import-embedded-fonts');
		const { parseXml } = await import('../../../../xml/index');
		const source = await withFonts([
			{ name: 'Brand Sans', data: font(0, 200) },
			{ name: 'Brand Sans', kind: 'bold', data: font(0, 100) },
		]);
		const [from, to] = [await Deck.open(source), await Deck.open(await blank())];
		const relationships = async (deck: Deck) =>
			parseRelationships(await deck.text(relationshipsPartFor(PRESENTATION)));
		to.zip.file('ppt/slides/used.xml', '<a typeface="Brand Sans"/>');
		const { added, leftOut } = await importEmbeddedFonts(
			{
				zip: to.zip,
				sourceZip: from.zip,
				imported: new Map(),
				sourceRels: await relationships(from),
				destinationRels: await relationships(to),
				relate: () => 'new',
			},
			parseXml(await to.text(PRESENTATION)).documentElement,
			parseXml(await from.text(PRESENTATION)).documentElement,
			['ppt/slides/used.xml'],
			150,
		);
		expect(added).toBe(1);
		expect(leftOut).toEqual([{ reason: 'fontSize', font: 'Brand Sans' }]);
	});

	it('brings the fonts of a file another producer wrote', async () => {
		const { bytes, leftOut } = await importInto(
			await blank(),
			fixture('e2e/Simplified_Chinese_10_Slides_1_8_MB_792c2c1166.pptx'),
			{ slideIndices: [0] },
		);
		expect(leftOut).toEqual([]);
		const { data } = await load(bytes);
		expect(data.embeddedFonts?.length).toBeGreaterThan(0);
		expect(data.embeddedFonts?.[0]?.rawFontData?.length).toBeGreaterThan(0);
	});
});
