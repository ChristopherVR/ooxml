// @vitest-environment jsdom
// Text copied in one window and pasted in another: the clipboard carries what the text names, and a
// page that puts something else there can do no harm with it.
import { newChartImage, newDocxChart, type InlineImage, type Paragraph } from 'ooxml-core/docx';
import { Fragment, Slice } from 'prosemirror-model';
import { NodeSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { describe, expect, it, vi } from 'vitest';
import {
	blocksText,
	copyText,
	notesShown,
	pasteAfter,
	placeOf,
	sourcePackage,
	targetPackage,
} from './__fixtures__/copied-text';
import {
	imageRel,
	noisePng,
	openPackage,
	packageOf,
	setUpEditors,
} from './__fixtures__/picture-stories';
import { COPY_ATTRIBUTE, copiedParts, keepReceived, newToken } from './copied-parts';
import { packCopy } from './copied-transfer';
import { carriedNow } from './drawing-carry';
import { readCopy } from './received-copy';

setUpEditors();

let windows = 0;
/** What is on the clipboard after a copy of `first` to `last`, as another window finds it. */
function send(view: EditorView, first: string, last = first) {
	const html = copyText(view, first, last);
	const data = packCopy(copiedParts(html)!, view.state.selection.content());
	return {
		html: html.replace(
			new RegExp(`${COPY_ATTRIBUTE}="[^"]+"`),
			`${COPY_ATTRIBUTE}="9-9-${++windows}"`,
		),
		data,
	};
}
async function receive(view: EditorView, after: string, html: string, data: string | undefined) {
	const parts = data && (await readCopy(data));
	if (parts) keepReceived(html, parts);
	pasteAfter(view, after, html);
	return parts;
}
const open = async () => ({
	from: await openPackage(await sourcePackage()),
	to: await openPackage(await targetPackage()),
});
const TARGET = ['target one', 'target two'];
const paragraph = (...runs: object[]) => ({ type: 'paragraph', id: 'p', runs });
const withNote = (...blocks: object[]) =>
	JSON.stringify({ version: 1, stories: { footnotes: [{ id: '1', blocks }] } });

describe('a copy for another window', () => {
	it('brings the notes, comments, styles, lists and bookmarks of the text', async () => {
		const { from, to } = await open();
		const { html, data } = send(from.view, 'First', 'Source end');
		await receive(to.view, 'Target end', html, data);
		const { model } = await to.save();
		expect(notesShown(model)).toEqual([
			...TARGET,
			'source one',
			'source two boldlink[picture]',
			'source end',
		]);
		expect(model.comments?.map(({ author, text }) => `${author}: ${text}`)).toEqual([
			'Bob: target comment',
			'Ann: source comment',
			'Zed: second',
		]);
		expect(Object.keys(model.paragraphStyles!.styles)).toEqual(
			expect.arrayContaining(['Callout', 'Base']),
		);
		const items = (model.blocks as Paragraph[]).filter(({ numbering }) => numbering);
		expect(items.map((block) => blocksText([block]))).toEqual([
			'target item',
			'item one',
			'item two',
		]);
		expect(new Set(items.map(({ numbering }) => numbering!.numId)).size).toBe(2);
		expect(to.errors).toEqual([]);
	});

	it('says nothing of the document but what was selected', async () => {
		const { from } = await open();
		const { data } = send(from.view, 'First', ' second');
		expect(data).toContain('source one');
		for (const other of ['source two', 'source end', 'source comment', 'Callout', 'Heading1', '%1'])
			expect(data).not.toContain(other);
		expect(send(from.view, 'Source end').data).toBeUndefined();
	});

	it('has no names of files or relationships of the package', async () => {
		const { from } = await open();
		const { data } = send(from.view, 'First', ' done.');
		expect(data).toContain('source two');
		expect(data).not.toMatch(/word\/|media\/|sourcePartName/);
	});

	it('brings an editable chart only for the paste that names its copy', async () => {
		const { from, to } = await open();
		const { unsupported, widthPx, heightPx, chart } = newChartImage(newDocxChart());
		const { state } = from.view;
		const node = state.schema.nodes.image!.create({
			...{ unsupported, widthPx, heightPx },
			chart: JSON.stringify(chart),
		});
		from.view.dispatch(state.tr.insert(placeOf(from.view, 'Source end') + 'Source'.length, node));
		const { html, data } = send(from.view, 'Source', ' end');
		// Its drawing token is unknown to the local editor as well.
		const local = /drawing#([\d-]+)/.exec(html)![1]!;
		const token = newToken();
		await receive(to.view, 'Target end', html.replace(local, token), data!.replace(local, token));
		const { model } = await to.save();
		const images = (model.blocks as Paragraph[]).flatMap(({ runs }) =>
			(runs ?? []).flatMap((run): InlineImage[] => (run.image ? [run.image] : [])),
		);
		expect(images).toHaveLength(1);
		expect(images[0]!.chart).toBeDefined();
		// An imported slice can go straight to the transforms without another HTML parse.
		const placeholder = node.type.create({ relId: `drawing#${token}` });
		let slice = new Slice(Fragment.from(placeholder), 0, 0);
		to.view.someProp('transformPasted', (change) => void (slice = change(slice, to.view, false)));
		expect(slice.size).toBe(0);
	});
});

describe('drawings that only their markup describes', () => {
	const WPG = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';
	const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
	const SIZE = 'cx="914400" cy="457200"';
	const XFRM = `<a:xfrm><a:off x="0" y="0"/><a:ext ${SIZE}/></a:xfrm>`;
	const drawn = `<w:r><w:drawing><wp:inline><wp:extent ${SIZE}/><wp:docPr id="7" name="G"/><a:graphic><a:graphicData uri="${WPG}"><wpg:wgp xmlns:wpg="${WPG}"><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext ${SIZE}/><a:chOff x="0" y="0"/><a:chExt ${SIZE}/></a:xfrm></wpg:grpSpPr><wps:wsp xmlns:wps="${WPS}"><wps:cNvSpPr/><wps:spPr>${XFRM}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>In the group</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/><a:stretch/></pic:blipFill><pic:spPr>${XFRM}</pic:spPr></pic:pic></wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
	const word = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
	const holding = async () =>
		openPackage(
			await packageOf({
				body: `<w:p><w:r><w:t>Source</w:t></w:r>${drawn}<w:r><w:t> end</w:t></w:r></w:p>${word('Other secret')}`,
				bodyRels: imageRel('rId1', 'media/image1.png'),
				parts: { 'word/media/image1.png': noisePng(8, 8) },
			}),
		);
	/** A copy made once the drawing has been selected for a moment. */
	async function sendDrawing(view: EditorView) {
		send(view, 'Source', ' end');
		await vi.waitFor(() => expect(send(view, 'Source', ' end').data).toContain('"carried":[['));
		return send(view, 'Source', ' end');
	}

	it('come with their parts and the text of their boxes', async () => {
		const from = await holding();
		const to = await openPackage(await targetPackage());
		const { html, data } = await sendDrawing(from.view);
		expect(data).not.toContain('secret');
		await receive(to.view, 'Target end', html, data);
		expect(to.errors).toEqual([]);
		const { zip } = await to.save();
		const xml = await zip.file('word/document.xml')!.async('string');
		expect(xml).toContain('In the group');
		const id = /<pic:pic.*?<a:blip [^>]*r:embed="([^"]+)"/s.exec(xml)![1]!;
		const rels = await zip.file('word/_rels/document.xml.rels')!.async('string');
		const target = new RegExp(`Id="${id}"[^>]*Target="([^"]+)"`).exec(rels)![1]!;
		expect(zip.file(`word/${target}`)).not.toBeNull();
	});

	it('are ready for the first copy when they have been selected for a moment', async () => {
		const { view } = await holding();
		let pos = -1;
		view.state.doc.descendants((node, at) => void (node.type.name === 'image' && (pos = at)));
		const node = view.state.doc.nodeAt(pos)!;
		view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, pos)));
		await vi.waitFor(
			() =>
				expect(
					carriedNow({ image: {} as InlineImage, pictures: new Map(), node })?.file,
				).toBeDefined(),
			{ timeout: 5000 },
		);
		expect(send(view, 'Source', ' end').data).toContain('"carried":[[');
	});

	it('are left out when the file of one is not what a copy makes', async () => {
		const from = await holding();
		const { data } = await sendDrawing(from.view);
		const sent = JSON.parse(data!) as { carried: [string, string, unknown[]][] };
		const [[token, file, texts]] = sent.carried as [[string, string, unknown[]]];
		const read = async (carried: unknown) =>
			(await readCopy(JSON.stringify({ ...sent, carried })))?.drawings.size;
		expect(await read([[token, file, texts]])).toBe(1);
		expect(await read([[token, 'AAAA', texts]])).toBe(0);
		expect(await read([[token, file, []]])).toBe(0);
		expect(await read([[5, file, texts], 'x', null])).toBe(0);
	});
});

describe('clipboard data that another page wrote', () => {
	it.each([
		['no JSON', 'x'],
		['no object', '5'],
		['another version', '{"version":2,"stories":{}}'],
		['arrays in arrays', `{"version":1,"stories":${'['.repeat(100_000)}${']'.repeat(100_000)}}`],
		[
			'a note that cannot be saved',
			withNote(paragraph({ text: 'x', link: { href: 'javascript:void 0' } })),
		],
	])('is not used when it is %s', async (_name, data) => {
		const { from, to } = await open();
		const { html } = send(from.view, 'First', ' done.');
		expect(await receive(to.view, 'Target end', html, data)).toBeUndefined();
		// The numbers of the references stay as text: never a note of this document.
		expect(notesShown((await to.save()).model)).toEqual(TARGET);
	});

	it('names no address to load, part or relationship', async () => {
		const image = { relId: 'rId1', partName: 'word/media/image1.png', contentType: 'image/png' };
		const size = { widthPx: 9, heightPx: 9 };
		const parts = await readCopy(
			withNote(
				paragraph(
					{ text: 'kept' },
					{ text: '', image: { ...image, ...size, linkedPicture: { url: 'https://evil.test/' } } },
				),
				{ ...paragraph({ text: 'too' }), sourceParagraphPropertiesXml: '<w:pPr r:id="rId1"/>' },
			),
		);
		const text = JSON.stringify(parts?.model?.footnotes);
		expect(text).toContain('kept');
		expect(text).toContain('too');
		expect(text).not.toMatch(/evil|r:id/);
	});

	it('brings no list whose numbers have no text', async () => {
		const listed = (level: object) => ({
			version: 1,
			numbering: {
				...{ nums: { 1: { id: '1', abstractNumId: '1' } }, warnings: [] },
				abstractNums: { 1: { id: '1', levels: { 0: { level: 0, start: 1, ...level } } } },
			},
		});
		const lists = async (level: object) =>
			(await readCopy(JSON.stringify(listed(level))))?.model?.numberingCatalog?.nums['1'];
		expect(await lists({ numFmt: 'decimal', lvlText: '%1.' })).toBeDefined();
		expect(await lists({ numFmt: 'decimal' })).toBeUndefined();
	});

	it('has each comment once, and replies only to one that is none', async () => {
		const comment = (id: string, parentId?: string) => ({ id, author: 'A', text: id, parentId });
		const comments = [
			comment('1'),
			comment('1'),
			comment('2', '1'),
			comment('3', '3'),
			comment('4', '2'),
			comment('5', '9'),
		];
		const read = await readCopy(JSON.stringify({ version: 1, comments }));
		expect(read?.comments?.map(({ id, parentId }) => [id, parentId])).toEqual([
			['1', undefined],
			['2', '1'],
			['3', undefined],
			['4', undefined],
			['5', undefined],
		]);
	});

	it('is pasted only with the copy it came with', async () => {
		const { from, to } = await open();
		const sent = send(from.view, 'First', ' done.');
		keepReceived(sent.html, (await readCopy(sent.data!))!);
		const other = sent.html.replace(/data-docx-copy="[^"]+"/, 'data-docx-copy="8-8-8"');
		pasteAfter(to.view, 'Target end', other);
		expect(notesShown((await to.save()).model)).toEqual(TARGET);
	});
});
