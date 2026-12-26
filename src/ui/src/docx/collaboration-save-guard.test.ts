// @vitest-environment jsdom
// A co-author's editor can put any value in a shared document. Whatever it is, the document can be
// saved, the file opens again with everybody's text, and the editor says that something is missing.
import JSZip from 'jszip';
import { createDocument, loadDocx, saveDocx, type DocumentModel } from 'ooxml-core/docx';
import { afterEach, beforeAll, describe, expect, it } from 'vitest';
import './index';
import type { DocxEditorElement } from './index';
import type { EditorCore } from './editor-core';

const editors: DocxEditorElement[] = [];
afterEach(() => {
	for (const editor of editors.splice(0)) {
		editor.stopCollaboration(true);
		editor.remove();
	}
});
const viewOf = (editor: DocxEditorElement) =>
	(editor as unknown as { core: EditorCore }).core.view!;

let file: Uint8Array;
beforeAll(async () => {
	const cell = (text: string) => ({
		paragraphs: [{ type: 'paragraph' as const, id: text, runs: [{ text }] }],
	});
	file = await saveDocx({
		...createDocument(),
		blocks: [
			{ type: 'paragraph', id: 'p1', style: 'Heading1', runs: [{ text: 'First' }] },
			{ type: 'table', id: 't1', rows: [[cell('one'), cell('two')]] },
			{ type: 'paragraph', id: 'p2', runs: [{ text: 'Last' }] },
		],
	} as DocumentModel);
});

/** An editor that shares the file, and `send`, by which a co-author changes one attribute. */
async function shared() {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	editors.push(editor);
	const [warnings, errors] = [[] as string[], [] as unknown[]];
	editor.addEventListener('document-warning', (event) =>
		warnings.push(String((event as CustomEvent).detail)),
	);
	editor.addEventListener('document-error', (event) => errors.push((event as CustomEvent).detail));
	await editor.load(file.slice());
	editor.startCollaboration({ sessionId: 'guard', clientId: 'me' });
	let version = 0;
	const send = (...steps: object[]) =>
		expect(
			editor.receiveCollaboration({
				protocol: 1,
				sessionId: 'guard',
				batchId: `b${version}`,
				version: version++,
				clientId: 'other',
				steps,
			} as never),
		).toBe('applied');
	const attribute = (attr: string, value: unknown) => send({ stepType: 'docAttr', attr, value });
	return { editor, warnings, errors, send, attribute };
}
type Shared = Awaited<ReturnType<typeof shared>>;

/** Saves, and gives the file, its model and one of its parts. */
async function saved({ editor, errors }: Shared) {
	const bytes = await editor.saveBytes();
	expect(errors).toEqual([]);
	const { model } = await loadDocx(bytes);
	const zip = await JSZip.loadAsync(bytes);
	const texts = JSON.stringify(model.blocks);
	for (const text of ['First', 'one', 'two', 'Last']) expect(texts).toContain(text);
	return { model, zip, part: (name: string) => zip.file(name)!.async('string') };
}
const attrsOf = ({ editor }: Shared) => viewOf(editor).state.doc.attrs;

describe('the theme from a co-author', () => {
	it.each([null, 5, [], {}, { colors: 'x' }, { colors: {}, fonts: { major: {} } }])(
		'stays the one of the document for %j',
		async (value) => {
			const room = await shared();
			const before = room.editor.documentModel!.theme;
			room.attribute('documentTheme', value);
			const { model } = await saved(room);
			expect(model.theme?.colors).toEqual(before?.colors);
			expect(model.theme?.fonts.minor.latin).toBe(before?.fonts.minor.latin);
			expect(room.warnings).toHaveLength(1);
		},
	);

	it('keeps each value that is one', async () => {
		const room = await shared();
		const { theme } = room.editor.documentModel!;
		room.attribute('documentTheme', {
			...theme,
			name: 'Ours',
			colors: { ...theme!.colors, accent1: '#112233', accent2: 'red', nope: '112233' },
			fonts: { ...theme!.fonts, minor: { latin: 'Arial', scripts: { Jpan: 7 } } },
			formatScheme: { fillStyles: 'x' },
		});
		const { model } = await saved(room);
		expect(model.theme).toMatchObject({ name: 'Ours', fonts: { minor: { latin: 'Arial' } } });
		expect(model.theme!.colors.accent1).toBe('112233');
		expect(model.theme!.colors.accent2).toBe(theme!.colors.accent2);
		expect(room.warnings).toHaveLength(1);
	});

	it('names no picture that did not come with it', async () => {
		const room = await shared();
		const { theme } = room.editor.documentModel!;
		const picture = {
			fill: { kind: 'picture', relId: 'rId99' },
			sourceXml:
				'<a:blipFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><a:blip r:embed="rId99"/></a:blipFill>',
		};
		room.attribute('documentTheme', {
			...theme,
			formatScheme: { ...theme!.formatScheme, fillStyles: [picture, picture, picture] },
		});
		const { part } = await saved(room);
		expect(await part('word/theme/theme1.xml')).not.toContain('rId99');
	});
});

describe('styles from a co-author', () => {
	it('are left out where they are no styles, and the others are saved', async () => {
		const room = await shared();
		const { paragraphStyles, characterStyles } = room.editor.documentModel!;
		room.attribute('styleCatalogs', {
			paragraphStyles: {
				...paragraphStyles,
				styles: {
					...paragraphStyles!.styles,
					Heading1: { ...paragraphStyles!.styles.Heading1, uiPriority: 'x', formatting: 7 },
					Good: { id: 'Good', name: 'Good', formatting: { align: 'center' } },
					Half: { id: 'Half', name: 'Half', formatting: { align: 'up', keepNext: true } },
					Bad: 5,
					Other: { id: 'Else', name: 'Else', formatting: {} },
				},
			},
			characterStyles: {
				...characterStyles,
				styles: {
					...characterStyles!.styles,
					Ink: {
						...{ id: 'Ink', type: 'character', name: 'Ink' },
						formatting: { bold: true, fontSize: 'big', color: 'reddish' },
					},
				},
			},
			tableStyles: 'none',
		});
		const { model } = await saved(room);
		const { styles } = model.paragraphStyles!;
		expect(styles.Good).toMatchObject({ formatting: { align: 'center' } });
		expect(styles.Half!.formatting).toEqual({ keepNext: true });
		expect(styles.Heading1!.name).toBe(paragraphStyles!.styles.Heading1!.name);
		expect(Object.keys(styles)).not.toEqual(expect.arrayContaining(['Bad']));
		expect(styles.Other).toBeUndefined();
		expect(model.characterStyles!.styles.Ink!.formatting).toEqual({ bold: true });
		expect(room.warnings).toHaveLength(1);
	});

	it.each([
		5,
		{ paragraphStyles: null },
		{ paragraphStyles: { styles: [] }, characterStyles: { styles: { a: null } } },
		{ numberingToInstall: { nums: 5 } },
	])('never stop a save (%j)', async (value) => {
		const room = await shared();
		room.attribute('styleCatalogs', value);
		await saved(room);
	});
});

describe('other settings from a co-author', () => {
	it.each([
		5,
		{ fieldMappings: 'x' },
		{ mainDocumentType: 'letters', fieldMappings: [null, { name: 5, column: 'x' }] },
	])('a mail merge never stops a save (%j)', async (value) => {
		const room = await shared();
		room.attribute('mailMerge', value);
		const { zip } = await saved(room);
		const settings = await zip.file('word/settings.xml')?.async('string');
		expect(settings ?? '').not.toMatch(/letters"|w:column/);
	});

	it.each(['[]', '[5]', '{}', 'x', 5, null])('page setup %j keeps the page', async (value) => {
		const room = await shared();
		const before = room.editor.documentModel!.sections;
		room.attribute('sections', value);
		const { model } = await saved(room);
		expect(model.sections).toHaveLength(1);
		expect(model.sections![0]!.pageWidthTwips).toBe(before![0]!.pageWidthTwips);
	});

	it('a break that ends at a table, and settings nobody can write, are left out', async () => {
		const room = await shared();
		const [only] = JSON.parse(String(attrsOf(room).sections)) as object[];
		const table = viewOf(room.editor).state.doc.child(1).attrs.id;
		const strange = { ...only, rightToLeft: true, foo: 1, marginTopTwips: 2000 };
		room.attribute('sections', JSON.stringify([{ ...only, endsAtBlockId: table }, strange]));
		const { model } = await saved(room);
		expect(model.sections).toHaveLength(1);
		expect(model.sections![0]).toMatchObject({ marginTopTwips: 2000 });
		expect(model.sections![0]!.rightToLeft).toBeUndefined();
		expect(room.warnings).toHaveLength(1);
	});
});

describe('a header from a co-author', () => {
	const header = (partName: string | undefined, text: string) => ({
		...(partName && { partName }),
		blocks: [{ type: 'paragraph', id: `${text}-p`, runs: [{ text }] }],
	});
	const textOf = (part: { blocks: DocumentModel['blocks'] } | undefined) => {
		const block = part?.blocks[0];
		return block?.type === 'paragraph' ? block.runs.map(({ text }) => text).join('') : undefined;
	};

	it.each([
		'word/bad name.xml',
		'header9.xml',
		'word/x/header9.xml',
		'word/Header9.XML',
		'word/styles.xml',
		'word/STYLES.xml',
		'word/document.xml',
		undefined,
	])('is saved with its text when its part is named %s', async (name) => {
		const room = await shared();
		const [section] = JSON.parse(String(attrsOf(room).sectionParts)) as object[];
		room.attribute(
			'sectionParts',
			JSON.stringify([
				{
					...section,
					headers: { default: header(name, 'top') },
					footers: { default: header(name, 'bottom') },
				},
			]),
		);
		const { model, zip } = await saved(room);
		const [saved_] = model.sections!;
		expect(textOf(saved_!.headers?.default)).toBe('top');
		expect(textOf(saved_!.footers?.default)).toBe(name ? 'top' : 'bottom');
		const types = await zip.file('[Content_Types].xml')!.async('string');
		expect(types).toContain(`PartName="/${saved_!.headers!.default!.partName}"`);
		expect(new Set([saved_!.headers, saved_!.footers].map((s) => s!.default!.partName)).size).toBe(
			2,
		);
	});
});

describe('a picture from a co-author', () => {
	const image = {
		...{ relId: 'rIdGone', partName: 'word/media/gone.png', contentType: 'image/png' },
		...{ widthPx: 20, heightPx: 10, altText: 'the gone picture' },
	};
	const paragraph = (extra: object = {}) => [
		{
			type: 'paragraph',
			id: 'pic-p',
			runs: [{ text: 'near' }, { text: '', image: { ...image, ...extra } }],
		},
	];

	it('whose image never came is left out of the body, a header and a note', async () => {
		const room = await shared();
		const { state } = viewOf(room.editor);
		const node = state.schema.nodes.image!.create({ ...image, alt: 'the gone picture' }).toJSON();
		room.send({ stepType: 'replace', from: 1, to: 1, slice: { content: [node] } });
		const [section] = JSON.parse(String(attrsOf(room).sectionParts)) as object[];
		room.attribute(
			'sectionParts',
			JSON.stringify([
				{ ...section, headers: { default: { partName: 'word/header1.xml', blocks: paragraph() } } },
			]),
		);
		const { model, zip } = await saved(room);
		expect(JSON.stringify(model.sections)).toContain('near');
		expect(Object.keys(zip.files).filter((name) => /media/.test(name))).toEqual([]);
		expect(room.warnings.length).toBeGreaterThan(0);
	});

	it.each([
		{ chart: { kind: 'nope' } },
		{ chart: { series: 'x', type: 'bar' } },
		{ shape: { geometry: 5, fill: { kind: 'x' } } },
		{ shape: { preset: 'rect', textBox: { blocks: [5] } } },
		{ diagram: { nodes: 7 } },
		{ ink: { strokes: 'x' } },
		{ outline: { width: 'x' }, effects: 5 },
	])('with bad drawing values never stops a save (%j)', async (extra) => {
		const room = await shared();
		const [section] = JSON.parse(String(attrsOf(room).sectionParts)) as object[];
		const blocks = paragraph({ relId: '', partName: '', contentType: '', ...extra });
		room.attribute(
			'sectionParts',
			JSON.stringify([
				{ ...section, headers: { default: { partName: 'word/header1.xml', blocks } } },
			]),
		);
		const { model } = await saved(room);
		expect(JSON.stringify(model.sections)).toContain('near');
	});
});
