// A document with a picture in every story, each part naming its own image by the same
// relationship id (ids are local to a part), and the mounted editor for the picture tests.
import JSZip from 'jszip';
import { loadDocx, type Block, type DocumentModel, type InlineImage } from 'ooxml-core/docx';
import { encodePng } from 'ooxml-core/drawingml';
import { NodeSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { afterEach, beforeAll, vi } from 'vitest';
import type { EditorCore } from '../editor-core';
import { loadPasteTools } from '../copied-parts';
import { registerDocxEditor, type DocxEditorElement } from '../index';

/** Call once in a test file that mounts the editor. */
export function setUpEditors(): void {
	registerDocxEditor();
	beforeAll(() => {
		vi.stubGlobal('ClipboardEvent', globalThis.ClipboardEvent ?? class extends Event {});
		// Defined, not assigned: another file of the worker can have left a read-only one.
		Object.defineProperty(document, 'execCommand', { configurable: true, value: () => false });
		return () => {
			vi.unstubAllGlobals();
			delete (document as unknown as { execCommand?: unknown }).execCommand;
		};
	});
	afterEach(() => document.body.replaceChildren());
}

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const NS = [
	'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
	'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
	'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"',
	'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"',
	'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"',
	'xmlns:v="urn:schemas-microsoft-com:vml"',
	`xmlns:r="${R}"`,
].join(' ');

/** Noise, so that a PNG of it only gets smaller with fewer pixels. */
export function noisePng(width: number, height: number, seed = 1, alpha = false): Uint8Array {
	const rgb = new Uint8Array(width * height * 3);
	let value = seed * 0x1234567;
	for (let i = 0; i < rgb.length; i++) {
		value = (Math.imul(value, 1664525) + 1013904223) >>> 0;
		rgb[i] = value >>> 24;
	}
	const mask = alpha
		? new Uint8Array(width * height).map((_, i) => (i % 2 ? 128 : 255))
		: undefined;
	return encodePng(width, height, rgb, mask);
}

export interface DrawingXml {
	id: number;
	rel?: string;
	/** Inside `a:blip`, and its attributes. */
	blip?: string;
	blipAttributes?: string;
	/** `a:srcRect` and the like, after the blip. */
	fill?: string;
	/** Inside `wp:docPr`. */
	docPr?: string;
	cx?: number;
	cy?: number;
}
export const drawingXml = ({
	id,
	rel = 'rId1',
	blip = '',
	blipAttributes = `r:embed="${rel}"`,
	fill = '',
	docPr = '',
	cx = 914400,
	cy = 457200,
}: DrawingXml) =>
	`<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${Number(cx)}" cy="${Number(cy)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${Number(id)}" name="Picture ${Number(id)}" descr="alt ${Number(id)}">${docPr}</wp:docPr><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="${Number(id)}" name="source ${Number(id)}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip ${blipAttributes}>${blip}</a:blip>${fill}<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${Number(cx)}" cy="${Number(cy)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>`;
export const pictureRun = (drawing: DrawingXml) => `<w:r>${drawingXml(drawing)}</w:r>`;
export const textRun = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
export const paragraph = (content: string) => `<w:p>${content}</w:p>`;

const attribute = (text: string) =>
	text.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('"', '&quot;');
export const relationship = (id: string, type: string, target: string, external = false) =>
	`<Relationship Id="${attribute(id)}" Type="${R}/${attribute(type)}" Target="${attribute(target)}"${external ? ' TargetMode="External"' : ''}/>`;
export const imageRel = (id: string, target: string) => relationship(id, 'image', target);
export const externalRel = (id: string, type: string, target: string) =>
	relationship(id, type, target, true);
const rels = (content: string) =>
	`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${content}</Relationships>`;

export interface PackageSpec {
	body: string;
	/** Relationships of the main document. */
	bodyRels: string;
	settings?: string;
	/** Other parts by name. */
	parts?: Record<string, string | Uint8Array>;
}
export async function packageOf({ body, bodyRels, settings = '', parts = {} }: PackageSpec) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document ${NS}><w:body>${body}${body.includes('<w:sectPr') ? '' : '<w:sectPr/>'}</w:body></w:document>`,
	);
	zip.file('word/_rels/document.xml.rels', rels(bodyRels + relationship('rIdS', 'settings', 'settings.xml')));
	zip.file('word/settings.xml', `<w:settings ${NS}>${settings}</w:settings>`);
	const types: Record<string, string> = {
		'word/header1.xml': 'header',
		'word/footer1.xml': 'footer',
		'word/footnotes.xml': 'footnotes',
		'word/endnotes.xml': 'endnotes',
		'word/comments.xml': 'comments',
		'word/styles.xml': 'styles',
		'word/numbering.xml': 'numbering',
	};
	const overrides = ['word/document.xml', ...Object.keys(parts)]
		.filter((name) => name === 'word/document.xml' || types[name])
		.map(
			(name) =>
				`<Override PartName="/${name}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${types[name] ?? 'document.main'}+xml"/>`,
		);
	zip.file(
		'[Content_Types].xml',
		`<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="png" ContentType="image/png"/><Default Extension="jpg" ContentType="image/jpeg"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>${overrides.join('')}</Types>`,
	);
	for (const [name, content] of Object.entries(parts)) zip.file(name, content);
	return zip.generateAsync({ type: 'uint8array' });
}

/** The images of {@link everyStory}, by the story that shows them. */
export const STORY_MEDIA = {
	body: 'word/media/body.png',
	header: 'word/media/header.png',
	footer: 'word/media/footer.png',
	footnote: 'word/media/footnote.png',
	endnote: 'word/media/endnote.png',
	comment: 'word/media/comment.png',
	box: 'word/media/box.png',
	cell: 'word/media/cell.png',
} as const;
export type Story = keyof typeof STORY_MEDIA;

/** A picture in every story; each part names its own image `rId1`. `seed` varies the images. */
export function everyStory(options: { settings?: string; seed?: number } = {}) {
	const { settings, seed = 1 } = options;
	const box = `<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="1828800" cy="914400"/><wp:docPr id="70" name="Text Box 70"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>${paragraph(pictureRun({ id: 7, rel: 'rId2' }))}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice></mc:AlternateContent></w:r>`;
	const note = (kind: 'footnote' | 'endnote', id: number) =>
		`<w:${kind}s ${NS}><w:${kind} w:id="1">${paragraph(`<w:r><w:${kind}Ref/></w:r>${pictureRun({ id })}`)}</w:${kind}></w:${kind}s>`;
	const media = Object.values(STORY_MEDIA).map((name, index) => [
		name,
		noisePng(240, 120, seed * 100 + index),
	]);
	return packageOf({
		body:
			paragraph(
				`<w:commentRangeStart w:id="0"/>${pictureRun({ id: 1 })}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>`,
			) +
			paragraph(
				`${textRun('Notes')}<w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:endnoteReference w:id="1"/></w:r>`,
			) +
			paragraph(box) +
			`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${paragraph(pictureRun({ id: 8, rel: 'rId3' }))}</w:tc></w:tr></w:tbl>` +
			paragraph(textRun('End')) +
			'<w:sectPr><w:headerReference w:type="default" r:id="rIdH"/><w:footerReference w:type="default" r:id="rIdF"/></w:sectPr>',
		bodyRels: [
			imageRel('rId1', 'media/body.png'),
			imageRel('rId2', 'media/box.png'),
			imageRel('rId3', 'media/cell.png'),
			relationship('rIdH', 'header', 'header1.xml'),
			relationship('rIdF', 'footer', 'footer1.xml'),
			relationship('rIdN', 'footnotes', 'footnotes.xml'),
			relationship('rIdE', 'endnotes', 'endnotes.xml'),
			relationship('rIdC', 'comments', 'comments.xml'),
		].join(''),
		...(settings ? { settings } : {}),
		parts: {
			'word/header1.xml': `<w:hdr ${NS}>${paragraph(pictureRun({ id: 2 }))}</w:hdr>`,
			'word/_rels/header1.xml.rels': rels(imageRel('rId1', 'media/header.png')),
			'word/footer1.xml': `<w:ftr ${NS}>${paragraph(pictureRun({ id: 3 }))}</w:ftr>`,
			'word/_rels/footer1.xml.rels': rels(imageRel('rId1', 'media/footer.png')),
			'word/footnotes.xml': note('footnote', 4),
			'word/_rels/footnotes.xml.rels': rels(imageRel('rId1', 'media/footnote.png')),
			'word/endnotes.xml': note('endnote', 5),
			'word/_rels/endnotes.xml.rels': rels(imageRel('rId1', 'media/endnote.png')),
			'word/comments.xml': `<w:comments ${NS}><w:comment w:id="0" w:author="A">${paragraph(pictureRun({ id: 6 }))}</w:comment></w:comments>`,
			'word/_rels/comments.xml.rels': rels(imageRel('rId1', 'media/comment.png')),
			...Object.fromEntries(media),
		},
	});
}

/** Runs Compress Pictures from its dialog and returns the dialog with the result on it. */
export async function compress(
	{ root }: { root: ShadowRoot },
	settings: { only?: boolean; crop?: boolean; ppi?: number } = {},
	answer = /Pictures compressed/,
) {
	const button = root.querySelector<HTMLButtonElement>('[aria-label="Compress Pictures"]')!;
	button.click();
	const dialog = await vi.waitFor(
		() => {
			const found = root.querySelector<HTMLElement>('.dve-picture-compress-dialog');
			if (!(found as unknown as { open?: boolean } | null)?.open) throw new Error('not open');
			return found!;
		},
		{ timeout: 8000 },
	);
	const [only, crop] = dialog.querySelectorAll<HTMLInputElement>('input[type=checkbox]');
	only!.checked = settings.only ?? true;
	only!.dispatchEvent(new Event('change'));
	crop!.checked = settings.crop ?? true;
	for (const radio of dialog.querySelectorAll<HTMLInputElement>('input[type=radio]'))
		radio.checked = Number(radio.value) === (settings.ppi ?? 96);
	[...dialog.querySelectorAll('button')].find((each) => each.textContent === 'OK')!.click();
	await vi.waitFor(
		() => {
			if (!answer.test(dialog.textContent ?? '')) throw new Error(dialog.textContent ?? '');
		},
		{ timeout: 8000 },
	);
	return dialog;
}

export const coreOf = (editor: DocxEditorElement) => (editor as unknown as { core: EditorCore }).core;

/** The editor with `bytes` open, its full plugin set, and what the picture tests do with it. */
export async function openPackage(bytes: Uint8Array) {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	// Loaded on first use: what the tests wait for is the command and not its module.
	await Promise.all([import('../picture-change'), loadPasteTools()]);
	await editor.load(bytes);
	const errors: string[] = [];
	editor.addEventListener('document-error', (event) => {
		const { detail } = event as CustomEvent;
		errors.push(String(detail?.message ?? detail));
	});
	const core = coreOf(editor);
	const view = core.view!;
	const root = editor.shadowRoot!;
	const picturePositions = (of: EditorView = view) => {
		const found: number[] = [];
		of.state.doc.descendants((node, pos) => {
			if (node.type.name === 'image') found.push(pos);
		});
		return found;
	};
	const select = (index: number, of: EditorView = view) =>
		of.dispatch(
			of.state.tr.setSelection(NodeSelection.create(of.state.doc, picturePositions(of)[index]!)),
		);
	const changeInput = root.querySelector<HTMLInputElement>('.dve-picture-change-input')!;
	/** Chooses `image` in the file chooser behind Change Picture. */
	const change = async (image: Uint8Array, type = 'image/png') => {
		Object.defineProperty(changeInput, 'files', {
			configurable: true,
			value: [new File([image.slice()], 'new.png', { type })],
		});
		changeInput.dispatchEvent(new Event('change'));
		await new Promise((resolve) => setTimeout(resolve, 20));
	};
	const save = async () => {
		const saved = await editor.saveBytes();
		const loaded = await loadDocx(saved);
		return { bytes: saved, zip: await JSZip.loadAsync(saved), model: loaded.model, loaded };
	};
	return { editor, core, view, root, errors, select, change, save, picturePositions };
}

/** Opens the in-place editor of a header, footer or note. */
export function openStory(
	{ core }: Awaited<ReturnType<typeof openPackage>>,
	story: 'header' | 'footer' | 'footnote' | 'endnote',
) {
	const container = document.createElement('div');
	document.body.append(container);
	const closed = () => {};
	if (story === 'header' || story === 'footer')
		core.parts.editOnPage({
			container,
			kind: `${story}s`,
			slot: 'default',
			sectionIndex: 0,
			blocks: core.model.sections![0]![`${story}s`]!.default!.blocks,
			closed,
		});
	else core.parts.editNoteOnPage({ container, kind: story, id: '1', closed });
	const view = core.parts.activeView();
	if (!view) throw new Error(`${story} did not open`);
	return view;
}

/** The pictures of `blocks`, those in table cells included. */
export function picturesIn(blocks: readonly Block[] | undefined): InlineImage[] {
	return (blocks ?? []).flatMap((block) =>
		block.type === 'table'
			? block.rows.flatMap((row) => row.flatMap((cell) => picturesIn(cell.paragraphs)))
			: 'runs' in block
				? block.runs.flatMap((run) =>
						run.image?.textBoxContent
							? picturesIn(run.image.textBoxContent.blocks)
							: run.image?.partName
								? [run.image]
								: [],
					)
				: [],
	);
}
/** The part each story's pictures show. */
export const storyParts = (model: DocumentModel) => {
	const parts = (blocks: readonly Block[] | undefined) =>
		picturesIn(blocks).map((image) => image.partName);
	const [section] = model.sections ?? [];
	return {
		body: parts(model.blocks),
		header: parts(section?.headers?.default?.blocks),
		footer: parts(section?.footers?.default?.blocks),
		footnote: parts(model.footnotes?.[0]?.blocks),
		endnote: parts(model.endnotes?.[0]?.blocks),
	};
};
