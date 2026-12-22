// @vitest-environment jsdom
import { createDocument, saveDocx, type DocumentModel, type TextRun } from 'ooxml-core/docx';
import { EditorState } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { updateBodyFields } from './body-fields';
import type { WordFieldFileSource } from './included-files';
import { docToModel, modelToDoc } from './model-adapter';

const PNG = Uint8Array.from(
	atob(
		'iVBORw0KGgoAAAANSUhEUgAAAAIAAAADCAIAAAA2iEnWAAAAEElEQVR4nGP4z8AARAwoFABE0AX7pM/egAAAAABJRU5ErkJggg==',
	),
	(char) => char.charCodeAt(0),
);

const field = (instr: string, result: TextRun[], locked = false): TextRun[] => [
	{ text: '', fieldChar: 'begin', ...(locked && { fieldFlags: { locked } }) },
	{ text: '', fieldCode: instr },
	{ text: '', fieldChar: 'separate' },
	...result.map((run) => ({ ...run, field: { instr } })),
	{ text: '', fieldChar: 'end' },
];

const documentOf = (...paragraphs: TextRun[][]): DocumentModel => ({
	...createDocument(),
	blocks: paragraphs.map((runs, index) => ({ type: 'paragraph', id: `p${index}`, runs })),
});

const views: EditorView[] = [];
afterEach(() => {
	for (const view of views.splice(0)) view.destroy();
});

async function update(model: DocumentModel, source?: WordFieldFileSource, only?: 'none') {
	const view = new EditorView(document.createElement('div'), {
		state: EditorState.create({ doc: modelToDoc(model) }),
	});
	views.push(view);
	const reportError = vi.fn<(error: Error) => void>();
	const stage = vi.fn();
	const host = {
		view: () => view,
		model: () => model,
		reportError,
		...(source && {
			files: {
				source,
				contentWidth: () => 600,
				newMediaPartName: () => 'word/media/new.png',
				stage,
			},
		}),
	};
	await updateBodyFields(view, host, 'en', only ? [] : undefined);
	return {
		view,
		stage,
		text: view.state.doc.textBetween(0, view.state.doc.content.size, '|'),
		message: reportError.mock.calls.map(([error]) => error.message).join(' '),
	};
}

describe('Update Field for INCLUDETEXT', () => {
	it('asks nothing and keeps the result without a source of files', async () => {
		const { text } = await update(documentOf(field('INCLUDETEXT a.docx', [{ text: 'saved' }])));
		expect(text).toBe('saved');
	});

	it('shows the file the application gives, between the text around the field', async () => {
		const file = await saveDocx(documentOf([{ text: 'first', bold: true }], [{ text: 'last' }]));
		const source = vi.fn(async () => file);
		const model = documentOf([
			{ text: 'a ' },
			...field('INCLUDETEXT "C:\\\\x\\\\a.docx"', [{ text: 'saved' }]),
			{ text: ' b' },
		]);
		const { text, view } = await update(model, source);
		expect(source.mock.calls).toEqual([[{ field: 'INCLUDETEXT', file: 'C:\\x\\a.docx' }]]);
		expect(text).toBe('a first|last b');
		const [first, second] = docToModel(view.state.doc, model).blocks;
		expect(first).toMatchObject({ type: 'paragraph' });
		expect(JSON.stringify(first)).toContain('"bold":true');
		expect(JSON.stringify(first)).toContain('"fieldChar":"separate"');
		expect(JSON.stringify(second)).toContain('"fieldChar":"end"');

		// The next update finds the field again, now over two paragraphs.
		const again = await update(docToModel(view.state.doc, model), async () =>
			saveDocx(documentOf([{ text: 'one' }])),
		);
		expect(again.text).toBe('a one b');
	});

	it('takes only the content of a bookmark', async () => {
		const file: DocumentModel = documentOf([{ text: 'other' }], [{ text: 'total' }]);
		file.blocks[1] = { ...file.blocks[1]!, bookmarks: ['Total'] } as never;
		const bytes = await saveDocx(file);
		const model = documentOf(field('INCLUDETEXT a.docx total', [{ text: 'saved' }]));
		expect((await update(model, () => bytes)).text).toBe('total');
		const missing = documentOf(field('INCLUDETEXT a.docx Nowhere', [{ text: 'saved' }]));
		const kept = await update(missing, () => bytes);
		expect(kept.text).toBe('saved');
		expect(kept.message).toContain('a.docx');
	});

	it('keeps the fields whose file is refused, damaged or fails, and names them', async () => {
		const good = await saveDocx(documentOf([{ text: 'new' }]));
		const model = documentOf(
			field('INCLUDETEXT refused.docx', [{ text: '1' }]),
			field('INCLUDETEXT damaged.docx', [{ text: '2' }]),
			field('INCLUDETEXT failing.docx', [{ text: '3' }]),
			field('INCLUDETEXT good.docx', [{ text: '4' }]),
		);
		const { text, message } = await update(model, ({ file }) => {
			if (file === 'failing.docx') throw new Error('offline');
			return { 'damaged.docx': new Uint8Array([0x50, 0x4b, 3, 4]), 'good.docx': good }[file];
		});
		expect(text).toBe('1|2|3|new');
		for (const name of ['refused.docx', 'damaged.docx', 'failing.docx'])
			expect(message).toContain(name);
		expect(message).not.toContain('good.docx');
	});

	it('leaves locked fields, DDE and LINK alone and reads each file once', async () => {
		const file = await saveDocx(documentOf([{ text: 'new' }]));
		const source = vi.fn(async () => file);
		const { text } = await update(
			documentOf(
				field('INCLUDETEXT a.docx', [{ text: 'locked' }], true),
				field('DDE excel a.docx', [{ text: 'dde' }]),
				field('LINK Word.Document.12 a.docx', [{ text: 'link' }]),
				field('INCLUDETEXT a.docx', [{ text: 'x' }]),
				field('INCLUDETEXT a.docx', [{ text: 'y' }]),
			),
			source,
		);
		expect(text).toBe('locked|dde|link|new|new');
		expect(source).toHaveBeenCalledOnce();
	});

	it('asks for no file when the field is not among the selected ones', async () => {
		const source = vi.fn(async () => undefined);
		await update(documentOf(field('INCLUDETEXT a.docx', [{ text: 'saved' }])), source, 'none');
		expect(source).not.toHaveBeenCalled();
	});
});

describe('Update Field for INCLUDEPICTURE', () => {
	const old: TextRun = {
		text: '',
		image: {
			relId: 'rId9',
			partName: 'word/media/old.png',
			contentType: 'image/png',
			widthPx: 40,
			heightPx: 60,
			pictureFill: { kind: 'picture' },
		},
	};
	const pictures = (view: EditorView) => {
		const found: Record<string, unknown>[] = [];
		view.state.doc.descendants((node) => {
			if (node.type.name === 'image') found.push(node.attrs);
		});
		return found;
	};

	it.each([
		['its own size', 'INCLUDEPICTURE logo.png \\d', 2, 3],
		['the size of the old one', 'INCLUDEPICTURE logo.png \\* MERGEFORMAT', 40, 60],
	])('shows the new picture at %s', async (_what, instr, widthPx, heightPx) => {
		const { view, stage } = await update(documentOf(field(instr, [old])), () => PNG);
		expect(pictures(view)).toMatchObject([{ partName: 'word/media/new.png', widthPx, heightPx }]);
		expect(stage).toHaveBeenCalledExactlyOnceWith(
			'word/media/new.png',
			expect.objectContaining({ contentType: 'image/png' }),
		);
	});

	it('puts a picture where the result was only text', async () => {
		const model = documentOf(field('INCLUDEPICTURE logo.png', [{ text: 'Error!' }]));
		const { view, text } = await update(model, () => PNG);
		expect(pictures(view)).toHaveLength(1);
		expect(text).not.toContain('Error!');
	});

	it('keeps the old picture when the file is no picture', async () => {
		const model = documentOf(field('INCLUDEPICTURE logo.png', [old]));
		const { view, message } = await update(model, () => new Uint8Array([1, 2, 3]));
		expect(pictures(view)).toMatchObject([{ partName: 'word/media/old.png' }]);
		expect(message).toContain('logo.png');
	});
});
