// @vitest-environment jsdom
import {
	createDocument,
	saveDocx,
	type DocumentModel,
	type DocxLoadLimits,
	type TextRun,
} from 'ooxml-core/docx';
import { EditorState } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { updateBodyFields } from './body-fields';
import { loadIncludedFiles, type WordFieldFileSource } from './included-files';
import { docToModel, modelToDoc } from './model-adapter';
import { sectionsOf } from './section-commands';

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

async function update(
	model: DocumentModel,
	source?: WordFieldFileSource,
	only?: 'none',
	limits?: DocxLoadLimits,
) {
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
				limits,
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

	it('keeps the paragraph the field ends in, with its section and bookmark', async () => {
		const file: DocumentModel = documentOf([{ text: 'first' }], [{ text: 'last' }]);
		file.blocks[0] = { ...file.blocks[0]!, align: 'right' } as never;
		const bytes = await saveDocx(file);
		const base = documentOf(
			[...field('INCLUDETEXT a.docx', [{ text: 'saved' }]), { text: '.' }],
			[{ text: 'next' }],
		);
		const [page] = sectionsOf(base);
		const model: DocumentModel = {
			...base,
			blocks: [{ ...base.blocks[0]!, align: 'center' } as never, base.blocks[1]!],
			sections: [
				{ ...page!, endsAtBlockId: 'p0' },
				{ ...page!, endsAtBlockId: 'p1' },
			],
		};
		const { view } = await update(model, () => bytes);
		const after = docToModel(view.state.doc, model);
		expect(after.blocks).toMatchObject([
			{ align: 'right' },
			{ id: 'p0', align: 'center' },
			{ id: 'p1' },
		]);
		expect(after.blocks[0]!.id).not.toBe('p0');
		expect(after.sections?.map(({ endsAtBlockId }) => endsAtBlockId)).toEqual(['p0', 'p1']);

		// The next update puts one paragraph over the two, and the host's own paragraph stays.
		const one = await saveDocx(documentOf([{ text: 'one' }]));
		const again = await update(after, () => one);
		expect(again.text).toBe('one.|next');
		expect(docToModel(again.view.state.doc, after).blocks).toMatchObject([
			{ id: 'p0', align: 'center' },
			{ id: 'p1' },
		]);
	});

	it('keeps the look of the text before a field that shows a table', async () => {
		const bytes = await saveDocx({
			...createDocument(),
			blocks: [
				{
					type: 'table',
					id: 't',
					rows: [[{ paragraphs: [{ type: 'paragraph', id: 'c', runs: [{ text: 'cell' }] }] }]],
				},
				{ type: 'paragraph', id: 'e', runs: [{ text: 'end' }] },
			],
		});
		const base = documentOf([
			{ text: 'Prices ' },
			...field('INCLUDETEXT table.docx', [{ text: 'saved' }]),
		]);
		const heading = { ...base.blocks[0]!, align: 'center', bookmarks: ['here'] } as never;
		const { view, text } = await update({ ...base, blocks: [heading] }, () => bytes);
		expect(text).toMatch(/^Prices .*cell.*end$/);
		const after = docToModel(view.state.doc, { ...base, blocks: [heading] }).blocks;
		expect(after[0]).toMatchObject({ type: 'paragraph', align: 'center' });
		expect(after.at(-1)).toMatchObject({ id: 'p0', align: 'center' });
		expect(after[0]!.id).not.toBe('p0');
		expect(after.filter((block) => 'bookmarks' in block && block.bookmarks?.length)).toHaveLength(
			1,
		);
	});

	it('leaves a result alone that holds the end of another section', async () => {
		const bytes = await saveDocx(documentOf([{ text: 'new' }]));
		const runs = field('INCLUDETEXT a.docx', [{ text: 'one' }, { text: 'two' }]);
		const base = documentOf(runs.slice(0, 4), runs.slice(4));
		const [page] = sectionsOf(base);
		const model: DocumentModel = {
			...base,
			sections: [
				{ ...page!, endsAtBlockId: 'p0' },
				{ ...page!, endsAtBlockId: 'p1' },
			],
		};
		const { text, message } = await update(model, () => bytes);
		expect(text).toBe('one|two');
		expect(message).toContain('does not fit');
		expect(message).toContain('a.docx');
	});

	it('shares one limit of content over all fields, and says which files met it', async () => {
		// Two units each: the paragraph and its run.
		const file = await saveDocx(documentOf([{ text: 'new' }]));
		const source = vi.fn(async () => file);
		const model = documentOf(
			...['1', '2', '3'].map((text) => field('INCLUDETEXT a.docx', [{ text }])),
		);
		const state = EditorState.create({ doc: modelToDoc(model) });
		const files = await loadIncludedFiles(state.doc, undefined, source, model, 'en', undefined, 7);
		const { tr } = state;
		files!.apply(tr, model, {
			contentWidth: () => 600,
			newMediaPartName: () => '',
			stage: vi.fn(),
		});
		// Two for reading the file, and two for each field but the third.
		expect(tr.doc.textBetween(0, tr.doc.content.size, '|')).toBe('new|new|3');
		expect(source).toHaveBeenCalledOnce();
		expect(files!.message()).toMatch(/limit.* a\.docx/);
	});

	it('charges long text for each field, and opens no file once the budget is used up', async () => {
		// One run of 2,560 characters: a paragraph, a run and ten more.
		const file = await saveDocx(documentOf([{ text: 'x'.repeat(2560) }]));
		const source = vi.fn(async () => file);
		const model = documentOf(
			...['a', 'a', 'a', 'b'].map((name) => field(`INCLUDETEXT ${name}.docx`, [{ text: 'old' }])),
		);
		const { doc } = EditorState.create({ doc: modelToDoc(model) });
		const files = await loadIncludedFiles(doc, undefined, source, model, 'en', undefined, 30);
		// Read once and shown once; the second field finds too little left, and b is not asked for.
		expect(source).toHaveBeenCalledOnce();
		expect(files!.message()).toMatch(/limit.* a\.docx, b\.docx/);
	});

	it('asks for no more than 64 files', async () => {
		const source = vi.fn(async () => undefined);
		const { message } = await update(
			documentOf(
				...Array.from({ length: 66 }, (_, at) =>
					field(`INCLUDETEXT f${at}.docx`, [{ text: 'saved' }]),
				),
			),
			source,
		);
		expect(source).toHaveBeenCalledTimes(64);
		expect(message).toMatch(/limit.* f64\.docx, f65\.docx/);
	});

	it('opens an included document under the limits of the element', async () => {
		const file = await saveDocx(documentOf([{ text: 'new' }]));
		const model = documentOf(field('INCLUDETEXT a.docx', [{ text: 'saved' }]));
		const refused = await update(model, () => file, undefined, { maxInputBytes: 10 });
		expect(refused.text).toBe('saved');
		expect(refused.message).toContain('a.docx');
		expect((await update(model, () => file, undefined, { maxInputBytes: 1e6 })).text).toBe('new');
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

	it('stores the picture of two fields that name one file once', async () => {
		const model = documentOf(
			field('INCLUDEPICTURE logo.png', [old]),
			field('INCLUDEPICTURE logo.png', [old]),
		);
		const { view, stage } = await update(model, () => PNG);
		expect(pictures(view)).toHaveLength(2);
		expect(stage).toHaveBeenCalledOnce();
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
