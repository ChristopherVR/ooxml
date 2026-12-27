// @vitest-environment jsdom
import { createDocument, type PendingMediaPart } from 'ooxml-core/docx';
import type { OpenEmbeddedDocumentDetail } from 'ooxml-core/embedding';
import { createEditSession, loadXlsx, saveXlsx } from 'ooxml-core/xlsx';
import { history, redo, undo } from 'prosemirror-history';
import { EditorState, NodeSelection, TextSelection } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { afterEach, expect, it, vi } from 'vitest';
import { selectObjectAt } from './arrange-selection';
import { computeMenuItems, menuStateFromView } from './context-menu-items';
import {
	insertOfficeObject,
	officePackageOf,
	openEmbeddedObject,
	runObjectCommand,
} from './embedded-object';
import type { InsertControllerHost } from './insert-controller';
import { schema } from './schema';

vi.mock('../picture-svg', () => ({
	rasterizeSvg: async (svg: Uint8Array) => ({ png: svg, width: 1, height: 1 }),
}));

afterEach(() => document.body.replaceChildren());

/** An editor in a page that opens embedded files in an editor of its own. */
function editor() {
	const parent = document.body.appendChild(document.createElement('div'));
	const view = new EditorView(parent.appendChild(document.createElement('div')), {
		state: EditorState.create({
			doc: schema.node('doc', null, [schema.node('paragraph', null, [schema.text('ab')])]),
			plugins: [history()],
		}),
		nodeViews: {
			// As the editor's own view of a picture, which loads its image.
			image: () => {
				const dom = document.createElement('span');
				dom.className = 'dve-picture';
				return { dom };
			},
		},
	});
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 2)));
	const parts = new Map<string, PendingMediaPart>();
	const stage = (name: string, part: PendingMediaPart) => void parts.set(name, part);
	const errors: Error[] = [];
	const model = createDocument();
	const host = {
		view: () => view,
		model: () => model,
		contentWidth: () => 600,
		toolbar: () => parent,
		mediaBytes: (name: string) => parts.get(name)?.bytes,
		reportError: (error: Error) => void errors.push(error),
	} as unknown as InsertControllerHost;
	const opened: OpenEmbeddedDocumentDetail[] = [];
	parent.addEventListener('file-command', (event) => {
		event.preventDefault();
		opened.push((event as CustomEvent<OpenEmbeddedDocumentDetail>).detail);
	});
	const insert = async () => {
		const done = insertOfficeObject(view, 'en', host, stage);
		parent
			.querySelector('office-ui-dialog-footer')!
			.dispatchEvent(new CustomEvent('office-dialog-footer-request', { detail: { id: 'insert' } }));
		await done;
	};
	const object = () => view.state.doc.nodeAt(2);
	const file = () => parts.get(officePackageOf(object())?.partName ?? '')?.bytes;
	const open = () => openEmbeddedObject(view, 2, 'en', host, stage);
	const run = () => runObjectCommand('open', view, 'en', host, stage);
	const lock = () => view.setProps({ editable: () => false });
	return { view, errors, opened, insert, object, file, open, run, lock };
}

async function withText(bytes: Uint8Array, text: string): Promise<Uint8Array> {
	const workbook = await loadXlsx(bytes);
	createEditSession(workbook).setCellInput(0, 0, 0, text);
	return saveXlsx(workbook);
}

it('creates a worksheet at the caret, opens it, and stores each edit as one undo step', async () => {
	const { view, errors, opened, insert, object, file } = editor();
	await insert();
	expect(errors).toEqual([]);
	expect(officePackageOf(object())).toMatchObject({ progId: 'Excel.Sheet.12', showContent: true });
	// The next insertion must not replace the object.
	expect(view.state.selection).toBeInstanceOf(TextSelection);
	expect(opened).toHaveLength(1);
	const empty = file();
	expect(opened[0]!.bytes).toEqual(empty);

	const first = await withText(opened[0]!.bytes, 'First');
	await opened[0]!.update!(first);
	expect(file()).toEqual(first);
	const second = await withText(first, 'Second');
	await opened[0]!.update!(second);
	expect(file()).toEqual(second);

	undo(view.state, view.dispatch);
	expect(file()).toEqual(first);
	undo(view.state, view.dispatch);
	expect(file()).toEqual(empty);
	redo(view.state, view.dispatch);
	expect(file()).toEqual(first);
	view.destroy();
});

it('stores an edit where the object is now, and refuses it once it is deleted', async () => {
	const { view, opened, insert } = editor();
	await insert();
	view.dispatch(view.state.tr.insertText('new ', 1));
	const first = await withText(opened[0]!.bytes, 'First');
	await opened[0]!.update!(first);
	expect(view.state.doc.textContent).toBe('new ab');
	expect(officePackageOf(view.state.doc.nodeAt(6))).toBeDefined();
	view.dispatch(view.state.tr.delete(6, 7));
	await expect(opened[0]!.update!(first)).rejects.toThrow('Save a copy to keep your edits.');
	view.destroy();
});

it('opens the selected object, and nothing when none is selected', async () => {
	const { view, opened, insert, run } = editor();
	await insert();
	await run();
	expect(opened).toHaveLength(1);
	view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, 2)));
	await run();
	expect(opened).toHaveLength(2);
	view.destroy();
});

it('inserts and stores an object although others edit the document meanwhile', async () => {
	const { view, errors, opened, insert } = editor();
	const inserted = insert();
	view.dispatch(view.state.tr.insertText('new ', 1));
	await inserted;
	expect(errors).toEqual([]);
	expect(officePackageOf(view.state.doc.nodeAt(6))).toBeDefined();
	// Moved and resized, it is still the object that is open.
	const node = view.state.doc.nodeAt(6)!;
	const wide = node.type.create({ ...node.attrs, widthPx: 100 }, null, node.marks);
	view.dispatch(view.state.tr.delete(6, 7).insert(1, wide));
	await opened[0]!.update!(await withText(opened[0]!.bytes, 'First'));
	expect(officePackageOf(view.state.doc.nodeAt(1))?.partName).not.toBe(
		officePackageOf(node)?.partName,
	);
	view.destroy();
});

it('opens the object as a copy where the document cannot be edited', async () => {
	const { view, opened, insert, open, lock } = editor();
	await insert();
	lock();
	await open();
	expect(opened[1]!.bytes).toEqual(opened[0]!.bytes);
	expect(opened[1]!.update).toBeUndefined();
	view.destroy();
});

it('offers Edit Object for an object that is right-clicked, also when read-only', async () => {
	const { view, insert } = editor();
	await insert();
	const ids = () => computeMenuItems(menuStateFromView(view, false)).map(({ id }) => id);
	expect(ids()).not.toContain('object-edit');
	selectObjectAt(view, view.dom.querySelector('.dve-picture'));
	expect(ids()).toContain('object-edit');
	const state = { ...menuStateFromView(view, false), readOnly: true };
	expect(computeMenuItems(state).find(({ id }) => id === 'object-edit')?.disabled).toBe(false);
	view.destroy();
});
