/**
 * The "Edit content" dialog of an embedded object, without its markup: loads the codecs when the
 * dialog opens, reads the content, and writes each edit back. Every binding maps the snapshot onto
 * its own fields.
 *
 * - The codecs are asked for on each use, so a failed download is tried again by the next one:
 *   opening the dialog again, or Replace File.
 * - Edits run one after another, each on the result of the one before it, and are saved also when
 *   the dialog closes meanwhile.
 * - The content is published again only when it is not what the fields already show, so that saving
 *   one field never takes the focus or the typed text of the next. A binding therefore reports
 *   every blur and leaves it to `editCell` and the others to see that nothing changed.
 *
 * @module render/controller/ole-content-controller
 */
import type { OleNestedDeckSlideDetail, OlePptxElement, OleSheetGrid } from 'ooxml-core/pptx';

import { buildOleContentUpdatePatch, resolveOleEditorKind } from '../ole-edit-model';
import { createControllerStore } from './controller';
import type { PptxController } from './controller';

type OleContentTools = typeof import('../ole-content-tools');

/** What the dialog shows for the object; a field is absent when the payload has no such content. */
export type OleContent =
	| { kind: 'sheet'; grid: OleSheetGrid | undefined }
	| { kind: 'document'; paragraphs: string[] | undefined }
	| { kind: 'deck'; slides: OleNestedDeckSlideDetail[] | undefined };

/** Snapshot of {@link createOleContentController}. */
export interface OleContentState {
	/** The content is not there yet. Also true while closed, so that opening never flashes. */
	loading: boolean;
	/** The fields to show; absent while loading, after a failed load and for a plain file. */
	content?: OleContent & {
		/** Changes when the fields have to be built again: the key of the binding's editor. */
		revision: number;
	};
	/** i18n key of what went wrong last. */
	errorKey?: string;
}

/** Saves the changed fields of the element, as every other inspector field does. */
export type OleContentCommit = (patch: Partial<OlePptxElement>) => void;

export interface OleContentController extends PptxController<OleContentState> {
	/**
	 * Show `element`. Call it when the dialog opens and whenever the element changes: the element
	 * that comes back from an edit made here is adopted without loading again.
	 */
	open(element: OlePptxElement, commit: OleContentCommit): void;
	/** Forget the content. Edits that are being saved still are. */
	close(): void;
	editCell(row: number, col: number, value: string): Promise<void>;
	editParagraph(index: number, text: string): Promise<void>;
	editSlideText(slideIndex: number, elementId: string, text: string): Promise<void>;
	/** Replace the whole payload; true when the dialog that asked for it can close. */
	replaceFile(file: File): Promise<boolean>;
}

const LOAD_FAILED = 'pptx.common.loadFailed';
const UNREADABLE = 'pptx.ole.editDialog.unsupported';
const SAVE_FAILED = 'pptx.ole.editDialog.saveError';

/** One opening of the dialog. */
interface Session {
	element: OlePptxElement;
	commit: OleContentCommit;
	/** The text in the file, by field. */
	fields: ReadonlyMap<string, string>;
}

const fieldKey = (...position: (number | string)[]): string => position.join(':');

function fieldsOf(content: OleContent | undefined): Map<string, string> {
	const fields = new Map<string, string>();
	if (content?.kind === 'sheet') {
		content.grid?.rows.forEach((row, r) =>
			row.cells.forEach((cell, c) => fields.set(fieldKey(r, c), cell.value)),
		);
	} else if (content?.kind === 'document') {
		content.paragraphs?.forEach((text, index) => fields.set(fieldKey(index), text));
	} else if (content?.kind === 'deck') {
		for (const slide of content.slides ?? [])
			for (const { elementId, text } of slide.elements)
				fields.set(fieldKey(slide.index, elementId), text);
	}
	return fields;
}

const sameFields = (a: ReadonlyMap<string, string>, b: ReadonlyMap<string, string>): boolean =>
	a.size === b.size && [...a].every(([key, text]) => b.get(key) === text);

async function readContent(
	tools: OleContentTools,
	element: OlePptxElement,
): Promise<OleContent | undefined> {
	const kind = resolveOleEditorKind(element);
	switch (kind) {
		case 'sheet':
			return { kind, grid: await tools.getOleSheetGrid(element) };
		case 'document':
			return { kind, paragraphs: await tools.getOleDocumentParagraphs(element) };
		case 'deck':
			return { kind, slides: await tools.getOleNestedDeckDetail(element) };
		default:
			return undefined;
	}
}

/** `loadTools` is for tests, which cannot take the network away. */
export function createOleContentController(
	loadTools: () => Promise<OleContentTools> = () => import('../ole-content-tools'),
): OleContentController {
	const store = createControllerStore<OleContentState>({ loading: true });
	let session: Session | undefined;
	let saving: Promise<unknown> = Promise.resolve();
	let revision = 0;

	const show = (content: OleContent | undefined): void =>
		store.set({
			loading: false,
			...(content && { content: { ...content, revision: ++revision } }),
		});

	const fail = (from: Session, errorKey: string): void => {
		if (session === from) store.update((state) => ({ ...state, loading: false, errorKey }));
	};

	async function load(opened: Session): Promise<void> {
		let tools: OleContentTools | undefined;
		try {
			tools = await loadTools();
			const content = await readContent(tools, opened.element);
			opened.fields = fieldsOf(content);
			if (session === opened) show(content);
		} catch {
			fail(opened, tools ? UNREADABLE : LOAD_FAILED);
		}
	}

	/** Run `change` after the edits before it; true when it went well. */
	function save(change: (tools: OleContentTools, from: Session) => Promise<void>) {
		const from = session;
		if (!from) return Promise.resolve(false);
		const run = saving.then(async () => {
			let tools: OleContentTools | undefined;
			try {
				tools = await loadTools();
				await change(tools, from);
				const { loading, content, errorKey } = store.getSnapshot();
				if (session === from && errorKey) store.set({ loading, ...(content && { content }) });
				return true;
			} catch {
				fail(from, tools ? SAVE_FAILED : LOAD_FAILED);
				return false;
			}
		});
		saving = run;
		return run;
	}

	function commit(from: Session, updated: OlePptxElement): boolean {
		if (updated === from.element || !updated.oleContentDirty) return false;
		from.element = updated;
		from.commit(buildOleContentUpdatePatch(updated));
		return true;
	}

	async function editField(
		key: string,
		text: string,
		apply: (tools: OleContentTools, element: OlePptxElement) => Promise<OlePptxElement>,
	): Promise<void> {
		await save(async (tools, from) => {
			if (from.fields.get(key) === text) return;
			commit(from, await apply(tools, from.element));
			const shown = new Map(from.fields).set(key, text);
			const content = await readContent(tools, from.element);
			from.fields = fieldsOf(content);
			if (session === from && !sameFields(shown, from.fields)) show(content);
		});
	}

	return {
		getSnapshot: store.getSnapshot,
		subscribe: store.subscribe,
		open(element, onCommit) {
			if (
				session?.element.id === element.id &&
				session.element.oleEmbeddedData === element.oleEmbeddedData
			) {
				session.element = element;
				session.commit = onCommit;
				return;
			}
			session = { element, commit: onCommit, fields: new Map() };
			if (resolveOleEditorKind(element) === 'file') {
				show(undefined);
				return;
			}
			store.set({ loading: true });
			void load(session);
		},
		close() {
			if (!session) return;
			session = undefined;
			store.set({ loading: true });
		},
		editCell: (row, col, value) =>
			editField(fieldKey(row, col), value, (tools, element) =>
				tools.applyOleSheetCellEdit(element, { row, col, value }),
			),
		editParagraph: (index, text) =>
			editField(fieldKey(index), text, (tools, element) =>
				tools.applyOleDocumentParagraphEdit(element, index, text),
			),
		editSlideText: (slideIndex, elementId, text) =>
			editField(fieldKey(slideIndex, elementId), text, (tools, element) =>
				tools.applyOleNestedDeckElementTextEdit(element, slideIndex, elementId, text),
			),
		replaceFile: async (file) => {
			const from = session;
			const replaced = await save(async (tools, own) => {
				const bytes = new Uint8Array(await file.arrayBuffer());
				commit(own, await tools.replaceOleFile(own.element, bytes, file.name));
			});
			return replaced && session === from;
		},
	};
}
