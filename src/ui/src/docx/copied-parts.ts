// What the last copy made on this page leaves behind for a paste: the document as it was, with the
// notes, comments, styles and lists that the copied text names, and the images and drawings in it.
// The clipboard only has a random name for it, so that no markup of another page is read as one.
import type { Comment, DocumentModel, InlineImage } from 'ooxml-core/docx';
import { pastedCommentsOf, restoreNoteParts } from 'ooxml-core/docx/ui';
import type { Node } from 'prosemirror-model';
import type { EditorState } from 'prosemirror-state';

export interface CopiedDrawing {
	image: InlineImage;
	/** What the images of the pictures in it are, by their part. */
	pictures: ReadonlyMap<string, string>;
}

export interface CopiedParts {
	/** What stands for the document it was copied from. */
	source: object;
	/** Undefined for content that is not of the open document (an imported part of it). */
	model: DocumentModel | undefined;
	doc: Node;
	from: number;
	to: number;
	/** The threads of the body; undefined in a header, footer or note. */
	comments: readonly Comment[] | undefined;
	/** The copied images, by what they are. */
	images: Map<string, Uint8Array>;
	/** What the images in the copied notes are, by their part. */
	pictures: Map<string, string>;
	drawings: Map<string, CopiedDrawing>;
}

/** Names the copy on the first element of its markup. */
export const COPY_ATTRIBUTE = 'data-docx-copy';

const page = crypto.getRandomValues(new Uint32Array(2)).join('-');
let serial = 0;
/** A name nobody else can know. */
export const newToken = (): string => `${page}-${++serial}`;

/** Ids for the tracked changes of one paste, the same one for the parts of a change. */
export function newRevisionIds(): (id: string) => string {
	const ids = new Map<string, string>();
	return (id) => {
		if (!ids.has(id)) ids.set(id, `paste-${newToken()}`);
		return ids.get(id)!;
	};
}

/** The last copies and drags by name: Paste Options paste an earlier one again, in any editor. */
const kept = new Map<string, CopiedParts>();
const MAX_KEPT = 8;
let drag: CopiedParts | undefined;

/** Begins a copy of the selection of `state`, or a drag of it. */
export function keepCopy(
	how: 'copy' | 'drag',
	state: EditorState,
	source: object,
	model: DocumentModel | undefined,
): { token: string; parts: CopiedParts } {
	const { from, to } = state.selection;
	const token = newToken();
	const parts: CopiedParts = {
		source,
		// What it holds is replaced, never changed, as the document is edited.
		model: model && { ...model },
		doc: state.doc,
		from,
		to,
		comments: pastedCommentsOf(state)?.threads(state),
		images: new Map(),
		pictures: new Map(),
		drawings: new Map(),
	};
	if (how === 'drag') drag = parts;
	kept.set(token, parts);
	for (const oldest of kept.keys()) if (kept.size > MAX_KEPT) kept.delete(oldest);
	return { token, parts };
}

/** The notes of the document as it was when it was copied from. */
export const copiedNotes = ({
	doc,
	model,
}: CopiedParts): Pick<DocumentModel, 'footnotes' | 'endnotes'> =>
	restoreNoteParts(doc.attrs.noteParts, model ?? {});

/** What the clipboard's `html` was copied from, when that was on this page. */
export function copiedParts(html: string): CopiedParts | undefined {
	const token = / data-docx-copy="([\d-]+)"/.exec(html)?.[1] ?? '';
	const found = kept.get(token);
	if (found) {
		kept.delete(token);
		kept.set(token, found);
	}
	return found;
}

/** What is dragged in this editor. */
export const keptDrag = (): CopiedParts | undefined => drag;

function find<T>(key: string, of: (parts: CopiedParts) => ReadonlyMap<string, T>): T | undefined {
	for (const parts of kept.values()) {
		const found = of(parts).get(key);
		if (found) return found;
	}
	return undefined;
}
export const copiedImage = (stamp: string) => find(stamp, ({ images }) => images);
export const copiedDrawing = (token: string) => find(token, ({ drawings }) => drawings);

type PasteTools = typeof import('./pasted-parts');
let tools: PasteTools | undefined;
let loading: Promise<PasteTools | undefined> | undefined;

/** The code that brings the copied parts into a document, loaded with the first copy. */
export const pasteTools = (): PasteTools | undefined => tools;
export const loadPasteTools = (): Promise<PasteTools | undefined> =>
	(loading ??= import('./pasted-parts').then(
		(loaded) => (tools = loaded),
		// Offline: the next copy tries again.
		() => (loading = undefined),
	));
