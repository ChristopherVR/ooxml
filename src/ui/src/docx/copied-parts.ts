// What the last copy made on this page leaves behind for a paste: the document as it was, with the
// notes, comments, styles and lists that the copied text names, and the images and drawings in it.
// The clipboard only has a random name for it, so that no markup of another page is read as one.
import type { Comment, DocumentModel, InlineImage } from 'ooxml-core/docx';
import {
	pastedCommentsOf,
	restoreNoteParts,
	type CarriedDrawing,
	type CutRanges,
} from 'ooxml-core/docx/ui';
import type { Node } from 'prosemirror-model';
import type { EditorState } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';

export interface CopiedDrawing {
	image: InlineImage;
	/** What the images of the pictures in it are, by their part. */
	pictures: ReadonlyMap<string, string>;
	/** What stands for the document it was copied from; undefined for another window's. */
	source?: object;
	/** What stands for the editor in it: the body, a header, a note. */
	home?: EditorState['plugins'];
	/** What it was copied from in the text. */
	node?: Node;
	/** It with its markup and parts, for a document that has neither (`drawing-carry.ts`). */
	carried?: CarriedDrawing;
}

export interface CopiedParts {
	/** What stands for the document it was copied from. */
	source: object;
	home?: EditorState['plugins'];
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
	/** It comes from another window, with nothing but what was copied and whole threads and ranges. */
	foreign?: true;
	ranges?: CutRanges | null;
	/** Prepares its drawings for other documents; gone once that is done. */
	carry?: () => Promise<void>;
}

/** Names the copy on the first element of its markup. */
export const COPY_ATTRIBUTE = 'data-docx-copy';
/** The clipboard format of a copy for another window (`copied-transfer.ts`). */
export const COPY_FORMAT = 'application/x-ooxml-docx-copy+json';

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

const trim = () => {
	for (const oldest of kept.keys()) if (kept.size > MAX_KEPT) kept.delete(oldest);
};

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
		home: state.plugins,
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
	trim();
	return { token, parts };
}

/** The notes of the document as it was when it was copied from. */
export const copiedNotes = ({
	doc,
	model,
}: CopiedParts): Pick<DocumentModel, 'footnotes' | 'endnotes'> =>
	restoreNoteParts(doc.attrs.noteParts, model ?? {});

const tokenOf = (html: string) => / data-docx-copy="(\d+-\d+-\d+)"/.exec(html)?.[1] ?? '';

/** The host can turn off both reading and writing copies between windows at any time. */
export const sharesCopies = (view: EditorView): boolean =>
	view.state.plugins.some(({ spec }) => spec.sharesCopies?.());

/** What the clipboard's `html` was copied from, when that was on this page or has been received. */
export function copiedParts(html: string, view?: EditorView): CopiedParts | undefined {
	const token = tokenOf(html);
	const found = kept.get(token);
	if (found?.foreign && view && !sharesCopies(view)) return undefined;
	if (found) {
		kept.delete(token);
		kept.set(token, found);
	}
	return found;
}

/** Both paste routes use the page's copy first. Only a named, unknown copy needs more data. */
export function copyOrigin(view: EditorView, html: string): 'known' | 'clipboard' | undefined {
	if (!tokenOf(html)) return undefined;
	if (copiedParts(html, view)) return 'known';
	return sharesCopies(view) ? 'clipboard' : undefined;
}

/** Whether a paste of `html` into the document `source` must wait for a drawing (`CopiedParts.carry`). */
export function isCarrying(html: string, source: object): boolean {
	const parts = copiedParts(html);
	return Boolean(parts?.carry && tools?.needsCarry(parts, source));
}

/** Keeps `parts`, which another window sent with `html`, for the pastes of it. */
export function keepReceived(html: string, parts: CopiedParts): void {
	kept.set(tokenOf(html), parts);
	copiedParts(html);
	trim();
}

/** What is dragged in this editor. */
export const keptDrag = (): CopiedParts | undefined => drag;

/** A view can use a foreign drawing or image only with the copy it came with. */
export function copiedMedia(allowed: () => boolean) {
	let token = '';
	const selected = () => {
		const parts = kept.get(token);
		return parts && (!parts.foreign || allowed()) ? parts : undefined;
	};
	function find<T>(key: string, of: (parts: CopiedParts) => ReadonlyMap<string, T>): T | undefined {
		if (token) {
			const parts = selected();
			return parts && of(parts).get(key);
		}
		// Imported content and local drags can have no markup naming the copy.
		for (const parts of [...kept.values()].reverse()) {
			if (parts.foreign) continue;
			const found = of(parts).get(key);
			if (found) return found;
		}
		return undefined;
	}
	return {
		from(html: string) {
			token = tokenOf(html);
			return html;
		},
		clear() {
			token = '';
		},
		canUse: () => !token || !!selected(),
		image: (stamp: string) => find(stamp, ({ images }) => images),
		drawing: (id: string) => find(id, ({ drawings }) => drawings),
	};
}

export type PasteTools = typeof import('./pasted-parts');
let tools: PasteTools | undefined;

/** The code that brings the copied parts into a document, once `paste-tools.ts` has loaded it. */
export const pasteTools = (): PasteTools | undefined => tools;
export const setPasteTools = (loaded: PasteTools): PasteTools => (tools = loaded);
