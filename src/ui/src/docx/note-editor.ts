import type { Block, Note, Paragraph, TextRun } from 'ooxml-core/docx';
import { anchorsCurrent, paragraphAnchors, type TextAnchor } from 'ooxml-core/docx/ui';
import { hintEditing, openBlocksEditor, type InlineEditorOptions } from './header-footer-editor';
import type { NoteKind } from './note-commands';

export interface NoteEditingOptions {
	editor?: InlineEditorOptions;
	note(kind: NoteKind, id: string): Note | undefined;
	change(kind: NoteKind, id: string, blocks: Block[]): void;
	editable(blocks: readonly Block[]): boolean;
}

/** A note's number mark while its text is edited without it, and what it had before the mark. */
export interface NoteMark {
	run: TextRun;
	/** Edges of bookmarks before the mark, as `start:name`: they go back there. */
	before: ReadonlySet<string>;
}

const edgeOf = (anchor: TextAnchor) => `${anchor.edge}:${anchor.name}`;

/** `paragraph` with `runs`, which leave out (-1) or bring back (1) the mark; its ranges follow. */
function shifted(paragraph: Paragraph, runs: TextRun[], by: 1 | -1, mark: NoteMark): Paragraph {
	const { permissions, bookmarkAnchors } = paragraph;
	const next: Paragraph = { ...paragraph, runs };
	if (permissions)
		next.permissions = permissions.map((range) => ({
			...range,
			from: Math.max(0, range.from + by),
			to: Math.max(0, range.to + by),
		}));
	// Anchors placed among other runs stay as they are: they do not match these runs either, and
	// the writer compares the text.
	if (anchorsCurrent(paragraph.runs, bookmarkAnchors))
		next.bookmarkAnchors = paragraphAnchors(
			runs,
			bookmarkAnchors.anchors.map((anchor) => {
				const outside =
					(anchor.block && anchor.edge === 'start') ||
					(by === 1 && anchor.offset === 0 && mark.before.has(edgeOf(anchor)));
				return outside ? anchor : { ...anchor, offset: Math.max(0, anchor.offset + by) };
			}),
		);
	return next;
}

/** Splits off the note's automatic number mark so it can't be edited away. */
export function withoutMark(blocks: Block[]): { editable: Block[]; mark?: NoteMark } {
	const [first, ...rest] = blocks;
	if (first?.type !== 'paragraph' || !first.runs[0]?.noteMark) return { editable: blocks };
	const [run, ...runs] = first.runs;
	const before = (first.bookmarkAnchors?.anchors ?? []).filter((anchor) => anchor.offset === 0);
	const mark: NoteMark = { run, before: new Set(before.map(edgeOf)) };
	return {
		editable: [shifted(first, runs.length ? runs : [{ text: '' }], -1, mark), ...rest],
		mark,
	};
}

export function withMark(blocks: Block[], mark: NoteMark | undefined): Block[] {
	const [first, ...rest] = blocks;
	if (!mark || first?.type !== 'paragraph') return blocks;
	return [shifted(first, [mark.run, ...first.runs], 1, mark), ...rest];
}

/** Double-click a footnote or endnote to edit its text in place. */
export function attachNoteEditing(root: HTMLElement, options: NoteEditingOptions): void {
	for (const item of root.querySelectorAll<HTMLElement>('li[data-docx-note-id]')) {
		const id = item.dataset.docxNoteId!;
		const kind = item.dataset.docxNoteKind;
		if (kind !== 'footnote' && kind !== 'endnote') continue;
		const body = item.querySelector<HTMLElement>('.dve-note-body');
		if (!body) continue;
		const canEdit = () => {
			const note = options.note(kind, id);
			return !!note && options.editable(note.blocks);
		};
		hintEditing(root, item, canEdit);
		item.addEventListener('dblclick', () => {
			if (item.classList.contains('dve-header-footer-editing')) return;
			const note = options.note(kind, id);
			if (!note || !options.editable(note.blocks)) return;
			const { editable, mark } = withoutMark(note.blocks);
			openBlocksEditor(
				item,
				body,
				editable,
				(blocks) => options.change(kind, id, withMark(blocks, mark)),
				options.editor,
			);
		});
	}
}
