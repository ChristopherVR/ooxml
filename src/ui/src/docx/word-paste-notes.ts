import { DOMParser, type Node } from 'prosemirror-model';
import type { Block, DocumentModel, Note, Paragraph, TextRun } from 'ooxml-core/docx';
import {
	appendInlineNode,
	notePartsJson,
	paragraphFromAttrs,
	restoreNoteParts,
} from 'ooxml-core/docx/ui';
import { createNote, newNoteId, type NoteKind } from './note-commands';

/** Adds the styles that the blocks or the drawing in `json` name to `styles`. */
export function addStylesOf(json: string, styles: Set<string>): void {
	for (const [, style] of json.matchAll(/"style":("(?:[^"\\]|\\.)*")/g))
		styles.add(JSON.parse(style!));
}

/** Hold pasted stories separately until the body edit has actually accepted their references. */
export class PastedWordNotes {
	private readonly model: DocumentModel;
	private readonly original: Pick<DocumentModel, 'footnotes' | 'endnotes'>;
	private readonly staged = new Map<string, { key: 'footnotes' | 'endnotes'; note: Note }>();

	constructor(
		private readonly doc: Node,
		private readonly owner: Document,
		model: DocumentModel,
		private readonly shared = false,
	) {
		this.original = restoreNoteParts(doc.attrs.noteParts, model);
		this.model = { ...model, ...this.original };
	}

	/** Whether a pasted reference is to a note that this paste adds. */
	has = ({ attrs }: Node): boolean => this.staged.has(`${attrs.kind}:${attrs.id}`);

	/** The document has a note `id` before this paste. */
	isThere = (kind: NoteKind, id: string): boolean =>
		this.original[`${kind}s`]?.some((note) => note.id === id) === true;

	/** Adds a copy of a note: `blocks` makes its text, with ids that begin with the prefix it gets. */
	copy(kind: NoteKind, blocks: (prefix: string) => Block[]): string {
		const { key, id, prefix } = newNoteId(this.model, kind, this.shared);
		this.stage(kind, key, { id, blocks: blocks(prefix) });
		return id;
	}

	private stage(kind: NoteKind, key: 'footnotes' | 'endnotes', note: Note): void {
		this.model[key] = [...(this.model[key] ?? []), note];
		this.staged.set(`${kind}:${note.id}`, { key, note });
	}

	add(kind: NoteKind, normalizedHtml: string) {
		if (!normalizedHtml || this.staged.size >= 512) return;
		const template = this.owner.createElement('template');
		template.innerHTML = normalizedHtml;
		const parsed = DOMParser.fromSchema(this.doc.type.schema).parse(template.content);
		const paragraphs: Paragraph[] = [];
		parsed.forEach((node) => {
			if (node.type.name !== 'paragraph') return;
			const runs: TextRun[] = [];
			node.forEach((child) => appendInlineNode(runs, child));
			paragraphs.push(paragraphFromAttrs(node.attrs, '', runs));
		});
		if (!paragraphs.length || paragraphs.length !== parsed.childCount) return;
		const { note, key, format } = createNote(this.model, kind, paragraphs, this.shared);
		if (!Number.isSafeInteger(Number(note.id))) return;
		this.stage(kind, key, note);
		return { id: note.id, format };
	}

	/** The notes of the document with those of `references` this paste adds; `styles` gets theirs. */
	insertedParts(references: ReadonlySet<string>, styles: Set<string>): string | undefined {
		const parts = { ...this.original };
		let changed = false;
		for (const id of references) {
			const story = this.staged.get(id);
			if (!story) continue;
			// Also those of tables and text boxes in it.
			addStylesOf(JSON.stringify(story.note.blocks), styles);
			parts[story.key] = [...(parts[story.key] ?? []), story.note];
			changed = true;
		}
		return changed ? notePartsJson(parts) : undefined;
	}
}
