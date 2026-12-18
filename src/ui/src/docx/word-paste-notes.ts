import { DOMParser, type Node } from 'prosemirror-model';
import type { DocumentModel, Note, Paragraph, TextRun } from 'ooxml-core/docx';
import {
	appendInlineNode,
	notePartsJson,
	paragraphFromAttrs,
	restoreNoteParts,
} from 'ooxml-core/docx/ui';
import { createNote, type NoteKind } from './note-commands';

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

	get size(): number {
		return this.staged.size;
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
		this.model[key] = [...(this.model[key] ?? []), note];
		this.staged.set(`${kind}:${note.id}`, { key, note });
		return { id: note.id, format };
	}

	insertedParts(references: ReadonlySet<string>, styles: Set<string>): string | undefined {
		const parts = { ...this.original };
		let changed = false;
		for (const id of references) {
			const story = this.staged.get(id);
			if (!story) continue;
			for (const block of story.note.blocks) {
				if (block.type !== 'paragraph') continue;
				if (block.style) styles.add(block.style);
				for (const run of block.runs) if (run.style) styles.add(run.style);
			}
			parts[story.key] = [...(parts[story.key] ?? []), story.note];
			changed = true;
		}
		return changed ? notePartsJson(parts) : undefined;
	}
}
