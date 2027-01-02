import { NotesEquationDialog, replaceEquation } from 'ooxml-ui/pptx';
import { hasTextProperties } from 'pptx-viewer-core';
import type { PptxElement } from 'pptx-viewer-core';

import type { EditorState } from './editor-state.svelte';

/** Existing-equation edit state with history-integrated OMML replacement. */
export class EditorEquationController {
	editingId = $state<string | null>(null);
	/** The speaker notes ask for the dialog: with their equation, or for a new one. */
	notes = $state.raw<{ omml: Record<string, unknown> | null } | null>(null);
	readonly #notesDialog = new NotesEquationDialog();

	constructor(private readonly editor: EditorState) {}

	/**
	 * Hear the notes fields below the viewer's root, unless the host removed the dialog. Returns the
	 * end of that.
	 */
	attachNotes(root: HTMLElement, isAvailable: () => boolean = () => true): () => void {
		return this.#notesDialog.attach(root, (omml) => {
			if (!isAvailable()) {
				return false;
			}
			this.editingId = null;
			this.notes = { omml: omml ?? null };
			return true;
		});
	}

	open(id: string): boolean {
		const element = this.editor.activeElements.find((candidate) => candidate.id === id);
		if (
			!element ||
			!hasTextProperties(element) ||
			!element.textSegments?.some((s) => s.equationXml)
		) {
			return false;
		}
		this.editingId = id;
		this.editor.select(id);
		return true;
	}

	get omml(): Record<string, unknown> | null {
		if (this.notes) {
			return this.notes.omml;
		}
		const element = this.editingId
			? this.editor.activeElements.find((candidate) => candidate.id === this.editingId)
			: undefined;
		if (!element || !hasTextProperties(element)) {
			return null;
		}
		return (
			(element.textSegments?.find((segment) => segment.equationXml)?.equationXml as Record<
				string,
				unknown
			>) ?? null
		);
	}

	apply(omml: Record<string, unknown>): void {
		if (this.#notesDialog.submit(omml)) {
			this.close();
			return;
		}
		const id = this.editingId;
		if (!id) {
			return;
		}
		this.editor.commitActiveElements(
			this.editor.activeElements.map((element): PptxElement => {
				if (element.id !== id || !hasTextProperties(element)) {
					return element;
				}
				const textSegments = replaceEquation(element.textSegments ?? [], omml);
				return { ...element, textSegments } as PptxElement;
			}),
		);
		this.close();
	}

	close(): void {
		this.editingId = null;
		this.notes = null;
		this.#notesDialog.clear();
	}
}
