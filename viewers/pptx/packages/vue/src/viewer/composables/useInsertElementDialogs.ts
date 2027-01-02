import { NotesEquationDialog, buildSmartArtPresetData, replaceEquation } from 'ooxml-ui/pptx';
import { hasTextProperties } from 'pptx-viewer-core';
import type {
	PptxElement,
	SmartArtLayout,
	SmartArtPptxElement,
	TextSegment,
} from 'pptx-viewer-core';
import { ref, watch } from 'vue';
import type { Ref } from 'vue';

import type { EditorOperations } from './useEditorOperations';

export interface UseInsertElementDialogsInput {
	ops: EditorOperations;
	selectedElementIds: Ref<string[]>;
	findActiveElement: (id: string) => PptxElement | undefined;
	/** The viewer's root, where the speaker notes ask for the equation editor. */
	root?: Ref<HTMLElement | null>;
	/** False when the host removed the equation editor. */
	hasEquationEditor?: () => boolean;
}

export interface UseInsertElementDialogsResult {
	showInsertSmartArt: Ref<boolean>;
	showEquationEditor: Ref<boolean>;
	/** The OMML being edited, or null when the dialog is in "insert" mode. */
	editingEquationOmml: Ref<Record<string, unknown> | null>;
	onInsertElement: (element: PptxElement) => void;
	/** Insert > SmartArt: add a diagram of `layout` seeded with `items`, and select it. */
	onInsertSmartArt: (layout: SmartArtLayout, items: string[]) => void;
	/** Open the equation editor seeded from an existing equation element; returns
	 *  false when `el` carries no equation segment (so the caller can fall back to
	 *  ordinary inline text editing). */
	openEquationEditorForElement: (el: PptxElement) => boolean;
	/** Apply an edited equation segment back onto the element being edited. */
	onApplyEquation: (segment: TextSegment) => void;
	/** Close the equation editor and drop any edit-mode state. */
	closeEquationEditor: () => void;
}

/** Best-effort unique id, mirroring the core element-factory style. */
function newId(prefix: string): string {
	if (typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function') {
		return `${prefix}-${crypto.randomUUID()}`;
	}
	return `${prefix}-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 10)}`;
}

/**
 * useInsertElementDialogs: Insert ▸ SmartArt / Equation dialogs. SmartArt and a
 * fresh equation hand back a fully-built element to add and select; an existing
 * equation is instead re-opened in edit mode (`editingEquationOmml` set) and its
 * segment patched in place via `onApplyEquation`, never routed through plain-text
 * inline editing (which would drop the OMML). Mirrors React's
 * `openEquationEditorForElement` / `handleUpdateEquation` split.
 */
export function useInsertElementDialogs(
	input: UseInsertElementDialogsInput,
): UseInsertElementDialogsResult {
	const { ops, selectedElementIds, findActiveElement, root, hasEquationEditor } = input;

	const showInsertSmartArt = ref(false);
	const showEquationEditor = ref(false);
	const editingEquationOmml = ref<Record<string, unknown> | null>(null);
	// The element whose equation is being edited (kept explicit so the patch
	// targets it even if selection changes while the dialog is open).
	const editingEquationElementId = ref<string | null>(null);

	// What the editor answers goes into the speaker notes when they asked for it.
	const notesEquations = new NotesEquationDialog();
	if (root) {
		watch(
			root,
			(element, _previous, onCleanup) => {
				if (element) {
					onCleanup(
						notesEquations.attach(element, (omml) => {
							if (hasEquationEditor?.() === false) return false;
							editingEquationElementId.value = null;
							editingEquationOmml.value = omml ?? null;
							showEquationEditor.value = true;
							return true;
						}),
					);
				}
			},
			{ immediate: true, flush: 'sync' },
		);
	}

	function answersNotes(segment: TextSegment | undefined): boolean {
		return Boolean(segment?.equationXml && notesEquations.submit(segment.equationXml));
	}

	function onInsertElement(element: PptxElement): void {
		const isEquation = showEquationEditor.value && hasTextProperties(element);
		if (isEquation && answersNotes(element.textSegments?.[0])) {
			closeEquationEditor();
			return;
		}
		ops.addElement(element);
		selectedElementIds.value = [element.id];
		showInsertSmartArt.value = false;
		showEquationEditor.value = false;
		editingEquationOmml.value = null;
		editingEquationElementId.value = null;
	}

	function onInsertSmartArt(layout: SmartArtLayout, items: string[]): void {
		const element: SmartArtPptxElement = {
			id: newId('smartart'),
			type: 'smartArt',
			x: 100,
			y: 120,
			width: 600,
			height: 340,
			smartArtData: buildSmartArtPresetData(layout, items, (i) => newId(`node-${i}`)),
		};
		onInsertElement(element);
	}

	function openEquationEditorForElement(el: PptxElement): boolean {
		if (!hasTextProperties(el)) {
			return false;
		}
		const eqSeg = el.textSegments?.find((seg) => seg.equationXml);
		if (!eqSeg?.equationXml) {
			return false;
		}
		editingEquationElementId.value = el.id;
		editingEquationOmml.value = eqSeg.equationXml;
		if (!selectedElementIds.value.includes(el.id)) {
			selectedElementIds.value = [el.id];
		}
		showEquationEditor.value = true;
		return true;
	}

	function onApplyEquation(segment: TextSegment): void {
		const id = editingEquationElementId.value;
		if (!answersNotes(segment) && id && segment.equationXml) {
			const el = findActiveElement(id);
			if (el && hasTextProperties(el)) {
				// Replace only the equation segment, preserving the host element
				// (id, geometry, everything else) and the text beside it. Never remap
				// from the literal "[Equation]" placeholder text: that was the 2026-07-04
				// data-loss bug that discarded the OMML.
				ops.updateElement(id, {
					textSegments: replaceEquation(el.textSegments ?? [], segment.equationXml),
				} as Partial<PptxElement>);
			}
		}
		closeEquationEditor();
	}

	function closeEquationEditor(): void {
		notesEquations.clear();
		showEquationEditor.value = false;
		editingEquationOmml.value = null;
		editingEquationElementId.value = null;
	}

	return {
		showInsertSmartArt,
		showEquationEditor,
		editingEquationOmml,
		onInsertElement,
		onInsertSmartArt,
		openEquationEditorForElement,
		onApplyEquation,
		closeEquationEditor,
	};
}
