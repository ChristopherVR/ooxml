import type { ElementBoxPatch } from 'ooxml-ui/pptx';
import {
	deferWhileComposing,
	draftIndents,
	duplicateSelection,
	elementWithDraft,
	formattedDraft,
	inlineListBodyText,
	keepFormatChange,
	liveTextFormatPatch,
	notesSlideIndex,
	planFormatFanOut,
	planTextPatchFanOut,
	replaceElementInList,
	updateSlideNotes,
	updateElementInTree,
	updateTextSegmentStyle,
} from 'ooxml-ui/pptx';
import type { PptxElement, TextSegment, TextStyle } from 'pptx-viewer-core';
import { hasTextProperties } from 'pptx-viewer-core';

import { appendElement, newElementId } from './editor-insert';
import type { EditorState } from './editor-state.svelte';
import type { ZOrderDirection } from './editor-zorder';
import { reorderElement } from './editor-zorder';
import {
	remapInlineText,
	resolveInlineTextAutoFitHeight,
	resolveInlineTextNormAutofitShrink,
} from './inline-text';

const NUDGE_COALESCE_MS = 800;

/** History-integrated element and notes mutations for {@link EditorState}. */
export class EditorElementController {
	readonly #editor: EditorState;
	#lastNudgeAt = 0;

	constructor(editor: EditorState) {
		this.#editor = editor;
	}

	resetNudge(): void {
		this.#lastNudgeAt = 0;
	}

	/**
	 * The active elements with `patch` merged into `id`. A top-level element is
	 * patched in place; a group member (selected by drilling into its group,
	 * shared `group-drill`) is found in the tree and its slide-space geometry
	 * written back into the group's space (shared `updateElementInTree`).
	 */
	#patched(id: string, patch: Partial<PptxElement>): PptxElement[] {
		const elements = this.#editor.activeElements;
		if (elements.some((element) => element.id === id)) {
			return elements.map((element) =>
				element.id === id ? ({ ...element, ...patch } as PptxElement) : element,
			);
		}
		return updateElementInTree(elements, id, patch);
	}

	patchGeometry(id: string, box: ElementBoxPatch): void {
		this.previewElement(id, box as Partial<PptxElement>);
	}

	/**
	 * Merge `patch` into `id` WITHOUT history, the dirty flag or a change event:
	 * a live frame its caller commits later as one undo step (a gesture frame, or
	 * a shade of a colour picker drag, which shared `createLiveColorInput` puts
	 * back before its one committed edit).
	 */
	previewElement(id: string, patch: Partial<PptxElement>): void {
		this.#editor.replaceActiveElements(this.#patched(id, patch));
	}

	deleteSelected(): void {
		const ids = this.#editor.selection.ids;
		if (!this.#editor.editable || ids.length === 0 || this.#editor.selectedElements.length === 0) {
			return;
		}
		this.#editor.pushHistory();
		this.#editor.replaceActiveElements(
			this.#editor.activeElements.filter((element) => !ids.includes(element.id)),
		);
		this.#editor.selection.clear();
		this.#editor.commitChange();
	}

	/** Copy every selected element, as one undo step; the id of the primary one's copy. */
	duplicateSelected(): string | null {
		if (!this.#editor.editable) {
			return null;
		}
		const elements = this.#editor.activeElements;
		const { copies, ids } = duplicateSelection(elements, this.#editor.selection.ids);
		if (copies.length === 0) {
			return null;
		}
		this.#editor.pushHistory();
		this.#editor.replaceActiveElements([...elements, ...copies]);
		this.#editor.selection.setAll(ids);
		this.#editor.commitChange();
		return this.#editor.selection.primary;
	}

	/** Replace element `id` with `elements` in place as one undoable edit (e.g. Convert to Shapes). */
	replaceElement(id: string, elements: readonly PptxElement[]): void {
		if (!this.#editor.editable || elements.length === 0) {
			return;
		}
		const next = replaceElementInList(this.#editor.activeElements, id, elements);
		if (!next) {
			return;
		}
		this.#editor.pushHistory();
		this.#editor.replaceActiveElements(next);
		this.#editor.selection.setAll(elements.map((element) => element.id));
		this.#editor.commitChange();
	}

	applyElementPatch(id: string, patch: Partial<PptxElement>): void {
		if (!this.#editor.editable || !this.#editor.elementById(id)) {
			return;
		}
		this.#editor.pushHistory();
		this.#editor.replaceActiveElements(this.#patched(id, patch));
		this.#editor.commitChange();
	}

	/**
	 * {@link applyElementPatch} for an edit made in the Format pane: the fields it
	 * changed on `id` also reach the rest of the selection that supports them,
	 * in the same undo step.
	 */
	applyFormatPatch(id: string, patch: Partial<PptxElement>, plan = planFormatFanOut): void {
		const primary = this.#editor.elementById(id);
		if (!this.#editor.editable || !primary) {
			return;
		}
		const others = plan(primary, patch, this.#editor.selectedElements);
		if (Object.keys(patch).length === 0 && others.length === 0) {
			return;
		}
		this.#editor.pushHistory();
		this.#editor.replaceActiveElements(this.#patched(id, patch));
		for (const other of others) {
			this.#editor.replaceActiveElements(this.#patched(other.id, other.patch));
		}
		this.#editor.commitChange();
	}

	patchSelected(
		build:
			| Partial<PptxElement>
			| ((
					element: PptxElement,
					snapshot?: import('ooxml-ui/pptx').InlineTextEditSnapshot,
			  ) => Partial<PptxElement>),
		scope: 'primary' | 'selection' | 'text' = 'primary',
	): void {
		const target = () => this.#editor.selectedElementId;
		if (deferWhileComposing(target, () => this.patchSelected(build, scope))) {
			return;
		}
		const id = this.#editor.selectedElementId;
		const element = this.#editor.selectedElement;
		if (!id || !element || !this.#editor.editable) {
			return;
		}
		const controller = this.#editor.inlineListController;
		const read = controller?.read();
		if (read?.kind === 'unsupported') {
			return;
		}
		const snapshot =
			read?.kind === 'supported' && read.snapshot.elementId === id ? read.snapshot : undefined;
		const current = snapshot ? elementWithDraft(element, snapshot) : element;
		let patch = typeof build === 'function' ? build(current, snapshot) : build;
		// Text in the case it has already is left as it is, but the rest of the selection may not be.
		if (!Object.keys(patch).length && scope !== 'text') {
			return;
		}
		// The text in the open editor, and only its selected part, not the text in the model.
		const live = liveTextFormatPatch(element, patch, snapshot);
		// Empty when the paragraphs it was for are gone.
		if (live !== patch && !Object.keys(live).length) {
			return;
		}
		const rebuilt = live !== patch;
		patch = live;
		if (
			snapshot &&
			hasTextProperties(current) &&
			('textStyle' in patch || 'textSegments' in patch)
		) {
			const changes = Object.fromEntries(
				Object.entries(patch.textStyle ?? {}).filter(
					([key, value]) => value !== current.textStyle?.[key as keyof TextStyle],
				),
			);
			const segments = ('textSegments' in patch ? patch.textSegments : snapshot.textSegments)?.map(
				(segment) => (rebuilt ? segment : updateTextSegmentStyle(segment, changes)),
			);
			const text = inlineListBodyText(segments);
			const draft = formattedDraft(snapshot, { ...patch, textSegments: segments });
			if (text !== snapshot.text) {
				this.#editor.cancelInlineListEdit?.();
			} else if (controller?.format(draft).kind !== 'supported') {
				return;
			}
			patch = keepFormatChange(patch, {
				...patch,
				text,
				textSegments: segments,
				...draftIndents(draft),
			} as Partial<PptxElement>);
		}
		if (scope === 'selection') {
			this.applyFormatPatch(id, patch);
		} else if (scope === 'text') {
			this.applyFormatPatch(id, patch, planTextPatchFanOut);
		} else {
			this.applyElementPatch(id, patch);
		}
	}

	insertElement(element: PptxElement): string | null {
		const current = this.#editor.currentSlideIndex;
		if (!this.#editor.editable || !this.#editor.slides[current]) {
			return null;
		}
		const withId = { ...element, id: element.id || newElementId() } as PptxElement;
		this.#editor.pushHistory();
		this.#editor.slides = appendElement(this.#editor.slides, current, withId);
		this.#editor.selection.set(withId.id);
		this.#editor.commitChange();
		return withId.id;
	}

	reorderSelected(direction: ZOrderDirection): void {
		const id = this.#editor.selectedElementId;
		if (!this.#editor.editable || !id) {
			return;
		}
		this.#editor.pushHistory();
		// Route by the element's own store, not the edit-template flag: a slide
		// element selected while template editing is on lives in the slide list.
		const owningLayer = {
			id: 'active',
			elements: this.#editor.templateOps.elementsOwning(id),
		} as never;
		const next = reorderElement([owningLayer], 0, id, direction);
		this.#editor.templateOps.replaceOwning(id, next[0].elements);
		this.#editor.commitChange();
	}

	nudgeSelected(dx: number, dy: number): void {
		const elements = this.#editor.selectedElements;
		if (elements.length === 0) {
			return;
		}
		const now = Date.now();
		if (now - this.#lastNudgeAt > NUDGE_COALESCE_MS) {
			this.#editor.pushHistory();
		}
		this.#lastNudgeAt = now;
		for (const element of elements) {
			this.patchGeometry(element.id, {
				x: element.x + dx,
				y: element.y + dy,
				width: element.width,
				height: element.height,
				rotation: element.rotation ?? 0,
			});
		}
		this.#editor.commitChange();
	}

	commitInlineText(
		id: string,
		rawText: string,
		snapshot?: import('ooxml-ui/pptx').InlineTextEditSnapshot,
	): void {
		// A group member resolves in slide space; its update goes back into the group.
		const target = this.#editor.elementById(id);
		if (!target) {
			return;
		}
		const text = this.#editor.transformCommittedText(rawText, (target as { text?: string }).text);
		this.#editor.pushHistory();
		// `a:spAutoFit`: grow/shrink the shape to the text's natural content
		// height, the way PowerPoint does. See `resolveInlineTextAutoFitHeight`
		// for why the editor DOM node is still resolvable here.
		const editorEl =
			typeof document !== 'undefined'
				? document.querySelector<HTMLElement>('[data-inline-editor]')
				: null;
		const newHeight = resolveInlineTextAutoFitHeight(target, editorEl);
		// `a:normAutofit` ("Shrink text on overflow"): recompute the font
		// scale/line-spacing reduction so the (possibly now longer or shorter)
		// text still fits the shape. Mutually exclusive with the `spAutoFit`
		// resize above (both read `autoFitMode`, only one mode is ever set).
		const shrink = resolveInlineTextNormAutofitShrink(target, editorEl);
		this.#editor.replaceActiveElements(
			this.#patched(id, {
				...remapInlineText(target, text, snapshot),
				...(newHeight !== undefined ? { height: newHeight } : {}),
				...(shrink !== 'unchanged'
					? {
							textStyle: {
								...(target as { textStyle?: TextStyle }).textStyle,
								autoFitFontScale: shrink.fontScale,
								autoFitLineSpacingReduction: shrink.lnSpcReduction,
							},
						}
					: {}),
			} as Partial<PptxElement>),
		);
		this.#editor.commitChange();
	}

	commitNotes(notes: string, notesSegments?: TextSegment[], target?: number | string): void {
		const current = notesSlideIndex(this.#editor.slides, target, this.#editor.currentSlideIndex);
		const slide = this.#editor.slides[current];
		if (
			!this.#editor.editable ||
			!slide ||
			(slide.notes === notes && notesSegments === undefined)
		) {
			return;
		}
		this.#editor.pushHistory();
		this.#editor.slides = updateSlideNotes(this.#editor.slides, current, notes, notesSegments);
		this.#editor.commitChange();
	}
}
