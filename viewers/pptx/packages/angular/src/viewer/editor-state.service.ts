/**
 * EditorStateService: signal-based editing state for the Angular viewer.
 *
 * The Angular counterpart of React's `useEditorOperations` / `useViewerState`
 * editing layer: it holds an editable copy of the slides, the current
 * selection, and an undo/redo history, and exposes element operations that
 * record a history snapshot before each mutation.
 *
 * Pure logic is delegated to `element-operations.ts` (immutable array
 * transforms) and the shared history controller (`createEditorHistoryController`,
 * adapted with `controllerSignal`); this service
 * only wires them to Angular signals. Provide it at the component level:
 * `@Component({ providers: [EditorStateService] })`.
 */

import { computed, inject, Injectable, signal, untracked } from '@angular/core';
import type { WritableSignal } from '@angular/core';
import { TranslateService } from '@ngx-translate/core';
import {
	insertSlidePaste,
	applySlidePasteTemplates,
	applyReroutedConnectors,
	buildSlideTemplateSlide,
	elementsToCopy,
	pasteCopies,
	pasteNewerCopy,
	reformatPasted,
	replaceElementsById,
	copyElementsToSystemClipboard,
	createEditorHistoryController,
	restoreTemplateHistory,
	restorableSelection,
	createRoomLayoutArtwork,
	duplicateSelection,
	groupSlidesBySection,
	pendingSlidesIntact,
	placeInsertedLayout,
	isTemplateElement,
	isTemplateElementId,
	makeCloneId,
	mergeSlidePatch,
	noteCopySource,
	pasteCopiedElements,
	pasteLayer,
	replaceElementInList,
	rerouteConnectorsForMovedElements,
	slideSpaceElement,
	remapZoomTargets,
	templateSchemeFromTheme,
} from 'ooxml-ui/pptx';
import type {
	HistorySelection,
	CollaborationHistory,
	CompatibilityWarningToast,
	LiveDeckStep,
	LiveDeckUpdate,
	PastedElement,
	PasteSpecialFormat,
	MasterViewCrudActionId,
	ProgressiveAssets,
	ProgressiveRewrite,
	SlideTemplateId,
	SlidePasteRequest,
} from 'ooxml-ui/pptx';
import { translationsEn } from 'ooxml-ui/pptx/i18n';
import {
	cloneElement,
	cloneSlide,
	cloneTemplateElementsBySlideId,
	duplicateSlide,
} from 'pptx-viewer-core';
import type { PptxElement, PptxHeaderFooter, PptxSection, PptxSlide } from 'pptx-viewer-core';

import { computeAlign, computeDistribute } from './align-distribute';
import type { AlignMode, DistributeMode } from './align-distribute';
import { controllerSignal } from './controller-signal';
import { recordLoaderTheme, restoreLoaderTheme } from './editor-history-theme';
import type { RecordedTheme } from './editor-history-theme';
import { createEditorSectionOperations } from './editor-section-operations';
import {
	bringForward,
	bringToFront,
	deleteElementsByIds,
	moveElementBy,
	resizeElement,
	sendBackward,
	sendToBack,
	setElementPosition,
	updateElementById,
} from './element-operations';
import { renderElementPngDataUrl } from './export-raster-tiles';
import { canGroupSelected, canUngroupGroup } from './group-lock-guard';
import { groupElements, ungroupElements } from './group-ops';
import { LoadContentService } from './load-content.service';
import { partitionSlides } from './template-mode';
import type { TemplateElementsBySlideId } from './template-mode';

/**
 * A complete editor snapshot recorded on the undo/redo stack: the editable
 * (template-free) deck plus the separated template store, so undoing a template
 * edit restores the template store alongside the slides, and the loader's theme,
 * so undoing a theme pick puts the theme back too.
 */
interface EditorSnapshot extends RecordedTheme {
	slides: readonly PptxSlide[];
	templateElementsBySlideId: TemplateElementsBySlideId;
	sections: readonly PptxSection[];
	headerFooter: PptxHeaderFooter;
}

/** What a paste from another file asks when it ends, some time after it was made. */
export interface EditorPasteHost {
	/** Shows what the paste left out, or why it came to nothing. */
	notify(toast: CompatibilityWarningToast): void;
	canEdit(): boolean;
	/** The slide that is shown. */
	slideIndex(): number;
	/** The element whose paste events the slide listens to, if it does. */
	root?(): HTMLElement | undefined;
	/** Whether copied elements also go to viewers in other windows, and come from there. */
	betweenWindows?(): boolean;
}

@Injectable()
export class EditorStateService {
	readonly importSlides = signal<import('ooxml-ui/pptx').ImportReusedSlides | undefined>(undefined);
	private readonly loader: LoadContentService | null = (() => {
		try {
			return inject(LoadContentService);
		} catch {
			return null;
		}
	})();
	/**
	 * Optional: `inject()` requires an active Angular injection context, which
	 * plain `new EditorStateService()` calls (used throughout this service's
	 * unit tests, deliberately bypassing TestBed for speed) do not provide.
	 * Falls back to raw dictionary keys via {@link t} when constructed outside
	 * DI, which is fine since only undo/redo action labels use it.
	 */
	private readonly translate: TranslateService | null = (() => {
		try {
			return inject(TranslateService);
		} catch {
			return null;
		}
	})();
	/** The shared undo/redo controller (one stack and one default depth for every binding). */
	private readonly history = createEditorHistoryController<EditorSnapshot>({
		restore: restoreTemplateHistory,
		selection: () => {
			const ids = this.selectedIds();
			return { slide: this.slideView?.current() ?? 0, ids, primary: ids[0] ?? null };
		},
	});
	/** The slide on screen, which Undo and Redo move with the selection. The viewer sets it. */
	slideView: { current(): number; show(index: number): void } | undefined;
	private readonly historyState = controllerSignal(this.history);
	/**
	 * Counts committed edits (recorded, undone or redone), never loads. The viewer component
	 * reports it to the host as `documentChange`.
	 */
	readonly editRevision = computed(() => this.historyState().revision);

	/** Shows a slide on the stage: the viewer's navigation, once it {@link bindSlideNavigation binds} it. */
	private showSlide: (index: number) => void = () => undefined;

	/**
	 * Wire the viewer's slide navigation (called once from its constructor), so a command that adds
	 * a slide shows it wherever it was started: the ribbon, the slide panel, the keyboard or the
	 * quick access toolbar.
	 */
	bindSlideNavigation(goTo: (index: number) => void): void {
		this.showSlide = goTo;
	}

	/** What a paste asks the viewer, once it {@link bindPasteHost binds} itself. */
	private pasteHost: EditorPasteHost | undefined;

	/** Wire the viewer's notices, slide and edit rights (called once from its constructor). */
	bindPasteHost(host: EditorPasteHost): void {
		this.pasteHost = host;
	}

	/**
	 * Apply File > Options > Advanced > "Maximum number of undos" at runtime.
	 * Trims the past stack immediately if the new limit is smaller.
	 */
	setHistoryDepth(depth: number): void {
		this.history.setMaxDepth(depth);
	}

	/**
	 * Resolve a translation. Outside an injection context (see {@link translate})
	 * falls back to the canonical English dictionary text, then the raw key.
	 */
	private t(key: string, params?: Record<string, unknown>): string {
		if (this.translate) {
			return this.translate.instant(key, params);
		}
		const fallback = translationsEn[key];
		if (fallback === undefined) {
			return key;
		}
		return params
			? fallback.replace(/\{\{(\w+)\}\}/gu, (_m, name: string) => String(params[name] ?? ''))
			: fallback;
	}

	/** Every write obeys the rules of a deck that opened before all of it had parsed. */
	private deckSlides(): WritableSignal<readonly PptxSlide[]> {
		const slides = signal<readonly PptxSlide[]>([]);
		const install = slides.set;
		slides.set = (next) => {
			const current = untracked(slides);
			install(this.loader?.acceptSlides?.(current, next) ?? next);
		};
		slides.update = (change) => slides.set(change(untracked(slides)));
		return slides;
	}

	/** The editable slide deck (a clone of the loaded presentation). */
	readonly slides = this.deckSlides();
	readonly sections = signal<readonly PptxSection[]>([]);
	readonly headerFooter = signal<PptxHeaderFooter>({});
	readonly sectionGroups = computed(() => groupSlidesBySection(this.sections(), this.slides()));
	readonly sectionOps = createEditorSectionOperations({
		sections: () => this.sections(),
		slides: () => this.slides(),
		commit: (sections, slides) => this.commitSections(sections, slides),
	});
	/** Ids of the currently selected elements (on the active slide). */
	readonly selectedIds = signal<readonly string[]>([]);
	/** Whether the deck has unsaved edits. */
	readonly dirty = signal(false);
	/** True while a Design gallery hover preview shows over the slides; collaboration waits. */
	readonly deckStyleHeld = signal(false);
	/** The real deck for that time: the room changes that one, never the previewed slides. */
	heldDeck: import('ooxml-ui/pptx').HeldDeck | undefined;
	/**
	 * When true, inherited master/layout (template) elements become interactive:
	 * selectable, draggable, deletable, and editable. When false (default) they
	 * render but are inert, so normal slide editing never disturbs the template.
	 *
	 * Note: a template element is shared by every slide inheriting the same
	 * layout/master, so editing one updates the shared part for all of them.
	 */
	readonly editTemplateMode = signal(false);
	/**
	 * Inherited master/layout (template) elements, separated out of every slide's
	 * own elements at load time and keyed by slide id. They render as a dedicated
	 * layer BEHIND the slide and are only mutated while {@link editTemplateMode} is
	 * on; {@link buildSaveSlides} re-merges them for serialization.
	 */
	readonly templateElementsBySlideId = signal<TemplateElementsBySlideId>({});

	readonly canUndo = computed(() => this.historyState().canUndo);
	readonly canRedo = computed(() => this.historyState().canRedo);
	readonly undoLabel = computed(() => this.historyState().undoLabel);
	readonly redoLabel = computed(() => this.historyState().redoLabel);

	readonly hasSelection = computed(() => this.selectedIds().length > 0);

	/**
	 * Replace the editable deck (clones the source); resets selection + history.
	 *
	 * Inherited template (master/layout) elements are PARTITIONED out of each
	 * slide here: the editable deck keeps only its own elements while the template
	 * elements move into {@link templateElementsBySlideId}, rendered as a separate
	 * layer and re-merged on save.
	 */
	setSlides(
		slides: readonly PptxSlide[],
		sections: readonly PptxSection[] = [],
		headerFooter: PptxHeaderFooter = this.loader?.headerFooter() ?? {},
	): void {
		const partitioned = partitionSlides(slides.map(cloneSlide));
		this.slides.set(partitioned.slides);
		this.templateElementsBySlideId.set(partitioned.templateElementsBySlideId);
		this.sections.set(structuredClone(sections));
		this.headerFooter.set(structuredClone(headerFooter));
		this.selectedIds.set([]);
		this.history.clear();
		this.dirty.set(false);
	}

	/**
	 * Slides of a deck that opened early arrived: bring the edited slides and every undo and redo
	 * state up to date. No undo step, and the dirty flag keeps what the user made of it. With
	 * `whole` the load has finished, and the theme and masters it delivered come too. Sections and
	 * header and footer came when the deck opened, and may have been edited since.
	 */
	absorbArrival(rewrite: ProgressiveRewrite, assets: ProgressiveAssets, whole: boolean): void {
		const copies = cloneTemplateElementsBySlideId(assets.templates);
		// Without the package: the arrival leaves it as it is, and a handler cannot be cloned.
		const recorded = whole && this.loader ? recordLoaderTheme(this.loader) : undefined;
		const { masterPackage: _package, ...parts } = recorded ?? {};
		this.history.rewrite((snapshot) => ({
			...snapshot,
			...structuredClone(parts),
			slides: rewrite(snapshot.slides, true),
			templateElementsBySlideId: { ...snapshot.templateElementsBySlideId, ...copies },
		}));
		this.slides.set(rewrite(this.slides()));
		this.templateElementsBySlideId.update((templates) => ({ ...templates, ...assets.templates }));
	}

	/** Bring every undo and redo state to another state of the file; no undo step of its own. */
	rewriteHistory(map: (step: LiveDeckStep) => LiveDeckStep): void {
		this.history.rewrite((snapshot) => {
			const { templateElementsBySlideId, ...parts } = snapshot;
			const step = { ...parts, templates: templateElementsBySlideId } as LiveDeckStep;
			const next = map(step);
			if (next === step) {
				return snapshot;
			}
			const { templates, ...rewritten } = next;
			return { ...rewritten, templateElementsBySlideId: templates } as EditorSnapshot;
		});
	}

	/**
	 * Others changed the open file: show it, with this person's own edits. No undo step, and the
	 * undo steps come along, so none of them takes back what others wrote.
	 */
	adoptVersion(update: LiveDeckUpdate): void {
		const { fields } = update;
		this.rewriteHistory(update.step);
		this.slides.set(fields.slides);
		this.templateElementsBySlideId.set(fields.templates);
		this.sections.set(fields.sections);
		this.headerFooter.set(fields.headerFooter);
		const selected = this.selectedIds();
		const kept = selected.filter(update.hasElement);
		if (kept.length < selected.length) {
			this.selectedIds.set(kept);
		}
	}

	/** Current editable (template-free) slides as a fresh (cloned) array. */
	snapshot(): readonly PptxSlide[] {
		return this.slides().map(cloneSlide);
	}

	/**
	 * Replace the whole deck with pre-computed slides (e.g. a find/replace
	 * result) as a single undoable history entry. Unlike {@link setSlides} this
	 * preserves history and selection.
	 */
	applyReplacement(
		newSlides: readonly PptxSlide[],
		label = this.t('pptx.undoAction.replace'),
	): void {
		if (this.refused(newSlides)) {
			return;
		}
		this.history.record(this.captureSnapshot(), label);
		this.slides.set(newSlides.map(cloneSlide));
		this.dirty.set(true);
	}

	/**
	 * Whether `next` reached a slide that has not parsed yet. The setter refuses it with a notice,
	 * so it is no undo step, and Redo stays.
	 */
	private refused(next: readonly PptxSlide[]): boolean {
		if (pendingSlidesIntact(next)) {
			return false;
		}
		this.slides.set(next);
		return true;
	}

	private async hydrateInsertedSlideLayout(index: number, id: string, path: string): Promise<void> {
		const handler = this.loader?.getHandler();
		const placed = this.slides()[index];
		if (!handler || placed?.id !== id) {
			return;
		}
		const updated = await handler
			.applyLayoutToSlide(index, path, [...this.slides()])
			.catch(() => null);
		if (!updated || updated.id !== id) {
			return;
		}
		const artwork = await handler.getTemplateElementsForSlide(id).catch(() => []);
		// The new slide is found by id, not at `index`: a collaborator's change
		// meanwhile rebuilds every slide object and can move it. An edit made to the new slide while
		// its layout loaded stays; it takes only the artwork.
		const { slides, completion } = placeInsertedLayout([...this.slides()], placed, updated);
		if (completion === 'none') {
			return;
		}
		if (completion === 'replace') {
			this.slides.set(slides);
		}
		this.templateElementsBySlideId.set({ ...this.templateElementsBySlideId(), [id]: artwork });
	}

	/**
	 * Apply a remote collaborator's slide set (already template-free, as broadcast
	 * over the CRDT) to the editable deck. Selection, history, and this peer's own
	 * separated template store are left untouched; remote edits are not local undo
	 * steps.
	 */
	applyRemoteSlides(slides: readonly PptxSlide[]): void {
		const next = slides.map(cloneSlide);
		this.roomLayouts.roomChanging(this.committedSlides());
		if (this.heldDeck) {
			this.heldDeck.adopt({ slides: next });
		} else {
			this.slides.set(next);
		}
		this.dirty.set(true);
		this.roomLayouts.roomChanged();
	}

	/** Reads the pictures of a layout that a co-author gave a slide. */
	private readonly roomLayouts = createRoomLayoutArtwork({
		getHandler: () => this.loader?.getHandler(),
		getSlides: () => this.committedSlides(),
		getTemplateElements: () =>
			this.heldDeck?.templateElementsBySlideId ?? this.templateElementsBySlideId(),
		updateTemplateElements: (update) => {
			if (this.heldDeck) {
				const map = update(this.heldDeck.templateElementsBySlideId);
				this.heldDeck.adopt({ templateElementsBySlideId: map });
			} else {
				this.templateElementsBySlideId.set(update(this.templateElementsBySlideId()));
			}
		},
	});

	/** The slides the document really holds: not what a Design gallery hover preview shows. */
	committedSlides(): readonly PptxSlide[] {
		return this.heldDeck?.slides ?? this.slides();
	}

	// ── Snapshot (deck + template store) ─────────────────────────────────────

	/** Capture the current deck + template store as one undo/redo snapshot. */
	private captureSnapshot(): EditorSnapshot {
		return {
			slides: this.slides().map(cloneSlide),
			templateElementsBySlideId: cloneTemplateElementsBySlideId(this.templateElementsBySlideId()),
			sections: structuredClone(this.sections()),
			headerFooter: structuredClone(this.headerFooter()),
			...recordLoaderTheme(this.loader),
		};
	}

	/** Restore both the deck and the template store from a snapshot. */
	private restoreSnapshot(snapshot: EditorSnapshot): void {
		this.slides.set(snapshot.slides);
		this.templateElementsBySlideId.set(snapshot.templateElementsBySlideId);
		this.sections.set(snapshot.sections);
		this.headerFooter.set(snapshot.headerFooter);
		this.loader?.headerFooter.set(structuredClone(snapshot.headerFooter));
	}

	/** Replace presentation-level header/footer settings as one undoable edit. */
	updateHeaderFooter(next: PptxHeaderFooter): void {
		this.history.record(this.captureSnapshot(), this.t('pptx.headerFooter.title'));
		const value = structuredClone(next);
		this.headerFooter.set(value);
		this.loader?.headerFooter.set(structuredClone(value));
		this.dirty.set(true);
	}

	/** The template (master/layout) elements separated out of a slide, by id. */
	private templatesForSlide(slideId: string): readonly PptxElement[] {
		return this.templateElementsBySlideId()[slideId] ?? [];
	}

	/** Replace a slide's template-element list (drops the entry when empty). */
	private writeTemplatesForSlide(slideId: string, elements: readonly PptxElement[]): void {
		const next: TemplateElementsBySlideId = { ...this.templateElementsBySlideId() };
		if (elements.length > 0) {
			next[slideId] = [...elements];
		} else {
			delete next[slideId];
		}
		this.templateElementsBySlideId.set(next);
	}

	/** Toggle whether inherited template (master/layout) elements are editable. */
	setEditTemplateMode(mode: boolean): void {
		this.editTemplateMode.set(mode);
	}

	// ── Selection ───────────────────────────────────────────────────────────

	select(ids: readonly string[]): void {
		this.selectedIds.set([...ids]);
	}

	toggleSelect(id: string, additive: boolean): void {
		const current = this.selectedIds();
		if (!additive) {
			this.selectedIds.set(current.includes(id) && current.length === 1 ? [] : [id]);
			return;
		}
		this.selectedIds.set(current.includes(id) ? current.filter((x) => x !== id) : [...current, id]);
	}

	clearSelection(): void {
		this.selectedIds.set([]);
	}

	/** Select every element on a slide. */
	selectAll(slideIndex: number): void {
		const slide = this.slides()[slideIndex];
		if (slide) {
			this.selectedIds.set(slide.elements.map((el) => el.id));
		}
	}

	isSelected(id: string): boolean {
		return this.selectedIds().includes(id);
	}

	// ── Element operations (each records a history snapshot) ─────────────────

	moveSelectedBy(slideIndex: number, dx: number, dy: number): void {
		const ids = this.selectedIds();
		if (ids.length === 0) {
			return;
		}
		this.commit(this.t('pptx.undoAction.move'), slideIndex, (els) =>
			ids.reduce<PptxElement[]>((acc, id) => moveElementBy(acc, id, dx, dy), [...els]),
		);
	}

	setPosition(slideIndex: number, id: string, x: number, y: number): void {
		this.commit(this.t('pptx.undoAction.move'), slideIndex, (els) =>
			setElementPosition(els, id, x, y),
		);
	}

	resize(slideIndex: number, id: string, width: number, height: number): void {
		this.commit(this.t('pptx.undoAction.resize'), slideIndex, (els) =>
			resizeElement(els, id, width, height),
		);
	}

	updateElement(slideIndex: number, id: string, patch: Partial<PptxElement>): void {
		this.commit(this.t('pptx.undoAction.edit'), slideIndex, (els) =>
			updateElementById(els, id, patch),
		);
	}

	/** Patch several elements of one slide as a single undo step (a multi-selection edit). */
	updateElements(
		slideIndex: number,
		entries: readonly { readonly id: string; readonly patch: Partial<PptxElement> }[],
	): void {
		if (entries.length === 0) {
			return;
		}
		this.commit(this.t('pptx.undoAction.edit'), slideIndex, (els) =>
			entries.reduce<PptxElement[]>(
				(acc, entry) => updateElementById(acc, entry.id, entry.patch),
				[...els],
			),
		);
	}

	replaceElement(slideIndex: number, id: string, elements: readonly PptxElement[]): void {
		if (elements.length === 0) {
			return;
		}
		this.commit(this.t('pptx.undoAction.edit'), slideIndex, (els) => [
			...(replaceElementInList(els, id, elements) ?? els),
		]);
		this.selectedIds.set(elements.map((element) => element.id));
	}

	/** Put `elements` on the slide in place of its own ones, as one undo step. */
	replaceSlideElements(slideId: string, elements: readonly PptxElement[]): void {
		const index = this.slides().findIndex((slide) => slide.id === slideId);
		const isDone = this.commit(this.t('pptx.undoAction.edit'), index, (all) => [
			...all.filter((element) => isTemplateElement(element)),
			...elements,
		]);
		if (isDone) {
			this.selectedIds.set([]);
		}
	}

	deleteSelected(slideIndex: number): void {
		const ids = this.selectedIds();
		if (ids.length === 0) {
			return;
		}
		const slide = this.slides()[slideIndex];
		// A selection can outlive its element (Delete All Ink, a peer): that is no undo step.
		if (
			slide &&
			[...this.templatesForSlide(slide.id), ...slide.elements].some(({ id }) => ids.includes(id))
		) {
			this.commit(this.t('pptx.undoAction.delete'), slideIndex, (els) =>
				deleteElementsByIds(els, ids),
			);
		}
		this.selectedIds.set([]);
	}

	duplicateSelected(slideIndex: number): void {
		const slide = this.slides()[slideIndex];
		if (!slide) {
			return;
		}
		// Together, so that a connector follows the shapes copied with it.
		const { copies, ids } = duplicateSelection(
			[...this.templatesForSlide(slide.id), ...slide.elements],
			this.selectedIds(),
		);
		if (copies.length === 0) {
			return;
		}
		this.commit(this.t('pptx.undoAction.duplicate'), slideIndex, (els) => [...els, ...copies]);
		this.selectedIds.set(ids);
	}

	bringSelectedToFront(slideIndex: number): void {
		this.zOrder(slideIndex, this.t('pptx.undoAction.bringToFront'), bringToFront);
	}
	sendSelectedToBack(slideIndex: number): void {
		this.zOrder(slideIndex, this.t('pptx.undoAction.sendToBack'), sendToBack);
	}
	bringSelectedForward(slideIndex: number): void {
		this.zOrder(slideIndex, this.t('pptx.undoAction.bringForward'), bringForward);
	}
	sendSelectedBackward(slideIndex: number): void {
		this.zOrder(slideIndex, this.t('pptx.undoAction.sendBackward'), sendBackward);
	}

	// ── Interactive transform (drag / resize: one history entry per gesture) ──

	/** Record a single history snapshot at the start of a drag/resize gesture. */
	beginTransform(label: string): void {
		this.history.record(this.captureSnapshot(), label);
		this.dirty.set(true);
	}

	/**
	 * Apply a live transform during a gesture WITHOUT recording history (the
	 * gesture's snapshot was taken in {@link beginTransform}). Accepts any subset
	 * of x/y/width/height (plus a picture's crop insets, for crop mode's live
	 * handle drags). Routes by id: template (master/layout) elements mutate
	 * the template store, normal elements mutate the slide.
	 */
	applyTransform(
		slideIndex: number,
		id: string,
		box: {
			x?: number;
			y?: number;
			width?: number;
			height?: number;
			rotation?: number;
			cropLeft?: number;
			cropTop?: number;
			cropRight?: number;
			cropBottom?: number;
		},
	): void {
		this.previewElement(slideIndex, id, box as Partial<PptxElement>);
	}

	/**
	 * The element `id` on a slide as the deck holds it now: a template element
	 * from the template store, a group member in slide space. What a live edit
	 * (a colour picker drag) rebases on, rather than the element a component
	 * was last rendered with.
	 */
	elementById(slideIndex: number, id: string): PptxElement | undefined {
		const target = this.slides()[slideIndex];
		if (!target) {
			return undefined;
		}
		return isTemplateElementId(id)
			? this.templatesForSlide(target.id).find((el) => el.id === id)
			: (slideSpaceElement(target.elements, id) ?? undefined);
	}

	/**
	 * Merge `patch` into an element WITHOUT recording history or marking the
	 * deck dirty: a live frame the caller commits later as one undo step (a
	 * gesture frame, or a shade of a colour picker drag, which shared
	 * `createLiveColorInput` puts back before its one committed edit). Routes by
	 * id like {@link applyTransform}.
	 */
	previewElement(slideIndex: number, id: string, patch: Partial<PptxElement>): void {
		const slides = this.slides();
		const target = slides[slideIndex];
		if (!target) {
			return;
		}
		if (isTemplateElementId(id)) {
			this.writeTemplatesForSlide(
				target.id,
				updateElementById(this.templatesForSlide(target.id), id, patch),
			);
			return;
		}
		this.slides.set(
			slides.map((slide, i) =>
				i === slideIndex
					? { ...slide, elements: updateElementById(slide.elements, id, patch) }
					: slide,
			),
		);
	}

	/**
	 * Recompute the endpoints of every connector bound to one of `movedIds` and
	 * write them back, WITHOUT recording history.
	 *
	 * Called at the end of a drag/resize gesture, whose single history snapshot
	 * was already taken by {@link beginTransform}; routing this through `commit()`
	 * instead would push a second, spurious undo step so undoing a move would
	 * take two presses. Both shared helpers no-op on empty input, and
	 * `applyReroutedConnectors` returns the same array reference when there is
	 * nothing to apply, so calling this unconditionally at every gesture end is
	 * free.
	 */
	rerouteConnectors(slideIndex: number, movedIds: Iterable<string>): void {
		const slides = this.slides();
		const target = slides[slideIndex];
		if (!target) {
			return;
		}
		const elements = [...target.elements];
		const rerouted = rerouteConnectorsForMovedElements(elements, new Set(movedIds));
		if (rerouted.length === 0) {
			return;
		}
		const next = applyReroutedConnectors(elements, rerouted);
		this.slides.set(
			slides.map((slide, i) => (i === slideIndex ? { ...slide, elements: next } : slide)),
		);
	}

	/**
	 * Set one `a:avLst` adjustment guide on an element during a live
	 * shape-adjustment drag. Non-history for the same reason as
	 * {@link applyTransform}: the gesture's snapshot was taken at its start.
	 *
	 * Merges into any existing `shapeAdjustments` rather than replacing the map,
	 * so a multi-parameter geometry does not lose its other guides to a drag of
	 * one handle.
	 */
	applyShapeAdjustment(slideIndex: number, id: string, key: string, value: number): void {
		this.applyShapeAdjustments(slideIndex, id, { [key]: value });
	}

	/**
	 * Merge a whole `a:avLst` patch. A callout's single diamond drives two
	 * guides, so the drag emits a MAP rather than one key/value pair.
	 */
	applyShapeAdjustments(slideIndex: number, id: string, adjustments: Record<string, number>): void {
		const target = this.slides()[slideIndex];
		if (!target) {
			return;
		}
		// A group member (selected by drilling into its group) is found in the tree.
		const current = (
			isTemplateElementId(id)
				? this.templatesForSlide(target.id).find((el) => el.id === id)
				: (slideSpaceElement(target.elements, id) ?? undefined)
		) as { shapeAdjustments?: Record<string, number> } | undefined;
		if (!current) {
			return;
		}
		const patch = {
			shapeAdjustments: { ...(current.shapeAdjustments ?? {}), ...adjustments },
		} as Partial<PptxElement>;
		if (isTemplateElementId(id)) {
			this.writeTemplatesForSlide(
				target.id,
				updateElementById(this.templatesForSlide(target.id), id, patch),
			);
			return;
		}
		this.slides.set(
			this.slides().map((slide, i) =>
				i === slideIndex
					? { ...slide, elements: updateElementById(slide.elements, id, patch) }
					: slide,
			),
		);
	}

	/**
	 * Commit a connector whose endpoint was re-bound (or unbound) on canvas.
	 *
	 * The WHOLE element is written, not a patch: a DETACHED end has had its
	 * `a:stCxn` / `a:endCxn` key deleted, and merging only the surviving keys
	 * would leave the stale binding behind and the connector would keep chasing
	 * a shape it no longer touches. Takes a history entry, because unlike the
	 * live drag branches this fires once, on release.
	 */
	applyConnectorEndpoint(slideIndex: number, id: string, element: PptxElement): void {
		const target = this.slides()[slideIndex];
		if (!target) {
			return;
		}
		this.beginTransform(this.t('pptx.undoAction.edit'));
		this.slides.set(
			this.slides().map((slide, i) =>
				i === slideIndex
					? { ...slide, elements: slide.elements.map((el) => (el.id === id ? element : el)) }
					: slide,
			),
		);
		this.dirty.set(true);
	}

	// ── Undo / redo ──────────────────────────────────────────────────────────

	undo(): void {
		const current = this.captureSnapshot();
		const result = this.history.undo(current);
		if (result) {
			restoreLoaderTheme(this.loader, current, result.snapshot);
			this.restoreSnapshot(result.snapshot);
			this.dirty.set(true);
			this.showSelection(result.selection);
		}
	}

	redo(): void {
		const current = this.captureSnapshot();
		const result = this.history.redo(current);
		if (result) {
			restoreLoaderTheme(this.loader, current, result.snapshot);
			this.restoreSnapshot(result.snapshot);
			this.dirty.set(true);
			this.showSelection(result.selection);
		}
	}

	/** Show the slide an undone or redone step was made on, with its selection. */
	private showSelection(selection: HistorySelection | undefined): void {
		const shown =
			selection && restorableSelection(selection, this.slides(), this.templateElementsBySlideId());
		if (shown) {
			this.slideView?.show(shown.slide);
		}
		this.selectedIds.set(shown?.ids ?? []);
	}

	/** The undo step of a Slide Master view command, recorded before its result is adopted. */
	recordMasterCommand(id: MasterViewCrudActionId): void {
		this.history.record(this.captureSnapshot(), this.t(`pptx.masterView.${id}`));
	}

	/** A picked command waits for its code; Undo takes it back. Returns what ends the wait. */
	holdPending(cancel: () => void): () => void {
		return this.history.holdPending(cancel);
	}

	/** Route Undo and Redo through a room's history while attached (returns the detach). */
	attachCollaboration(history: CollaborationHistory | null): () => void {
		return this.history.attachCollaboration(history);
	}

	/** Say whether a master view is open: a room's history is off there. */
	setMasterView(open: boolean): void {
		this.history.setMasterView(open);
	}

	// ── Align / distribute (multi-selection) ─────────────────────────────────

	/**
	 * Align the selected elements (one history entry): two or more against their
	 * shared bounds, a lone element against the slide, as in PowerPoint.
	 */
	alignSelected(slideIndex: number, mode: AlignMode): void {
		const slideSize = this.loader?.canvasSize();
		this.applyPositionMap(slideIndex, this.t('pptx.undoAction.align', { mode }), (boxes) =>
			computeAlign(boxes, mode, { slideSize }),
		);
	}

	/** Evenly distribute the selected elements along an axis (one history entry). */
	distributeSelected(slideIndex: number, mode: DistributeMode): void {
		this.applyPositionMap(slideIndex, this.t('pptx.undoAction.distribute'), (boxes) =>
			computeDistribute(boxes, mode),
		);
	}

	private applyPositionMap(
		slideIndex: number,
		label: string,
		compute: (
			boxes: { id: string; x: number; y: number; width: number; height: number }[],
		) => Map<string, { x?: number; y?: number }>,
	): void {
		const ids = new Set(this.selectedIds());
		const slide = this.slides()[slideIndex];
		if (!slide) {
			return;
		}
		const boxes = slide.elements
			.filter((el) => ids.has(el.id))
			.map((el) => ({ id: el.id, x: el.x, y: el.y, width: el.width, height: el.height }));
		const map = compute(boxes);
		if (map.size === 0) {
			return;
		}
		this.history.record(this.captureSnapshot(), label);
		this.slides.set(
			this.slides().map((s, i) =>
				i === slideIndex
					? {
							...s,
							elements: s.elements.map((el) => {
								const pos = map.get(el.id);
								return pos ? { ...el, x: pos.x ?? el.x, y: pos.y ?? el.y } : el;
							}),
						}
					: s,
			),
		);
		this.dirty.set(true);
	}

	// ── Group / ungroup ──────────────────────────────────────────────────────

	/** Group the selected elements into a single group element. */
	groupSelected(slideIndex: number): void {
		const ids = this.selectedIds();
		if (ids.length < 2) {
			return;
		}
		const slides = this.slides();
		const slide = slides[slideIndex];
		if (!slide) {
			return;
		}
		// G10: a:spLocks/@noGrouping rejects the whole attempt if it involves a
		// locked shape, not just that one shape.
		if (!canGroupSelected(slide.elements, ids)) {
			return;
		}
		const { elements, groupId } = groupElements(slide.elements, ids, this.newId());
		if (!groupId) {
			return;
		}
		this.history.record(this.captureSnapshot(), this.t('pptx.undoAction.group'));
		this.slides.set(slides.map((s, i) => (i === slideIndex ? { ...s, elements } : s)));
		this.selectedIds.set([groupId]);
		this.dirty.set(true);
	}

	/** Ungroup the single selected group back into its children. */
	ungroupSelected(slideIndex: number): void {
		const ids = this.selectedIds();
		if (ids.length !== 1) {
			return;
		}
		const slides = this.slides();
		const slide = slides[slideIndex];
		if (!slide) {
			return;
		}
		const group = slide.elements.find((el) => el.id === ids[0]);
		if (!group || group.type !== 'group') {
			return;
		}
		// G10: a:grpSpLocks/@noGrouping forbids ungrouping this specific group.
		if (!canUngroupGroup(group)) {
			return;
		}
		// A template group's children must keep a template id prefix or later
		// edits route to the slide store and are lost on save; the shared op
		// applies the same rule to a promoted NESTED group's descendants.
		const intoTemplate = isTemplateElementId(group.id);
		const childIds = (group.children ?? []).map((child) =>
			intoTemplate ? makeCloneId(true, child.id || group.id) : this.newId(),
		);
		const { elements, childIds: used } = ungroupElements(slide.elements, ids[0], childIds, {
			intoTemplate,
		});
		this.history.record(this.captureSnapshot(), this.t('pptx.undoAction.ungroup'));
		this.slides.set(slides.map((s, i) => (i === slideIndex ? { ...s, elements } : s)));
		this.selectedIds.set(used);
		this.dirty.set(true);
	}

	// ── Clipboard ──────────────────────────────────────────────────────────────

	private clipboard: readonly PptxElement[] = [];
	/** Whether the clipboard holds copied elements (enables paste). */
	readonly hasClipboard = signal(false);

	// ── Paste Special / Paste Options ──────────────────────────────────────
	/** Ctrl/Cmd+Alt+V dialog visibility. */
	readonly isPasteSpecialDialogOpen = signal(false);
	/** The Paste Options toolbar's target: the elements a normal paste just inserted. */
	readonly pasteOptionsToolbar = signal<PastedElement[] | null>(null);

	/** Copy the selected elements to the in-memory clipboard. */
	copySelected(slideIndex: number): void {
		const slide = this.slides()[slideIndex];
		if (!slide) {
			return;
		}
		const active = this.editTemplateMode() ? this.templatesForSlide(slide.id) : slide.elements;
		const picked = elementsToCopy(active, this.selectedIds());
		if (picked.length === 0) {
			return;
		}
		this.clipboard = picked.map(cloneElement);
		noteCopySource(this.clipboard, this.loader?.getHandler?.(), this.loader?.tableStyleMap?.());
		this.hasClipboard.set(true);
		// Other applications get a picture of the selection and its text (best effort).
		void copyElementsToSystemClipboard({
			elements: this.clipboard,
			betweenWindows: this.pasteHost?.betweenWindows?.() === true,
			rasterize: (node) => renderElementPngDataUrl(node, 2).catch(() => null),
		});
	}

	/** Copy then delete the selected elements. */
	cutSelected(slideIndex: number): void {
		this.copySelected(slideIndex);
		this.deleteSelected(slideIndex);
	}

	/**
	 * Paste clipboard elements onto a slide (offset + fresh ids) and select them. With nothing copied
	 * in the viewer, or something newer elsewhere, that is read from the system clipboard and pasted.
	 */
	paste(slideIndex: number): void {
		const viewer = this.pasteHost;
		const pasteOwn = (): void => void this.pasteWithFormat(slideIndex, 'keep-source-formatting');
		const isTaken =
			viewer?.canEdit() &&
			pasteNewerCopy(viewer.root?.(), this.clipboard, pasteOwn, (toast) => viewer.notify(toast));
		if (!isTaken) {
			pasteOwn();
		}
	}

	/** Put elements that were copied in another window on the clipboard, and paste them. */
	pasteReceived(slideIndex: number, elements: readonly PptxElement[]): void {
		this.clipboard = elements;
		this.hasClipboard.set(true);
		this.pasteWithFormat(slideIndex, 'keep-source-formatting');
	}

	/** Paste what another window copied, while the host allows it. */
	elementPaste(): ((elements: readonly PptxElement[]) => void) | undefined {
		const viewer = this.pasteHost;
		return viewer?.betweenWindows?.()
			? (elements) => this.pasteReceived(viewer.slideIndex(), elements)
			: undefined;
	}

	/**
	 * Paste Special (Ctrl+Alt+V) / the dialog's OK: paste the clipboard with one
	 * of the four PowerPoint formats already applied, and hand back each
	 * inserted element's id alongside its own pristine "Keep Source Formatting"
	 * clone, so the Paste Options toolbar can re-derive from it non-cumulatively.
	 * Elements copied in another file have to become part of this one first
	 * (shared `pasteCopiedElements`): the result is empty then, and only `done`
	 * gets the entries.
	 */
	pasteWithFormat(
		slideIndex: number,
		format: PasteSpecialFormat,
		done?: (entries: PastedElement[]) => void,
	): PastedElement[] {
		const slideId = this.slides()[slideIndex]?.id;
		if (slideId === undefined) {
			return [];
		}
		let entries: PastedElement[] = [];
		const viewer = this.pasteHost;
		const layer = (): string | undefined => pasteLayer(null, this.editTemplateMode());
		void pasteCopiedElements(
			{
				elements: () => this.clipboard,
				deck: () => this.loader?.getHandler?.(),
				slides: () => this.slides(),
				target: () => {
					const shown = viewer ? this.slides()[viewer.slideIndex()]?.id : slideId;
					return shown !== undefined && viewer?.canEdit() !== false
						? { slideId: shown, layer: layer() }
						: undefined;
				},
				replace: (elements) => (this.clipboard = elements),
				notify: (toast) => viewer?.notify(toast),
				tableStyles: () => this.loader?.tableStyleMap?.(),
				setTableStyles: (styles) => this.loader?.changeTableStyles(styles),
				paste: (elements, elsewhere) => {
					const isShown = elsewhere === undefined;
					entries = this.insertCopies(slideId, elements, format, isShown);
					if (isShown && entries.length > 0) {
						done?.(entries);
					}
				},
			},
			{ slideId, layer: layer() },
		);
		return entries;
	}

	private insertCopies(
		slideId: string,
		elements: readonly PptxElement[],
		format: PasteSpecialFormat,
		isShown: boolean,
	): PastedElement[] {
		const slideIndex = this.slides().findIndex(({ id }) => id === slideId);
		if (slideIndex < 0) {
			return [];
		}
		const intoTemplate = this.editTemplateMode();
		// A picture is rasterized from the mounted clone by the caller.
		const { inserted: additions, pasted: entries } = pasteCopies(elements, format, {
			intoTemplate,
		});
		const landed = this.commit(this.t('pptx.undoAction.paste'), slideIndex, (elements) => [
			...elements,
			...additions,
		]);
		if (!landed) {
			return [];
		}
		if (isShown) {
			this.selectedIds.set(additions.map((el) => el.id));
			this.pasteOptionsToolbar.set(entries);
		}
		return entries;
	}

	/**
	 * Re-derive already-pasted elements (the Paste Options toolbar) from their
	 * own pristine source clones. Non-cumulative: every choice starts over from
	 * the clone `pasteWithFormat` returned, matching PowerPoint's own toolbar.
	 * "Picture" is handled by the caller (it needs a DOM rasterize step this
	 * service does not perform) via `replaceElements`.
	 */
	reformatPasted(
		slideIndex: number,
		entries: readonly PastedElement[],
		format: Exclude<PasteSpecialFormat, 'picture'>,
	): void {
		this.replaceElements(slideIndex, reformatPasted(entries, format));
	}

	/** Replace elements by id in one undo step, e.g. after rasterizing them to pictures. */
	replaceElements(slideIndex: number, next: readonly PptxElement[]): void {
		const slide = this.slides()[slideIndex];
		const current = slide ? [...this.templatesForSlide(slide.id), ...slide.elements] : [];
		if (current.some(({ id }) => next.some((element) => element.id === id))) {
			this.commit(this.t('pptx.undoAction.paste'), slideIndex, (els) =>
				replaceElementsById([...els], next),
			);
		}
	}

	// ── Element insertion ────────────────────────────────────────────────────

	/** Append a new element to a slide (records history) and select it. */
	addElement(slideIndex: number, element: PptxElement): string | undefined {
		const slides = this.slides();
		if (!slides[slideIndex]) {
			return;
		}
		const withId: PptxElement = { ...element, id: element.id || this.newId() };
		const next = slides.map((slide, i) =>
			i === slideIndex ? { ...slide, elements: [...slide.elements, withId] } : slide,
		);
		if (this.refused(next)) {
			return;
		}
		this.history.record(this.captureSnapshot(), this.t('pptx.undoAction.insert'));
		this.slides.set(next);
		this.selectedIds.set([withId.id]);
		this.dirty.set(true);
		return withId.id;
	}

	// ── Slide operations ─────────────────────────────────────────────────────

	/** Patch slide-level properties (background, notes, …); one history entry. */
	updateSlide(slideIndex: number, patch: Partial<PptxSlide>): void {
		const slides = this.slides();
		if (!slides[slideIndex]) {
			return;
		}
		const next = slides.map((s, i) => (i === slideIndex ? mergeSlidePatch(s, patch) : s));
		if (this.refused(next)) {
			return;
		}
		this.history.record(this.captureSnapshot(), this.t('pptx.undoAction.slideProperties'));
		this.slides.set(next);
		this.dirty.set(true);
	}

	/**
	 * Insert a blank slide after `afterIndex` and show it, as PowerPoint does (records history).
	 *
	 * @param layoutPath - Package path of the slide layout the new slide should
	 *   inherit from, as offered by the Home tab's "New Slide" split button.
	 *   Omitted for a plain blank slide, which is what the button itself does.
	 */
	addSlide(afterIndex: number, layoutPath?: string): void {
		const slides = this.slides();
		this.history.record(this.captureSnapshot(), this.t('pptx.undoAction.addSlide'));
		const id = this.newId();
		const blank = {
			id,
			rId: id,
			slideNumber: 0,
			elements: [],
			...(layoutPath ? { layoutPath } : {}),
		} as PptxSlide;
		const index = Math.min(afterIndex + 1, slides.length);
		const next = [...slides];
		next.splice(index, 0, blank);
		this.slides.set(this.renumber(next));
		this.selectedIds.set([]);
		this.dirty.set(true);
		this.showSlide(index);
		if (layoutPath) {
			void this.hydrateInsertedSlideLayout(index, id, layoutPath);
		}
	}

	/**
	 * Re-map the slide at `index` onto `layoutPath`, keeping its content.
	 *
	 * Core moves the slide's placeholders onto the target layout's geometry and
	 * rewrites the layout relationship, so this replaces one slide rather than
	 * adding one. Does nothing without a loaded deck, since the operation reads
	 * the target layout out of the package.
	 *
	 * @param index - Index of the slide to re-map.
	 * @param layoutPath - Package path of the target layout.
	 */
	async applyLayout(index: number, layoutPath: string): Promise<void> {
		const handler = this.loader?.getHandler();
		const slides = this.slides();
		const target = slides[index];
		if (!handler || !target) {
			return;
		}
		const updated = await handler
			.applyLayoutToSlide(index, layoutPath, [...slides])
			.catch(() => null);
		if (!updated || this.slides()[index]?.id !== target.id) {
			return;
		}
		const templateElements = await handler.getTemplateElementsForSlide(updated.id).catch(() => []);
		const currentSlides = this.slides();
		if (currentSlides[index]?.id !== target.id) {
			return;
		}
		const next = currentSlides.map((slide, i) => (i === index ? updated : slide));
		if (this.refused(next)) {
			return;
		}
		this.history.record(this.captureSnapshot(), this.t('pptx.master.layout'));
		this.slides.set(next);
		this.templateElementsBySlideId.set({
			...this.templateElementsBySlideId(),
			[updated.id]: templateElements,
		});
		this.dirty.set(true);
	}

	/**
	 * Insert a pre-designed template slide after `afterIndex` (records history).
	 *
	 * The slide is built by the shared catalogue (`buildSlideTemplateSlide`) on
	 * the loaded deck's canvas size and theme scheme, so inserted content matches
	 * the deck's look; without a loaded deck it falls back to the standard
	 * 1280x720 canvas and the Office default scheme.
	 */
	insertSlideFromTemplate(afterIndex: number, templateId: SlideTemplateId): void {
		const slides = this.slides();
		this.history.record(this.captureSnapshot(), this.t('pptx.undoAction.insertTemplateSlide'));
		const canvas = this.loader?.canvasSize();
		const draft = buildSlideTemplateSlide(templateId, this.newId(), 0, {
			...(canvas ? { slideWidth: canvas.width, slideHeight: canvas.height } : {}),
			scheme: templateSchemeFromTheme(this.loader?.theme()?.colorScheme),
		});
		const next = [...slides];
		next.splice(Math.min(afterIndex + 1, next.length), 0, draft);
		this.slides.set(this.renumber(next));
		this.selectedIds.set([]);
		this.dirty.set(true);
	}

	/** Delete a slide (keeps at least one; records history). */
	deleteSlide(index: number): void {
		const slides = this.slides();
		if (slides.length <= 1 || !slides[index]) {
			return;
		}
		this.history.record(this.captureSnapshot(), this.t('pptx.undoAction.deleteSlide'));
		this.slides.set(this.renumber(slides.filter((_, i) => i !== index)));
		this.selectedIds.set([]);
		this.dirty.set(true);
	}

	/** Duplicate a slide, inserting the copy after it (records history). */
	pasteSlides(request: SlidePasteRequest): void {
		if (!request.copies.length) {
			return;
		}
		const next = insertSlidePaste(this.slides(), request);
		if (this.refused(next)) {
			return;
		}
		this.history.record(this.captureSnapshot(), this.t('pptx.undoAction.duplicateSlide'));
		this.slides.set(next);
		this.templateElementsBySlideId.set(
			applySlidePasteTemplates(this.templateElementsBySlideId(), request),
		);
		this.selectedIds.set([]);
		this.dirty.set(true);
	}

	duplicateSlide(index: number): void {
		const slides = this.slides();
		if (!slides[index]) {
			return;
		}
		const id = this.newId();
		const copy: PptxSlide = { ...duplicateSlide(slides[index], slides.length + 1), id, rId: id };
		const next = [...slides];
		next.splice(index + 1, 0, copy);
		if (this.refused(next)) {
			return;
		}
		this.history.record(this.captureSnapshot(), this.t('pptx.undoAction.duplicateSlide'));
		this.slides.set(this.renumber(next));
		this.dirty.set(true);
	}

	/** Reorder a slide from `from` to `to` (records history). */
	moveSlide(from: number, to: number): void {
		const slides = this.slides();
		if (from === to || !slides[from] || to < 0 || to >= slides.length) {
			return;
		}
		this.history.record(this.captureSnapshot(), this.t('pptx.undoAction.moveSlide'));
		const next = [...slides];
		const [moved] = next.splice(from, 1);
		next.splice(to, 0, moved);
		this.slides.set(this.renumber(remapZoomTargets(slides, next)));
		this.dirty.set(true);
	}

	addSection(afterSlideIndex: number): void {
		this.sectionOps.add(afterSlideIndex, this.t('pptx.sections.defaultName'));
	}

	commitSummaryZoom(mutation: import('ooxml-ui/pptx').SummaryZoomMutation): void {
		this.commitSections(mutation.sections, mutation.slides);
		this.showSlide(mutation.slideIndex);
	}

	private commitSections(sections: readonly PptxSection[], slides: readonly PptxSlide[]): void {
		this.history.record(this.captureSnapshot(), this.t('pptx.sections.sectionButtonLabel'));
		this.sections.set(sections);
		this.slides.set(slides);
		this.dirty.set(true);
	}

	// ── Internals ────────────────────────────────────────────────────────────

	private renumber(slides: readonly PptxSlide[]): PptxSlide[] {
		return slides.map((slide, i) => ({ ...slide, slideNumber: i + 1 }));
	}

	private zOrder(
		slideIndex: number,
		label: string,
		op: (els: readonly PptxElement[], id: string) => PptxElement[],
	): void {
		const ids = this.selectedIds();
		if (ids.length === 0) {
			return;
		}
		this.commit(label, slideIndex, (els) =>
			ids.reduce<PptxElement[]>((acc, id) => op(acc, id), [...els]),
		);
	}

	/** Answers false when nothing was written: no such slide, or one that has not parsed yet. */
	private commit(
		label: string,
		slideIndex: number,
		mutate: (elements: readonly PptxElement[]) => PptxElement[],
	): boolean {
		const slides = this.slides();
		const target = slides[slideIndex];
		if (!target) {
			return false;
		}
		// The mutation runs over the COMBINED list (template elements ahead of the slide's own), then the
		// result is re-partitioned by id prefix back into the two stores. This
		// routes every element-update operation (move/resize/edit/delete/duplicate/
		// z-order) to the correct store, even for a mixed selection, without each
		// caller having to branch on template vs. normal ids.
		const combined = mutate([...this.templatesForSlide(target.id), ...target.elements]);
		const nextTemplates = combined.filter((el) => isTemplateElement(el));
		const nextNormal = combined.filter((el) => !isTemplateElement(el));
		const next = slides.map((slide, i) =>
			i === slideIndex ? { ...slide, elements: nextNormal } : slide,
		);
		if (this.refused(next)) {
			return false;
		}
		this.history.record(this.captureSnapshot(), label);
		this.slides.set(next);
		this.writeTemplatesForSlide(target.id, nextTemplates);
		this.dirty.set(true);
		return true;
	}

	private newId(): string {
		const c = globalThis.crypto;
		if (c && typeof c.randomUUID === 'function') {
			return `el-${c.randomUUID()}`;
		}
		// Fallback id (no crypto): index-free uniqueness via a monotonic counter.
		this.idCounter += 1;
		return `el-${this.idCounter}`;
	}

	private idCounter = 0;
}
