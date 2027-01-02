import { computed, inject, signal } from '@angular/core';
import { TranslateService } from '@ngx-translate/core';
import { asksAboutInk, resolveAuthoredSlideRange } from 'ooxml-ui/pptx';
import type { InkQuestionAnswer } from 'ooxml-ui/pptx';

import type { SlideAnnotationMap } from '../viewer/presentation-annotations-helpers';
import { buildSaveSlides } from '../viewer/template-mode';
import type { ViewerCollaborationShellService } from '../viewer/viewer-collaboration-shell.service';
import { ViewerCustomShowsService } from '../viewer/viewer-custom-shows.service';
import { countAnnotationStrokes, withAnnotationInk } from '../viewer/viewer-extra-dialogs-helpers';
import { ViewerOptionsService } from '../viewer/viewer-options.service';
import { ViewerPresentationModeService } from '../viewer/viewer-presentation-mode.service';

/**
 * The slide show of the building blocks: what `pptx-building-blocks-show` draws, and the question
 * about the ink of a show that has ended. No show starts while that block is not on the page.
 */
export class BuildingBlocksShow {
	readonly mode = inject(ViewerPresentationModeService);
	readonly customShows = inject(ViewerCustomShowsService);
	readonly options = inject(ViewerOptionsService);
	private readonly translation = inject(TranslateService, { optional: true });
	/** The ink of the show that ended, while the question about it waits for an answer. */
	readonly question = signal<SlideAnnotationMap | null>(null);
	readonly strokeCount = computed(() => countAnnotationStrokes(this.question() ?? new Map()));
	readonly slides = computed(() => {
		const { editor, packageDisplaySlides } = this.shell;
		return buildSaveSlides(
			packageDisplaySlides() ?? editor.slides(),
			editor.templateElementsBySlideId(),
		);
	});
	readonly authoredRange = computed(
		() =>
			resolveAuthoredSlideRange(
				this.shell.loader.presentationProperties(),
				this.shell.editor.slides().length,
			) ?? null,
	);
	private readonly block = signal<object | null>(null);

	constructor(
		readonly shell: ViewerCollaborationShellService,
		content: () => Uint8Array | ArrayBuffer | null,
	) {
		this.mode.bind({
			slideCount: () => shell.editor.slides().length,
			activeSlideIndex: () => shell.activeSlideIndex(),
			setActiveSlideIndex: (index) => shell.activeSlideIndex.set(index),
			clearEditing: () => shell.canvasEditing.editingId.set(null),
			clearSelection: () => shell.editor.clearSelection(),
			sourceContent: content,
			canEdit: () => shell.canEdit(),
			authoredRange: () => this.authoredRange(),
			promptKeepAnnotations: (map) => this.ask(map),
			// The blocks start no rehearsal.
			applyRehearsalTimings: () => undefined,
		});
	}

	/** The show block is on the page. */
	available(): boolean {
		return this.block() !== null;
	}

	/** Called by the show block while it is mounted. */
	attach(): () => void {
		const block = {};
		this.block.set(block);
		return () => {
			if (this.block() === block) {
				this.block.set(null);
				this.question.set(null);
				if (this.mode.presenting()) {
					this.mode.closePresentation();
				}
			}
		};
	}

	/** Start the show; false without the show block or without slides. */
	start(from: 'beginning' | 'current'): boolean {
		if (!this.available()) {
			return false;
		}
		if (from === 'beginning') {
			this.mode.presentFromBeginning();
		} else {
			this.mode.present();
		}
		return this.mode.presenting();
	}

	/** An action of the show runs a custom show. */
	runCustomShow(id: string, returnAfter: boolean): void {
		const index = this.customShows.runCustomShow(id, returnAfter);
		if (index !== null) {
			this.shell.activeSlideIndex.set(index);
		}
	}

	/** The show reached its end: a custom show that has to return goes back to its caller. */
	endReached(isEnd: boolean): void {
		const origin = isEnd ? this.customShows.consumeReturnAfterOnEnd() : null;
		if (origin !== null) {
			this.shell.activeSlideIndex.set(origin);
		}
	}

	private ask(map: SlideAnnotationMap): void {
		if (
			asksAboutInk({
				hasInk: countAnnotationStrokes(map) > 0,
				prompt: this.options.options().advanced.slideShowPromptKeepInkAnnotations,
				canEdit: this.shell.canEdit(),
			})
		) {
			this.question.set(map);
		}
	}

	/** Keep the ink as `ink` elements on its slides, in one undo step, or drop it. */
	answer(answer: InkQuestionAnswer): void {
		const map = this.question();
		this.question.set(null);
		if (!map || answer !== 'keep') {
			return;
		}
		const { editor } = this.shell;
		const slides = editor.slides();
		const next = withAnnotationInk(slides, map);
		if (next !== slides) {
			editor.applyReplacement(
				next,
				this.translation?.instant('pptx.undoAction.keepInkAnnotations') ?? 'Keep ink annotations',
			);
		}
	}
}
