/**
 * designer.service.ts: Design > Designer. Gives the shared controller
 * (`createDesignerController` in `ooxml-ui/pptx`) this viewer's slide, and the Design tab its
 * state. The viewer component binds what it alone owns. Provide it once per viewer.
 */
import { computed, DestroyRef, effect, inject, Injectable } from '@angular/core';
import { TranslateService } from '@ngx-translate/core';
import { createDesignerController } from 'ooxml-ui/pptx';
import type { DesignerHost } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';

import { CollaborationService } from './collaboration.service';
import { controllerSignal } from './controller-signal';
import { EditorStateService } from './editor-state.service';
import { LoadContentService } from './load-content.service';
import { ViewerInspectorPanelService } from './viewer-inspector-panel.service';
import type { InspectorToolPanel } from './viewer-inspector-panel.service';

export interface DesignerBinding extends Pick<DesignerHost, 'root' | 'options' | 'locale'> {
	activeSlide(): number;
	canEdit(): boolean;
}

@Injectable()
export class DesignerService {
	private readonly editor = inject(EditorStateService);
	private readonly loader = inject(LoadContentService);
	private readonly collab = inject(CollaborationService);
	private readonly translate = inject(TranslateService);
	private readonly inspector = inject(ViewerInspectorPanelService);
	private binding: DesignerBinding | undefined;
	/** The tool panel that Designer took the place of. */
	private closedPanel: InspectorToolPanel | null = null;

	private readonly controller = createDesignerController({
		root: () => this.binding?.root() ?? null,
		view: () => {
			const index = this.binding?.activeSlide() ?? 0;
			const slides = this.editor.slides();
			const slide = slides[index] as PptxSlide | undefined;
			return {
				slide,
				templates: slide && this.editor.templateElementsBySlideId()[slide.id],
				slideCount: slides.length,
				canvasSize: this.loader.canvasSize(),
				themeColorMap: this.loader.themeColorMap(),
				canEdit: (this.binding?.canEdit() ?? false) && !this.editor.editTemplateMode(),
				isShared: this.collab.presence().some((peer) => peer.activeSlideIndex === index),
			};
		},
		options: () => this.binding?.options(),
		locale: () => this.binding?.locale(),
		translate: (key) => this.translate.instant(key),
		apply: (slideId, elements) => this.editor.replaceSlideElements(slideId, elements),
		panes: [
			{
				isOpen: () => !this.inspector.formatPanelClosed(),
				setOpen: (isOpen) => this.inspector.formatPanelClosed.set(!isOpen),
			},
			{
				// Comments, Selection, Accessibility and Signatures: one of them at a time.
				isOpen: () => this.inspector.activePanel() !== null,
				setOpen: (isOpen) => {
					if (!isOpen) {
						this.closedPanel = this.inspector.activePanel();
					}
					this.inspector.activePanel.set(isOpen ? this.closedPanel : null);
				},
			},
		],
	});

	private readonly state = controllerSignal(this.controller);
	/** Undefined in a ribbon without the viewer that has the pane. */
	readonly isOpen = computed(() => {
		const { isOpen } = this.state();
		return this.binding ? isOpen : undefined;
	});

	constructor() {
		// Follows every signal the pane depends on, but only while it is open.
		effect(() => {
			if (this.isOpen()) {
				this.controller.sync();
			}
		});
		inject(DestroyRef).onDestroy(() => this.controller.dispose());
	}

	/** Wire the viewer's accessors (called once from the component constructor). */
	bind(binding: DesignerBinding): void {
		this.binding = binding;
	}

	toggle(): void {
		this.controller.toggle();
	}
}
