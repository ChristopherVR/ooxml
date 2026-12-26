/**
 * smart-art-layout-switch.service.ts: the viewer's one SmartArt layout switch (shared
 * `createSmartArtLayoutSwitch`), for the inspector and the ribbon. A pick waits for the layout
 * library and lands on the slides as they are then.
 */
import { DestroyRef, effect, ElementRef, inject, Injectable, signal } from '@angular/core';
import { TranslateService } from '@ngx-translate/core';
import { createSmartArtLayoutSwitch } from 'ooxml-ui/pptx';

import { EditorStateService } from './editor-state.service';
import { LoadContentService } from './load-content.service';
import { ngxTranslate } from './ribbon-home-lang';

@Injectable()
export class SmartArtLayoutSwitchService {
	private readonly editor = inject(EditorStateService);
	private readonly loader = inject(LoadContentService, { optional: true });
	private readonly translate = ngxTranslate(inject(TranslateService, { optional: true }));
	private readonly root: HTMLElement = inject(ElementRef<HTMLElement>).nativeElement;

	/** The slide on screen, or nothing while it cannot be edited; the viewer keeps it current. */
	readonly slideIndex = signal<number | undefined>(undefined);

	private readonly layoutSwitch = createSmartArtLayoutSwitch({
		root: () => this.root,
		translate: this.translate,
		slide: () => this.slide(),
		themeColorMap: () => this.loader?.themeColorMap(),
		endPreview: () => this.editor.heldDeck?.end(),
		commit: (elementId, patch) =>
			this.editor.updateElement(this.slideIndex() ?? -1, elementId, patch),
		history: { holdPending: (cancel) => this.editor.holdPending(cancel) },
	});

	/** Give the diagram `layout`: a layout family, or the id of a built-in layout. */
	readonly switchTo = this.layoutSwitch.switchTo;

	constructor() {
		effect(() => {
			this.slide();
			this.layoutSwitch.refresh();
		});
		inject(DestroyRef).onDestroy(() => this.layoutSwitch.cancel());
	}

	private slide() {
		const slide = this.editor.slides()[this.slideIndex() ?? -1];
		return (
			slide && {
				id: slide.id,
				elements: [...slide.elements, ...(this.editor.templateElementsBySlideId()[slide.id] ?? [])],
			}
		);
	}
}
