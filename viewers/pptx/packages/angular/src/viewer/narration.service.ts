/**
 * narration.service.ts: Record > From Beginning and From Current Slide. Gives the shared controller
 * (`createNarrationController` in `ooxml-ui/pptx`) this viewer, and the ribbon the command.
 * The viewer component binds what it alone owns. Provide it once per viewer.
 */
import { DestroyRef, inject, Injectable } from '@angular/core';
import { TranslateService } from '@ngx-translate/core';
import { createNarrationController } from 'ooxml-ui/pptx';
import type { NarrationHost, NarrationStart } from 'ooxml-ui/pptx';

import { EditorStateService } from './editor-state.service';
import { LiveDocumentService } from './live-document.service';
import { LoadContentService } from './load-content.service';
import { ViewerPresentationModeService } from './viewer-presentation-mode.service';

type NarrationBinding = Pick<NarrationHost, 'root' | 'canEdit' | 'locale'>;

@Injectable()
export class NarrationService {
	private readonly editor = inject(EditorStateService);
	private readonly loader = inject(LoadContentService);
	private readonly presentation = inject(ViewerPresentationModeService);
	private readonly translate = inject(TranslateService);
	private binding: NarrationBinding | undefined;

	private readonly controller = createNarrationController({
		live: inject(LiveDocumentService).controller,
		root: () => this.binding?.root() ?? null,
		slides: () => this.editor.slides(),
		canvasSize: () => this.loader.canvasSize(),
		canEdit: () => this.binding?.canEdit() ?? false,
		startShow: (from) =>
			from === 'beginning'
				? this.presentation.presentFromBeginning()
				: this.presentation.presentFromCurrent(),
		commitSlides: (slides) =>
			this.editor.applyReplacement(
				slides,
				this.translate.instant('pptx.ribbon.tab.record') as string,
			),
		locale: () => this.binding?.locale(),
		translate: (key) => this.translate.instant(key) as string,
	});

	constructor() {
		inject(DestroyRef).onDestroy(() => this.controller.dispose());
	}

	/** Wire the viewer's accessors (called once from the component constructor). */
	bind(binding: NarrationBinding): void {
		this.binding = binding;
	}

	/** Records, or does what `otherwise` says where the presentation is only read. */
	start(from: NarrationStart, otherwise: () => void): void {
		if (this.binding?.canEdit()) {
			this.controller.start(from);
		} else {
			otherwise();
		}
	}
}
