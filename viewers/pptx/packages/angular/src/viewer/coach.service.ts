/**
 * coach.service.ts: Slide Show > Rehearse with Coach. Gives the shared controller
 * (`createCoachController` in `ooxml-ui/pptx`) this viewer, and the Slide Show tab the command.
 * The viewer component binds what it alone owns. Provide it once per viewer.
 */
import { DestroyRef, inject, Injectable } from '@angular/core';
import { TranslateService } from '@ngx-translate/core';
import { createCoachController } from 'ooxml-ui/pptx';
import type { CoachHost } from 'ooxml-ui/pptx';

import { EditorStateService } from './editor-state.service';
import { LiveDocumentService } from './live-document.service';
import { ViewerPresentationModeService } from './viewer-presentation-mode.service';

@Injectable()
export class CoachService {
	private readonly editor = inject(EditorStateService);
	private readonly presentation = inject(ViewerPresentationModeService);
	private readonly translate = inject(TranslateService);
	private binding: Pick<CoachHost, 'root' | 'options' | 'locale'> | undefined;

	private readonly controller = createCoachController({
		live: inject(LiveDocumentService).controller,
		root: () => this.binding?.root() ?? null,
		slides: () => this.editor.slides(),
		startShow: () => this.presentation.presentFromBeginning(),
		options: () => this.binding?.options(),
		locale: () => this.binding?.locale(),
		translate: (key) => this.translate.instant(key),
	});

	constructor() {
		inject(DestroyRef).onDestroy(() => this.controller.dispose());
	}

	/** Wire the viewer's accessors (called once from the component constructor). */
	bind(binding: Pick<CoachHost, 'root' | 'options' | 'locale'>): void {
		this.binding = binding;
	}

	start(): void {
		this.controller.start();
	}
}
