import {
	DestroyRef,
	effect,
	ElementRef,
	inject,
	Injectable,
	signal,
	untracked,
} from '@angular/core';
import type { Signal } from '@angular/core';
import { TranslateService } from '@ngx-translate/core';
import { COMMENT_READ_OFF, createViewerCommentRead } from 'ooxml-ui/pptx';
import type { CommentReadController, CommentReadState } from 'ooxml-ui/pptx';

import { controllerSignal } from './controller-signal';
import { EditorStateService } from './editor-state.service';
import { injectResolvedCustomization } from './viewer-customization.service';
import { ViewerOptionsService } from './viewer-options.service';

/** What the viewer supplies once its own signals exist. */
export interface CommentReadHost {
	activeSlideIndex: () => number;
	/** Whether the current slide is on screen: not in a show, the sorter or Slide Master view. */
	viewing: () => boolean;
	/** The name the host or the user chose, never the fallback author. */
	author: () => string | undefined;
}

/**
 * Which comments the user has not read: the shared `createViewerCommentRead`, for the ribbon, the
 * comments pane, the markers and the thumbnails. Provided per viewer
 * (`POWER_POINT_VIEWER_PROVIDERS`); it starts when the viewer calls {@link attach}.
 */
@Injectable()
export class CommentReadStateService {
	private readonly editor = inject(EditorStateService);
	private readonly options = inject(ViewerOptionsService);
	private readonly customization = injectResolvedCustomization();
	private readonly translate = inject(TranslateService);
	private readonly element = inject<ElementRef<HTMLElement>>(ElementRef);
	private readonly host = signal<CommentReadHost | null>(null);

	readonly controller: CommentReadController = createViewerCommentRead({
		slides: () => this.editor.slides(),
		currentSlide: () => this.host()?.activeSlideIndex() ?? 0,
		viewing: () => this.host()?.viewing() ?? false,
		author: () => this.host()?.author(),
		customization: () => this.customization(),
		options: () => this.options.options(),
		root: () => this.element.nativeElement,
		translate: (key, params) => this.translate.instant(key, params) as string,
	});
	/** The controller's snapshot as a signal. */
	readonly state: Signal<CommentReadState> = controllerSignal(this.controller);

	constructor() {
		effect(() => {
			const host = this.host();
			if (!host) {
				return;
			}
			this.editor.slides();
			this.customization();
			this.options.options();
			host.activeSlideIndex();
			host.viewing();
			host.author();
			untracked(() => this.controller.sync());
		});
		inject(DestroyRef).onDestroy(() => this.controller.dispose());
	}

	attach(host: CommentReadHost): void {
		this.host.set(host);
	}
}

const NOTHING_NEW = signal(COMMENT_READ_OFF).asReadonly();

/** Which comments are new. In a component that is mounted without a viewer nothing is. */
export function injectCommentRead(): Signal<CommentReadState> {
	return inject(CommentReadStateService, { optional: true })?.state ?? NOTHING_NEW;
}
