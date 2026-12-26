import {
	ChangeDetectionStrategy,
	Component,
	CUSTOM_ELEMENTS_SCHEMA,
	computed,
	DestroyRef,
	inject,
	Input,
	output,
	signal,
} from '@angular/core';
import { TranslateService } from '@ngx-translate/core';
import {
	buildReviewRibbon,
	commentCounts,
	findCommentLocation,
	isReviewCommentCommand,
	reviewClearState,
	runReviewClearCommand,
	runReviewCommentCommand,
	runReviewProofing,
	trackActiveComment,
} from 'ooxml-ui/pptx';
import type { ReviewCommentsHost, RibbonCommandRequestEvent } from 'ooxml-ui/pptx';

import { CommentReadStateService, injectCommentRead } from './comment-read-state.service';
import { EditorStateService } from './editor-state.service';
import { ReviewCommentsNavigationService } from './review-comments-navigation.service';
import { injectResolvedCustomization } from './viewer-customization.service';
import { ViewerInspectorPanelService } from './viewer-inspector-panel.service';

@Component({
	selector: 'pptx-ribbon-review-section',
	standalone: true,
	changeDetection: ChangeDetectionStrategy.OnPush,
	host: { class: 'contents' },
	schemas: [CUSTOM_ELEMENTS_SCHEMA],
	template: `<pptx-ui-ribbon-section [groups]="groups()" (command-request)="request($event)" />`,
})
export class RibbonReviewSectionComponent {
	private readonly translator = inject(TranslateService);
	private readonly editor = inject(EditorStateService, { optional: true });
	private readonly nav = inject(ReviewCommentsNavigationService, { optional: true });
	private readonly customization = injectResolvedCustomization();
	private readonly read = inject(CommentReadStateService, { optional: true })?.controller;
	private readonly readState = injectCommentRead();
	private readonly panel = inject(ViewerInspectorPanelService, { optional: true });
	/** The comment Previous / Next / Delete act on; follows the user's own picks in the panel. */
	private readonly activeCommentId = signal<string | null>(null);
	private readonly commentsHost: ReviewCommentsHost | null =
		this.editor && this.nav
			? {
					slides: () => this.editor?.slides() ?? [],
					currentSlide: () => this.nav?.currentSlide() ?? 0,
					goToSlide: (index) => this.nav?.goToSlide(index),
					ensureCommentsOpen: () => {
						this.panel?.mobileInspectorHidden.set(false);
						this.panel?.activePanel.set('comments');
					},
					applyComments: (changes) => {
						const editor = this.editor;
						if (!editor) {
							return;
						}
						const next = editor.slides().map((slide, index) => {
							const change = changes.find((candidate) => candidate.slideIndex === index);
							return change ? { ...slide, comments: change.comments } : slide;
						});
						editor.applyReplacement(next);
					},
					deck: {
						slides: () => this.editor?.slides() ?? [],
						commit: (slides) => this.editor?.applyReplacement([...slides]),
					},
				}
			: null;
	constructor() {
		const stop = trackActiveComment(document, (id) => this.activeCommentId.set(id));
		inject(DestroyRef).onDestroy(stop);
	}
	private readonly state = signal({ spellCheck: false, editable: false, commentsOpen: false });
	@Input() get spellCheckEnabled(): boolean {
		return this.state().spellCheck;
	}
	set spellCheckEnabled(value: boolean) {
		this.state.update((state) => ({ ...state, spellCheck: value }));
	}
	@Input() get canEdit(): boolean {
		return this.state().editable;
	}
	set canEdit(value: boolean) {
		this.state.update((state) => ({ ...state, editable: value }));
	}
	@Input() get commentsOpen(): boolean {
		return this.state().commentsOpen;
	}
	set commentsOpen(value: boolean) {
		this.state.update((state) => ({ ...state, commentsOpen: value }));
	}
	readonly comments = output<boolean | void>();
	readonly spellCheckChange = output<boolean>();
	readonly a11y = output<void>();
	readonly openCompare = output<void>();
	readonly language = output<void>();
	readonly link = output<void>();
	readonly groups = computed(() =>
		buildReviewRibbon((key) => this.translator.instant(key) as string, {
			editable: this.canEdit,
			spellCheck: this.spellCheckEnabled,
			proofing: this.customization().proofing,
			canAccessibility: true,
			canLanguage: true,
			canCompare: true,
			canComments: true,
			commentsOpen: this.commentsOpen,
			...this.commentState(),
			...reviewClearState(
				{ read: this.readState(), host: this.commentsHost ?? undefined },
				this.customization(),
			),
		}),
	);
	private commentState(): {
		commentCount: number;
		totalCommentCount: number;
		canNavigateComments: boolean;
		hasActiveComment: boolean;
	} {
		const slides = this.editor?.slides() ?? [];
		const counts = commentCounts(slides, this.nav?.currentSlide() ?? 0);
		return {
			commentCount: counts.slide,
			totalCommentCount: counts.total,
			canNavigateComments: this.commentsHost !== null,
			hasActiveComment: findCommentLocation(slides, this.activeCommentId()) !== null,
		};
	}
	protected request(event: Event): void {
		const id = (event as RibbonCommandRequestEvent).detail.id;
		const proofed = runReviewProofing(id, {
			providers: this.customization().proofing,
			host: () => this.commentsHost,
			editable: this.canEdit,
			translate: (key) => this.translator.instant(key) as string,
			origin: event.currentTarget as Element,
		});
		if (proofed) {
			return;
		}
		const cleared = runReviewClearCommand(id, {
			read: this.read,
			host: this.commentsHost ?? undefined,
			editable: this.canEdit,
		});
		if (cleared) {
			return;
		}
		if (isReviewCommentCommand(id)) {
			const navigation = id === 'review.comments.previous' || id === 'review.comments.next';
			if (this.commentsHost && (navigation || this.canEdit)) {
				const next = runReviewCommentCommand(id, this.commentsHost, this.activeCommentId());
				if (next !== undefined) {
					this.activeCommentId.set(next);
				}
			}
			return;
		}
		switch (id) {
			case 'review.proofing.spelling':
				this.spellCheckChange.emit(!this.spellCheckEnabled);
				break;
			case 'review.accessibility.check':
				this.a11y.emit();
				break;
			case 'review.language.language':
				this.language.emit();
				break;
			case 'review.compare.compare':
				if (this.canEdit) {
					this.openCompare.emit();
				}
				break;
			case 'review.comments.newComment':
				this.comments.emit(true);
				break;
			case 'review.comments.showComments':
				this.comments.emit();
				break;
		}
	}
}
