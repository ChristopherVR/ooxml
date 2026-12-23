import { NgStyle } from '@angular/common';
import { ChangeDetectionStrategy, Component, computed, inject, input } from '@angular/core';
import { DomSanitizer } from '@angular/platform-browser';

import type { NotesSegmentViewModel } from './presenter-view-helpers';

/** Rich speaker notes, as the presenter's console and its phone layout show them. */
@Component({
	selector: 'pptx-presenter-notes-text',
	standalone: true,
	changeDetection: ChangeDetectionStrategy.OnPush,
	imports: [NgStyle],
	template: `
		@for (run of runs(); track run.key) {
			@if (run.isBreak) {
				<br />
			} @else if (run.math) {
				<span [ngStyle]="run.style" [innerHTML]="run.math"></span>
			} @else {
				<span [ngStyle]="run.style">{{ run.text }}</span>
			}
		}
	`,
	styles: [
		`
			:host {
				display: contents;
			}
		`,
	],
})
export class PresenterNotesTextComponent {
	readonly segments = input.required<readonly NotesSegmentViewModel[]>();

	private readonly sanitizer = inject(DomSanitizer);

	/** Angular's own sanitiser strips `<math>`; the shared spec has sanitised this markup. */
	readonly runs = computed(() =>
		this.segments().map((segment) => ({
			...segment,
			math: segment.mathMl && this.sanitizer.bypassSecurityTrustHtml(segment.mathMl),
		})),
	);
}
