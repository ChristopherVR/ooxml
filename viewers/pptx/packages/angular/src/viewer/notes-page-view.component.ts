/**
 * View > Notes Page: a thin adapter around the shared `pptx-ui-notes-page`, which owns the page,
 * its pictures and the notes editor.
 */
import {
	ChangeDetectionStrategy,
	Component,
	computed,
	CUSTOM_ELEMENTS_SCHEMA,
	inject,
	input,
	output,
} from '@angular/core';
import { TranslateService } from '@ngx-translate/core';
import type {
	NotesPageChange,
	NotesPageChangeEvent,
	NotesPageObjectsEvent,
	NotesPageSelectEvent,
	NotesPageViewState,
} from 'ooxml-ui/pptx';

import { injectLinkedContentAllowed } from './external-content.service';
import { ViewerCustomizationService } from './viewer-customization.service';

/** What the viewer supplies; this component adds the translations and linked content rule. */
export type NotesPageDeck = Omit<
	NotesPageViewState,
	'translate' | 'linkedContent' | 'hasEquationDialog'
>;

@Component({
	selector: 'pptx-notes-page-view',
	standalone: true,
	changeDetection: ChangeDetectionStrategy.OnPush,
	host: { class: 'contents' },
	schemas: [CUSTOM_ELEMENTS_SCHEMA],
	template: `<pptx-ui-notes-page
		[state]="state()"
		(notes-page-change)="change($event)"
		(notes-page-objects)="objects($event)"
		(notes-page-select)="select($event)"
		(notes-page-close)="closed.emit()"
	/>`,
})
export class NotesPageViewComponent {
	private readonly translation = inject(TranslateService, { optional: true });
	private readonly linkedContentAllowed = injectLinkedContentAllowed();
	private readonly customization = inject(ViewerCustomizationService, { optional: true });

	readonly deck = input.required<NotesPageDeck>();
	readonly notesChange = output<NotesPageChange>();
	readonly objectsChange = output<NotesPageObjectsEvent['detail']>();
	readonly selectSlide = output<number>();
	readonly closed = output<void>();

	protected readonly state = computed<NotesPageViewState>(() => ({
		...this.deck(),
		linkedContent: this.linkedContentAllowed(),
		hasEquationDialog: this.customization?.dialogAvailable('equation') !== false,
		translate: (key: string) => this.translation?.instant(key) ?? key,
	}));

	protected change(event: Event): void {
		this.notesChange.emit((event as NotesPageChangeEvent).detail);
	}

	protected objects(event: Event): void {
		this.objectsChange.emit((event as NotesPageObjectsEvent).detail);
	}

	protected select(event: Event): void {
		this.selectSlide.emit((event as NotesPageSelectEvent).detail.slideIndex);
	}
}
