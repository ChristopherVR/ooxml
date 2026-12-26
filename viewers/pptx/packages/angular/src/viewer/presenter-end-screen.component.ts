/**
 * presenter-end-screen.component.ts: the black "End of slide show" screen over the slide of
 * Presenter View. A click on it ends the show, as Next does then.
 */
import { ChangeDetectionStrategy, Component, output } from '@angular/core';
import { TranslatePipe } from '@ngx-translate/core';

@Component({
	selector: 'pptx-presenter-end-screen',
	standalone: true,
	imports: [TranslatePipe],
	changeDetection: ChangeDetectionStrategy.OnPush,
	styleUrl: './presenter-end-screen.component.css',
	template: `
		<button type="button" data-pptx-end-of-show (click)="onClick($event)">
			{{ 'pptx.presentation.endOfSlideShow' | translate }}
		</button>
	`,
})
export class PresenterEndScreenComponent {
	readonly leave = output<void>();

	protected onClick(event: MouseEvent): void {
		// The slide pane under it moves the show on a click, too.
		event.stopPropagation();
		this.leave.emit();
	}
}
