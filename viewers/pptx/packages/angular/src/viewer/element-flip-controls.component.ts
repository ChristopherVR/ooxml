import { ChangeDetectionStrategy, Component, input, output } from '@angular/core';
import { formatEditPatch } from 'ooxml-ui/pptx';
import type { PptxElement } from 'pptx-viewer-core';

import { injectMixedControls } from './mixed-control.directive';

/** A flip of a selection that disagrees on it (`mixed`) flips all of it. */
export function toggleElementFlip(
	element: PptxElement,
	key: 'flipHorizontal' | 'flipVertical',
	mixed = false,
): Partial<PptxElement> {
	return formatEditPatch(element, { geometry: { [key]: mixed || !element[key] } });
}

@Component({
	selector: 'pptx-element-flip-controls',
	standalone: true,
	changeDetection: ChangeDetectionStrategy.OnPush,
	template: `
		<div class="row" role="group" aria-label="Flip element">
			<button
				type="button"
				[class.active]="pressed('flipHorizontal') === true"
				[attr.aria-pressed]="pressed('flipHorizontal')"
				(click)="toggle('flipHorizontal')"
			>
				Flip horizontal
			</button>
			<button
				type="button"
				[class.active]="pressed('flipVertical') === true"
				[attr.aria-pressed]="pressed('flipVertical')"
				(click)="toggle('flipVertical')"
			>
				Flip vertical
			</button>
		</div>
	`,
	styles: `
		.row {
			display: grid;
			grid-template-columns: repeat(2, minmax(0, 1fr));
			gap: 6px;
			padding: 6px 0;
			border-bottom: 1px solid var(--pptx-inspector-border, #333);
		}
		button {
			padding: 4px;
			border: 1px solid var(--pptx-inspector-border, #444);
			border-radius: 3px;
			background: var(--pptx-inspector-input-bg, #2d2d2d);
			color: inherit;
			font-size: 10px;
			cursor: pointer;
		}
		button[aria-pressed='mixed'] {
			border-style: dashed;
			border-color: var(--pptx-primary, #2563eb);
		}
		button.active {
			border-color: var(--pptx-primary, #2563eb);
			background: color-mix(in srgb, var(--pptx-primary, #2563eb) 25%, transparent);
		}

		/*
		 * Touch target: matches MIN_TOUCH_TARGET_PX (44) from
		 * pptx-viewer-shared's render/responsive module.
		 */
		@media (max-width: 767px) {
			button {
				min-height: 44px;
			}
		}
	`,
})
export class ElementFlipControlsComponent {
	readonly element = input.required<PptxElement>();
	readonly patch = output<Partial<PptxElement>>();

	private readonly mixed = injectMixedControls();

	protected pressed(key: 'flipHorizontal' | 'flipVertical'): boolean | 'mixed' {
		return this.mixed(key) ? 'mixed' : Boolean(this.element()[key]);
	}

	protected toggle(key: 'flipHorizontal' | 'flipVertical'): void {
		this.patch.emit(toggleElementFlip(this.element(), key, this.mixed(key)));
	}
}
