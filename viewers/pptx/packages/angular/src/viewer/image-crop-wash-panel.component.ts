import {
	ChangeDetectionStrategy,
	Component,
	computed,
	input,
	output,
	CUSTOM_ELEMENTS_SCHEMA,
} from '@angular/core';
import { TranslatePipe } from '@ngx-translate/core';
import {
	cropResetPatch,
	cropResetState,
	PICTURE_CROP_SECTIONS,
	replacementPicturePatch,
} from 'ooxml-ui/pptx';
import type { PptxCropShape, PptxElement, PptxImageEffects } from 'pptx-viewer-core';
import { isImageLikeElement } from 'pptx-viewer-core';

import { InspectorFieldsComponent } from './inspector-fields.component';

const CROP_SHAPES: readonly { value: PptxCropShape; label: string; glyph: string }[] = [
	{ value: 'none', label: 'None', glyph: '▭' },
	{ value: 'ellipse', label: 'Ellipse', glyph: '●' },
	{ value: 'roundedRect', label: 'Rounded rectangle', glyph: '▣' },
	{ value: 'triangle', label: 'Triangle', glyph: '▲' },
	{ value: 'diamond', label: 'Diamond', glyph: '◆' },
	{ value: 'pentagon', label: 'Pentagon', glyph: '⬟' },
	{ value: 'hexagon', label: 'Hexagon', glyph: '⬢' },
	{ value: 'star', label: 'Star', glyph: '★' },
];
type ImageElement = PptxElement & { imageEffects?: PptxImageEffects };

export async function replacementImagePatch(
	picture: PptxElement,
	dataUrl: string,
): Promise<Partial<PptxElement>> {
	if (!isImageLikeElement(picture)) return {};
	return (await replacementPicturePatch(picture, dataUrl)) as Partial<PptxElement>;
}

@Component({
	schemas: [CUSTOM_ELEMENTS_SCHEMA],
	selector: 'pptx-image-crop-wash-panel',
	standalone: true,
	imports: [TranslatePipe, InspectorFieldsComponent],
	changeDetection: ChangeDetectionStrategy.OnPush,
	template: `
		<section class="panel">
			<label class="replace">
				<span>{{ 'pptx.image.replaceImage' | translate }}</span>
				<input type="file" accept="image/*" (change)="onReplaceImage($event)" />
			</label>
			<pptx-inspector-fields
				[sections]="cropSections"
				[target]="element()"
				[disabled]="!croppable()"
				(patch)="onCrop($event)"
			/>
			<button type="button" [disabled]="!croppable()" (click)="resetCrop()">
				{{ 'pptx.image.resetCrop' | translate }}
			</button>
			<div class="shapes" role="group" aria-label="Crop to shape">
				@for (shape of cropShapes; track shape.value) {
					<button
						type="button"
						[class.active]="cropShape() === shape.value"
						[disabled]="!croppable()"
						[title]="shape.label"
						[attr.aria-label]="shape.label"
						(click)="setCropShape(shape.value)"
					>
						{{ shape.glyph }}
					</button>
				}
			</div>
		</section>
	`,
	styles: `
		.panel {
			display: grid;
			gap: 8px;
			padding-top: 4px;
			font-size: 11px;
		}
		.replace input {
			width: 100%;
			font-size: 10px;
			color: inherit;
		}
		.shapes {
			display: grid;
			grid-template-columns: repeat(4, minmax(0, 1fr));
			gap: 4px;
		}
		.shapes button {
			font-size: 17px;
			line-height: 1;
		}
		.shapes button.active {
			border-color: var(--pptx-primary, #2563eb);
			background: color-mix(in srgb, var(--pptx-primary, #2563eb) 25%, transparent);
		}
		label {
			display: grid;
			gap: 3px;
			color: var(--pptx-inspector-muted, #aaa);
		}
		.toggle {
			display: flex;
			align-items: center;
			justify-content: space-between;
		}
		input[type='range'] {
			width: 100%;
			accent-color: var(--pptx-primary, #2563eb);
		}
		button {
			padding: 4px 7px;
			border: 1px solid var(--pptx-inspector-border, #444);
			border-radius: 3px;
			background: var(--pptx-inspector-input-bg, #2d2d2d);
			color: inherit;
			cursor: pointer;
		}
	`,
})
export class ImageCropWashPanelComponent {
	readonly element = input.required<PptxElement>();
	readonly canEdit = input<boolean>(true);
	readonly patch = output<Partial<PptxElement>>();
	protected readonly cropSections = PICTURE_CROP_SECTIONS;
	protected readonly cropShapes = CROP_SHAPES;
	protected readonly cropShape = computed(
		() => (this.element() as ImageElement & { cropShape?: PptxCropShape }).cropShape ?? 'none',
	);
	/** G7: `a:picLocks/@noCrop` forbids cropping this specific picture. */
	protected readonly croppable = computed(
		() => cropResetState(this.element(), this.canEdit(), true).enabled,
	);

	protected onReplaceImage(event: Event): void {
		const file = (event.target as HTMLInputElement).files?.[0];
		if (!file) {
			return;
		}
		const reader = new FileReader();
		reader.onload = () => {
			if (typeof reader.result === 'string') {
				const picture = this.element();
				void replacementImagePatch(picture, reader.result).then((patch) => {
					// The selection may have moved while the picture was read.
					if (this.element().id === picture.id) this.patch.emit(patch);
				});
			}
		};
		reader.readAsDataURL(file);
	}

	protected onCrop(patch: Partial<PptxElement>): void {
		if (isImageLikeElement(this.element()) && this.croppable()) {
			this.patch.emit(patch);
		}
	}
	protected resetCrop(): void {
		if (!this.croppable()) {
			return;
		}
		this.patch.emit(cropResetPatch());
	}
	protected setCropShape(value: PptxCropShape): void {
		if (!this.croppable()) {
			return;
		}
		this.patch.emit({ cropShape: value } as Partial<PptxElement>);
	}
}
