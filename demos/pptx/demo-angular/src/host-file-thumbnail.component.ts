import { ChangeDetectionStrategy, Component, effect, input, signal } from '@angular/core';
import { loadSlideThumbnail, SlideThumbnailComponent } from 'pptx-angular-viewer';
import type { LoadedSlideThumbnail } from 'pptx-angular-viewer';

import {
	HOST_FILE_THUMBNAIL_LABEL,
	HOST_FILE_THUMBNAIL_STYLE,
	hostFileThumbnailOptions,
} from '../../shared/host-file-thumbnail';
import { cssText } from '../../shared/host-thumbnail-strip';

/** A host's file card: slide `slideIndex` of `content`, drawn without opening the deck. */
@Component({
	selector: 'app-host-file-thumbnail',
	standalone: true,
	changeDetection: ChangeDetectionStrategy.OnPush,
	imports: [SlideThumbnailComponent],
	template: `
		<figure
			[attr.aria-label]="label"
			[attr.data-slide-count]="thumbnail()?.slideCount"
			[attr.style]="style"
		>
			@if (thumbnail(); as t) {
				<pptx-slide-thumbnail
					[slide]="t.slide"
					[templateElements]="t.templateElements"
					[canvasSize]="t.canvasSize"
					[mediaDataUrls]="t.mediaDataUrls"
					[headerFooter]="t.headerFooter"
					[customProperties]="t.customProperties"
					[firstSlideNumber]="t.firstSlideNumber"
					[theme]="t.theme"
					[tableStyleMap]="t.tableStyleMap"
				/>
			}
		</figure>
	`,
})
export class HostFileThumbnailComponent {
	readonly content = input.required<ArrayBuffer | Uint8Array>();
	readonly slideIndex = input.required<number>();
	protected readonly thumbnail = signal<LoadedSlideThumbnail | null>(null);
	protected readonly label = HOST_FILE_THUMBNAIL_LABEL;
	protected readonly style = cssText(HOST_FILE_THUMBNAIL_STYLE);

	constructor() {
		effect((onCleanup) => {
			let current = true;
			const loading = loadSlideThumbnail(
				this.content(),
				hostFileThumbnailOptions(this.slideIndex()),
			);
			loading.then((loaded) => current && this.thumbnail.set(loaded)).catch(() => {});
			onCleanup(() => {
				current = false;
				this.thumbnail.set(null);
				loading.then((loaded) => loaded.dispose()).catch(() => {});
			});
		});
	}
}
