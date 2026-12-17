/**
 * presentation-ink-mirror.component.ts: the presenter's ink and laser, mirrored
 * from the presenter session snapshot.
 *
 * Mount it INSIDE the box the slide is drawn in: the snapshot carries fractions
 * of the slide, so a layer over a letterboxed display would put them beside the
 * content they mark. Geometry, widths and stacking are the shared
 * `presenterInkMirror` every binding maps.
 *
 * Selector: `pptx-presentation-ink-mirror`
 *
 * Inside a box drawn with `transform: scale()` (projected into a fitted
 * `pptx-slide-canvas`, as the presenter console does), pass that scale as
 * `counterScale` so the laser dot keeps its fixed screen size.
 */
import { NgStyle } from '@angular/common';
import { ChangeDetectionStrategy, Component, computed, input } from '@angular/core';
import {
	PRESENTER_MIRROR_LAYER_STYLE,
	PRESENTER_MIRROR_PATH,
	PRESENTER_MIRROR_SVG,
	presenterInkMirror,
} from 'ooxml-ui/pptx';
import type { PresentationSnapshot } from 'ooxml-ui/pptx';

@Component({
	selector: 'pptx-presentation-ink-mirror',
	standalone: true,
	changeDetection: ChangeDetectionStrategy.OnPush,
	imports: [NgStyle],
	// The host takes no box of its own: the layer inside covers the slide box.
	styles: [':host { display: contents; }'],
	template: `
		@if (mirror().paths.length > 0 || mirror().laser) {
			<div data-pptx-ink-mirror [ngStyle]="layerStyle">
				@if (mirror().paths.length > 0) {
					<svg
						[ngStyle]="layerStyle"
						[attr.viewBox]="svg.viewBox"
						[attr.preserveAspectRatio]="svg.preserveAspectRatio"
						aria-hidden="true"
					>
						@for (path of mirror().paths; track path.id) {
							<path
								[attr.d]="path.d"
								[attr.fill]="pathAttrs.fill"
								[attr.stroke]="path.stroke"
								[attr.stroke-width]="path.strokeWidth"
								[attr.vector-effect]="pathAttrs.vectorEffect"
								[attr.stroke-linecap]="pathAttrs.strokeLinecap"
								[attr.stroke-linejoin]="pathAttrs.strokeLinejoin"
								[attr.opacity]="path.opacity"
							/>
						}
					</svg>
				}
				@if (laserStyle(); as laser) {
					<div data-pptx-laser [ngStyle]="laser"></div>
				}
			</div>
		}
	`,
})
export class PresentationInkMirrorComponent {
	/** The presenter session snapshot to mirror. */
	readonly snapshot = input.required<PresentationSnapshot>();

	/** The CSS scale of the box the mirror is drawn in (1 for an unscaled slide box). */
	readonly counterScale = input<number>(1);

	protected readonly mirror = computed(() => presenterInkMirror(this.snapshot()));
	protected readonly laserStyle = computed<Record<string, string> | null>(() => {
		const laser = this.mirror().laser;
		if (!laser) {
			return null;
		}
		const scale = this.counterScale();
		return scale > 0 && scale !== 1 ? { ...laser, transform: `scale(${1 / scale})` } : { ...laser };
	});
	protected readonly layerStyle: Record<string, string> = { ...PRESENTER_MIRROR_LAYER_STYLE };
	protected readonly svg = PRESENTER_MIRROR_SVG;
	protected readonly pathAttrs = PRESENTER_MIRROR_PATH;
}
