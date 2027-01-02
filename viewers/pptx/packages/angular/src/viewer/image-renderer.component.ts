import { NgStyle, NgTemplateOutlet } from '@angular/common';
import {
	ChangeDetectionStrategy,
	Component,
	computed,
	CUSTOM_ELEMENTS_SCHEMA,
	inject,
	input,
	signal,
} from '@angular/core';
import type { SafeHtml } from '@angular/platform-browser';
import { DomSanitizer } from '@angular/platform-browser';
import { TranslateService } from '@ngx-translate/core';
import {
	BLOCKED_PICTURE_STYLE,
	BLOCKED_PICTURE_TEXT_KEY,
	cameoView,
	elementHitTargetStyle,
	getCachedNativeImageSize,
	getImageOverflow,
	getPictureFrameLayers,
	isBlockedPicture,
	probeNativeImageSize,
	shouldRenderHitTarget,
	strokeOutlineViewBox,
} from 'ooxml-ui/pptx';
import type { CameoView, NativeImageSize, PictureFrameLayers } from 'ooxml-ui/pptx';
import { translationsEn } from 'ooxml-ui/pptx/i18n';
import type { PptxElement } from 'pptx-viewer-core';

import { ColorChangedImageComponent } from './color-changed-image.component';
import { getReflectionOverlay, getStrokeOutline } from './element-effect-defs';
import type { ReflectionOverlay } from './element-effect-defs';
import { getContainerStyle, getImageSrc } from './element-style';
import { buildAngularImageRenderView } from './image-renderer-helpers';
import { ReflectionMirrorContentComponent } from './reflection-mirror-content.component';
import { StrokeOutlineComponent } from './stroke-outline.component';

@Component({
	selector: 'pptx-image-renderer',
	standalone: true,
	changeDetection: ChangeDetectionStrategy.OnPush,
	schemas: [CUSTOM_ELEMENTS_SCHEMA],
	imports: [
		NgStyle,
		NgTemplateOutlet,
		ColorChangedImageComponent,
		ReflectionMirrorContentComponent,
		StrokeOutlineComponent,
	],
	template: `
		<div
			class="pptx-ng-element pptx-ng-image"
			[ngStyle]="containerStyle()"
			[style.pointer-events]="rootPointerEvents()"
			[attr.data-element-id]="elementIdAttr()"
			[attr.data-pptx-element]="interactive() || marked() ? 'true' : null"
		>
			<!-- Interaction-only hit target for a degenerate picture; see hitTargetStyle below. -->
			@if (hitTargetStyle(); as hit) {
				<div aria-hidden="true" data-pptx-hit-target="true" [ngStyle]="hit"></div>
			}
			<!-- A framed or shadowed picture clips its pixels on an inner surface, so
			     the centred frame and the shadow extend past the box. -->
			@if (frameLayers().surface; as surface) {
				<div class="pptx-ng-image-surface" [ngStyle]="surface">
					<ng-container [ngTemplateOutlet]="pixels" />
				</div>
			} @else {
				<ng-container [ngTemplateOutlet]="pixels" />
			}
			@if (frameOutline(); as outline) {
				<svg
					pptx-stroke-outline
					[outline]="outline"
					aria-hidden="true"
					[attr.viewBox]="outlineViewBox()"
					preserveAspectRatio="none"
					style="position:absolute;inset:0;width:100%;height:100%;overflow:visible;pointer-events:none"
				></svg>
			}
			<!-- a:reflection mirror. -->
			@if (reflection(); as refl) {
				<div class="pptx-ng-reflection" aria-hidden="true" [ngStyle]="refl.wrapperStyle">
					<pptx-reflection-mirror-content [element]="element()" [mediaDataUrls]="mediaDataUrls()" />
				</div>
			}
		</div>
		<ng-template #pixels>
			@for (filter of safeFilters(); track filter.id) {
				<svg
					width="0"
					height="0"
					aria-hidden="true"
					style="position:absolute;width:0;height:0;overflow:hidden"
				>
					<defs>
						<filter
							[attr.id]="filter.id"
							color-interpolation-filters="sRGB"
							[innerHTML]="filter.markup"
						></filter>
					</defs>
				</svg>
			}
			@if (blocked()) {
				<div [ngStyle]="blockedStyle">{{ blockedText() }}</div>
			} @else if (view().tilingStyle; as tilingStyle) {
				<!-- a:blipFill/a:tile is a repeating texture, painted as a background
				     layer because an img element cannot repeat. -->
				<div class="pptx-ng-image-tile" [ngStyle]="tilingStyle"></div>
			} @else if (imageSrc(); as src) {
				@if (view().clrChange; as clrChange) {
					<pptx-color-changed-image
						[src]="src"
						[clrChange]="clrChange"
						[imgStyle]="view().imageStyle"
						alt=""
						imgClass="pptx-ng-img"
					/>
				} @else {
					<!-- Not draggable: the browser's own image drag would cancel the
					     pointer stream of the editor's move gesture. -->
					<img
						[src]="src"
						alt=""
						class="pptx-ng-img"
						draggable="false"
						[ngStyle]="view().imageStyle"
					/>
				}
			}
			@if (view().colorWashStyle; as washStyle) {
				<div class="pptx-ng-image-color-wash" [ngStyle]="washStyle"></div>
			}
			@if (cameo(); as cameo) {
				@if (cameo.tag === 'pptx-ui-cameo-still') {
					<pptx-ui-cameo-still [attr.cameo-id]="cameo.attributes['cameo-id']"></pptx-ui-cameo-still>
				} @else {
					<pptx-ui-cameo-preview
						[attr.cameo-id]="cameo.attributes['cameo-id']"
						[attr.camera-label]="cameo.attributes['camera-label']"
						[attr.choice-label]="cameo.attributes['choice-label']"
						[attr.default-label]="cameo.attributes['default-label']"
						[attr.unavailable-label]="cameo.attributes['unavailable-label']"
						[attr.missing-label]="cameo.attributes['missing-label']"
					></pptx-ui-cameo-preview>
				}
			}
		</ng-template>
	`,
})
export class ImageRendererComponent {
	protected readonly translate = inject(TranslateService, { optional: true });
	readonly element = input.required<PptxElement>();
	readonly mediaDataUrls = input<Map<string, string>>(new Map());
	readonly zIndex = input<number>(0);
	readonly interactive = input<boolean>(false);
	/** Keep the data-pptx-element marker on interaction-locked template elements. */
	readonly marked = input<boolean>(false);
	/**
	 * When true (default), the rendered node carries `data-element-id`. The
	 * miniature surfaces that paint every slide at once turn it off so one
	 * element id resolves to exactly one node in the document; see
	 * `ElementRendererComponent.exposeElementId`.
	 */
	readonly exposeElementId = input<boolean>(true);
	/** Whether inline editing (drag/resize) is enabled on this surface. */
	readonly editable = input<boolean>(false);
	/** True only on the live presentation stage; see `ElementRendererComponent.presenting`. */
	readonly presenting = input<boolean>(false);
	/** Not a `computed`, which would keep the names of the language it was first shown in. */
	protected cameo(): CameoView | undefined {
		return cameoView(this.element(), this.interactive() || this.presenting(), (key) =>
			this.translate?.instant(key),
		);
	}

	/** `data-element-id` for this element, or null on a miniature surface. */
	readonly elementIdAttr = computed<string | null>(() =>
		this.exposeElementId() ? this.element().id : null,
	);

	/**
	 * Interaction-only hit target for a degenerate (sub-`MIN_ELEMENT_SIZE`)
	 * picture; see `ElementRendererShapeComponent.hitTargetStyle`'s fuller doc
	 * (issue #285).
	 */
	readonly hitTargetStyle = computed(() =>
		shouldRenderHitTarget(this.editable(), this.presenting())
			? elementHitTargetStyle(this.element())
			: undefined,
	);

	/**
	 * `pointer-events: none` while not interactive, mirroring React's
	 * `pointer-events-none` class. {@link marked} keeps the element findable via
	 * `data-pptx-element` even while locked (e.g. a template/master picture with
	 * `editTemplateMode` off); this is what actually stops it from being clicked
	 * or dragged.
	 */
	readonly rootPointerEvents = computed<'none' | null>(() => (this.interactive() ? null : 'none'));

	private readonly sanitizer = inject(DomSanitizer);

	// The clip is load-bearing, not cosmetic: a cropped picture is rendered by
	// scaling the source up and translating the cropped-away part out of the
	// frame, so without it the discarded region paints over its neighbours. A
	// picture with a frame (`a:ln`) or an outer shadow keeps that clip on the
	// inner surface instead (shared `getPictureFrameLayers`).
	readonly frameLayers = computed<PictureFrameLayers>(() => {
		const mask = this.view().frameGeometryMask;
		return getPictureFrameLayers(this.element(), {
			overflow: getImageOverflow(this.element()),
			borderRadius: mask?.['border-radius'] as string | undefined,
			clipPath: mask?.['clip-path'] as string | undefined,
		});
	});
	readonly containerStyle = computed(() => ({
		...getContainerStyle(this.element(), this.zIndex()),
		...this.frameLayers().box,
	}));
	/** The picture's own frame (`a:ln`), stroked beside the clipped surface. */
	readonly frameOutline = computed(() =>
		this.frameLayers().surface ? getStrokeOutline(this.element()) : undefined,
	);
	readonly outlineViewBox = computed(() => strokeOutlineViewBox(this.element()));
	readonly imageSrc = computed(() => getImageSrc(this.element(), this.mediaDataUrls()));
	/** A linked picture this viewer has not allowed to be downloaded. */
	readonly blocked = computed(() => !this.imageSrc() && isBlockedPicture(this.element()));
	protected readonly blockedStyle = BLOCKED_PICTURE_STYLE;
	protected blockedText(): string {
		return (
			this.translate?.instant(BLOCKED_PICTURE_TEXT_KEY) ?? translationsEn[BLOCKED_PICTURE_TEXT_KEY]
		);
	}

	/**
	 * The picture's native (unscaled) pixel size, probed asynchronously and
	 * cached (see `image-native-size.ts`). `a:blipFill/a:tile`'s `@sx`/`@sy`
	 * (ECMA-376 §20.1.8.58) is a percentage of THIS, not of the container, so
	 * `view()` re-renders once with an absolute-pixel tile size when it
	 * resolves; until then it falls back to the container-relative percentage.
	 *
	 * Deliberately NOT an `effect()`: this component is unit-tested via direct
	 * `new ImageRendererComponent()` (no `TestBed`/compiler in this repo's
	 * vitest setup, see the component's own test file), and `effect()` injects
	 * a `ChangeDetectionScheduler` that only a real bootstrapped app provides.
	 * `ensureNativeSizeProbeStarted` is called from the `view` computed
	 * instead; it only ever WRITES `nativeSize` from a microtask (after the
	 * computed's own synchronous evaluation has finished), which Angular
	 * permits, so this needs no extra injected dependency at all.
	 */
	private readonly nativeSize = signal<NativeImageSize | undefined>(undefined);
	private lastProbedSrc: string | undefined;

	private ensureNativeSizeProbeStarted(src: string | undefined): void {
		if (src === this.lastProbedSrc) {
			return;
		}
		this.lastProbedSrc = src;
		if (!src) {
			return;
		}
		const cached = getCachedNativeImageSize(src);
		if (cached) {
			queueMicrotask(() => this.nativeSize.set(cached));
			return;
		}
		probeNativeImageSize(src)
			.then((size) => {
				if (size && this.lastProbedSrc === src) {
					this.nativeSize.set(size);
				}
				return undefined;
			})
			.catch(() => {
				// Keep the container-relative fallback already in use.
			});
	}

	readonly view = computed(() => {
		this.ensureNativeSizeProbeStarted(this.imageSrc());
		return buildAngularImageRenderView(this.element(), this.nativeSize());
	});
	readonly reflection = computed<ReflectionOverlay | undefined>(() =>
		getReflectionOverlay(this.element()),
	);
	readonly safeFilters = computed<Array<{ id: string; markup: SafeHtml }>>(() =>
		this.view().svgFilters.map((filter) => ({
			id: filter.id,
			markup: this.sanitizer.bypassSecurityTrustHtml(filter.markup),
		})),
	);
}
