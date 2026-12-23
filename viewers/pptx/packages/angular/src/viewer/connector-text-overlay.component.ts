/**
 * Connector text overlay: Angular port of the Vue `ConnectorTextOverlay.vue`
 * (packages/vue/src/viewer/components/ConnectorTextOverlay.vue).
 *
 * Renders a connector's label text centred over the connector's bounding box.
 * PowerPoint allows authors to attach a text run to a connector element
 * (`<p:cxnSp>` with a non-empty `<p:txBody>`); the label is painted on top of
 * the connector path, centred both horizontally and vertically within the
 * element's bounding box.
 *
 * The overlay is an absolutely-positioned flex container rendered as a sibling
 * of the SVG connector (NOT part of the SVG), so per-segment rich text
 * renders with standard HTML text layout. It is `pointer-events: none` and
 * never intercepts selection or hit-testing on the connector beneath it.
 *
 * The styles come from the shared `connectorLabel*Style` functions every
 * binding uses; `buildOverlayContainerStyle`, `buildOverlayBlockStyle` and
 * `buildSegmentStyle` add the overlay's own layout as `[ngStyle]` maps, and can
 * be unit-tested without TestBed (see `connector-text-overlay.component.test.ts`).
 * They stay maps: Angular reads a `[style]` string with a parser of its own.
 */

import { NgStyle } from '@angular/common';
import { ChangeDetectionStrategy, Component, computed, input } from '@angular/core';
import {
	connectorLabelBlockStyle,
	connectorLabelContainerStyle,
	connectorLabelSegmentStyle,
} from 'ooxml-ui/pptx';
import type { TextSegment, TextStyle } from 'pptx-viewer-core';

/** An `[ngStyle]` map of the label. */
type LabelStyle = Readonly<Record<string, string | undefined>>;

// ---------------------------------------------------------------------------
// Pure exported helpers (tested independently, no Angular dependency)
// ---------------------------------------------------------------------------

/**
 * Style of the outer overlay container.
 *
 * The container fills the connector bounding box, uses flexbox to centre
 * content, and is `pointer-events: none`.
 *
 * @param align - OOXML paragraph alignment token. Variants `justLow`, `dist`,
 *   and `thaiDist` collapse to `justify`; absent or unknown → `center`
 *   (connector-label convention).
 */
export function buildOverlayContainerStyle(align: TextStyle['align'] | undefined): LabelStyle {
	return {
		position: 'absolute',
		inset: '0',
		display: 'flex',
		alignItems: 'center',
		justifyContent: 'center',
		overflow: 'hidden',
		pointerEvents: 'none',
		...connectorLabelContainerStyle(align),
	};
}

/** Style of the inner text-block `<div>`: the paragraph's font and the layout. */
export function buildOverlayBlockStyle(textStyle: TextStyle | undefined): LabelStyle {
	return {
		...connectorLabelBlockStyle(textStyle),
		padding: '0 4px',
		whiteSpace: 'pre-wrap',
		lineHeight: '1.2',
		maxWidth: '100%',
	};
}

/** Style of a single text-run `<span>`, falling back to the paragraph's style. */
export function buildSegmentStyle(
	segment: TextSegment,
	textStyle: TextStyle | undefined,
): LabelStyle {
	return connectorLabelSegmentStyle(segment, textStyle);
}

// ---------------------------------------------------------------------------
// Derived segment type (carries the style so the template loops cleanly)
// ---------------------------------------------------------------------------

/** A `TextSegment` pre-processed with its computed inline style. */
export interface StyledSegment {
	text: string;
	style: LabelStyle;
}

// ---------------------------------------------------------------------------
// Component
// ---------------------------------------------------------------------------

/**
 * `<pptx-connector-text-overlay>`: renders a connector's text label.
 *
 * **Usage** (inside `ConnectorRendererComponent`'s host wrapper `<div>`):
 * ```html
 * @if (hasLabel()) {
 *   <pptx-connector-text-overlay
 *     [text]="element().text"
 *     [segments]="element().textSegments"
 *     [textStyle]="element().textStyle"
 *   />
 * }
 * ```
 *
 * All inputs are optional; the component renders nothing when `text` is falsy
 * or `segments` is empty.
 */
@Component({
	selector: 'pptx-connector-text-overlay',
	standalone: true,
	changeDetection: ChangeDetectionStrategy.OnPush,
	imports: [NgStyle],
	template: `
		@if (hasText()) {
			<div class="pptx-ng-connector-text" [ngStyle]="containerStyle()">
				<div class="pptx-ng-connector-text__block" [ngStyle]="blockStyle()">
					@for (seg of styledSegments(); track $index) {
						<span class="pptx-ng-connector-text__run" [ngStyle]="seg.style">{{ seg.text }}</span>
					}
				</div>
			</div>
		}
	`,
})
export class ConnectorTextOverlayComponent {
	/**
	 * Trimmed plain-text label. When falsy the overlay is not rendered.
	 * This is the `text` property from `ConnectorPptxElement`.
	 */
	readonly text = input<string | undefined>(undefined);

	/**
	 * Per-run rich-text segments from `ConnectorPptxElement.textSegments`.
	 * When absent or empty the overlay is not rendered.
	 */
	readonly segments = input<ReadonlyArray<TextSegment> | undefined>(undefined);

	/**
	 * Paragraph-level text style from `ConnectorPptxElement.textStyle`.
	 * Controls alignment, default font, colour, etc.
	 */
	readonly textStyle = input<TextStyle | undefined>(undefined);

	// -----------------------------------------------------------------------
	// Derived signals
	// -----------------------------------------------------------------------

	/** True when there is a non-empty label to display. */
	readonly hasText = computed(
		() =>
			Boolean(this.text()) && this.segments() !== undefined && (this.segments()?.length ?? 0) > 0,
	);

	/** Inline style for the outer flex container. */
	readonly containerStyle = computed(() => buildOverlayContainerStyle(this.textStyle()?.align));

	/** Inline style for the inner paragraph block. */
	readonly blockStyle = computed(() => buildOverlayBlockStyle(this.textStyle()));

	/** Pre-computed segments with their individual inline styles. */
	readonly styledSegments = computed<StyledSegment[]>(() => {
		const segs = this.segments() ?? [];
		const ts = this.textStyle();
		return segs
			.filter((s) => !s.isParagraphBreak)
			.map((s) => ({ text: s.text, style: buildSegmentStyle(s, ts) }));
	});
}
