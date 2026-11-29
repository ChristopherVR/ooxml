/**
 * The editors' entry to small caps: it marks a run and hands the drawing to `small-caps-dom`,
 * which is loaded on demand (only an editor holding a small-caps run needs it, and the view starts
 * loading it as soon as it draws one, so it is normally there by the time a run is edited).
 *
 * @module render/small-caps-editor
 */
import type { TextSegment } from 'ooxml-core/pptx';

import { strikeLayer } from 'ooxml-core/pptx/editor/render/small-caps-parts';

import type { RunFontSpec } from './text-metric-tracking';
import { resolveFontAscentPx } from './text-metric-tracking';
import { nestSmallCaps } from './text-run-small-caps';
import { authoredLetterSpacingPx } from './text-run-spacing';

/** Marks a small-caps run's span in an editor. */
export const SMALL_CAPS_RUN_ATTRIBUTE = 'data-pptx-small-caps-run';
/** Marks a part span inside such a run (`small` on a lowercase part). */
export const SMALL_CAPS_PART_ATTRIBUTE = 'data-pptx-caps-part';

type SmallCapsDom = typeof import('./small-caps-dom');
let loaded: SmallCapsDom | undefined;
let loading: Promise<SmallCapsDom> | undefined;

/** Load the editors' small caps helper (once). */
export function loadSmallCapsEditor(): Promise<SmallCapsDom> {
	loading ??= import('./small-caps-dom').then((module) => (loaded = module));
	return loading;
}

/** What `small-caps-dom` draws with (it imports nothing, so this code stays in the view's chunk). */
const tools = {
	nestSmallCaps,
	authoredLetterSpacingPx,
	partAttribute: SMALL_CAPS_PART_ATTRIBUTE,
	strikeLayer: (font: RunFontSpec, double: boolean) =>
		strikeLayer(font, resolveFontAscentPx(font), double),
};
export type SmallCapsTools = typeof tools;

/**
 * Draw an editor run `span` (styled as the run) with `text` in small caps and re-split it as it is
 * typed into: at once when the helper is loaded, else as soon as it is (the span shows `text`
 * until then). `surface` is the editor to watch; without it, the span's editable ancestor.
 */
export function fillEditorSmallCaps(
	span: HTMLElement,
	text: string,
	font: RunFontSpec,
	segmentStyle: TextSegment['style'],
	surface?: HTMLElement,
	/** Add PowerPoint's metric tracking (shape text); table cells draw the authored spacing only. */
	track = true,
): void {
	span.setAttribute(SMALL_CAPS_RUN_ATTRIBUTE, '');
	span.textContent = text;
	const fill = (dom: SmallCapsDom) =>
		dom.fillSmallCapsRun(span, font, segmentStyle, surface, tools, track);
	if (loaded) {
		fill(loaded);
	} else {
		void loadSmallCapsEditor().then(fill);
	}
}
