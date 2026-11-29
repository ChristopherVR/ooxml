/**
 * DOM half of `a:normAutofit` live shrink: measuring how tall the body would
 * render at a candidate {@link NormAutofitStep}, and the one composed call
 * every binding's inline-text-editor commit handler makes.
 *
 * See `text-autofit-shrink.ts` for the pure decision this measurement feeds.
 *
 * @module render/text-autofit-shrink-measure
 */
import type { TextStyle } from 'ooxml-core/pptx';

import type { NormAutofitShrinkResult, NormAutofitStep } from './text-autofit-shrink';
import { computeNormAutofitShrink } from './text-autofit-shrink';

interface FontSnapshotEntry {
	el: HTMLElement;
	fontSize: number | undefined;
	lineHeight: number | undefined;
}

function snapshotFontSizes(root: HTMLElement): FontSnapshotEntry[] {
	const elements: HTMLElement[] = [root, ...Array.from(root.querySelectorAll<HTMLElement>('*'))];
	return elements.map((el) => {
		const computed = getComputedStyle(el);
		const fontSize = Number.parseFloat(computed.fontSize);
		const lineHeight = Number.parseFloat(computed.lineHeight);
		return {
			el,
			fontSize: Number.isFinite(fontSize) ? fontSize : undefined,
			// `getComputedStyle().lineHeight` resolves to `'normal'` (not a px
			// value) when unset; `Number.parseFloat` on that is `NaN`, which the
			// `Number.isFinite` guard below correctly treats as "leave it alone".
			lineHeight: Number.isFinite(lineHeight) ? lineHeight : undefined,
		};
	});
}

function applyScaledFontSizes(
	snapshot: readonly FontSnapshotEntry[],
	fontFactor: number,
	lineFactor: number,
): void {
	for (let i = 0; i < snapshot.length; i++) {
		const entry = snapshot[i]!;
		if (entry.fontSize !== undefined) {
			entry.el.style.fontSize = `${entry.fontSize * fontFactor}px`;
		}
		if (entry.lineHeight !== undefined) {
			entry.el.style.lineHeight = `${entry.lineHeight * lineFactor}px`;
		}
	}
}

function createOffscreenClone(editorEl: HTMLElement, widthPx: number): HTMLElement {
	const clone = editorEl.cloneNode(true) as HTMLElement;
	if (editorEl instanceof HTMLTextAreaElement && clone instanceof HTMLTextAreaElement) {
		clone.value = editorEl.value;
	}
	clone.style.position = 'fixed';
	clone.style.visibility = 'hidden';
	clone.style.pointerEvents = 'none';
	clone.style.left = '-99999px';
	clone.style.top = '0';
	clone.style.right = 'auto';
	clone.style.bottom = 'auto';
	clone.style.width = `${widthPx}px`;
	clone.style.height = 'auto';
	clone.style.minHeight = '0';
	clone.style.maxHeight = 'none';
	clone.removeAttribute('contenteditable');
	return clone;
}

/**
 * Measure the natural content height (px, insets/padding included, matching
 * `measureAutoFitContentHeightPx`'s convention) that `editorEl` would render
 * at `step`, relative to the `baseline` step already baked into its current
 * rendering (i.e. whatever `autoFitFontScale`/`autoFitLineSpacingReduction`
 * the element carried before this edit).
 */
export function measureNormAutofitStepHeightPx(
	editorEl: HTMLElement,
	widthPx: number,
	baseline: NormAutofitStep,
	step: NormAutofitStep,
): number {
	if (typeof document === 'undefined' || !editorEl.ownerDocument) {
		return 0;
	}
	const doc = editorEl.ownerDocument;
	const clone = createOffscreenClone(editorEl, widthPx);
	doc.body.appendChild(clone);
	try {
		const baselineScale = baseline.fontScale > 0 ? baseline.fontScale : 1;
		const fontFactor = step.fontScale / baselineScale;
		const lineFactor = (1 - step.lnSpcReduction) / (1 - baseline.lnSpcReduction || 1);
		applyScaledFontSizes(snapshotFontSizes(clone), fontFactor, lineFactor);
		return clone.scrollHeight;
	} finally {
		doc.body.removeChild(clone);
	}
}

/**
 * The one call every binding's inline-text-editor commit handler makes for
 * `normAutofit`: build the DOM-measuring callback and hand it to the shared
 * decision, exactly the way `resolveInlineEditAutoFitHeight` composes
 * `spAutoFit`'s measurement and decision.
 *
 * Clones and snapshots computed font sizes once across all candidate steps
 * instead of cloning and re-querying computed styles on every step.
 */
export function resolveInlineEditNormAutofitShrink(
	textStyle: TextStyle | undefined,
	boxHeightPx: number,
	editorEl: HTMLElement | null,
): NormAutofitShrinkResult {
	if (
		!editorEl ||
		textStyle?.autoFitMode !== 'normal' ||
		!(boxHeightPx > 0) ||
		typeof document === 'undefined' ||
		!editorEl.ownerDocument
	) {
		return 'unchanged';
	}
	const baseline: NormAutofitStep = {
		fontScale: textStyle.autoFitFontScale ?? 1,
		lnSpcReduction: textStyle.autoFitLineSpacingReduction ?? 0,
	};
	const baselineScale = baseline.fontScale > 0 ? baseline.fontScale : 1;
	const baselineLine = 1 - baseline.lnSpcReduction || 1;
	const widthPx = editorEl.offsetWidth;
	const doc = editorEl.ownerDocument;
	const clone = createOffscreenClone(editorEl, widthPx);
	doc.body.appendChild(clone);
	try {
		const snapshot = snapshotFontSizes(clone);
		return computeNormAutofitShrink({
			autoFitMode: textStyle.autoFitMode,
			currentFontScale: textStyle.autoFitFontScale,
			currentLnSpcReduction: textStyle.autoFitLineSpacingReduction,
			boxHeightPx,
			measureAtStep: (step) => {
				const fontFactor = step.fontScale / baselineScale;
				const lineFactor = (1 - step.lnSpcReduction) / baselineLine;
				applyScaledFontSizes(snapshot, fontFactor, lineFactor);
				return clone.scrollHeight;
			},
		});
	} finally {
		doc.body.removeChild(clone);
	}
}
