/**
 * The size a bullet marker is drawn at, in its own module: the SVG exporter imports it, and
 * `bullet-list` pulls in the `ooxml-core/pptx` entry, which loads the handler that imports the
 * exporter, so importing it from there made a cycle.
 */
import type { ParagraphBulletResult } from './bullet-list';

/**
 * The bullet marker's own size in px, or `undefined` when it follows the text: `a:buSzPts` is an
 * absolute size in points (the model's run sizes are px, 96 per inch), `a:buSzPct` a share of the
 * first run's size, and an autofit `fontScale` shrinks the run-relative sizes with the text.
 * Shared by the screen renderer and the SVG exporter so a marker has one size everywhere.
 */
export function bulletMarkerFontSize(
	bullet: Pick<ParagraphBulletResult, 'sizePts' | 'sizePercent'>,
	runFontSize: number | undefined,
	fontScale = 1,
): number | undefined {
	if (typeof bullet.sizePts === 'number') return bullet.sizePts * (96 / 72);
	if (typeof runFontSize !== 'number') return undefined;
	if (typeof bullet.sizePercent === 'number') {
		return runFontSize * fontScale * (bullet.sizePercent / 100);
	}
	return fontScale !== 1 ? runFontSize * fontScale : undefined;
}
