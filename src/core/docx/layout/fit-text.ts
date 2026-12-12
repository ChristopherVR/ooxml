import { effectiveTextScalePercent } from '../simple-types';
import type { LayoutRun } from './input';
import type { TextMeasurer } from './measure';
import { runTextWidth } from './paragraph-tokens';
import { twipsToPx } from './units';

/** Apply one horizontal scale to the whole w:fitText group after resolving script and glyph
 * fallback fonts. A source run without an id still shares its width across its own pieces. */
export function fitTextRuns(runs: LayoutRun[], measurer?: TextMeasurer): LayoutRun[] {
	if (!measurer) return runs;
	let start = 0;
	while (start < runs.length) {
		const fit = runs[start]!.fitText;
		if (!fit?.widthTwips) {
			start++;
			continue;
		}
		let end = start;
		let natural = 0;
		let supported = true;
		while (end < runs.length) {
			const run = runs[end]!;
			if (run.fitText !== fit && (fit.id === undefined || fit.id !== run.fitText?.id)) break;
			end++;
			if (run.hidden) continue;
			if (run.object || run.breakAfter || /[\r\n\t]/.test(run.text)) supported = false;
			else natural += runTextWidth(run.text, run, measurer);
		}
		const factor = twipsToPx(fit.widthTwips) / natural;
		if (supported && factor > 0 && Number.isFinite(factor)) {
			for (let i = start; i < end; i++) {
				const run = runs[i]!;
				runs[i] = {
					...run,
					textScalePercent: effectiveTextScalePercent(run.textScalePercent) * factor,
					...(run.characterSpacingPx !== undefined
						? { characterSpacingPx: run.characterSpacingPx * factor }
						: {}),
				};
			}
		}
		start = end;
	}
	return runs;
}
