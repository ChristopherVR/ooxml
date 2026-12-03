import { segmentByScript } from '../../text/unicode-script-detection';
import type { SectionDocumentGrid } from '../section-model';
import type { LayoutBlock, LayoutRun } from './input';
import { ptToPx, twipsToPx } from './units';

const CHAR_SPACE_UNITS_PER_POINT = 4096;

function gridCharacterSpacing(run: LayoutRun, spacingPx: number): LayoutRun[] {
	if (
		run.snapToGrid === false ||
		run.synthetic ||
		run.hidden ||
		run.object ||
		(run.sourceLength !== undefined && run.sourceLength !== run.text.length)
	)
		return [run];
	const pieces = segmentByScript(run.text);
	if (!pieces.some(({ script }) => script === 'eastAsia')) return [run];
	const { breakAfter, ...style } = run;
	return pieces.map(({ text, script }, index) => ({
		...style,
		text,
		sourceLength: text.length,
		...(script === 'eastAsia' && {
			characterSpacingPx: (run.characterSpacingPx ?? 0) + spacingPx,
		}),
		...(index === pieces.length - 1 && breakAfter && { breakAfter }),
	}));
}

/** Apply section grid settings to body paragraphs, after adapting their ordinary formatting. */
export function applyDocumentGrid(
	block: LayoutBlock,
	grid: SectionDocumentGrid | undefined,
): LayoutBlock {
	if (block.kind !== 'paragraph' || (grid?.type !== 'linesAndChars' && grid?.type !== 'lines'))
		return block;
	const gridLinePitchPx = grid.linePitchTwips ? twipsToPx(grid.linePitchTwips) : 0;
	const spacingPx =
		grid.type === 'linesAndChars' ? ptToPx((grid.charSpace ?? 0) / CHAR_SPACE_UNITS_PER_POINT) : 0;
	return {
		...block,
		...(gridLinePitchPx > 0 && block.snapToGrid !== false && { gridLinePitchPx }),
		runs:
			spacingPx === 0
				? block.runs
				: block.runs.flatMap((run) => gridCharacterSpacing(run, spacingPx)),
	};
}
