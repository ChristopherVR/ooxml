import type { LayoutObject, LayoutRun } from './input';
import { overstrikeObject } from './legacy-eq';
import type { TextMeasurer } from './measure';
import { sourceLengthOf } from './paragraph-tokens';
import { graphemesOf } from './text-breaks';
import { DEFAULT_FONT_SIZE_PT } from './units';

const pairs = { round: '()', square: '[]', angle: '〈〉', curly: '{}', none: '' };
const identity = (run: LayoutRun) => [run];

function singleLine(runs: LayoutRun[], measurer: TextMeasurer): LayoutObject | undefined {
	return overstrikeObject({ align: 'c', operands: [{ offsetPt: 0, runs }] }, identity, measurer);
}

function rotate(runs: LayoutRun[], measurer: TextMeasurer): LayoutObject | undefined {
	const line = singleLine(runs, measurer);
	if (!line?.inlineText) return undefined;
	const { widthPx: heightPx, heightPx: widthPx } = line;
	return {
		...line,
		widthPx,
		heightPx,
		descentPx: Math.min(heightPx, line.descentPx ?? 0),
		inlineText: {
			widthPx,
			heightPx,
			rotation: 270,
			frame: { xPx: 0, yPx: 0, widthPx, heightPx },
			blocks: line.inlineText.blocks,
		},
	};
}

/** Two lines in one. Balance whole graphemes across the rows, keeping all font boundaries. */
function combine(runs: LayoutRun[], measurer: TextMeasurer): LayoutObject | undefined {
	const first = runs[0]!;
	const text = runs.map((run) => run.text).join('');
	const chars = graphemesOf(text);
	const cut = chars.slice(0, Math.ceil(chars.length / 2)).join('').length;
	const top: LayoutRun[] = [];
	const bottom: LayoutRun[] = [];
	let at = 0;
	let size = 0;
	for (const run of runs) {
		const fontSizePt = (run.fontSizePt ?? DEFAULT_FONT_SIZE_PT) / 2;
		size = Math.max(size, fontSizePt);
		const offset = Math.max(0, cut - at);
		if (offset > 0) top.push({ ...run, fontSizePt, text: run.text.slice(0, offset) });
		if (offset < run.text.length) bottom.push({ ...run, fontSizePt, text: run.text.slice(offset) });
		at += run.text.length;
	}
	const operands = [{ runs: top, offsetPt: bottom.length ? size : size / 2 }];
	if (bottom.length) operands.push({ runs: bottom, offsetPt: 0 });
	const box = overstrikeObject({ align: 'c', operands }, identity, measurer);
	if (!box?.inlineText) return undefined;
	const pair = pairs[first.eastAsianLayout?.combineBrackets ?? 'none'];
	if (!pair) return box;
	const sides = [...pair].map((text) => singleLine([{ ...first, text }], measurer));
	const [left, right] = sides;
	if (!left?.inlineText || !right?.inlineText) return undefined;
	const boxes = [left, box, right];
	const ascent = Math.max(...boxes.map((part) => part.heightPx - (part.descentPx ?? 0)));
	const descentPx = Math.max(...boxes.map((part) => part.descentPx ?? 0));
	const heightPx = ascent + descentPx;
	let widthPx = 0;
	const blocks = boxes.flatMap((part) => {
		const x = widthPx;
		const y = ascent - part.heightPx + (part.descentPx ?? 0);
		widthPx += part.widthPx;
		return part.inlineText!.blocks.map((block) => ({
			...block,
			xPx: x + (block.xPx ?? 0),
			yPx: y + block.yPx,
		}));
	});
	return {
		...box,
		widthPx,
		heightPx,
		descentPx,
		inlineText: { widthPx, heightPx, frame: { xPx: 0, yPx: 0, widthPx, heightPx }, blocks },
	};
}

/** MS-OI29500 2.1.75. A fit overrides combination, and combination overrides rotation. */
export function eastAsianRuns(
	runs: LayoutRun[],
	measurer: TextMeasurer | undefined,
	rtl: boolean,
): LayoutRun[] {
	if (!measurer || !runs.some((run) => run.eastAsianLayout)) return runs;
	const result: LayoutRun[] = [];
	const settings = (run: LayoutRun) =>
		run.hidden ||
		run.object ||
		run.marker ||
		run.fitText ||
		run.breakAfter ||
		!run.text ||
		/[\t\r\n]/.test(run.text) ||
		!!run.rtl !== rtl
			? undefined
			: run.eastAsianLayout;
	for (let i = 0; i < runs.length;) {
		const first = runs[i]!;
		const layout = settings(first);
		if (!layout?.combine && !layout?.vert) {
			result.push(first);
			i++;
			continue;
		}
		let end = i + 1;
		while (end < runs.length) {
			const next = settings(runs[end]!);
			if (
				!next ||
				(next !== layout && (layout.id === undefined || next.id !== layout.id)) ||
				!!layout.combine !== !!next.combine ||
				(!layout.combine && !next.vert)
			)
				break;
			end++;
		}
		const pieces = runs.slice(i, end);
		const object = layout.combine ? combine(pieces, measurer) : rotate(pieces, measurer);
		if (object) {
			const sourceLength = pieces.reduce((n, run) => n + sourceLengthOf(run), 0);
			result.push({ text: '', object, sourceLength });
		} else for (const run of pieces) result.push(run);
		i = end;
	}
	return result;
}
