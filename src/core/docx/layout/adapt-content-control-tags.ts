import type { ContentControl, TextRun } from '../model';
import type { LayoutRun } from './input';
import type { BlockContentControlTags } from './block-content-control-tags';
import { contentControlTagMetrics } from './content-control-tag-metrics';

function tag(control: ContentControl, edge: 'start' | 'end', uncounted = false): LayoutRun {
	const structural = control.level !== 'inline';
	return {
		...(uncounted && { contentControlTagUncounted: true as const }),
		text: edge === 'start' || structural ? (control.alias ?? '').replace(/\s+/g, ' ').trim() : '',
		contentControlTag: edge,
		...(structural && { blockContentControlTag: true }),
		synthetic: true,
		sourceLength: 0,
		fontSizePt: contentControlTagMetrics.fontSizePt,
		fontFamily: contentControlTagMetrics.fontFamily,
	};
}

/** Adds the enclosing controls' tags outside any inline tags already in the paragraph. */
export function adaptBlockContentControlTags(
	runs: LayoutRun[],
	edges: BlockContentControlTags,
): LayoutRun[] {
	return [
		...edges.start.map((control) => tag(control, 'start')),
		...runs,
		...edges.end.map((control) => tag(control, 'end')),
	];
}

/** Every control around a run, outermost first, whatever its appearance. */
const fullChain = (run: TextRun): ContentControl[] => [
	...(run.outerContentControls ?? []),
	...(run.contentControl ? [run.contentControl] : []),
];

/** A span can include several source runs and each can produce several font runs. */
export function adaptContentControlTags(
	runs: readonly TextRun[],
	adapt: (run: TextRun) => LayoutRun[],
	endChangesFormatting: (control: ContentControl) => boolean = () => false,
): LayoutRun[] {
	const result: LayoutRun[] = [];
	const open: { control: ContentControl; visible: boolean; uncounted: boolean }[] = [];
	let previousChain: ContentControl[] = [];
	const closeTo = (chain: readonly ContentControl[]) => {
		let keep = 0;
		while (keep < previousChain.length && previousChain[keep]?.id === chain[keep]?.id) keep++;
		const closed = previousChain.slice(keep);
		const afterUntagged = closed.some((control) => control.appearance !== 'tags');
		let changesEnd = false;
		for (const control of closed.reverse()) {
			changesEnd ||= afterUntagged && endChangesFormatting(control);
			if (control.appearance !== 'tags') continue;
			const entry = open.pop();
			if (entry?.visible) result.push(tag(control, 'end', afterUntagged && !changesEnd));
		}
		previousChain = [...chain];
		return { keep, afterUntagged };
	};
	for (const run of runs) {
		const chain = fullChain(run);
		const { keep, afterUntagged } = closeTo(chain);
		for (const control of chain.slice(keep))
			if (control.appearance === 'tags')
				open.push({ control, visible: false, uncounted: afterUntagged });
		for (const part of adapt(run)) {
			if (!part.hidden)
				for (const entry of open)
					if (!entry.visible) {
						entry.visible = true;
						result.push(tag(entry.control, 'start', entry.uncounted));
					}
			result.push(part);
		}
	}
	closeTo([]);
	return result;
}
