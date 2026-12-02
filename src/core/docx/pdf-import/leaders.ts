/**
 * Dot leaders (a table of contents, an index): a run of dots between a line's text and a short
 * item at its right end, such as a page number, becomes a tab to a right-aligned tab stop with a
 * dot leader, as Word writes it.
 */
import type { Line } from './lines';
import type { ParagraphBlock, TextArea } from './paragraphs';

const DOTS = /^[\s.\u2026\u00b7_]*$/;

export interface LeaderTab {
	/** Points from the text area's left edge. */
	position: number;
	align?: 'left' | 'right';
	leader?: 'dot' | 'underscore';
}

export function applyLeaders(lines: Line[]): void {
	for (const line of lines) {
		const { fragments } = line;
		let last = fragments.length;
		while (last > 0 && !fragments[last - 1]!.text.trim()) last--;
		let end = last;
		while (end > 0 && !DOTS.test(fragments[end - 1]!.text)) end--;
		let start = end;
		while (start > 0 && DOTS.test(fragments[start - 1]!.text)) start--;
		const leader = fragments
			.slice(start, end)
			.map((fragment) => fragment.text)
			.join('');
		const tail = fragments
			.slice(end, last)
			.map((fragment) => fragment.text)
			.join('')
			.trim();
		const dots = leader.replace(/\s/g, '');
		if (start === 0 || dots.length < 4 || !tail || tail.length > 12) continue;
		const kind: LeaderTab['leader'] = dots.startsWith('_') ? 'underscore' : 'dot';
		const before = fragments[start - 1]!;
		before.text = before.text.replace(/\s+$/, '');
		// The tab keeps where the right-aligned item ends, for the paragraph's tab stop.
		const tab = { ...fragments[start]!, text: '\t', leader: { kind, right: line.right } };
		const rest = fragments
			.slice(end)
			.map((fragment, index) =>
				index === 0 ? { ...fragment, text: fragment.text.replace(/^\s+/, '') } : fragment,
			);
		line.fragments = [...fragments.slice(0, start), tab, ...rest];
		line.text = line.fragments.map((fragment) => fragment.text).join('');
	}
}

/** The leader tab stops of a paragraph whose lines had dot leaders. */
export function leaderTabs(blocks: ParagraphBlock[], area: TextArea): void {
	for (const block of blocks) {
		const ends = block.fragments.flatMap((fragment) => fragment.leader ?? []);
		if (!ends.length) continue;
		const right = Math.max(...ends.map((item) => item.right));
		block.tabs = [
			{ position: Math.min(right, area.right) - area.left, align: 'right', leader: ends[0]!.kind },
		];
	}
}

/**
 * Tab stops for plain `<w:tab/>` gaps (without dot leaders) so text after a tab lands where the
 * PDF placed it rather than on the reader's default stops (#573).
 */
export function plainTabStops(blocks: ParagraphBlock[], area: TextArea): void {
	const width = area.right - area.left;
	for (const block of blocks) {
		if (block.tabs?.length) continue;
		if (!block.fragments.some((fragment) => !fragment.leader && fragment.text.includes('\t')))
			continue;
		const stops: LeaderTab[] = [];
		for (const line of block.lines) {
			const frags = line.fragments;
			for (let i = 0; i < frags.length - 1; i++) {
				const frag = frags[i]!;
				if (frag.leader || !frag.text.endsWith('\t')) continue;
				const next = frags[i + 1]!;
				// Collect the segment up to the next tab or end of line.
				let endIdx = i + 1;
				while (endIdx < frags.length - 1 && !frags[endIdx]!.text.endsWith('\t')) endIdx++;
				const last = frags[endIdx]!;
				const isLastSegment = endIdx === frags.length - 1;
				const segStart = next.x;
				const trailing = last.text.length - last.text.trimEnd().length;
				const trimWidth =
					trailing > 0
						? Math.min(
								last.width * (trailing / Math.max(1, last.text.length)),
								trailing * 0.28 * last.size,
							)
						: 0;
				const segEnd = last.x + Math.max(0, last.width - trimWidth);
				const tolerance = Math.max(4, line.size * 0.4);
				const rightAligned =
					isLastSegment &&
					Math.abs(area.right - segEnd) < tolerance &&
					segStart - area.left > width * 0.45;
				const position = Math.max(0, (rightAligned ? segEnd : segStart) - area.left);
				if (position < 2) continue;
				if (!stops.some((stop) => Math.abs(stop.position - position) < 2)) {
					stops.push({ position, align: rightAligned ? 'right' : 'left' });
				}
			}
		}
		if (stops.length) {
			stops.sort((a, b) => a.position - b.position);
			block.tabs = stops;
		}
	}
}
