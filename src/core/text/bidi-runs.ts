// The runs of a paragraph for the Unicode Bidirectional Algorithm (UAX #9): `w:dir`, `w:bdo` and
// run-level right-to-left flags put around the text that `bidi-levels.ts` resolves.
import type { BidiControl, BidiDirection, BidiFragmentInput } from './bidi';
import { bidiLevels } from './bidi-levels';

const RTL_RUN: readonly BidiControl[] = [{ kind: 'dir', direction: 'rtl' }];
const CONTROL_CHARACTERS = {
	dir: { ltr: '\u202a', rtl: '\u202b' },
	bdo: { ltr: '\u202d', rtl: '\u202e' },
} as const;

/**
 * The UAX #9 levels of `runs`, the text of one paragraph: `levels` for each UTF-16 unit of them and
 * the controls put around them, and where each run starts in it. `w:dir` and `w:bdo` are the
 * embeddings and overrides of the algorithm; a right-to-left run without them is embedded too.
 */
export function resolveBidiRuns(
	runs: readonly BidiFragmentInput[],
	baseDirection: BidiDirection = 'ltr',
): { levels: Uint8Array; starts: number[] } {
	let text = '';
	let open: readonly BidiControl[] = [];
	const starts = runs.map((run) => {
		const controls = run.bidiControls?.length
			? run.bidiControls
			: run.rtl && baseDirection === 'ltr'
				? RTL_RUN
				: [];
		let same = 0;
		while (
			same < Math.min(open.length, controls.length) &&
			open[same]!.kind === controls[same]!.kind &&
			open[same]!.direction === controls[same]!.direction
		)
			same++;
		text += '\u202c'.repeat(open.length - same);
		for (const { kind, direction } of controls.slice(same))
			text += CONTROL_CHARACTERS[kind][direction];
		open = controls;
		const start = text.length;
		text += run.text;
		return start;
	});
	return { levels: bidiLevels(text, baseDirection), starts };
}

/** The level of the first letter or digit of `text`, whose levels start at `at`, else of its start. */
export const leadingLevel = (levels: Uint8Array, at: number, text: string): number | undefined =>
	levels[at + Math.max(0, text.search(/[\p{L}\p{N}]/u))];
