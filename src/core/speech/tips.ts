/**
 * The short remarks during a rehearsal: one at a time, the most useful first, and never the same
 * one again at once.
 *
 * @module speech/tips
 */
import type { CoachWording } from './languages';
import type { PaceReport, PaceTarget } from './types';

export const MINUTE = 60_000;
/** Least speech a pace is worked out from. */
export const LEAST_STEP_MS = 10_000;
/** The latest speech a tip about pace looks at. */
const LATEST_MS = 20_000;
const TIP_GAP_MS = 8000;
/** The same tip does not come back sooner. */
const SAME_TIP_MS = 30_000;
const FILLERS_FOR_TIP = 3;

export type CoachTipKind =
	| 'slowDown'
	| 'speedUp'
	| 'filler'
	| 'wording'
	| 'reading'
	| 'flat'
	| 'goodPace';

export interface CoachTip {
	kind: CoachTipKind;
	/** The filler or the wording it is about. */
	word?: string | undefined;
	suggestion?: string | undefined;
}

export function verdictOf(pace: number, { min, max }: PaceTarget): PaceReport['verdict'] {
	if (pace < min) return 'slow';
	return pace > max ? 'fast' : 'good';
}

export interface CoachTips {
	hearPace(endMs: number, words: number, speechMs: number): void;
	hearFiller(word: string, count: number): void;
	hearWording(wording: CoachWording): void;
	next(nowMs: number, slide: { index: number; isRead: boolean }): CoachTip | undefined;
}

export function createTips({
	target,
	isFlat,
}: {
	target: PaceTarget | undefined;
	isFlat: () => boolean;
}): CoachTips {
	const latest: Array<{ endMs: number; words: number; speechMs: number }> = [];
	const fillers = new Map<string, number>();
	let wording: CoachWording | undefined;
	const readSlides = new Set<number>();
	const lastTips = new Map<CoachTipKind, number>();
	let lastTip = -Infinity;

	function forget(nowMs: number): void {
		while (latest[0] && latest[0].endMs < nowMs - LATEST_MS) latest.shift();
	}

	function latestVerdict(nowMs: number): PaceReport['verdict'] | undefined {
		forget(nowMs);
		const speech = latest.reduce((total, item) => total + item.speechMs, 0);
		if (!target || speech < LEAST_STEP_MS) return undefined;
		const words = latest.reduce((total, item) => total + item.words, 0);
		return verdictOf((words / speech) * MINUTE, target);
	}

	return {
		hearPace(endMs, words, speechMs) {
			latest.push({ endMs, words, speechMs });
			forget(endMs);
		},
		hearFiller(word, count) {
			fillers.set(word, (fillers.get(word) ?? 0) + count);
		},
		hearWording(entry) {
			wording = entry;
		},
		next(nowMs, { index, isRead }) {
			if (nowMs - lastTip < TIP_GAP_MS) return undefined;
			const isReady = (kind: CoachTipKind): boolean =>
				nowMs - (lastTips.get(kind) ?? -Infinity) >= SAME_TIP_MS;
			const give = (tip: CoachTip): CoachTip => {
				lastTips.set(tip.kind, nowMs);
				lastTip = nowMs;
				return tip;
			};
			// A remark about wording only helps right after it was said.
			const said = wording;
			wording = undefined;
			if (said && isReady('wording')) {
				return give({ kind: 'wording', word: said.phrase, suggestion: said.suggestion });
			}
			if (isRead && !readSlides.has(index) && isReady('reading')) {
				readSlides.add(index);
				return give({ kind: 'reading' });
			}
			const [most] = [...fillers].sort(([, a], [, b]) => b - a);
			const count = [...fillers.values()].reduce((total, value) => total + value, 0);
			if (most && count >= FILLERS_FOR_TIP && isReady('filler')) {
				fillers.clear();
				return give({ kind: 'filler', word: most[0] });
			}
			const verdict = latestVerdict(nowMs);
			if (verdict === 'fast' && isReady('slowDown')) return give({ kind: 'slowDown' });
			if (verdict === 'slow' && isReady('speedUp')) return give({ kind: 'speedUp' });
			if (isFlat()) return isReady('flat') ? give({ kind: 'flat' }) : undefined;
			return verdict === 'good' && isReady('goodPace') ? give({ kind: 'goodPace' }) : undefined;
		},
	};
}
