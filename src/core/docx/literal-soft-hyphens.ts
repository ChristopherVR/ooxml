import { SOFT_HYPHEN } from '../text/hyphenation';
import type { TextRun } from './model-run';

/** Ordinals count only U+00AD, so ordinary edits before a hyphen leave its origin intact. */
export function isLiteralSoftHyphen(run: TextRun, ordinal: number): boolean {
	return run.literalSoftHyphens === true || run.literalSoftHyphens?.includes(ordinal) === true;
}

/** Slice run text and rebase the literal hyphen ordinals when a formatting edit splits the run. */
export function sliceRunText(run: TextRun, from: number, to?: number): TextRun {
	const text = run.text.slice(from, to);
	const slice = { ...run, text };
	const literal = run.literalSoftHyphens;
	if (!literal || !text.includes(SOFT_HYPHEN)) {
		delete slice.literalSoftHyphens;
	} else if (literal !== true) {
		const first = run.text.slice(0, from).split(SOFT_HYPHEN).length - 1;
		const count = text.split(SOFT_HYPHEN).length - 1;
		const ordinals = literal
			.filter((ordinal) => ordinal >= first && ordinal < first + count)
			.map((ordinal) => ordinal - first);
		if (ordinals.length) slice.literalSoftHyphens = ordinals.length === count ? true : ordinals;
		else delete slice.literalSoftHyphens;
	}
	return slice;
}
