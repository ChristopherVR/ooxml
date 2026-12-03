/**
 * No-break spaces read from a justified line's geometry. Justification moves every word space of
 * a line by one shared amount (wider, or narrower when the producer squeezes) and leaves a
 * no-break space at its own width: in a line where at least two spaces moved by the same amount
 * (well beyond what pair kerning moves a space by) and they clearly outnumber the spaces drawn at
 * their width, a space drawn at its width is a no-break space. Text after a tab is justified apart (Word
 * justifies only the text after a line's last tab), so each stretch between tabs is read alone.
 */

export const NO_BREAK_SPACE = '\u00a0';

/** A space moved by at least this share of its font size was stretched or squeezed. */
const MOVED = 0.03;
/** A space within this share of its font size of its own width was left alone. */
const KEPT = 0.015;
/**
 * The shared move of a justified stretch is at least this share of the font size. Pair kerning
 * after a space (space-A, space-T, space-Y) reaches about 0.055 em in common fonts and up to about
 * 0.09 em in some, so a smaller shared move can be kerning, not justification.
 */
const JUSTIFIED_MOVE = 0.1;
/** Moved spaces outnumber the spaces left at their width at least this many times over. */
const OUTNUMBER = 2;
/** The spread allowed between the moved spaces of one stretch: this share of the size... */
const SPREAD = 0.02;
/** ...or this share of the amount they moved by, whichever is larger. */
const SPREAD_SHARE = 0.1;

export interface SpacedText {
	text: string;
	size: number;
}

interface Space<T> {
	piece: T;
	index: number;
	/** Points drawn beyond the space glyph's own advance (undefined: not measured). */
	gap: number | undefined;
}

/**
 * Turns the spaces of `pieces` (one line, left to right) that a justified stretch left at their
 * own width into no-break spaces. `gaps` gives a piece's measured spaces (see
 * `PdfTextSpan.spaceGaps`). Returns how many spaces it turned, and how many stretches were
 * justified (whose spaces are known: moved ones are breaking spaces).
 */
export function markNoBreakSpaces<T extends SpacedText>(
	pieces: readonly T[],
	gaps: (piece: T) => ReadonlyMap<number, number> | undefined,
): { turned: number; justified: number } {
	const stretches: Space<T>[][] = [[]];
	for (const piece of pieces) {
		const measured = gaps(piece);
		for (let index = 0; index < piece.text.length; index++) {
			const char = piece.text[index];
			if (char === '\t') stretches.push([]);
			if (char !== ' ') continue;
			// Two spaces in a row: which one a stretch moved is not known.
			const double = piece.text[index - 1] === ' ' || piece.text[index + 1] === ' ';
			stretches[stretches.length - 1]!.push({
				piece,
				index,
				gap: double ? undefined : measured?.get(index),
			});
		}
	}
	const turned = new Map<T, number[]>();
	let count = 0;
	let justified = 0;
	for (const spaces of stretches) {
		const moved = spaces.filter(
			({ piece, gap }) => gap !== undefined && Math.abs(gap) >= MOVED * piece.size,
		);
		if (moved.length < 2) continue;
		const amounts = moved.map(({ gap }) => gap!).sort((a, b) => a - b);
		const low = amounts[0]!;
		const high = amounts[amounts.length - 1]!;
		if (Math.sign(low) !== Math.sign(high)) continue;
		const median = amounts[amounts.length >> 1]!;
		const size = Math.max(...moved.map(({ piece }) => piece.size));
		if (high - low > Math.max(SPREAD * size, SPREAD_SHARE * Math.abs(median))) continue;
		// Kerning moves a few spaces by a small amount; justification moves most of them further.
		if (Math.abs(median) < JUSTIFIED_MOVE * size) continue;
		const kept = spaces.filter(
			({ piece, gap }) => gap !== undefined && Math.abs(gap) <= KEPT * piece.size,
		);
		if (moved.length < OUTNUMBER * kept.length) continue;
		justified++;
		for (const space of kept) {
			const list = turned.get(space.piece) ?? [];
			list.push(space.index);
			turned.set(space.piece, list);
			count++;
		}
	}
	for (const [piece, indexes] of turned) {
		// Indexes count UTF-16 code units, as `split('')` does.
		const units = piece.text.split('');
		for (const index of indexes) units[index] = NO_BREAK_SPACE;
		piece.text = units.join('');
	}
	return { turned: count, justified };
}

/** Where the typography of several languages puts a no-break space. */
export type SpaceContext = 'before-mark' | 'after-quote' | 'digits' | 'number-sign' | 'unit';

/** The typographic context of the space at `index` of `text`, when no-break spaces go there. */
export function spaceContext(text: string, index: number): SpaceContext | undefined {
	const before = text.slice(Math.max(0, index - 8), index);
	const after = text.slice(index + 1, index + 9);
	if (/^[:;!?\u00bb]/.test(after)) return 'before-mark';
	if (/\u00ab$/.test(before)) return 'after-quote';
	if (/(?:^|[^\d.,])\d{1,3}$/.test(before) && /^\d{3}(?!\d)/.test(after)) return 'digits';
	if (/(?:^|[^\p{L}])[nN]\u00b0$|\u00a7$/u.test(before)) return 'number-sign';
	if (/\d$/.test(before) && /^[\u20ac%]/.test(after)) return 'unit';
	return undefined;
}

/** A context takes no-break spaces in the other lines when justified lines show this many... */
const LEARNED = 3;
/** ...and at most this share of breaking spaces in it. */
const AGAINST = 0.1;

interface SpacedLine {
	text: string;
	fragments: SpacedText[];
	justified?: true;
}

/**
 * Lines justification did not move keep no geometry to tell a no-break space from a breaking one.
 * Where the document's justified lines show a context (see `spaceContext`) taking no-break spaces
 * and (almost) never a breaking one, the spaces of that context in the other lines become
 * no-break spaces too. Justified lines are left as their geometry reads. Returns how many spaces
 * it turned.
 */
export function learnNoBreakSpaces(lines: readonly SpacedLine[]): number {
	const seen = new Map<SpaceContext, { kept: number; broken: number }>();
	for (const line of lines) {
		if (!line.justified) continue;
		const text = line.fragments.map((fragment) => fragment.text).join('');
		for (let index = 0; index < text.length; index++) {
			const char = text[index];
			if (char !== ' ' && char !== NO_BREAK_SPACE) continue;
			const context = spaceContext(text, index);
			if (!context) continue;
			const counts = seen.get(context) ?? { kept: 0, broken: 0 };
			if (char === NO_BREAK_SPACE) counts.kept++;
			else counts.broken++;
			seen.set(context, counts);
		}
	}
	const learned = new Set<SpaceContext>();
	for (const [context, { kept, broken }] of seen)
		if (kept >= LEARNED && broken <= AGAINST * (kept + broken)) learned.add(context);
	if (!learned.size) return 0;
	let count = 0;
	for (const line of lines) {
		if (line.justified) continue;
		const before = line.fragments.map((fragment) => fragment.text).join('');
		let offset = 0;
		let changed = false;
		for (const fragment of line.fragments) {
			const units = fragment.text.split('');
			units.forEach((char, index) => {
				const at = offset + index;
				if (char !== ' ' || before[at - 1] === ' ' || before[at + 1] === ' ') return;
				const context = spaceContext(before, at);
				if (!context || !learned.has(context)) return;
				units[index] = NO_BREAK_SPACE;
				changed = true;
				count++;
			});
			offset += fragment.text.length;
			fragment.text = units.join('');
		}
		if (changed) line.text = line.fragments.map((fragment) => fragment.text).join('');
	}
	return count;
}
