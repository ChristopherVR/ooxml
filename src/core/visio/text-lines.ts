import type { VisioTabStop } from './shape-sections-types';
import type { VisioTextRun } from './model';
import { visioTabPlace, visioTabStop } from './tab-stops';
import { fontShares } from './run-measures';
import { SOFT_HYPHEN, visioTextUnits, type VisioTextUnit } from './text-breaks';

/** Widths in inches, as everything here. */
export interface VisioTextLine {
	runs: VisioTextRun[];
	/** The advance of the line up to its last visible character. */
	width: number;
	/** The advance of the spaces that hang at its end: they count for nothing but `TEXTWIDTH`. */
	hanging: number;
	/** The largest font size on the line, its spaces and paragraph mark included. */
	size: number;
	/**
	 * What its line spacing is a multiple of: that size, or more where fonts mix, being the most that
	 * any of them has above the baseline and the most that any has below it.
	 */
	extent: number;
	/** Whether it starts after a line break within its paragraph. */
	afterBreak?: boolean;
}

export interface VisioLineBreaking {
	/** The room for the line with this index. */
	room(index: number): number;
	measure(text: string, run: VisioTextRun): number;
	/** Whether text of `width` stays on a line with this much room; exact by default. */
	fits?(width: number, room: number): boolean;
	tabs?: readonly VisioTabStop[];
	/** The spacing of the stops past the last one. */
	tabSpacing?: number;
	/** Where the line with this index starts, from where its tab stops are measured. */
	start?(index: number): number;
	/** Whether the text belongs to a right-to-left paragraph, where few spaces hang. */
	rtl?: boolean;
	/** The run the paragraph mark belongs to: its size counts on the last line. */
	mark: VisioTextRun;
	/** The bullet, which counts on the first line where its font is known. */
	bullet?: VisioTextRun | undefined;
	/** Called before each line and each styled fragment is made, to bound them. */
	line?(): void;
	fragment?(): void;
}

/** Text exactly as wide as its box goes to the next line in Visio; a sum may be off by this much. */
const ROUNDING = 1e-6;
const exact = (width: number, room: number) => width < room - ROUNDING;

const sameStyle = (a: VisioTextRun, b: VisioTextRun): boolean =>
	a.fontFamily === b.fontFamily &&
	a.fallbackFont === b.fallbackFont &&
	a.fontSize === b.fontSize &&
	a.color === b.color &&
	a.opacity === b.opacity &&
	a.bold === b.bold &&
	a.italic === b.italic &&
	a.underline === b.underline &&
	!!a.strikethrough === !!b.strikethrough &&
	a.doubleUnderline === b.doubleUnderline &&
	a.doubleStrikethrough === b.doubleStrikethrough &&
	a.overline === b.overline &&
	(a.letterSpacing ?? 0) === (b.letterSpacing ?? 0) &&
	(a.fontScale ?? 1) === (b.fontScale ?? 1) &&
	a.position === b.position &&
	a.positionSize === b.positionSize &&
	a.textCase === b.textCase;

/**
 * Breaks the text of one paragraph into lines as Visio 16 does
 * (`scripts/office/visio/record-visio-text-lines.ps1`): greedily, at the breaks of
 * {@link visioTextUnits}. Spaces hang past the edge; a tab goes to the next line with the word
 * after it; a word wider than the line starts a line of its own and is cut between characters.
 * In a right-to-left paragraph only the first space after a word hangs; any further one goes to the
 * next line where it does not fit.
 */
export function breakVisioLines(
	runs: readonly VisioTextRun[],
	{
		room,
		measure,
		fits = exact,
		tabs = [],
		tabSpacing,
		start = () => 0,
		rtl = false,
		mark,
		bullet,
		line: onLine,
		fragment,
	}: VisioLineBreaking,
): VisioTextLine[] {
	const lines: VisioTextLine[] = [];
	const empty = (): VisioTextLine => ({ runs: [], width: 0, hanging: 0, size: 0, extent: 0 });
	let line = empty();
	// Above and below the baseline; not a number once a font on the line is unknown.
	let above = 0,
		below = 0;
	const count = (run: VisioTextRun, text = '') => {
		const size = run.fontSize;
		for (const share of fontShares(run, text)) {
			above = Math.max(above, size * (share ?? NaN));
			below = Math.max(below, size * (1 - (share ?? NaN)));
		}
		line.size = Math.max(line.size, size);
	};
	if (bullet?.ascent !== undefined) count(bullet);
	// The text since the last tab, and where that tab leaves it: see `visioTabPlace`.
	let stop: VisioTabStop | undefined,
		edge = 0,
		segment = 0,
		decimal: number | undefined;
	const finish = () => {
		onLine?.();
		// A soft hyphen that is not shown is nothing to paint, and some fonts have a glyph for it.
		if (line.runs.some((run) => run.text.includes(SOFT_HYPHEN)))
			line.runs = line.runs
				.map((run) => ({ ...run, text: run.text.replaceAll(SOFT_HYPHEN, '') }))
				.filter((run) => run.text);
		line.extent = above + below || line.size;
		lines.push(line);
		line = empty();
		above = below = 0;
		stop = undefined;
		edge = segment = 0;
		decimal = undefined;
	};
	const append = (text: string, run: VisioTextRun) => {
		const last = line.runs.at(-1);
		if (last && sameStyle(last, run)) last.text += text;
		else {
			fragment?.();
			line.runs.push({ ...run, text });
		}
		count(run, text);
	};
	/** Where text at a tab stop has to end: just before the edge, so that it counts as inside. */
	const tabEnd = () => room(lines.length) - 2 * ROUNDING;
	/** The line's width with `more` text after what it holds, hanging spaces included. */
	const reach = (more: number) => {
		const width = segment + more;
		return stop
			? visioTabPlace(stop, { width, decimal: decimal ?? width }, edge, tabEnd()) + width
			: line.width + line.hanging + more;
	};
	const advance = (text: string, run: VisioTextRun, width: number) => {
		if (stop?.align === 'decimal' && decimal === undefined && text.includes('.'))
			decimal = segment + measure(text.slice(0, text.indexOf('.')), run);
		const reached = reach(width);
		append(text, run);
		segment += width;
		line.width = reached;
		line.hanging = 0;
	};
	/** The stop a tab at `at` goes to, both from where the line starts. */
	const stopAfter = (at: number): VisioTabStop => {
		const from = start(lines.length);
		const next = visioTabStop(tabs, from + at, tabSpacing);
		return { ...next, position: next.position - from };
	};
	const tab = (run: VisioTextRun) => {
		edge = line.width + line.hanging;
		stop = stopAfter(edge);
		segment = 0;
		decimal = undefined;
		append('\t', run);
		line.width = reach(0);
		line.hanging = 0;
	};
	const widthOf = (unit: VisioTextUnit) =>
		unit.pieces.map((piece) => measure(piece.text.replaceAll(SOFT_HYPHEN, ''), piece));
	const word = (unit: VisioTextUnit, widths: number[], total: number) => {
		if (fits(reach(total), room(lines.length))) {
			unit.pieces.forEach((piece, index) => advance(piece.text, piece, widths[index]!));
			return;
		}
		for (const piece of unit.pieces) {
			// Fragments, not characters, so a long word costs one append per line.
			let text = '',
				width = 0;
			for (const char of piece.text) {
				const one = char === SOFT_HYPHEN ? 0 : measure(char, piece);
				if ((text || line.width) && !fits(reach(width + one), room(lines.length))) {
					if (text) advance(text, piece, width);
					finish();
					text = '';
					width = 0;
				}
				text += char;
				width += one;
			}
			if (text) advance(text, piece, width);
		}
	};
	/** Ends the line before a word; a soft hyphen there shows when it has the room. */
	const wrap = () => {
		const last = line.runs.at(-1);
		if (last?.text.endsWith(SOFT_HYPHEN)) {
			const hyphen = measure('-', last);
			if (fits(line.width + hyphen, room(lines.length))) {
				last.text = `${last.text.slice(0, -1)}-`;
				line.width += hyphen;
			}
		}
		finish();
	};
	let waiting: VisioTextRun | undefined;
	/** Sets the waiting tab, with the `width` of the word after it, on the next line if need be. */
	const setTab = (width: number) => {
		if (!waiting) return false;
		if (line.runs.length) {
			const at = line.width + line.hanging;
			const text = { width, decimal: width };
			const next = stopAfter(at);
			const place = visioTabPlace(next, text, at, tabEnd());
			const limit = room(lines.length);
			// A tab whose stop itself is past the room stays, and only the word goes to the next line. At
			// the default spacing, with no stop set there, the tab goes along (`default-tabs-native.md`).
			const from = start(lines.length) + at;
			const set = tabs.some(({ position }) => position > from + 1e-9);
			const stays = set && next.align === 'left' && fits(at, limit) && !fits(next.position, limit);
			if (!stays && !fits(place + width, limit)) wrap();
		}
		tab(waiting);
		waiting = undefined;
		return true;
	};
	for (const unit of visioTextUnits(runs)) {
		const run = unit.pieces[0]!;
		if (unit.kind === 'break') {
			setTab(0);
			count(run);
			finish();
			line.afterBreak = true;
		} else if (unit.kind === 'tab') {
			setTab(0);
			waiting = run;
		} else if (unit.kind === 'space') {
			setTab(0);
			// Only a line that is itself too narrow for its one character lets no space hang.
			if (line.width && !fits(line.width, room(lines.length))) finish();
			if (rtl) {
				// One space after a word hangs, any other one needs its room.
				let hangs = line.width > 0 && !line.hanging;
				for (const space of run.text) {
					const width = measure(space, run);
					if (!hangs && line.runs.length && !fits(reach(width), room(lines.length))) finish();
					hangs = false;
					append(space, run);
					segment += width;
					line.hanging += width;
				}
				continue;
			}
			const width = measure(run.text, run);
			append(run.text, run);
			segment += width;
			line.hanging += width;
		} else {
			const widths = widthOf(unit);
			const total = widths.reduce((sum, width) => sum + width, 0);
			if (!setTab(total) && line.runs.length && !fits(reach(total), room(lines.length))) wrap();
			word(unit, widths, total);
		}
	}
	setTab(0);
	count(mark);
	finish();
	return lines;
}
