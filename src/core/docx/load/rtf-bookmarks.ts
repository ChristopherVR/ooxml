// Bookmarks of RTF text (`\bkmkstart`, `\bkmkend`), which REF and PAGEREF fields name.
import { runPositions } from '../inline-marker-positions';
import type { Paragraph } from '../model';
import { paragraphAnchors, sortAnchors, type TextAnchor } from '../text-anchors';

interface Mark {
	name: string;
	edge: 'start' | 'end';
	/** The run it stands before. */
	run: number;
}

export class RtfBookmarks {
	private pending: Mark[] = [];
	private readonly placed: { paragraph: Paragraph; marks: Mark[]; runs: number }[] = [];
	/** Each started name as it was first written. */
	private readonly started = new Map<string, string>();
	private readonly ended = new Set<string>();
	private last: Paragraph | undefined;

	/** `taken` holds the names of the whole document: a story cannot repeat one of another. */
	constructor(private readonly taken = new Set<string>()) {}

	add(edge: 'start' | 'end', name: string, run: number): void {
		const key = name.toLowerCase();
		// Word's rule for a name; one used twice keeps its first place.
		if (!/^[\p{L}_][\p{L}\p{N}_]{0,39}$/u.test(name)) return;
		if (edge === 'start' ? this.taken.has(key) : !this.started.has(key) || this.ended.has(key))
			return;
		if (edge === 'start') {
			this.taken.add(key);
			this.started.set(key, name);
		} else this.ended.add(key);
		this.pending.push({ name: this.started.get(key) ?? name, edge, run });
	}

	/** The marks since the last paragraph belong to this one. */
	paragraph(paragraph: Paragraph): void {
		if (this.pending.length)
			this.placed.push({ paragraph, marks: this.pending, runs: paragraph.runs.length });
		this.pending = [];
		this.last = paragraph;
	}

	/** Once every run is final: only a bookmark that starts and ends in the text is kept. */
	finish(): void {
		// Marks after the last paragraph mark have no text of their own: they stand at its end.
		if (this.pending.length && this.last) {
			const end = this.last.runs.length;
			const marks = this.pending.map((mark) => ({ ...mark, run: end }));
			const known = this.placed.find(({ paragraph }) => paragraph === this.last);
			if (known) known.marks.push(...marks);
			else this.placed.push({ paragraph: this.last, marks, runs: end });
			this.pending = [];
		}
		for (const { paragraph, marks, runs } of this.placed) {
			const positions = runPositions(paragraph.runs);
			// A note that had no number of its own got one before its text.
			const added = paragraph.runs.length - runs;
			const anchors = marks
				.filter(({ name }) => this.ended.has(name.toLowerCase()))
				.map(({ name, edge, run }): TextAnchor => ({
					name,
					edge,
					offset: positions[Math.min(run + added, positions.length - 1)]!,
				}));
			if (!anchors.length) continue;
			const names = sortAnchors(anchors).flatMap(({ name, edge }) =>
				edge === 'start' ? name : [],
			);
			if (names.length) paragraph.bookmarks = names;
			paragraph.bookmarkAnchors = paragraphAnchors(paragraph.runs, anchors);
		}
	}
}
