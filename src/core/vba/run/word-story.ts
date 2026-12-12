import { VbaHostError } from './host-objects';

export interface Span {
	readonly start: number;
	readonly end: number;
}

export interface WordStoryPort {
	readonly text: () => string;
	readonly selection?: () => Span | undefined;
	readonly select?: (span: Span) => void;
	readonly bookmarks?: () => readonly (Span & { name: string })[];
	readonly setBookmark?: (name: string, span: Span) => void;
	readonly deleteBookmark?: (name: string) => void;
	/** Identity of the currently accepted document, including changes with the same text. */
	readonly revision?: () => object | undefined;
	readonly replaceText?: (range: Span, value: string) => number;
}

interface Change extends Span {
	readonly next: number;
}

export function checkRange({ start, end }: Span, length: number): void {
	if (
		!Number.isInteger(start) ||
		!Number.isInteger(end) ||
		start < 0 ||
		end < start ||
		end > length
	)
		throw new VbaHostError(4608, 'Value out of range.');
}

/** Adjust live Office ranges lazily. Keep no reference to abandoned ranges, and refuse a
 * stale handle if a different editor changed the document or its edit history expired. */
export class TextSpanHistory {
	readonly #changes: Change[] = [];
	#revision: object | string | undefined;
	#epoch = {};
	#count = 0;

	constructor(private readonly port: Pick<WordStoryPort, 'text' | 'revision'>) {}

	#version(): object | string {
		return this.port.revision?.() ?? this.port.text();
	}

	#refresh(): void {
		const revision = this.#version();
		if (this.#revision === revision) return;
		this.#revision = revision;
		this.#epoch = {};
		this.#count = 0;
		this.#changes.length = 0;
	}

	track(start: number, end: number) {
		this.#refresh();
		checkRange({ start, end }, this.port.text().length);
		const epoch = this.#epoch;
		let at = this.#count;
		const read = () => {
			this.#refresh();
			if (epoch !== this.#epoch || this.#count - at > this.#changes.length)
				throw new VbaHostError(5825, 'This range is no longer available.');
			while (at < this.#count) {
				const edit = this.#changes[at++ % 1024]!;
				const delta = edit.next - edit.end;
				if (edit.end <= start) {
					start += delta;
					end += delta;
				} else if (edit.start < end) {
					start = Math.min(start, edit.start);
					end = Math.max(edit.next, end + delta);
				}
			}
			checkRange({ start, end }, this.port.text().length);
			return { start, end };
		};
		const set = (next: Span) => {
			checkRange(next, this.port.text().length);
			start = next.start;
			end = next.end;
			at = this.#count;
		};
		return { read, set };
	}

	accept(span: Span, next: number): void {
		this.#revision = this.#version();
		this.#changes[this.#count++ % 1024] = { ...span, next };
	}

	metadata(change: () => void): void {
		this.#refresh();
		const before = this.port.text();
		change();
		if (this.port.text() !== before) throw new VbaHostError(5825);
		this.#revision = this.#version();
	}
}

export class WordStory {
	private readonly history: TextSpanHistory;

	constructor(private readonly port: WordStoryPort) {
		this.history = new TextSpanHistory(port);
	}

	metadata(change: () => void): void {
		this.history.metadata(change);
	}

	selection(): Span {
		const span = this.port.selection?.();
		if (!span) throw new VbaHostError(4605);
		checkRange(span, this.port.text().length);
		return span;
	}

	select(span: Span): void {
		if (!this.port.select) throw new VbaHostError(438);
		checkRange(span, this.port.text().length);
		this.port.select(span);
	}

	track(from: number, to: number) {
		const { read, set } = this.history.track(from, to);
		const replace = (value: string, where: 'before' | 'after' | 'replace') => {
			const old = read();
			if (!this.port.replaceText) throw new VbaHostError(70);
			if (value.length > 1_000_000) throw new VbaHostError(7);
			const text = this.port.text();
			const last = text.endsWith('\r') ? text.length - 1 : text.length;
			const point = Math.min(where === 'before' ? old.start : old.end, last);
			const span = where === 'replace' ? old : { start: point, end: point };
			const next = this.port.replaceText(span, value);
			this.history.accept(span, next);
			set(
				where === 'replace'
					? { start: old.start, end: next }
					: { start: Math.min(point, old.start), end: old.end + next - point },
			);
		};
		return { read, set, replace };
	}
}
