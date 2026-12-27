/**
 * text-breaks.ts: the paragraph and line ends of a text that two people change around one place.
 *
 * What makes a line feed one of them is its format, and Yjs keeps a format as marks around the
 * letters. It tidies those around a break that somebody takes out, and with them the marks of one
 * that is written there at the same moment.
 */
import { forget, keyOf, type TextPage } from './text-page';
import type { Unit, YText } from './text-units';

type Format = Readonly<Record<string, unknown>>;

/** Holds the format of a paragraph without letters. */
const EMPTY_RUN = '\u200b';
/** The breaks that are followed: those written last. */
const MAX_BREAKS = 2000;

const isBreak = (format: Format | undefined): boolean => Boolean(format?.pb || format?.lb);

/** The line feeds of `text`, by where they are, and the format each has. */
function lineFeedsOf(
	text: YText,
	units: readonly Unit[] | undefined,
): { id: string; index: number; format: Format }[] {
	const alive = (units ?? []).filter((unit) => unit.alive);
	let index = 0;
	return text.toDelta().flatMap(({ insert, attributes }) =>
		(insert as string).split('').flatMap((char) => {
			const unit = alive[index++];
			return char === '\n' && unit
				? [{ id: keyOf(unit), index: index - 1, format: attributes ?? {} }]
				: [];
		}),
	);
}

export class TextBreaks {
	readonly #page: TextPage;
	/** The breaks this page wrote. */
	readonly #written = new Map<string, Format>();
	/** The signs this page put into empty paragraphs. */
	readonly #holders = new Set<string>();

	constructor(page: TextPage) {
		this.#page = page;
	}

	/** Remember what this page just wrote. */
	note(text: YText, units: readonly Unit[]): void {
		if (units.some(({ char, isNew, alive }) => isNew && alive && char === '\n')) {
			for (const { id, format } of lineFeedsOf(text, units)) {
				if (id.startsWith(`${this.#page.clientID}.`) && isBreak(format)) {
					this.#written.delete(id);
					this.#written.set(id, format);
				}
			}
			forget(this.#written, MAX_BREAKS);
		}
		const alive = units.filter((unit) => unit.alive);
		alive.forEach((unit, index) => {
			const isEmpty = [alive[index - 1], alive[index + 1]].every(
				(next) => (next?.char ?? '\n') === '\n',
			);
			if (unit.isNew && unit.char === EMPTY_RUN && isEmpty) {
				this.#holders.add(keyOf(unit));
			}
		});
		forget(this.#holders, MAX_BREAKS);
	}

	/** Set right what somebody else's change did to them. */
	keep(text: YText): void {
		this.#freeWords(text);
		const lost =
			this.#written.size === 0
				? []
				: lineFeedsOf(text, this.#page.units(text)).flatMap(({ id, index, format }) => {
						const was = this.#written.get(id);
						return was && !isBreak(format) ? [{ index, was }] : [];
					});
		if (lost.length > 0) {
			this.#page.repair(() => lost.forEach(({ index, was }) => text.format(index, 1, { ...was })));
		}
		this.#dropHolders(text);
	}

	/** Released versions read a word that is marked as a break as nothing but a break. */
	#freeWords(text: YText): void {
		let index = 0;
		const marked = text.toDelta().flatMap(({ insert, attributes }) => {
			const [letters, from] = [insert as string, index];
			index += letters.length;
			return isBreak(attributes)
				? [...letters.matchAll(/[^\n]+/gu)].map(
						(part) => [from + part.index, part[0].length] as const,
					)
				: [];
		});
		if (marked.length > 0) {
			this.#page.repair(() =>
				marked.forEach(([at, length]) => text.format(at, length, { pb: null, lb: null })),
			);
		}
	}

	/** Somebody typed in a paragraph that was empty here, so it is not any more. */
	#dropHolders(text: YText): void {
		if (this.#holders.size === 0) {
			return;
		}
		const alive = (this.#page.units(text) ?? []).filter((unit) => unit.alive);
		const isText = (unit: Unit | undefined): boolean => unit !== undefined && unit.char !== '\n';
		const found = alive.flatMap((unit, index) =>
			this.#holders.has(keyOf(unit)) && (isText(alive[index - 1]) || isText(alive[index + 1]))
				? [index]
				: [],
		);
		if (found.length > 0) {
			this.#page.repair(() => found.reverse().forEach((index) => text.delete(index, 1)));
		}
	}
}
