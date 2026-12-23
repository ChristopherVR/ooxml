// Which list of a room numbers the headings, and which one a list style. The room holds one answer
// for all headings together and one for each other set of styles, so two people who choose a heading
// list at once do not each keep the half that came to them last.
import type * as Y from 'yjs';
import type { DocumentModel, ParagraphStyleDefinition } from '../model';
import type { NumberingLevelDefinition } from '../numbering-model';
import type { ListSource } from './definition';

const HEADINGS = 'headings';
/** Far more than the styles of a document that lists number. */
const MAX_LINKS = 500;

type Numbering = NonNullable<ParagraphStyleDefinition['numbering']>;
type Styles = DocumentModel['paragraphStyles'];
type Levels = readonly NumberingLevelDefinition[];

const isHeading = ({ id, name }: ParagraphStyleDefinition): boolean =>
	/^heading ?[1-9]$/i.test(name ?? id);

/** The styles that the list `numId` of `source` numbers, by the name the room has for them. */
export function linkName(
	{ paragraphStyles }: ListSource,
	numId: string,
	levels: readonly NumberingLevelDefinition[],
): string | undefined {
	const named = new Set(levels.map(({ paragraphStyleId }) => paragraphStyleId));
	const styles = Object.values(paragraphStyles?.styles ?? {})
		.filter(({ id, numbering }) => named.has(id) && String(numbering?.numId) === numId)
		.sort((a, b) => (a.id < b.id ? -1 : 1));
	if (!styles.length) return undefined;
	return styles.some(isHeading) ? HEADINGS : `style:${styles[0]!.id}`;
}

export class ListLinks {
	readonly map: Y.Map<unknown>;

	constructor(
		doc: Y.Doc,
		/** The number and levels of the room's list with that key. */
		private readonly listOf: (key: unknown) => { numId: string; levels: Levels } | undefined,
	) {
		this.map = doc.getMap('docx:list-links');
	}

	/**
	 * Has the list `key` number the styles of `name`. The headings follow the list chosen last; a list
	 * style keeps the one it has, as it is the same style for everybody.
	 */
	set(name: string, key: string): void {
		if (name === HEADINGS || !this.listOf(this.map.get(name))) this.map.set(name, key);
	}

	/**
	 * `styles` numbered as the room says. One that a list of the room numbered, and none does now,
	 * goes back to what the file has. `styles` itself when nothing changes.
	 */
	apply(
		styles: Styles,
		file: ListSource | undefined,
		/** The levels of the room's list with that number; null for one that the room has not got yet. */
		levelsOf: (numId: string) => Levels | null | undefined,
	): Styles {
		if (!styles) return styles;
		const headings = this.numbered([HEADINGS]);
		const names = [...this.map.keys()].filter((name) => name !== HEADINGS).sort();
		const others = this.numbered(names.slice(0, MAX_LINKS));
		const changed: [string, ParagraphStyleDefinition][] = [];
		for (const [id, style] of Object.entries(styles.styles)) {
			const { numbering, ...rest } = style;
			const levels = numbering ? levelsOf(String(numbering.numId)) : undefined;
			// A list made here that the others do not know yet.
			if (levels === null) continue;
			const next =
				(isHeading(style) ? undefined : others.get(id)) ??
				headings.get(id) ??
				(levels?.some(({ paragraphStyleId }) => paragraphStyleId === id)
					? file?.paragraphStyles?.styles[id]?.numbering
					: numbering);
			if (next?.numId === numbering?.numId && next?.level === numbering?.level) continue;
			changed.push([id, next ? { ...rest, numbering: next } : rest]);
		}
		if (!changed.length) return styles;
		return { ...styles, styles: { ...styles.styles, ...Object.fromEntries(changed) } };
	}

	private numbered(names: readonly string[]): Map<string, Numbering> {
		const found = new Map<string, Numbering>();
		for (const name of names) {
			const list = this.listOf(this.map.get(name));
			for (const { level, paragraphStyleId } of list?.levels ?? [])
				if (paragraphStyleId) found.set(paragraphStyleId, { numId: Number(list!.numId), level });
		}
		return found;
	}
}
