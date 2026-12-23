// Which list of a room numbers a heading or a list style: one answer for each style, by its id. So
// two headings can have two lists, and a list chosen for some of the headings leaves the others where
// they are, as in the editor of whoever chose it. Two people who choose a list for the same headings
// at once each set the same entries, and Yjs has the same one of them win in all.
import type * as Y from 'yjs';
import type { DocumentModel, ParagraphStyleDefinition } from '../model';
import type { NumberingLevelDefinition } from '../numbering-model';
import type { ListSource } from './definition';
import { isRoomListId } from './numbers';

type Numbering = NonNullable<ParagraphStyleDefinition['numbering']>;
type Styles = DocumentModel['paragraphStyles'];
type Levels = readonly NumberingLevelDefinition[];

const isHeading = ({ id, name }: ParagraphStyleDefinition): boolean =>
	/^heading ?[1-9]$/i.test(name ?? id);

export class ListLinks {
	readonly map: Y.Map<unknown>;

	constructor(
		doc: Y.Doc,
		private readonly file: ListSource | undefined,
		/** The levels of a list of the room. */
		private readonly levelsOf: (id: string) => Levels | undefined,
	) {
		this.map = doc.getMap('docx:list-links');
	}

	/** The number the room gives a style: a list that has a level for it. */
	private numberingOf(style: string): Numbering | undefined {
		const id = this.map.get(style);
		const levels = typeof id === 'string' ? this.levelsOf(id) : undefined;
		const level = levels?.find(({ paragraphStyleId }) => paragraphStyleId === style)?.level;
		return level === undefined ? undefined : { numId: Number(id), level };
	}

	/**
	 * Has the list `id` number the styles that it numbers in `source`. A heading follows the list
	 * chosen last; a list style keeps the one it has, as it is the same style for everybody.
	 */
	add({ paragraphStyles }: ListSource, id: string, levels: Levels): void {
		const named = new Set(levels.map(({ paragraphStyleId }) => paragraphStyleId));
		for (const style of Object.values(paragraphStyles?.styles ?? {}))
			if (
				named.has(style.id) &&
				String(style.numbering?.numId) === id &&
				(isHeading(style) || !this.numberingOf(style.id))
			)
				this.map.set(style.id, id);
	}

	/**
	 * `styles` numbered as the room says. One that a list of the room numbered, and none does now,
	 * goes back to what the file has. `styles` itself when nothing changes.
	 */
	apply(styles: Styles): Styles {
		const changed: [string, ParagraphStyleDefinition][] = [];
		for (const [id, style] of Object.entries(styles?.styles ?? {})) {
			const { numbering, ...rest } = style;
			const numId = String(numbering?.numId);
			const levels = this.levelsOf(numId);
			// A list made here that the others do not know yet.
			if (!levels && isRoomListId(numId) && !this.inFile(numId)) continue;
			const next =
				this.numberingOf(id) ??
				(levels?.some(({ paragraphStyleId }) => paragraphStyleId === id)
					? this.file?.paragraphStyles?.styles[id]?.numbering
					: numbering);
			if (next?.numId === numbering?.numId && next?.level === numbering?.level) continue;
			changed.push([id, next ? { ...rest, numbering: next } : rest]);
		}
		if (!styles || !changed.length) return styles;
		return { ...styles, styles: { ...styles.styles, ...Object.fromEntries(changed) } };
	}

	private inFile(id: string): boolean {
		return Object.hasOwn(this.file?.numberingCatalog?.nums ?? {}, id);
	}
}
