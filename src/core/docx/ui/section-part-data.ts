// The headers and footers a `sectionParts` attribute holds, as lists with one entry for each part a
// section has. A co-author's editor can put any text there: whatever is no part is left out.
import type { Note, SectionProperties } from '../model';
import type { Entry, ListCodec, Lists } from './list-step';
import { isNote, parseJson } from './note-data';
import { checkedBlocks } from './story-data';

export type SectionParts = Pick<SectionProperties, 'endsAtBlockId' | 'headers' | 'footers'>;

const KINDS = ['headers', 'footers'] as const;

/** The sections of `text` with their headers and footers, undefined where it is no list of them. */
export function parseSectionParts(text: unknown): SectionParts[] | undefined {
	const value = parseJson(text);
	if (!Array.isArray(value)) return undefined;
	return (value as (Record<string, unknown> | null)[]).map((section) => {
		const parts: Record<string, unknown> = { endsAtBlockId: section?.endsAtBlockId };
		for (const kind of KINDS) {
			const slots = section?.[kind];
			if (slots && typeof slots === 'object')
				parts[kind] = Object.fromEntries(
					Object.entries(slots as Record<string, Note>)
						.filter(([, part]) => isNote({ ...part, id: '' }))
						.map(([slot, part]) => [slot, { ...part, blocks: checkedBlocks(part.blocks) }]),
				);
		}
		return parts as unknown as SectionParts;
	});
}

type Part = Entry & { section: string; slot: string; part: unknown };

/** The last section has no name of its own: the block it ends at changes as text is added. */
export const sectionPartLists: ListCodec = {
	read(text) {
		const sections = parseSectionParts(text);
		if (!sections) return undefined;
		const lists = { ends: [] as Entry[], headers: [] as Part[], footers: [] as Part[] };
		sections.forEach((parts, index) => {
			const section = index < sections.length - 1 ? String(parts.endsAtBlockId) : '';
			lists.ends.push({ id: section, endsAtBlockId: parts.endsAtBlockId } as Entry);
			for (const kind of KINDS)
				for (const [slot, part] of Object.entries(parts[kind] ?? {}))
					lists[kind].push({ id: `${slot}:${section}`, section, slot, part });
		});
		return lists;
	},
	write({ ends = [], ...lists }: Lists) {
		const last = ends.filter(({ id }) => !id);
		return JSON.stringify(
			[...ends.filter(({ id }) => id), ...last].map(({ id, ...section }) => {
				const parts: Record<string, unknown> = section;
				for (const kind of KINDS) {
					const own = ((lists[kind] ?? []) as Part[]).filter((part) => part.section === id);
					if (own.length)
						parts[kind] = Object.fromEntries(own.map((part) => [part.slot, part.part]));
				}
				return parts;
			}),
		);
	},
};
