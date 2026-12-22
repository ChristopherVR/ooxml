// The headers and footers a `sectionParts` attribute holds, as lists with one entry for each part a
// section has. A co-author's editor can put any text there: whatever is no part is left out.
import type { Note, SectionProperties } from '../model';
import type { Entry, ListCodec, Lists } from './list-step';
import { isNote, parseJson } from './note-data';
import { checkedBlocks } from './story-data';

export type SectionParts = Pick<SectionProperties, 'endsAtBlockId' | 'headers' | 'footers'>;

const KINDS = ['headers', 'footers'] as const;

/** Whether `part` is a header or footer whose name stays inside the package, or that has none. */
const isPart = (part: unknown): part is Note => {
	const { partName: name = 'x' } = (part ?? {}) as { partName?: unknown };
	return (
		isNote({ ...(part as Note), id: '' }) &&
		typeof name === 'string' &&
		!name.split(/[\\/]/).some((segment) => /^\.*$/.test(segment))
	);
};

type SectionPart = Pick<Note, 'blocks'> & { partName?: string };

/** The sections of `text` with their headers and footers, undefined where it is no list of them. */
export function parseSectionParts(text: unknown): SectionParts[] | undefined {
	const value = parseJson(text);
	if (!Array.isArray(value)) return undefined;
	/** One package part has one content, however many sections use it. */
	const contents = new Map<unknown, SectionPart['blocks']>();
	const contentOf = ({ partName, blocks }: SectionPart) => {
		const content = contents.get(partName) ?? checkedBlocks(blocks);
		if (partName) contents.set(partName, content);
		return content;
	};
	return (value as (Record<string, unknown> | null)[]).map((section) => {
		const parts: Record<string, unknown> = { endsAtBlockId: section?.endsAtBlockId };
		for (const kind of KINDS) {
			const slots = section?.[kind];
			if (slots && typeof slots === 'object')
				parts[kind] = Object.fromEntries(
					Object.entries(slots as Record<string, SectionPart>)
						.filter(([, part]) => isPart(part))
						.map(([slot, part]) => [slot, { ...part, blocks: contentOf(part) }]),
				);
		}
		return parts as unknown as SectionParts;
	});
}

type Part = Entry & { section: string; slot: string; part: SectionPart };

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
	write({ ends = [], ...lists }: Lists, latest = []) {
		// The content of a part that several sections use is the one changed last.
		const contents = new Map<unknown, SectionPart['blocks']>();
		for (const key of latest)
			for (const kind of KINDS)
				for (const { id, part } of (lists[kind] ?? []) as Part[])
					if (key === `${kind}:${id}` && part.partName) contents.set(part.partName, part.blocks);
		const last = ends.filter(({ id }) => !id);
		return JSON.stringify(
			[...ends.filter(({ id }) => id), ...last].map(({ id, ...section }) => {
				const parts: Record<string, unknown> = section;
				for (const kind of KINDS) {
					const own = ((lists[kind] ?? []) as Part[]).filter((part) => part.section === id);
					if (own.length)
						parts[kind] = Object.fromEntries(
							own.map(({ slot, part }) => [
								slot,
								{ ...part, blocks: contents.get(part.partName) ?? part.blocks },
							]),
						);
				}
				return parts;
			}),
		);
	},
};
