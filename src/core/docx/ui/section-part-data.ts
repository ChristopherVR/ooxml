// The headers and footers a `sectionParts` attribute holds, as lists with one entry for each part a
// section has, and the page setup in `sections`, with one for each setting of a section. A
// co-author's editor can put any text there: whatever is no part is left out.
import type { Node } from 'prosemirror-model';
import { createDocument, type Note, type SectionProperties } from '../model';
import { sectionsOf } from '../section-layout';
import { Checker, type ValidationIssue } from '../validate-issues';
import { validateSection } from '../validate-structure';
import { noLists, type Entry, type ListCodec, type Lists } from './list-step';
import { isNote, parseJson } from './note-data';
import { checkedBlocks, isObject, leftOut, revision } from './story-data';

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

type Part = Entry & { part: SectionPart };

/** The last section has no name of its own: the block it ends at changes as text is added. */
const nameOf = (section: { endsAtBlockId?: unknown }, index: number, all: readonly unknown[]) =>
	index < all.length - 1 ? String(section.endsAtBlockId) : '';
/**
 * What each section ends at, to add the rest to, with the one that has no name at the end. A name
 * says where its section ends whatever its entry holds: two entries never make one section twice.
 */
function sectionsById(ends: readonly Entry[]): Map<string, Record<string, unknown>> {
	const sections = new Map<string, Record<string, unknown>>();
	let last: Record<string, unknown> = {};
	for (const { id, ...section } of ends)
		if (id) sections.set(id, { endsAtBlockId: id });
		else last = section;
	return ends.length ? sections.set('', last) : sections;
}

export const sectionPartLists: ListCodec = {
	read(text) {
		const sections = parseSectionParts(text);
		if (!sections) return undefined;
		const lists = { ends: [] as Entry[], headers: [] as Part[], footers: [] as Part[] };
		sections.forEach((parts, index) => {
			const section = nameOf(parts, index, sections);
			lists.ends.push({ id: section, endsAtBlockId: parts.endsAtBlockId } as Entry);
			for (const kind of KINDS)
				for (const [slot, part] of Object.entries(parts[kind] ?? {}))
					lists[kind].push({ id: `${slot}:${section}`, part });
		});
		return lists;
	},
	write({ ends = [], ...lists }: Lists, latest = []) {
		// The content of a part that several sections use is the one changed last.
		const contents = new Map<unknown, SectionPart['blocks']>();
		for (const key of latest)
			for (const kind of KINDS)
				for (const { id, part } of (lists[kind] ?? []) as Part[])
					if (key === `${kind}:${id}` && part?.partName) contents.set(part.partName, part.blocks);
		const sections = sectionsById(ends);
		for (const kind of KINDS)
			for (const { id, part } of (lists[kind] ?? []) as Part[]) {
				const colon = id.indexOf(':');
				const section = sections.get(id.slice(colon + 1));
				if (!section || !part) continue;
				const blocks = contents.get(part.partName) ?? part.blocks;
				section[kind] = { ...(section[kind] as object), [id.slice(0, colon)]: { ...part, blocks } };
			}
		return JSON.stringify([...sections.values()]);
	},
};

/** Settings that are one choice: a page turned by one person keeps no width of another's. */
const settingOf = (field: string) =>
	/^page(Width|Height)|^orient/.test(field)
		? 'page'
		: /^line/.test(field)
			? 'line'
			: field === 'endsAtBlockId'
				? 'ends'
				: field;

/** A section with what a save refuses, or drawing needs and it lacks, as in a new document. */
function checkedLayout(section: Record<string, unknown>): Record<string, unknown> {
	const usual: Record<string, unknown> = { ...sectionsOf(createDocument())[0]! };
	const needed = Object.keys(usual).filter((field) => !/Distance|gutter/.test(field));
	const wrong = needed.filter((field) => (section[field] ?? null) === null);
	if (!(section.columns as SectionProperties['columns'] | null)?.count) wrong.push('columns');
	const issues: ValidationIssue[] = [];
	try {
		validateSection(new Checker(issues, ''), section as unknown as SectionProperties);
	} catch {
		leftOut.count++;
		return { ...usual, endsAtBlockId: section.endsAtBlockId };
	}
	for (const { path, field } of issues) wrong.push(/\w+/.exec(path + field)![0]);
	if (section.formatRevision && !revision(section.formatRevision)) wrong.push('formatRevision');
	if (wrong.length) leftOut.count++;
	for (const field of [...wrong, 'headers', 'footers'])
		if (field in usual) section[field] = usual[field];
		else delete section[field];
	return section;
}

let checked: { text: unknown; json: string } | undefined;
/** The sections of a layout text, undefined where it is no list of them. */
export function parseLayout(text: unknown): SectionProperties[] | undefined {
	if (!checked || checked.text !== text) {
		const value = parseJson(text);
		if (!Array.isArray(value)) return undefined;
		checked = { text, json: JSON.stringify(value.filter(isObject).map(checkedLayout)) };
	}
	return JSON.parse(checked.json) as SectionProperties[];
}

/**
 * The sections of the editor document without their headers and footers, in the order of the blocks
 * they end at: a break that a co-author adds comes last in the attribute.
 */
export function sectionLayoutOf(doc: Node): SectionProperties[] {
	const sections = parseLayout(doc.attrs.sections) ?? [];
	if (sections.length < 3) return sections;
	const order = new Map<unknown, number>();
	doc.forEach((block, _offset, index) => order.set(block.attrs.id, index));
	const last = sections.pop()!;
	const place = ({ endsAtBlockId }: SectionProperties) => order.get(endsAtBlockId) ?? -1;
	return [...sections.sort((a, b) => place(a) - place(b)), last];
}

/** Page setup, setting by setting: two people can each change something of one section at once. */
export const sectionLayoutLists: ListCodec = {
	read(text) {
		const sections = parseLayout(text);
		if (!sections) return undefined;
		const lists = noLists();
		sections.forEach((section, index) => {
			const id = nameOf(section, index, sections);
			for (const [field, value] of Object.entries(section)) {
				const list = (lists[settingOf(field)] ??= []);
				const entry = list.at(-1)?.id === id ? list.pop()! : { id };
				list.push({ ...entry, [field]: value, id });
			}
		});
		return lists;
	},
	write({ ends = [], ...lists }) {
		const sections = sectionsById(ends);
		for (const [name, list] of Object.entries(lists))
			for (const { id, ...settings } of list) {
				const section = sections.get(id);
				for (const [field, value] of Object.entries(settings))
					if (section && settingOf(field) === name) section[field] = value;
			}
		return JSON.stringify([...sections.values()]);
	},
};
