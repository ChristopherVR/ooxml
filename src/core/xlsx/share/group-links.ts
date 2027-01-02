// The cells that the shapes of a group are linked to, in a shared workbook. A peer of an earlier
// release takes a group whose contents are others as a new one and loses the macros of its members,
// so inserted rows must not change those: where the links moved is a value of its own, `{ from: to }`
// by the text of a link in the contents. It also stays right when someone changes the group at the
// same moment. A leaf module, for the workbook entry and the collaboration binding.
import { isCellLink, isRecord, sameJson } from './checks';

type Fields = Record<string, unknown>;
/** Where links went; '' is a link that is gone. */
export type MovedLinks = Readonly<Record<string, string>>;

const MAX_LINKS = 10_000;
/** Groups in groups beyond this are not read either (`shape-node.ts`). */
const MAX_DEPTH = 32;

export const isMovedLinks = (raw: unknown): raw is MovedLinks => {
	if (!isRecord(raw)) return false;
	const entries = Object.entries(raw);
	return (
		entries.length <= MAX_LINKS &&
		entries.every(([from, to]) => isCellLink(from) && (to === '' || isCellLink(to)))
	);
};

/** The shared contents of a group. */
export const isGroup = (content: Fields): content is Fields & { node: Fields & { g: unknown[] } } =>
	isRecord(content.node) && Array.isArray(content.node.g);

/** The contents with `change(link)` for each link of a shape in the group, and '' for none. */
function mapLinks(content: Fields, change: (link: string) => string): Fields {
	const visit = (node: unknown, depth: number): unknown => {
		if (!isRecord(node) || depth > MAX_DEPTH) return node;
		const next = { ...node };
		if (Array.isArray(node.g)) next.g = node.g.map((child) => visit(child, depth + 1));
		if (!Array.isArray(node.t) || node.t[0] !== 'sp') return next;
		const [tag, attrs, ...rest] = node.t as unknown[];
		const fields = isRecord(attrs) ? { ...attrs } : {};
		const link = typeof fields.textlink === 'string' ? fields.textlink : '';
		const to = change(link);
		if (to === link) return next;
		if (to) fields.textlink = to;
		else delete fields.textlink;
		next.t = [tag, Object.keys(fields).length ? fields : 0, ...rest];
		return next;
	};
	return { ...content, node: visit(content.node, 0) };
}

const follow = (content: Fields, moved: ReadonlyMap<string, string>): Fields =>
	mapLinks(content, (link) => (link && moved.get(link)) ?? link);

/** The contents of a group with its links where they are now. */
export const withMovedLinks = (content: Fields, moved: unknown): Fields =>
	isGroup(content) && isMovedLinks(moved)
		? follow(content, new Map(Object.entries(moved)))
		: content;

const linksOf = (content: Fields): string[] => {
	const links: string[] = [];
	mapLinks(content, (link) => {
		links.push(link);
		return link;
	});
	return links;
};
/** The contents of a shape or a group without its links, to compare the rest. */
export const withoutLinks = (content: Fields): Fields => mapLinks(content, () => '');

/**
 * What to store for a group that is now `content`, where the room has the contents `known` and the
 * moved links `moved`: the known contents when only links differ, else new ones with the links they
 * had there, so that links which others move at the same moment are still found.
 */
export function splitLinks(
	content: Fields,
	known: unknown,
	moved: unknown,
): { content: Fields; moved?: MovedLinks } {
	if (!isRecord(known) || !isGroup(known) || !isGroup(content)) return { content };
	if (sameJson(withoutLinks(known), withoutLinks(content))) {
		const now = linksOf(content);
		const places = new Map<string, string>();
		const isOne = linksOf(known).every((from, n) => {
			const to = now[n]!;
			// One link cannot go to two places, and what has none cannot be named.
			if (from ? (places.get(from) ?? to) !== to : to) return false;
			places.set(from, to);
			return true;
		});
		if (isOne) {
			const other = [...places].filter(([from, to]) => from !== to);
			return { content: known, ...(other.length && { moved: Object.fromEntries(other) }) };
		}
	} else if (isMovedLinks(moved)) {
		const back = new Map(Object.entries(moved).flatMap(([from, to]) => (to ? [[to, from]] : [])));
		const base = follow(content, back);
		if (sameJson(withMovedLinks(base, moved), content)) return { content: base, moved };
	}
	return { content };
}
