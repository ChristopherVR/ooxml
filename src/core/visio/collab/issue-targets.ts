// Check Diagram's saved issues name pages and shapes by number, inside a part the room keeps whole.
// A number can be given out again after a delete, and changes when two peers took the same one, so
// the peer that writes the part also writes which page and shape keys its issues mean. The reader
// follows those keys: an issue goes with its target, whoever deleted it, and keeps to it when it is
// renumbered. Without them (an older writer) an issue stays while something has its number.
import type { DrawingKeys } from './keys';
import { decoder, encoder, fromBase64, toBase64 } from './package';
import { setAttr } from './read-shapes';
import { hashTexts } from './read-util';
import { attrOf, scanContainer } from './scan';
import { type SharedDrawing, isRecord, setIfChanged } from './schema';

/** The `visio:meta` entry: the hash of the part it is about, and `page/shape` numbers to keys. */
const ISSUE_KEYS = 'issueTargets';
const NONE = '4294967295';
/** More targets than this are followed by number only. */
const MAX_TARGETS = 10_000;

export const isValidationPart = (path: string): boolean =>
	/(?:^|\/)validation\d*\.xml$/i.test(path);

const targetTag = (issue: string) => /<(?:\w+:)?IssueTarget\b[^>]*>/.exec(issue)?.[0];
const numberOf = (tag: string, name: string) => {
	const id = attrOf(tag, name);
	return id === NONE ? undefined : id;
};

/** Writes the keys of the pages and shapes that the issues of a part name. */
export function writeIssueTargets(
	shared: SharedDrawing,
	keys: DrawingKeys,
	data: Uint8Array,
	part: string,
): void {
	const xml = decoder.decode(data);
	const targets: Record<string, string> = {};
	let count = 0;
	for (const span of scanContainer(xml, 'Issues')?.children ?? []) {
		const tag = targetTag(xml.slice(span.start, span.end));
		const pageId = tag && numberOf(tag, 'PageID');
		const page = pageId ? keys.findPage(pageId) : undefined;
		if (!tag || page === undefined || ++count > MAX_TARGETS) continue;
		const shapeId = numberOf(tag, 'ShapeID');
		const shape = shapeId === undefined ? undefined : keys.findShape(page, shapeId);
		if (shapeId === undefined) targets[`${pageId}/`] = `${page}/`;
		else if (shape !== undefined) targets[`${pageId}/${shapeId}`] = `${page}/${shape}`;
	}
	setIfChanged(shared.meta, ISSUE_KEYS, { part: hashTexts([part]), targets });
}

type Numbered = { key: string; id: string; shapes: readonly { key: string; id: string }[] };

/** The part as every peer reads it: issues of deleted targets are gone, renumbered ones follow. */
export function resolveIssueTargets(
	shared: SharedDrawing,
	part: string,
	pages: readonly Numbered[],
): string {
	const xml = decoder.decode(fromBase64(part));
	const issues = xml.includes('IssueTarget') ? scanContainer(xml, 'Issues')?.children : undefined;
	if (!issues?.length) return part;
	const saved = shared.meta.get(ISSUE_KEYS);
	const known =
		isRecord(saved) && isRecord(saved.targets) && saved.part === hashTexts([part])
			? new Map(Object.entries(saved.targets))
			: undefined;
	const pageIds = new Map<string, string>();
	const ids = new Map<string, string>();
	const exists = new Set<string>();
	for (const page of pages) {
		pageIds.set(`${page.key}/`, page.id);
		exists.add(`${page.id}/`);
		for (const shape of page.shapes) {
			pageIds.set(`${page.key}/${shape.key}`, page.id);
			ids.set(`${page.key}/${shape.key}`, shape.id);
			exists.add(`${page.id}/${shape.id}`);
		}
	}
	let result = '';
	let copied = 0;
	for (const span of issues) {
		const issue = xml.slice(span.start, span.end);
		const tag = targetTag(issue);
		const pageId = tag && numberOf(tag, 'PageID');
		if (!tag || pageId === undefined) continue;
		const shapeId = numberOf(tag, 'ShapeID');
		const name = `${pageId}/${shapeId ?? ''}`;
		const key = known?.get(name);
		let next: string | undefined;
		if (typeof key !== 'string') next = exists.has(name) ? issue : '';
		else if (!pageIds.has(key)) next = '';
		else {
			let moved = setAttr(tag, 'PageID', pageIds.get(key)!);
			if (shapeId !== undefined) moved = setAttr(moved, 'ShapeID', ids.get(key) ?? shapeId);
			next = issue.replace(tag, () => moved);
		}
		if (next === issue) continue;
		result += xml.slice(copied, span.start) + next;
		copied = span.end;
	}
	return copied ? toBase64(encoder.encode(result + xml.slice(copied))) : part;
}
