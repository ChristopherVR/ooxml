import type { EditVsdxResult, VisioEdit } from './edit';
import { openEditablePackage } from './edit-package';
import { COMMENTS } from './edit-comments';
import type { VisioReplacedBy } from './edit-replaced-by';
import { openRelatedPart, writeRelatedPart, type RelatedPartKind } from './edit-related-part';
import { DATA_RECORDSETS_TYPE } from './data-recordsets';
import { VALIDATION } from './edit-validation-part';
import { VisioPackage } from './package';
import { fail, type VisioPackageLimits } from './package-common';
import { indexedPart, related, visioXml } from './parts';
import { attribute, child, children } from './sheet';
import { NO_VALIDATION_TARGET } from './validation-issues';

/** Page ID to page part. */
export type PageParts = ReadonlyMap<string, string>;

const shapesOf = (root: Element) =>
	Array.from(root.getElementsByTagNameNS(root.namespaceURI, 'Shape'));
const idOf = (node: Element) => attribute(node, 'ID') ?? '';

/** The IDs of every shape of a page, members of groups included. */
export async function pageShapeIds(pkg: VisioPackage, path: string): Promise<Set<string>> {
	return new Set(shapesOf(await visioXml(pkg, path, 'PageContents')).map(idOf));
}

async function pageParts(pkg: VisioPackage, documentPart: string): Promise<PageParts> {
	const part = (await related(pkg, documentPart, 'pages'))!;
	const pages = new Map<string, string>();
	for (const page of children(await visioXml(pkg, part, 'Pages'), 'Page'))
		pages.set(idOf(page), await indexedPart(pkg, part, page, 'page'));
	return pages;
}

/** The page and shape an Issue element names, where it names them. */
function targetOf(issue: Element): { pageId?: string; shapeId?: string } {
	const target = child(issue, 'IssueTarget');
	const read = (name: string) => {
		const id = target && attribute(target, name);
		return id === NO_VALIDATION_TARGET ? undefined : id;
	};
	const pageId = read('PageID');
	const shapeId = read('ShapeID');
	return {
		...(pageId === undefined ? {} : { pageId }),
		...(pageId === undefined || shapeId === undefined ? {} : { shapeId }),
	};
}

/** What the edits remove by name: `page`, or `page/shape` with the members of a deleted group. */
async function removedByName(
	before: VisioPackage,
	pages: PageParts,
	edits: readonly VisioEdit[],
): Promise<Set<string>> {
	const removed = new Set<string>();
	const byPage = new Map<string, Set<string>>();
	for (const edit of edits)
		if (edit.type === 'delete-page') removed.add(edit.pageId);
		else if (edit.type === 'delete-shape')
			byPage.set(edit.pageId, (byPage.get(edit.pageId) ?? new Set()).add(edit.shapeId));
	for (const [pageId, ids] of byPage) {
		const path = pages.get(pageId);
		if (!path) continue;
		for (const shape of shapesOf(await visioXml(before, path, 'PageContents')))
			if (ids.has(idOf(shape)))
				for (const id of [idOf(shape), ...shapesOf(shape).map(idOf)])
					removed.add(`${pageId}/${id}`);
	}
	return removed;
}

/** The deleted shapes, by `page/shape`, that another shape of the result takes the place of. */
async function replacedShapes(
	before: VisioPackage,
	oldPages: PageParts,
	now: VisioPackage,
	newPages: PageParts,
	edits: readonly VisioEdit[],
): Promise<Map<string, VisioReplacedBy>> {
	const result = new Map<string, VisioReplacedBy>();
	for (const edit of edits) {
		if (edit.type !== 'delete-shape' || !edit.replacedBy) continue;
		const { pageId, shapeId } = edit.replacedBy;
		const [old, next] = [oldPages.get(edit.pageId), newPages.get(pageId)];
		if (!old || !next || !(await pageShapeIds(now, next)).has(shapeId)) continue;
		const deleted = shapesOf(await visioXml(before, old, 'PageContents')).find(
			(shape) => idOf(shape) === edit.shapeId,
		);
		// The members of a replaced group are other shapes in the new one: its own number is all
		// that is known, so what is said about a member stays with the group.
		for (const shape of deleted ? [deleted, ...shapesOf(deleted)] : [])
			result.set(`${edit.pageId}/${idOf(shape)}`, { pageId, shapeId });
	}
	return result;
}

interface Named {
	pageId?: string;
	shapeId?: string;
}
/** A part whose entries name pages and shapes by number, and how to read them. */
interface NamingPart {
	kind: RelatedPartKind;
	entries(root: Element): Element[];
	target(entry: Element): Named;
}
const RECORDSETS: RelatedPartKind = {
	name: 'recordsets',
	root: 'DataRecordSets',
	empty: '',
	contentType: DATA_RECORDSETS_TYPE,
	relationship: 'http://schemas.microsoft.com/visio/2010/relationships/recordsets',
	label: 'data recordsets',
};
/** A comment or a data link names its page and shape itself; a reply repeats its thread's shape. */
const ownTarget = (entry: Element): Named => {
	const pageId = attribute(entry, 'PageID');
	const shapeId = attribute(entry, 'ShapeID');
	return {
		...(pageId === undefined ? {} : { pageId }),
		...(pageId === undefined || shapeId === undefined ? {} : { shapeId }),
	};
};
const ISSUES: NamingPart = {
	kind: VALIDATION,
	entries: (root) => children(child(root, 'Issues'), 'Issue'),
	target: targetOf,
};
/** Comments and data links with their refresh conflicts; the recordset they belong to stays. */
const LINKS: readonly NamingPart[] = [
	{
		kind: COMMENTS,
		entries: (root) => children(child(root, 'CommentList'), 'CommentEntry'),
		target: ownTarget,
	},
	{
		kind: RECORDSETS,
		entries: (root) =>
			children(root, 'DataRecordSet').flatMap((set) => [
				...children(set, 'RowMap'),
				...children(set, 'RefreshConflict'),
			]),
		target: ownTarget,
	},
];
const mayRemove = (edit: VisioEdit) =>
	/^(?:delete|ungroup)-|swimlane|^set-page-decoration$/.test(edit.type);

/**
 * Drops what names a shape or page that an edit removed, so that one that gets a freed ID later
 * starts without it: comments, the links of data rows, and saved Check Diagram issues. Comments
 * and links of a shape that another one replaces go over to that one. An edit
 * that adds a shape or page also drops the issues that already named nothing: Visio leaves those
 * in the file until the next check. Everything else stays as it is.
 */
export async function dropNamesOfRemovedTargets(
	/** Opens the drawing as it was; asked only when a part names something. */
	openBefore: () => Promise<VisioPackage>,
	parts: ReadonlySet<string>,
	edits: readonly VisioEdit[],
	result: EditVsdxResult,
	limits: VisioPackageLimits,
	maxOutput: number,
	deadline: number,
): Promise<EditVsdxResult> {
	const naming = [ISSUES, ...(edits.some(mayRemove) ? LINKS : [])].filter(({ kind }) =>
		parts.has(kind.name),
	);
	if (!naming.length) return result;
	const before = await openBefore();
	const documentPart = (await related(before, '', 'document'))!;
	const found: { part: NamingPart; targets: Named[] }[] = [];
	for (const part of naming) {
		const path = await related(before, documentPart, part.kind.name, false);
		const root = path && (await visioXml(before, path, part.kind.root));
		const targets = root ? part.entries(root).map(part.target) : [];
		if (targets.length) found.push({ part, targets });
	}
	if (!found.length) return result;
	const changed = new Set(result.changedParts);
	const now = await VisioPackage.openReadOnly(result.bytes, {
		...limits,
		maxInputBytes: maxOutput,
	});
	const oldPages = await pageParts(before, documentPart);
	const newPages = await pageParts(now, (await related(now, '', 'document'))!);
	const removed = await removedByName(before, oldPages, edits);
	for (const id of oldPages.keys()) if (!newPages.has(id)) removed.add(id);
	const samePages =
		oldPages.size === newPages.size && [...oldPages.keys()].every((id) => newPages.has(id));
	/** Issues only: what named nothing before the edit as well. */
	const stale = new Set<string>();
	const all = found.flatMap(({ targets }) => targets);
	for (const pageId of new Set(all.map((target) => target.pageId))) {
		if (pageId === undefined) continue;
		const [old, next] = [oldPages.get(pageId), newPages.get(pageId)];
		if (!old || !next) {
			if (!samePages) stale.add(pageId);
			continue;
		}
		if (!changed.has(next)) continue;
		const [had, has] = [await pageShapeIds(before, old), await pageShapeIds(now, next)];
		if (had.size === has.size && [...had].every((id) => has.has(id))) continue;
		for (const { pageId: page, shapeId } of all)
			if (page === pageId && shapeId !== undefined && !has.has(shapeId))
				(had.has(shapeId) ? removed : stale).add(`${pageId}/${shapeId}`);
			else if (page === pageId && shapeId !== undefined && !had.has(shapeId))
				stale.add(`${pageId}/${shapeId}`);
	}
	const replacements = await replacedShapes(before, oldPages, now, newPages, edits);
	const isGone = (part: NamingPart, { pageId, shapeId }: Named) =>
		pageId !== undefined &&
		[pageId, `${pageId}/${shapeId}`].some(
			(name) => removed.has(name) || (part === ISSUES && stale.has(name)),
		);
	const pruning = found.filter(({ part, targets }) =>
		targets.some((target) => isGone(part, target)),
	);
	if (!pruning.length) return result;

	const check = () => {
		if (Date.now() >= deadline) fail('LIMIT_RUNTIME', 'Visio edit deadline exceeded.');
	};
	const opened = await openEditablePackage(
		result.bytes,
		{ ...limits, maxInputBytes: maxOutput },
		check,
	);
	const context = { pkg: opened.pkg, parts: opened.parts, limits, maxOutput, deadline, check };
	let final = result;
	for (const { part } of pruning) {
		const target = await openRelatedPart(context, part.kind);
		if (target.created) continue;
		const gone = part.entries(target.root).filter((entry) => isGone(part, part.target(entry)));
		if (!gone.length) continue;
		for (const entry of gone) {
			const { pageId, shapeId } = part.target(entry);
			const next = part === ISSUES ? undefined : replacements.get(`${pageId}/${shapeId}`);
			if (next) {
				entry.setAttribute('PageID', next.pageId);
				entry.setAttribute('ShapeID', next.shapeId);
			} else entry.parentNode!.removeChild(entry);
		}
		const pruned = await writeRelatedPart(context, part.kind, target, result.diagnostics);
		final = {
			...pruned,
			changedParts: [...new Set([...final.changedParts, ...pruned.changedParts])],
		};
	}
	return final;
}
