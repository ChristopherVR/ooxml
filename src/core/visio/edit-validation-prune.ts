import type { EditVsdxResult, VisioEdit } from './edit';
import { openEditablePackage } from './edit-package';
import { openRelatedPart, writeRelatedPart } from './edit-related-part';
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

/**
 * Drops the saved Check Diagram issues of what an edit removed, so that a shape or page that gets
 * a freed ID later starts without them. An edit that adds a shape or page also drops the issues
 * that already named nothing: Visio leaves those in the file until the next check. Other issues,
 * and every issue when the edit changed no shape list, stay as they are.
 */
export async function dropIssuesOfRemovedTargets(
	before: VisioPackage,
	edits: readonly VisioEdit[],
	result: EditVsdxResult,
	limits: VisioPackageLimits,
	maxOutput: number,
	deadline: number,
): Promise<EditVsdxResult> {
	const documentPart = (await related(before, '', 'document'))!;
	const path = await related(before, documentPart, VALIDATION.name, false);
	const issues = path && child(await visioXml(before, path, VALIDATION.root), 'Issues');
	const targets = issues ? children(issues, 'Issue').map(targetOf) : [];
	if (!targets.length) return result;
	const changed = new Set(result.changedParts);
	const now = await VisioPackage.openReadOnly(result.bytes, {
		...limits,
		maxInputBytes: maxOutput,
	});
	const oldPages = await pageParts(before, documentPart);
	const newPages = await pageParts(now, (await related(now, '', 'document'))!);
	const gone = await removedByName(before, oldPages, edits);
	const samePages =
		oldPages.size === newPages.size && [...oldPages.keys()].every((id) => newPages.has(id));
	for (const pageId of new Set(targets.map((target) => target.pageId))) {
		if (pageId === undefined) continue;
		const [old, next] = [oldPages.get(pageId), newPages.get(pageId)];
		if (!old || !next) {
			if (!samePages) gone.add(pageId);
			continue;
		}
		if (!changed.has(next)) continue;
		const [had, has] = [await pageShapeIds(before, old), await pageShapeIds(now, next)];
		if (had.size === has.size && [...had].every((id) => has.has(id))) continue;
		for (const { pageId: page, shapeId } of targets)
			if (page === pageId && shapeId !== undefined && !(had.has(shapeId) && has.has(shapeId)))
				gone.add(`${pageId}/${shapeId}`);
	}
	const isGone = ({ pageId, shapeId }: { pageId?: string; shapeId?: string }) =>
		pageId !== undefined && (gone.has(pageId) || gone.has(`${pageId}/${shapeId}`));
	if (!targets.some(isGone)) return result;

	const check = () => {
		if (Date.now() >= deadline) fail('LIMIT_RUNTIME', 'Visio edit deadline exceeded.');
	};
	const opened = await openEditablePackage(
		result.bytes,
		{ ...limits, maxInputBytes: maxOutput },
		check,
	);
	const context = { pkg: opened.pkg, parts: opened.parts, limits, maxOutput, deadline, check };
	const part = await openRelatedPart(context, VALIDATION);
	const list = child(part.root, 'Issues');
	if (part.created || !list) return result;
	for (const issue of children(list, 'Issue')) if (isGone(targetOf(issue))) list.removeChild(issue);
	const pruned = await writeRelatedPart(context, VALIDATION, part, result.diagnostics);
	return {
		...pruned,
		changedParts: [...new Set([...result.changedParts, ...pruned.changedParts])],
	};
}
