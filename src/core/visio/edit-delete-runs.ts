import type { VisioEdit } from './edit-commands';
import { isVisioMasterDrop } from './edit-master-drop-commands';
import { pageShapes } from './edit-instance-shape';
import type { VisioPackage } from './package';
import { indexedPart, related, visioXml } from './parts';
import { attribute, children } from './sheet';

/** The IDs of the groups drawn here that sit on a page itself. */
async function drawnGroups(pkg: VisioPackage, pageIds: ReadonlySet<string>): Promise<Set<string>> {
	const groups = new Set<string>();
	const documentPart = await related(pkg, '', 'document');
	const pagesPart = documentPart && (await related(pkg, documentPart, 'pages', false));
	if (!pagesPart) return groups;
	for (const page of children(await visioXml(pkg, pagesPart, 'Pages'), 'Page')) {
		const pageId = attribute(page, 'ID') ?? '';
		if (!pageIds.has(pageId)) continue;
		const path = await indexedPart(pkg, pagesPart, page, 'page');
		for (const shape of pageShapes(await visioXml(pkg, path, 'PageContents')))
			if (attribute(shape, 'Type') === 'Group' && !shape.hasAttribute('Master'))
				groups.add(`${pageId}/${attribute(shape, 'ID')}`);
	}
	return groups;
}

/**
 * The transactions of a batch that deletes a group among other edits, in the order given; none
 * when the batch is one transaction. A group is only deleted by the writer that proves a whole set
 * of deletions, so each run of deletions is a transaction of its own. Dropping a stencil shape
 * orders its batch itself (`edit-master-drop.ts`) and comes back here for the other edits.
 */
export async function groupDeletionRuns(
	pkg: VisioPackage,
	edits: readonly VisioEdit[],
): Promise<VisioEdit[][] | undefined> {
	const deletions = edits.filter((edit) => edit.type === 'delete-shape');
	if (!deletions.length || deletions.length === edits.length || edits.some(isVisioMasterDrop))
		return undefined;
	const groups = await drawnGroups(pkg, new Set(deletions.map((edit) => edit.pageId)));
	for (const edit of edits)
		if (edit.type === 'group-shapes') groups.add(`${edit.pageId}/${edit.shapeId}`);
	if (!deletions.some((edit) => groups.has(`${edit.pageId}/${edit.shapeId}`))) return undefined;
	const runs: VisioEdit[][] = [];
	let deleting: boolean | undefined;
	for (const edit of edits) {
		const deletes = edit.type === 'delete-shape';
		if (deletes !== deleting) runs.push([]);
		runs.at(-1)!.push(edit);
		deleting = deletes;
	}
	return runs;
}
