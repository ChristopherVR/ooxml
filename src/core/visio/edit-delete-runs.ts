import type { VisioEdit } from './edit-commands';
import { bringsMaster } from './edit-master-drop-commands';
import { connectRows } from './edit-connector';
import { pageShapes } from './edit-instance-shape';
import type { EditVsdxResult } from './edit';
import { operationStep } from './memory-budget';
import { VisioPackage } from './package';
import { fail, type VisioPackageLimits } from './package-common';
import { indexedPart, related, visioXml } from './parts';
import { attribute, children } from './sheet';

/**
 * What only a transaction of deletions alone can delete, as `page/shape`: the groups drawn here
 * and the stencil shapes on a page itself, and the shapes a stencil line is glued to.
 */
async function deletedApart(pkg: VisioPackage, pageIds: ReadonlySet<string>): Promise<Set<string>> {
	const apart = new Set<string>();
	const documentPart = await related(pkg, '', 'document');
	const pagesPart = documentPart && (await related(pkg, documentPart, 'pages', false));
	if (!pagesPart) return apart;
	for (const page of children(await visioXml(pkg, pagesPart, 'Pages'), 'Page')) {
		const pageId = attribute(page, 'ID') ?? '';
		if (!pageIds.has(pageId)) continue;
		const path = await indexedPart(pkg, pagesPart, page, 'page');
		const root = await visioXml(pkg, path, 'PageContents');
		const stencils = new Set<string | undefined>();
		for (const shape of pageShapes(root)) {
			if (shape.hasAttribute('Master')) stencils.add(attribute(shape, 'ID'));
			else if (attribute(shape, 'Type') !== 'Group') continue;
			apart.add(`${pageId}/${attribute(shape, 'ID')}`);
		}
		for (const row of connectRows(root))
			if (stencils.has(attribute(row, 'FromSheet')))
				apart.add(`${pageId}/${attribute(row, 'ToSheet')}`);
	}
	return apart;
}

/**
 * The transactions of a batch that deletes a group or a stencil shape among other edits, in the
 * order given; none when the batch is one transaction. They are only deleted by the writer that
 * proves a whole set of deletions, so each run of deletions is a transaction of its own. Dropping a
 * stencil shape orders its batch itself (`edit-master-drop.ts`) and comes back here for the other edits.
 */
async function deletionRuns(
	pkg: VisioPackage,
	edits: readonly VisioEdit[],
): Promise<VisioEdit[][] | undefined> {
	const deletions = edits.filter((edit) => edit.type === 'delete-shape');
	if (!deletions.length || deletions.length === edits.length || edits.some(bringsMaster))
		return undefined;
	const apart = await deletedApart(pkg, new Set(deletions.map((edit) => edit.pageId)));
	for (const edit of edits)
		if (edit.type === 'group-shapes') apart.add(`${edit.pageId}/${edit.shapeId}`);
	if (!deletions.some((edit) => apart.has(`${edit.pageId}/${edit.shapeId}`))) return undefined;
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

/**
 * Runs a batch that deletes a group or a stencil shape among other edits as several
 * transactions within the time of one; undefined when the batch is one transaction. The caller drops the names of deleted shapes
 * once, from the whole batch, when a shape that replaces one exists.
 */
export async function editInRuns(
	input: Uint8Array,
	edits: readonly VisioEdit[],
	limits: VisioPackageLimits,
	preopened: VisioPackage | undefined,
	edit: (
		bytes: Uint8Array,
		run: readonly VisioEdit[],
		limits: VisioPackageLimits,
	) => Promise<EditVsdxResult>,
): Promise<EditVsdxResult | undefined> {
	const deadline = Date.now() + limits.maxRuntimeMs;
	const runs = await operationStep(limits, async () =>
		deletionRuns(preopened ?? (await VisioPackage.openReadOnly(input, limits)), edits),
	);
	if (!runs) return undefined;
	let bytes = input;
	const changedParts = new Set<string>();
	const diagnostics: EditVsdxResult['diagnostics'][number][] = [];
	for (const run of runs) {
		const maxRuntimeMs = deadline - Date.now();
		if (maxRuntimeMs <= 0) fail('LIMIT_RUNTIME', 'Visio edit deadline exceeded.');
		const result = await edit(bytes, run, { ...limits, maxRuntimeMs });
		bytes = result.bytes;
		for (const part of result.changedParts) changedParts.add(part);
		diagnostics.push(...result.diagnostics);
	}
	return { bytes, changedParts: [...changedParts], diagnostics };
}
