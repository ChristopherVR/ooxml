import type { EditVsdxResult } from './edit';
import {
	calloutMasterSpec,
	dataGraphicMasterSpec,
	type NativeMasterItem,
} from './data-graphic-masters';
import { VISIO_DATA_GRAPHIC_DEFAULT_POSITION, visioDataGraphicPoint } from './data-graphic-place';
import type { VisioSetDataGraphicEdit } from './edit-data-graphic-commands';
import { inheritsDataGraphic } from './edit-data-graphic-group';
import {
	calloutKey,
	graphicPageShapes,
	graphicField,
	writeDataGraphicPage,
	type PageGraphic,
} from './edit-data-graphic-page';
import { isDataGraphicCallout, isDataGraphicOwner } from './edit-data-graphic-owner';
import {
	graphicMasters,
	graphicRow,
	masterIdentities,
	type GraphicMasters,
} from './edit-data-graphic-sheets';
import { addMasterToDrawing, shapesOf } from './edit-master-add';
import { openEditablePackage } from './edit-package';
import { operationStep } from './memory-budget';
import { fail, type VisioPackageLimits } from './package-common';
import { visioXml } from './parts';
import { attribute } from './sheet';

const fnv = (text: string): string => {
	let hash = 0x811c9dc5;
	for (let index = 0; index < text.length; index++)
		hash = Math.imul(hash ^ text.charCodeAt(index), 0x01000193) >>> 0;
	return hash.toString(16).toUpperCase().padStart(8, '0');
};

/**
 * Whether a shape has a data graphic that was not made here. Another one would take the place of its
 * reference and leave its callouts in the shape. Beside callouts of ours it only stops an `added` one,
 * so that ours can be taken off again.
 */
async function hasForeignGraphic(
	owner: Element,
	masters: GraphicMasters,
	added: boolean,
): Promise<boolean> {
	if (!isDataGraphicOwner(owner)) return false;
	let own = false;
	let foreign = false;
	for (const member of shapesOf(owner))
		if (isDataGraphicCallout(member)) own = true;
		else if (member.hasAttribute('Master'))
			foreign ||= !!graphicRow(
				member,
				await masters(attribute(member, 'Master')),
				'User',
				'visDGDefaultPos',
			);
	return !own || (foreign && added);
}

/**
 * Refuse what cannot be done before a master is added for it. A graphic that is written again
 * after another edit loses the items whose Shape Data that edit took away.
 */
async function prove(
	bytes: Uint8Array,
	edits: readonly VisioSetDataGraphicEdit[],
	limits: VisioPackageLimits,
	check: () => void,
	restoring: boolean,
): Promise<{ edits: VisioSetDataGraphicEdit[]; known: Map<string, string> }> {
	const { pkg, pages } = await openEditablePackage(bytes, limits, check);
	const masters = graphicMasters(pkg);
	const owners = new Map<string, Map<string, Element>>();
	const proven: VisioSetDataGraphicEdit[] = [];
	for (const edit of edits) {
		check();
		const path = pages.get(edit.pageId);
		if (!path && restoring) continue;
		if (!path) fail('EDIT_TARGET_NOT_FOUND', 'Page does not exist.');
		let known = owners.get(path!);
		if (!known)
			owners.set(path!, (known = graphicPageShapes(await visioXml(pkg, path!, 'PageContents'))));
		const owner = known.get(edit.shapeId);
		if (!owner && restoring) continue;
		if (!owner) fail('EDIT_TARGET_NOT_FOUND', 'Shape does not exist.');
		if (owner!.hasAttribute('MasterShape'))
			fail(
				'UNSUPPORTED_DATA_GRAPHIC',
				'A data graphic cannot be applied to a shape inside an instance of a master.',
			);
		const masterId = attribute(owner!, 'Master');
		const master = await masters(masterId);
		if (masterId !== undefined && !master)
			fail('UNSUPPORTED_DATA_GRAPHIC', 'The master of the shape cannot be found.');
		if (inheritsDataGraphic(master))
			fail('UNSUPPORTED_DATA_GRAPHIC', 'The data graphic of this shape belongs to its master.');
		if (!restoring && (await hasForeignGraphic(owner!, masters, !!edit.items.length)))
			fail(
				'UNSUPPORTED_DATA_GRAPHIC',
				`${attribute(owner!, 'Name') ?? attribute(owner!, 'NameU') ?? `Shape ${edit.shapeId}`} has a data graphic made in Visio. Remove it there first, or select other shapes.`,
			);
		const type = attribute(owner!, 'Type') ?? attribute(master ?? owner!, 'Type') ?? 'Shape';
		if (!['Shape', 'Group'].includes(type))
			fail('UNSUPPORTED_DATA_GRAPHIC', 'A data graphic needs a shape or a group.');
		const items = restoring
			? edit.items.filter((item) => graphicRow(owner!, master, 'Property', item.field))
			: edit.items;
		for (const item of items) graphicField(owner!, master, item.field);
		proven.push({ ...edit, items });
	}
	return { edits: proven, known: await masterIdentities(pkg) };
}

/**
 * Write the data graphics of `edits`, in order. Every page is read and saved once, however many
 * of its shapes get a graphic.
 */
export async function editVsdxDataGraphics(
	source: Uint8Array,
	requested: readonly VisioSetDataGraphicEdit[],
	limits: VisioPackageLimits,
	maxOutput: number,
	deadline: number,
	check: () => void,
	restoring = false,
): Promise<EditVsdxResult> {
	// Each step returns bytes or edits only, so what it read is free again before the next.
	const step = <T>(run: () => Promise<T>) => operationStep(limits, run);
	const { edits, known } = await step(() => prove(source, requested, limits, check, restoring));
	let bytes = source;
	const changed = new Set<string>();
	const callouts = new Map<string, string>();
	const graphics = new Set<string>();
	const add = async (spec: Parameters<typeof addMasterToDrawing>[1]): Promise<string> => {
		const present = known.get(spec.uniqueId.toUpperCase());
		if (present) return present;
		const added = await step(() =>
			addMasterToDrawing(bytes, spec, limits, maxOutput, deadline, check),
		);
		bytes = added.bytes;
		for (const part of added.changedParts) changed.add(part);
		return added.masterId;
	};
	const pages = new Map<string, PageGraphic[]>();
	for (const edit of edits) {
		check();
		let graphicUid = '';
		if (edit.items.length) {
			for (const item of edit.items) {
				const key = calloutKey(item);
				if (!callouts.has(key))
					callouts.set(key, await add(calloutMasterSpec(item.kind, item.design)));
			}
			const listed: NativeMasterItem[] = edit.items.map((item) => {
				const point = visioDataGraphicPoint(
					item.position ?? VISIO_DATA_GRAPHIC_DEFAULT_POSITION[item.kind],
				);
				return {
					kind: item.kind,
					...(item.design ? { design: item.design } : {}),
					field: item.field,
					position: `PNT(${point.x},${point.y})`,
				};
			});
			graphicUid = `{${fnv(listed.map((item) => `${item.kind}:${item.field}:${item.position}${item.design ? `:${item.design}` : ''}`).join('|'))}-0000-0000-8E40-00608CF305B2}`;
			if (!graphics.has(graphicUid)) {
				await add(dataGraphicMasterSpec(graphicUid, 'Data Graphic', listed));
				graphics.add(graphicUid);
			}
		}
		const page = pages.get(edit.pageId);
		if (page) page.push({ edit, graphicUid });
		else pages.set(edit.pageId, [{ edit, graphicUid }]);
	}
	for (const [pageId, items] of pages) {
		const done = await step(() =>
			writeDataGraphicPage(bytes, pageId, items, callouts, limits, maxOutput, deadline, check),
		);
		bytes = done.bytes;
		for (const part of done.changedParts) changed.add(part);
	}
	return { bytes, changedParts: [...changed], diagnostics: [] };
}
