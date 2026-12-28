import { CALLOUT_DESIGN_ROW, isVisioDataGraphicDesign } from './data-graphic-design-names';
import { NATIVE_CALLOUTS, type NativeDataGraphicKind } from './data-graphic-masters';
import { visioDataGraphicPositionOf } from './data-graphic-place';
import { editVsdxDataGraphics } from './edit-data-graphic';
import type {
	VisioDataGraphicItemSpec,
	VisioSetDataGraphicEdit,
} from './edit-data-graphic-commands';
import { isDataGraphicCallout, isDataGraphicOwner } from './edit-data-graphic-owner';
import { graphicPageShapes } from './edit-data-graphic-page';
import { graphicMasters, graphicRowValue, type GraphicMasters } from './edit-data-graphic-sheets';
import type { EditVsdxResult } from './edit';
import { openEditablePackage } from './edit-package';
import { shapesOf } from './edit-master-add';
import { operationStep } from './memory-budget';
import type { VisioPackageLimits } from './package-common';
import { visioXml } from './parts';
import { attribute } from './sheet';

const KIND_OF = new Map<string, NativeDataGraphicKind>(
	(Object.entries(NATIVE_CALLOUTS) as [NativeDataGraphicKind, { type: string }][]).map(
		([kind, definition]) => [definition.type, kind],
	),
);

/**
 * The callouts a shape's data graphic is made of, as the shape's cells record them. Visio drops
 * the cells a callout has the same as its master when it saves, so the master is asked for those.
 */
export async function readDataGraphicItems(
	owner: Element,
	masters: GraphicMasters,
): Promise<VisioDataGraphicItemSpec[] | undefined> {
	if (!isDataGraphicOwner(owner)) return undefined;
	const items: VisioDataGraphicItemSpec[] = [];
	for (const member of shapesOf(owner)) {
		if (!isDataGraphicCallout(member)) continue;
		const master = await masters(attribute(member, 'Master'));
		const user = (name: string) => graphicRowValue(member, master, 'User', name) ?? '';
		const field = /^\{(.*)\}$/.exec(user('visDGField0'))?.[1];
		const kind = KIND_OF.get(user('msvCalloutType'));
		if (!field || !kind) continue;
		const point = /^PNT\((-?\d+),(-?\d+)\)$/.exec(user('visDGDefaultPos'));
		const position = point
			? visioDataGraphicPositionOf(Number(point[1]), Number(point[2]))
			: undefined;
		const range = (name: string) => {
			const text = graphicRowValue(member, master, 'Property', name);
			return text === undefined || !Number.isFinite(Number(text)) ? undefined : Number(text);
		};
		const [min, max] = [range('msvCalloutPropMin'), range('msvCalloutPropMax')];
		const design = user(CALLOUT_DESIGN_ROW);
		items.push({
			kind,
			field,
			...(isVisioDataGraphicDesign(kind, design) ? { design } : {}),
			...(position ? { position } : {}),
			...(kind === 'text' || min === undefined ? {} : { min }),
			...(kind === 'text' || max === undefined ? {} : { max }),
		});
	}
	return items.length ? items : undefined;
}

/** The graphics of these pages, as the cells of their callouts record them. */
async function storedGraphics(
	bytes: Uint8Array,
	pageIds: ReadonlySet<string> | 'all',
	limits: VisioPackageLimits,
): Promise<VisioSetDataGraphicEdit[]> {
	const { pkg, pages } = await openEditablePackage(bytes, limits, () => undefined);
	const masters = graphicMasters(pkg);
	const edits: VisioSetDataGraphicEdit[] = [];
	for (const [pageId, path] of pages) {
		if (pageIds !== 'all' && !pageIds.has(pageId)) continue;
		const root = await visioXml(pkg, path, 'PageContents');
		for (const shape of graphicPageShapes(root).values()) {
			const items = await readDataGraphicItems(shape, masters);
			if (items)
				edits.push({
					type: 'set-data-graphic',
					pageId,
					shapeId: attribute(shape, 'ID') ?? '',
					items,
				});
		}
	}
	return edits;
}

/**
 * Callouts read their value from the shape by formula, which Visio recalculates; the cached
 * values and the callout sizes this package writes must follow too. After an edit that can
 * change them, write every native data graphic of the touched pages again from its own cells.
 */
export async function refreshDataGraphics(
	result: EditVsdxResult,
	pageIds: ReadonlySet<string> | 'all',
	limits: VisioPackageLimits,
	maxOutput: number,
	deadline: number,
): Promise<EditVsdxResult> {
	const check = () => undefined;
	const edits = await operationStep(limits, () => storedGraphics(result.bytes, pageIds, limits));
	if (!edits.length) return result;
	const refreshed = await editVsdxDataGraphics(
		result.bytes,
		edits,
		limits,
		maxOutput,
		deadline,
		check,
		true,
	);
	return {
		...result,
		bytes: refreshed.bytes,
		changedParts: [...new Set([...result.changedParts, ...refreshed.changedParts])],
		diagnostics: result.diagnostics,
	};
}
