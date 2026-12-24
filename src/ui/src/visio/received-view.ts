// What the user has selected and hidden, in a version of the open drawing with the changes of
// others: their pages and shapes can have other numbers there.
import type { VisioDocument } from 'ooxml-core/visio';
import type { VisioShapeSelection } from 'ooxml-core/visio/ui';
import type { DrawingLink } from 'ooxml-core/visio/collab';
import type { LayerVisibilityOverride } from './viewer-layers';

/** What `ref` is called now, or undefined when it is gone (`follow` of the collaboration area). */
const follow = (link: DrawingLink | undefined, ref: string): string | undefined =>
	link ? link.get(ref) : ref;

export const followPage = (link: DrawingLink | undefined, pageId: string): string | undefined =>
	follow(link, `p/${pageId}`)?.split('/')[1];

export function followShape(
	link: DrawingLink | undefined,
	pageId: string,
	shapeId: string,
): { pageId: string; shapeId: string } | undefined {
	const [, page, shape] = follow(link, `p/${pageId}/${shapeId}`)?.split('/') ?? [];
	return page === undefined || shape === undefined ? undefined : { pageId: page, shapeId: shape };
}

/** The selected shapes that are still there; `pageId` is the page of those that name none. */
export function followSelection(
	link: DrawingLink | undefined,
	pageId: string | undefined,
	selection: readonly VisioShapeSelection[],
): readonly VisioShapeSelection[] {
	if (!link) return selection;
	return selection.flatMap((item) => {
		const now = followShape(link, item.pageId ?? pageId ?? '', item.id);
		if (!now) return [];
		return [
			{
				...item,
				id: now.shapeId,
				...(item.pageId === undefined ? {} : { pageId: now.pageId }),
			},
		];
	});
}

/** The layers shown or hidden here. Layers count up in each file, so their names tell them apart. */
export function followOverrides(
	link: DrawingLink | undefined,
	before: VisioDocument | null,
	after: VisioDocument,
	overrides: readonly LayerVisibilityOverride[],
): readonly LayerVisibilityOverride[] {
	if (!overrides.length) return overrides;
	const layersOf = (model: VisioDocument | null, pageId: string | undefined) =>
		model?.pages.find((page) => page.id === pageId)?.layers ?? [];
	const kept = overrides.flatMap((entry) => {
		const pageId = followPage(link, entry.pageId);
		const layer = layersOf(before, entry.pageId).find(({ id }) => id === entry.layerId);
		const layers = layersOf(after, pageId);
		const named = layers.filter(({ name }) => name === layer?.name);
		const now = named.length === 1 ? named[0] : named.find(({ id }) => id === entry.layerId);
		return pageId === undefined || !now ? [] : [{ ...entry, pageId, layerId: now.id }];
	});
	return Object.freeze(kept);
}
