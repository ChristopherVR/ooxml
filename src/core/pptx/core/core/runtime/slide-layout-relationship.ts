import type JSZip from 'jszip';

import { resolvePartPath } from '../../../../opc/relationships';
import type { PptxSlide, XmlObject } from '../../types';
import { isSharedSlide } from '../../utils/shared-model';

const LAYOUT_PART = /^ppt\/slideLayouts\/[\w.-]{1,200}\.xml$/u;

const nameOf = (layout: XmlObject | undefined): string =>
	String(
		((layout?.['p:sldLayout'] as XmlObject | undefined)?.['p:cSld'] as XmlObject | undefined)?.[
			'@_name'
		] ?? '',
	)
		.trim()
		.toLowerCase();

/**
 * The layout `slide` is saved with. Layouts are not shared, so a slide of a shared deck can name one
 * that this file does not have, and a relationship to nothing makes a file PowerPoint does not open:
 * the layout of the same name stands in, else the one the slide has here, else the first.
 */
export function layoutInFile(
	slide: PptxSlide,
	zip: JSZip,
	layouts: ReadonlyMap<string, XmlObject>,
	relationships: readonly XmlObject[],
): string | undefined {
	const { layoutPath, layoutName } = slide;
	if (!layoutPath) return undefined;
	const isLayout = (path: string): boolean =>
		(layouts.has(path) || LAYOUT_PART.test(path) || !isSharedSlide(slide)) && !!zip.file(path);
	if (isLayout(layoutPath)) return layoutPath;
	const wanted = layoutName?.trim().toLowerCase();
	const here = relationships
		.filter((rel) => String(rel['@_Type']).endsWith('/slideLayout'))
		.map((rel) => resolvePartPath(slide.id, String(rel['@_Target'])));
	const known = [...layouts.keys()];
	return (
		(wanted && known.find((path) => nameOf(layouts.get(path)) === wanted && isLayout(path))) ||
		here.find(isLayout) ||
		known.find(isLayout) ||
		Object.keys(zip.files).find(isLayoutPart) ||
		layoutPath
	);
}

const isLayoutPart = (path: string): boolean => LAYOUT_PART.test(path);

/** Persist the selected layout for both newly attached and existing slides. */
export function updateSlideLayoutRelationship(
	relationships: XmlObject[],
	layoutPath: string | undefined,
	relationshipType: string,
): void {
	if (!layoutPath) {
		return;
	}
	const target = `../${layoutPath.replace(/^\/?ppt\//, '')}`;
	const existing = relationships.find((rel) => String(rel['@_Type']).endsWith('/slideLayout'));
	if (existing) {
		existing['@_Target'] = target;
		delete existing['@_TargetMode'];
		return;
	}
	const ids = new Set(relationships.map((rel) => String(rel['@_Id'])));
	let id = 1;
	while (ids.has(`rId${id}`)) {
		id++;
	}
	relationships.push({ '@_Id': `rId${id}`, '@_Type': relationshipType, '@_Target': target });
}

/**
 * Point the relationships read for a slide at `target`, a layout: the one it has is changed, else
 * one is added under `relationshipId` or the next free id.
 */
export function pointSlideAtLayout(
	relationships: Map<string, string>,
	target: string,
	relationshipId?: string,
): void {
	const existing = [...relationships].find(([, to]) => to.includes('slideLayout'));
	if (existing) {
		relationships.set(existing[0], target);
		return;
	}
	let id = 1;
	while (relationships.has(`rId${id}`)) {
		id++;
	}
	relationships.set(relationshipId || `rId${id}`, target);
}
