import type { XmlObject } from '../../types';

/** Persist the selected layout for both newly attached and existing slides. */
export function updateSlideLayoutRelationship(
	relationships: XmlObject[],
	layoutPath: string | undefined,
	relationshipType: string,
): void {
	// A layout of a shared session that this file does not have (`collaboration-layout-names.ts`).
	if (!layoutPath || layoutPath.startsWith('room-layout:')) {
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
