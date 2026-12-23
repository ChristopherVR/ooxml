/**
 * The web address of a picture a document links to (`a:blip r:link`) instead of holding it. Shared
 * by the products that draw such pictures; nothing here requests one.
 */
import { RELATIONSHIP_TYPES } from './relationship-types';
import type { Relationship } from './relationships';

const MAX_ADDRESS = 2083;

/** Only an http(s) address of a bounded length, without a user name or password (which a tooltip
 * would show and a request would send); anything else is never offered for drawing. */
export function pictureAddress(raw: unknown): string | undefined {
	const text = typeof raw === 'string' ? raw.trim() : '';
	if (!/^https?:\/\//i.test(text) || text.length > MAX_ADDRESS) return undefined;
	try {
		const url = new URL(text);
		return url.username || url.password ? undefined : url.href;
	} catch {
		return undefined;
	}
}

/** The address an external image relationship points at, when it may be offered for drawing. */
export function linkedPictureAddress(
	relationship: Pick<Relationship, 'mode' | 'type' | 'target'> | undefined,
): string | undefined {
	return relationship?.mode === 'External' && relationship.type === RELATIONSHIP_TYPES.image
		? pictureAddress(relationship.target)
		: undefined;
}
