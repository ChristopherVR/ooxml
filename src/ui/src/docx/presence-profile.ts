import { sanitizeColor, sanitizeUserName } from 'ooxml-core/collab/light';

/** A peer's name and colour from its Yjs awareness `user` field, checked like every product's. */
export function yjsPresenceProfile(raw: unknown): { name: string; color: string } {
	const value = raw && typeof raw === 'object' ? (raw as Record<string, unknown>) : {};
	return { name: sanitizeUserName(value.name, 'Collaborator'), color: sanitizeColor(value.color) };
}
