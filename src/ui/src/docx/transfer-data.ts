// What is common to the two ends of a copy for another window (`copied-transfer.ts` writes it and
// `received-copy.ts` reads it): its limits, and what may be in it.
import { plainPicture } from 'ooxml-core/drawingml/plain-picture';

export const VERSION = 1;
/** Characters of the whole text, and of the pictures in it. */
export const MAX_LENGTH = 32 * 1024 * 1024;
/** Bytes of the drawings that come with their parts, compressed. */
export const MAX_CARRIED_BYTES = 24 * 1024 * 1024;
/** Objects in one another, more than a table in a table in a text box has. */
const MAX_DEPTH = 200;
/** Notes, comments, styles, lists, drawings or pictures: more than a paste of a whole book brings. */
const MAX_ENTRIES = 5000;

export type Fields = Record<string, unknown>;
export const isFields = (value: unknown): value is Fields =>
	typeof value === 'object' && value !== null && !Array.isArray(value);
export const isText = (value: unknown): value is string => typeof value === 'string';
export const listOf = (value: unknown): unknown[] =>
	Array.isArray(value) ? value.slice(0, MAX_ENTRIES) : [];

const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
/** Whether the markup `text` names a relationship: there is none that it could mean here. */
function namesRelationship(text: string): boolean {
	if (!text.includes('<')) return false;
	const prefixes = new Set(['r']);
	for (const [, prefix, name] of text.matchAll(/xmlns:([\w.-]+)\s*=\s*["']([^"']*)["']/g))
		if (name === RELATIONSHIPS || name?.includes('&')) prefixes.add(prefix!);
	return [...text.matchAll(/\s([\w.-]+):[\w.-]+\s*=/g)].some(([, prefix]) => prefixes.has(prefix!));
}

/** A copy of `value` without the pictures and markup that name something outside of it. */
export function selfContained(value: unknown, depth = 0): unknown {
	if (depth > MAX_DEPTH) throw new Error('Too deep');
	if (isText(value)) return namesRelationship(value) ? undefined : value;
	if (Array.isArray(value)) return value.map((item) => selfContained(item, depth + 1) ?? null);
	if (!isFields(value)) return value;
	if (value.linkedPicture) return undefined;
	const kept: Fields = {};
	for (const [key, field] of Object.entries(value)) {
		// The parts that a picture has in its own file.
		if (/^(?:__proto__|sourcePartName|svgPartName|payload)$/.test(key)) continue;
		// What is written in the document is no markup.
		const next = key === 'text' && isText(field) ? field : selfContained(field, depth + 1);
		if (next !== undefined) kept[key] = next;
	}
	return kept;
}

const PICTURES = ['image/png', 'image/jpeg', 'image/svg+xml'];
/** The picture without what its file says of the camera, the place or the author; or undefined. */
export const plain = (bytes: Uint8Array) => {
	for (const type of PICTURES) {
		// Any text could be a drawing.
		if (type === 'image/svg+xml' && !/^\uFEFF?\s*<(?:\?xml|svg)/.test(startOf(bytes))) continue;
		const picture = plainPicture(type, bytes);
		if (picture) return picture;
	}
	return undefined;
};
const startOf = (bytes: Uint8Array) => new TextDecoder().decode(bytes.subarray(0, 64));
