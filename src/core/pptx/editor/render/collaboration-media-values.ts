/**
 * collaboration-media-values.ts: the values of a slide read from the room, as this viewer
 * shows them.
 *
 * Every media token becomes this page's own URL for the bytes the room holds. A token whose
 * bytes have not arrived, were too large to send or could not be read, stays as it is: it draws nothing, and a
 * write of this viewer's slides keeps it in the room instead of deleting it. A `blob:` URL
 * another page wrote is left out. Linked addresses pass through: each viewer gates them where
 * it draws.
 */

import { markTextMediaSource, textMediaRoom } from '../../core/utils/text-media-provenance';
import type { CollaborationMedia } from './collaboration-media';
import {
	isLiteralText,
	isLocalOnlyUrl,
	isMediaDisplayUrl,
	mayContainMediaDisplayUrl,
	mediaTokenId,
} from './collaboration-media-token';

/** Why a value from the room was left out, when the reader should be told. */
export interface MediaValueIssue {
	readonly field: string;
	readonly reason: 'invalid' | 'withheld' | 'unreadable';
}

/** One string from the room as this viewer uses it, or `undefined` to leave it out. */
export function inboundString(
	media: CollaborationMedia,
	key: string,
	value: string,
	issues: MediaValueIssue[],
	preserveSource?: boolean,
): string | undefined {
	if (isLiteralText(key)) return value;
	if (value.startsWith('ooxml-media:')) {
		const id = mediaTokenId(value);
		const resolved =
			id === undefined ? { missing: 'invalid' as const } : media.resolve(id, false, preserveSource);
		if ('url' in resolved) {
			return resolved.url;
		}
		if (resolved.missing === 'invalid') {
			issues.push({ field: key, reason: 'invalid' });
			return undefined;
		}
		if (resolved.missing !== 'pending') {
			issues.push({ field: key, reason: resolved.missing });
		}
		return value;
	}
	if (isMediaDisplayUrl(value) || (isLocalOnlyUrl(value) && !media.ownsUrl(value))) {
		issues.push({ field: key, reason: 'invalid' });
		return undefined;
	}
	if (value.startsWith('data:')) {
		media.noteInlineDataUrl(value);
	}
	return value;
}

/** Whether a JSON text from the room holds anything {@link inboundString} handles. */
function needsInbound(media: CollaborationMedia, json: string): boolean {
	return (
		json.includes('"ooxml-media:') ||
		json.includes('"blob:') ||
		(json.includes('"data:') && (media.sharesDataUrls() || mayContainMediaDisplayUrl(json)))
	);
}

/** Hydrate nested JSON, retaining media identity across rebuilt objects and displaced array slots. */
export function parseInbound(
	media: CollaborationMedia | undefined,
	json: string,
	issues: MediaValueIssue[],
): unknown {
	if (!media || !needsInbound(media, json)) {
		return JSON.parse(json);
	}
	return JSON.parse(json, (key, value: unknown) =>
		typeof value === 'string' ? inboundString(media, key, value, issues, true) : value,
	);
}

/** Hydrate rich-text fields, retaining the exact wire source of each data display URL. */
export function mapInboundText(
	media: CollaborationMedia,
	value: unknown,
	issues: MediaValueIssue[],
	key = '',
): unknown {
	if (typeof value === 'string') {
		return inboundString(media, key, value, issues, true);
	}
	if (Array.isArray(value)) {
		return value.map((item) => mapInboundText(media, item, issues, key));
	}
	if (typeof value !== 'object' || value === null) {
		return value;
	}
	const result: Record<string, unknown> = {};
	for (const [field, item] of Object.entries(value)) {
		const mapped = mapInboundText(media, item, issues, field);
		if (mapped !== undefined && field !== '__proto__') {
			result[field] = mapped;
			if (
				typeof item === 'string' &&
				typeof mapped === 'string' &&
				mapped.startsWith('data:') &&
				!isLiteralText(field)
			) {
				const writer = media.dataUrlIds();
				if (writer) markTextMediaSource(result, field, textMediaRoom(writer), mapped, item);
			}
		}
	}
	return result;
}
