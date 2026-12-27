import type { AttributeSpec, Node } from 'prosemirror-model';
import type { TextRun } from '../model';
import { DIRECT_RUN_PROPERTY_KEYS } from '../run-formatting';

const attributeName = (key: string) => `runFormat_${key}`;
const directKeys = new Set<string>(DIRECT_RUN_PROPERTY_KEYS);
export const RUN_PROPERTY_ATTRIBUTES = new Set(DIRECT_RUN_PROPERTY_KEYS.map(attributeName));
/** Null means no override; the string "null" removes a property from the imported basis. */
export const inlineRunFormattingAttrs: Record<string, AttributeSpec> = Object.fromEntries(
	[...RUN_PROPERTY_ATTRIBUTES].map((name) => [name, { default: null }]),
);

/** The properties in an attribute's JSON; a co-author's editor can put any text there. */
export function propertiesOf(json: unknown): Record<string, unknown> {
	try {
		const value: unknown = typeof json === 'string' ? JSON.parse(json) : {};
		return value && typeof value === 'object' ? (value as Record<string, unknown>) : {};
	} catch {
		return {};
	}
}

export function inlineRunProperties(node: Node): Partial<TextRun> {
	const properties = propertiesOf(node.attrs.format);
	for (const key of DIRECT_RUN_PROPERTY_KEYS) {
		const override = node.attrs[attributeName(key)];
		if (typeof override !== 'string') continue;
		// In an object of its own, so that a value alone (null, a number) is read by the same guard.
		const { value } = propertiesOf(`{"value":${override}}`);
		if (value === undefined) continue;
		if (value === null) delete properties[key];
		else properties[key] = value;
	}
	const projection = node.marks.find((mark) => mark.type.name === 'inlineCommentAnchors');
	if (projection) {
		const ids = projection.attrs.ids as string[];
		if (ids.length) properties.commentIds = [...ids];
		else delete properties.commentIds;
	}
	return properties as Partial<TextRun>;
}

/** Copies serialize effective properties, so they do not depend on the source room's overrides. */
export function inlineRunPropertiesDomAttrs(node: Node): Record<string, string> {
	const properties = inlineRunProperties(node);
	return Object.keys(properties).length
		? { 'data-run-properties': JSON.stringify(properties) }
		: {};
}

/** Keeps the imported basis stable and changes each direct property independently for Yjs. */
export function updatedInlineRunAttributes(node: Node, format: string | null): Node['attrs'] {
	if (!node.type.spec.attrs?.[attributeName('bold')]) return { ...node.attrs, format };
	const base = propertiesOf(node.attrs.format);
	const desired: Record<string, unknown> = format ? JSON.parse(format) : {};
	const metadata = { ...base };
	for (const key of new Set([...Object.keys(base), ...Object.keys(desired)])) {
		if (directKeys.has(key)) continue;
		if (Object.hasOwn(desired, key)) metadata[key] = desired[key];
		else delete metadata[key];
	}
	const attrs: Record<string, unknown> = {
		...node.attrs,
		format: Object.keys(metadata).length ? JSON.stringify(metadata) : null,
	};
	for (const key of DIRECT_RUN_PROPERTY_KEYS)
		attrs[attributeName(key)] =
			JSON.stringify(base[key]) === JSON.stringify(desired[key])
				? null
				: JSON.stringify(desired[key] ?? null);
	return attrs;
}

export function wordInlinePropertyCodec(
	schema: Node['type']['schema'],
): 'word-yjs-v1' | 'word-yjs-v2' | 'word-yjs-v3' {
	return Object.values(schema.nodes).some((type) => type.spec.attrs?.[attributeName('bold')])
		? schema.marks.inlineCommentAnchors
			? 'word-yjs-v3'
			: 'word-yjs-v2'
		: 'word-yjs-v1';
}
