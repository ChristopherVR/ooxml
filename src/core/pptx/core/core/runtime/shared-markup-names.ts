/**
 * Slides of a shared session carry markup in object form (`rawXml`, `extLstXml`, a timing tree)
 * that another person can have sent, and the serializer writes its keys unchecked: a key that is
 * not one whole name would be written as markup of its own.
 *
 * @module core/core/runtime/shared-markup-names
 */
import type { PptxSlide } from '../../types';
import {
	chartFormatTargetKey,
	parseChartFormatTargetKey,
} from '../../utils/chart-element-format-keys';
import { isTemplateElementId } from '../../utils/group-ops';
import { isXmlName } from '../../utils/raw-markup-names';

/** A key that is written as markup: an attribute, or a name with a prefix (an address is no name). */
const MARKUP_KEY = /^@_|^(?!\w+:\/\/)[^:]*:/u;
const RAW_FIELD = /^raw[A-Z]|Xml$|^(?:tableParagraph|breakRunProperties|endParaRunProperties)$/u;

/** Whether what `key` holds is markup in object form, not a part of the model. */
export const isMarkupField = (key: string): boolean => RAW_FIELD.test(key) || MARKUP_KEY.test(key);

/**
 * Remove every key that is no name from `slides`, private copies about to be saved. An inherited
 * shape at the top level is the original object: it is taken off the slide instead.
 * Returns the ids of the slides that had one.
 */
export function dropInvalidMarkupNames(slides: readonly PptxSlide[]): string[] {
	return slides
		.filter((slide) => {
			const inherited = new Set<object>(slide.elements.filter(({ id }) => isTemplateElementId(id)));
			const refused = new Set<object>(
				[...inherited].filter((element) => hasInvalidNames(element, false, new WeakSet(), false)),
			);
			if (refused.size) slide.elements = slide.elements.filter((item) => !refused.has(item));
			const seen = new WeakSet<object>(inherited);
			return hasInvalidNames(slide, false, seen, true) || refused.size > 0;
		})
		.map(({ id }) => id);
}

/** Whether `key` names an element of a chart (`axis:0`), as the model keeps its format under. */
function isFormatKey(key: string): boolean {
	const target = parseChartFormatTargetKey(key);
	return target !== undefined && chartFormatTargetKey(target) === key;
}

/** Whether `value` has a key that is no name; with `drop` every such key is taken out. */
function hasInvalidNames(
	value: unknown,
	raw: boolean,
	seen: WeakSet<object>,
	drop: boolean,
	formats = false,
): boolean {
	if (typeof value !== 'object' || value === null || seen.has(value)) return false;
	if (ArrayBuffer.isView(value) || value instanceof ArrayBuffer) return false;
	seen.add(value);
	let found = false;
	if (Array.isArray(value)) {
		for (const item of value) found = hasInvalidNames(item, raw, seen, drop) || found;
		return found;
	}
	const isKey = (key: string): boolean =>
		formats
			? isFormatKey(key)
			: !/[<>]/u.test(key) && (!(raw || MARKUP_KEY.test(key)) || isXmlName(key));
	const fields = value as Record<string, unknown>;
	for (const [key, child] of Object.entries(fields)) {
		if (!isKey(key)) {
			if (drop) delete fields[key];
			found = true;
			continue;
		}
		const inMarkup = raw || (!formats && isMarkupField(key));
		const isFormats = !inMarkup && !formats && key === 'elementFormats';
		found = hasInvalidNames(child, inMarkup, seen, drop, isFormats) || found;
	}
	return found;
}
