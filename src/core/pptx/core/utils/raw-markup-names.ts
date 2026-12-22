/**
 * The object form of XML that another person can send (`rawXml` and the like) is written without a
 * look at its keys, so a key that is not a name would be written as markup of its own.
 */

/** Text and processing instructions, as the parser names them. */
const SPECIAL_KEY = /^(?:#text|\?[\w.-]+)$/u;
/** Only an element has a place among its siblings, never an attribute. */
const NAME =
	/^(?:@_(?!.*#)|(?!@_))[\p{L}_][\p{L}\p{N}_.-]*(?::[\p{L}_][\p{L}\p{N}_.-]*)?(?:#pptx-order-\d+)?$/u;

/** Above what the parser accepts (256 elements), each perhaps with a list around it. */
const MAX_DEPTH = 600;

/** Whether `key` is one whole element or attribute name, or a key the parser makes itself. */
export const isXmlName = (key: string): boolean => NAME.test(key) || SPECIAL_KEY.test(key);

/** Whether every key of `markup`, at any depth, is one whole element or attribute name. */
export function hasOnlyXmlNames(markup: unknown, depth = 0): boolean {
	if (typeof markup !== 'object' || markup === null) return true;
	if (depth > MAX_DEPTH) return false;
	if (Array.isArray(markup)) return markup.every((item) => hasOnlyXmlNames(item, depth + 1));
	return Object.entries(markup).every(
		([key, value]) => isXmlName(key) && hasOnlyXmlNames(value, depth + 1),
	);
}
