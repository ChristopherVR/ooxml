// What the name of a cell range or formula in a workbook can be.
import { looksLikeReference } from './address';
import { hasNonXml } from './write/xml-out';

/**
 * Whether a file can hold `name`: letters of any script, digits, `_`, `.`, `\` and `?`, not starting
 * with a digit, a full stop or a question mark, and nothing that reads as a reference.
 */
export const isNameText = (name: unknown): name is string =>
	typeof name === 'string' &&
	name.length <= 255 &&
	/^[A-Za-z_\\\u00a1-\uffff][\w.\\?\u00a1-\uffff]*$/.test(name) &&
	!/\s/.test(name) &&
	!hasNonXml(name) &&
	!looksLikeReference(name);
