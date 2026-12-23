// What the name of a cell range or formula in a workbook can be.
import { hasNonXml } from './write/xml-out';
import { parseAddress } from './address';

/** Defined name attributes the model keeps without interpreting them. */
export const NAME_EXTRA_ATTRIBUTES = [
	'function',
	'vbProcedure',
	'xlm',
	'customMenu',
	'description',
	'help',
	'statusBar',
	'shortcutKey',
	'functionGroupId',
	'publishToServer',
	'workbookParameter',
] as const;

/** Whether a name reads as a cell, a row or a column, in the A1 or the R1C1 style. */
export const looksLikeReference = (name: string): boolean =>
	!!parseAddress(name) || /^(?:[RC]|R\d*C\d*)$/i.test(name);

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
