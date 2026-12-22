/** Fields whose result comes from outside the document: a file, a link, the user or the machine. */
export const OUTSIDE: ReadonlySet<string> = new Set([
	'INCLUDETEXT',
	// Word still reads INCLUDE as INCLUDETEXT and IMPORT as INCLUDEPICTURE, their older names.
	'INCLUDE',
	'INCLUDEPICTURE',
	'IMPORT',
	'LINK',
	'DDE',
	'DDEAUTO',
	'DATABASE',
	'FILESIZE',
	'TEMPLATE',
	'USERNAME',
	'USERINITIALS',
	'USERADDRESS',
	'INFO',
]);

/**
 * Refused like `OUTSIDE`, though neither has a result of its own: RD names a file that Word reads
 * for a table of contents or an index, and PRINT sends its codes to the printer.
 */
const REACHES_OUT: ReadonlySet<string> = new Set(['RD', 'PRINT']);

/**
 * Whether an instruction names a field that reaches outside the document (`OUTSIDE`, RD, PRINT).
 * Updating some of them makes Word read a file (INCLUDETEXT, INCLUDEPICTURE), reach a network path
 * (a UNC path sends the user's credentials) or start another program (LINK, DDE, DDEAUTO), so the
 * tools that write field instructions refuse all of them, and pasted text keeps only their result.
 * The name is the instruction's leading letters, so a name glued to its argument
 * (`INCLUDETEXT"path"`) is caught too, and so is one after the quotes and backslash Word 16 skips
 * there (`"INCLUDETEXT"`, `\INCLUDETEXT`, `"INCLUDE"TEXT`, which it reads as INCLUDE).
 */
export function fieldFromOutside(instr: string): boolean {
	const name = fieldName(instr);
	return OUTSIDE.has(name) || REACHES_OUT.has(name);
}

const fieldName = (instr: string): string =>
	/^[\s"\\]*([a-z]+)/iu.exec(instr)?.[1]?.toUpperCase() ?? '';

/**
 * Whether a pasted field leaves only its result: one that reaches outside the document, one that
 * runs a macro (MACROBUTTON) and one that stands for an object the clipboard does not hold (EMBED).
 */
export function fieldRefusedInPaste(instr: string): boolean {
	return fieldFromOutside(instr) || ['MACROBUTTON', 'EMBED'].includes(fieldName(instr));
}
