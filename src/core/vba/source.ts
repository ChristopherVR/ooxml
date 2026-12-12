/**
 * A module's source as stored ([MS-OVBA] 2.3.4.3, 3.1.3): the header `Attribute VB_*` lines the
 * VBA editor hides (`VB_Name`, `VB_Base`, `VB_PredeclaredId`, ...), then the code it shows. The
 * model keeps the header as read and lets an edit change only the code, with CRLF line ends.
 */

/** One header attribute: `Attribute VB_Base = "0{...}"` is `{ name: 'VB_Base', value: '0{...}' }`. */
export interface VbaModuleAttribute {
	readonly name: string;
	/** The value with a string's quotes removed (`""` read as `"`); others as written (`True`). */
	readonly value: string;
}

export interface VbaModuleSource {
	/** The header exactly as stored, including any final line break. */
	readonly header: string;
	readonly attributes: readonly VbaModuleAttribute[];
	/** The source after the header: what the VBA editor shows. */
	readonly code: string;
}

// Linear: the value runs to the line end and is trimmed afterwards (no overlapping quantifiers).
const HEADER_LINE = /\ufeff?[ \t]*Attribute[ \t]+(VB_\w+)[ \t]*=([^\r\n]*)(?:\r\n|\r|\n|$)/iy;

const unquote = (raw: string): string =>
	raw.length >= 2 && raw.startsWith('"') && raw.endsWith('"')
		? raw.slice(1, -1).replaceAll('""', '"')
		: raw;

/** Splits a module's source into its header attributes and its code (linear in the source). */
export function splitVbaModuleSource(source: string): VbaModuleSource {
	const attributes: VbaModuleAttribute[] = [];
	let at = 0;
	for (;;) {
		HEADER_LINE.lastIndex = at;
		const match = HEADER_LINE.exec(source);
		if (!match || match[0].length === 0) break;
		attributes.push({ name: match[1]!, value: unquote(match[2]!.trim()) });
		at = HEADER_LINE.lastIndex;
		if (at >= source.length) break;
	}
	return { header: source.slice(0, at), attributes, code: source.slice(at) };
}

/** A module with only attributes can end immediately after the last quote. */
export function joinVbaModuleSource(header: string, body: string): string {
	return header && body && !/[\r\n]$/.test(header) ? header + '\r\n' + body : header + body;
}

/** Line ends as VBA stores them: CRLF, with a final one after non-empty code. */
export function normalizeVbaCode(code: string): string {
	const body = code.replace(/\r\n|\r|\n/g, '\r\n');
	return body && !body.endsWith('\r\n') ? `${body}\r\n` : body;
}

/** A code line that would rename the module behind the model's back. */
const NAME_ATTRIBUTE = /^\ufeff?[ \t]*Attribute[ \t]+VB_Name\b/im;

/** Whether code names the module itself (`Attribute VB_Name = ...`), which only a rename may do. */
export const namesVbaModule = (code: string): boolean => NAME_ATTRIBUTE.test(code);
