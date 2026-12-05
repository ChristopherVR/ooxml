/**
 * Small XML helpers for the generated PPTX parts.
 *
 * @module ppt/pptx/xml-utils
 */

import { encodeXmlAttributeValue, encodeXmlTextValue } from '../../utils/xml-entities';
import { stripNonXml } from '../../../../xml/xml-chars';

/** Escape text content for XML. */
export function esc(value: string): string {
	return stripNonXml(value)
		.replace(/&/g, '&amp;')
		.replace(/</g, '&lt;')
		.replace(/>/g, '&gt;')
		.replace(/"/g, '&quot;')
		.replace(/'/g, '&apos;');
}

/**
 * Escape a value for an ATTRIBUTE inside a hand-written XML template such as
 * `` `<p:cSld name="${escAttr(name)}">` ``.
 *
 * This is `encodeXmlAttributeValue` (which carries the XML 1.0 §3.3.3 rule that
 * a literal newline or tab inside an attribute is normalised to a space on
 * read-back, so both must become numeric references) PLUS the quote delimiters.
 * The raw `encodeXmlAttributeValue` deliberately leaves `"` and `'` alone
 * because its own caller, fast-xml-parser, escapes the delimiter itself
 * immediately afterwards; a template literal has no such second pass, so an
 * unescaped `"` in a name would terminate the attribute and produce a package
 * PowerPoint refuses to open.
 */
export function escAttr(value: string): string {
	return encodeXmlAttributeValue(stripNonXml(value))
		.replace(/"/g, '&quot;')
		.replace(/'/g, '&apos;');
}

/**
 * Escape a value for ELEMENT TEXT inside a hand-written XML template such as
 * `` `<dc:title>${escText(title)}</dc:title>` ``.
 *
 * Prefer this over {@link esc} for text nodes: it additionally writes `\r` as
 * `&#xD;`, the one character that XML line-ending normalisation would otherwise
 * destroy on the way back in.
 */
export function escText(value: string): string {
	return encodeXmlTextValue(stripNonXml(value));
}

/** Uppercase hex color without '#'. */
export function hexColor(rgb: string): string {
	return rgb.replace(/^#/, '').toUpperCase();
}

/** A solid fill element. */
export function solidFill(rgb: string): string {
	return `<a:solidFill><a:srgbClr val="${hexColor(rgb)}"/></a:solidFill>`;
}

/** A straight two-stop linear gradient fill element. */
export function gradFill(
	stops: Array<{ rgb: string; position: number }>,
	angleDeg: number,
): string {
	const gsLst = stops
		.map(
			(s) =>
				`<a:gs pos="${Math.round(s.position * 100_000)}"><a:srgbClr val="${hexColor(
					s.rgb,
				)}"/></a:gs>`,
		)
		.join('');
	const angle = Math.round((((angleDeg % 360) + 360) % 360) * 60_000);
	return `<a:gradFill><a:gsLst>${gsLst}</a:gsLst><a:lin ang="${angle}" scaled="1"/></a:gradFill>`;
}

/** Clamp and round an EMU value to a safe integer. */
export function emu(value: number): number {
	return Math.round(value);
}

/** The `a:`/`r:`/`p:` namespace declarations every top-level presentation part needs. */
export const PML_XMLNS =
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
	'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
	'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
