// Word's "Mark as decorative": the drawing extension that tells assistive technology to skip an object.
import type { XmlElement } from './xml';

/** The `wp:docPr` extension that marks an object as decorative. */
export const DECORATIVE_NS = 'http://schemas.microsoft.com/office/drawing/2017/decorative';
export const DECORATIVE_EXT_URI = '{C183D7F6-B498-43B3-948B-1728B52AA6E4}';

/** Whether a `wp:docPr` marks its object as decorative, for assistive technology to skip. */
export function isDecorative(docPr: XmlElement | undefined): boolean {
	const flag = docPr?.getElementsByTagNameNS(DECORATIVE_NS, 'decorative')[0]?.getAttribute('val');
	return flag === '1' || flag === 'true';
}
