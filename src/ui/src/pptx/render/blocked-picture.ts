/**
 * What stands in for a linked picture this viewer does not download.
 *
 * PowerPoint draws the picture's frame with a line saying why nothing is in it. The decision is
 * made where the address is withheld (`options/linked-content`), so every surface agrees; each
 * binding puts {@link BLOCKED_PICTURE_TEXT_KEY} in a box with {@link BLOCKED_PICTURE_STYLE}.
 *
 * @module render/blocked-picture
 */
import type { CssStyleMap } from './element-style-transform';
import { WITHHELD_PICTURE } from './options/linked-content';

/** The translation key of the line. */
export const BLOCKED_PICTURE_TEXT_KEY = 'pptx.externalContent.blockedPicture';

/** The box over the picture's own frame. It takes no press: the picture stays selectable. */
export const BLOCKED_PICTURE_STYLE: CssStyleMap = {
	position: 'absolute',
	inset: '0',
	boxSizing: 'border-box',
	padding: '6px',
	overflow: 'hidden',
	border: '1px solid #8a8a8a',
	backgroundColor: '#ffffff',
	color: '#404040',
	fontFamily: 'sans-serif',
	fontSize: '12px',
	lineHeight: '1.3',
	textAlign: 'start',
	overflowWrap: 'anywhere',
	pointerEvents: 'none',
};

/** Whether `element`, as `linkedContentView` returned it, is a picture left without its source. */
export function isBlockedPicture(element: object): boolean {
	return WITHHELD_PICTURE in element;
}
