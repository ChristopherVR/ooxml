/**
 * A resource address as CSS carries it. A document, a clipboard and another person in a shared
 * room all hold picture addresses as plain text, and most pictures are painted through CSS
 * (`background-image`, `mask-image`), where that text sits inside `url("...")`. Everything that
 * paints such a picture builds the `url()` here, so the address always stays one address.
 */
import { isObjectUrl } from './object-url';
import { quotedCssUrl } from './quoted-css-url';
import { isAllowedResourceUrl } from './safe-resource-url';

/**
 * The CSS `url()` that paints the picture at `value`, or `undefined` when `value` is no address of
 * a picture: only a `data:` URL of an image type, an object URL of the page, or an `http(s)`
 * address (which each viewer's linked-content choice withholds before it gets here).
 */
export function cssPictureUrl(value: unknown): string | undefined {
	return isObjectUrl(value) || isAllowedResourceUrl(value, { kind: 'image', web: true })
		? quotedCssUrl(value as string)
		: undefined;
}
