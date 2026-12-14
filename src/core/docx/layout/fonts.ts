import type { FontFallback } from '../font-table';
import { metricFontFamily } from '../../text/metric-font-family';
import { DEFAULT_FONT_FAMILY } from './units';
import {
	wordOfficeVerticalMetrics,
	type VerticalMetrics,
} from '../../text/font-metrics/vertical-metrics';
import {
	familyKeys,
	isWordDefaultFaceList,
	wordDefaultFaces,
	wordNamedDefaultFaces,
} from '../word-default-faces';

/**
 * Word's pagination policy uses metric-compatible substitutes from shared text. A font Word
 * neither has nor knows is measured with the face Word draws it with (Calibri or Cambria, or their
 * clones), as the PDF export draws it, rather than with the browser's generic family: an installed
 * copy of the font still comes first.
 */
export function cssFontStack(
	family: string | undefined,
	fallback?: FontFallback,
	complexScript = false,
): string {
	const name = family?.trim() || DEFAULT_FONT_FAMILY;
	const keys = familyKeys(name, fallback);
	const faces = wordDefaultFaces(keys, fallback);
	// A font of the Windows and Office table is one Word has (Arial Rounded MT Bold, which Office
	// installs): Word draws it, and wordFaceVerticalMetrics lays it out on its own metrics, so a
	// browser without it measures the generic family rather than Word's face for a missing font.
	const has =
		isWordDefaultFaceList(faces) &&
		!wordNamedDefaultFaces(keys) &&
		!!wordOfficeVerticalMetrics(name);
	// Calibri and Cambria are the faces for the Latin text of a font Word lacks: right-to-left
	// complex-script text in such a font (an Arabic sermon in adwa-assalaf) comes out in Arial in
	// Word's PDF, the face the browser's generic family gives it too.
	return metricFontFamily(name, fallback, has || complexScript ? undefined : faces);
}

/**
 * The Office table's metrics (em) for `family` itself, without its alternate or Word's default
 * face.
 */
export function wordOwnVerticalMetrics(family: string | undefined): VerticalMetrics | undefined {
	const name = family?.trim() || DEFAULT_FONT_FAMILY;
	return wordNamedDefaultFaces(familyKeys(name)) ? undefined : wordOfficeVerticalMetrics(name);
}

/**
 * The vertical metrics (em) Word lays a line of `family` out on: those of the Office font itself
 * or of its font table alternate (Marianne's Calibri), or of the face Word draws a font it neither
 * has nor knows with (Calibri or Cambria). `undefined` for a font outside the Windows and Office
 * table, whose own metrics are all there is.
 */
export function wordFaceVerticalMetrics(
	family: string | undefined,
	fallback?: FontFallback,
): VerticalMetrics | undefined {
	const name = family?.trim() || DEFAULT_FONT_FAMILY;
	const named = wordNamedDefaultFaces(familyKeys(name));
	if (named) return wordOfficeVerticalMetrics(named[0]);
	const own = wordOfficeVerticalMetrics(name) ?? wordOfficeVerticalMetrics(fallback?.alternate);
	if (own) return own;
	const face = wordDefaultFaces(familyKeys(name, fallback), fallback)?.[0];
	return face ? wordOfficeVerticalMetrics(face) : undefined;
}
