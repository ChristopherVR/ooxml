// WordArt colours without a theme or its arithmetic, for a reader that only needs a stand-in.
import { OFFICE_COLORS } from './office-theme-colors';
import type { WordArtColors } from './word-art-gradient';

/** Every theme colour name with its place among the Office theme's colours. */
const PLACES: Readonly<Record<string, number>> = {
	...{ bg1: 0, lt1: 0, tx1: 1, dk1: 1, bg2: 2, lt2: 2, tx2: 3, dk2: 3, hlink: 10, folHlink: 11 },
	...Object.fromEntries([1, 2, 3, 4, 5, 6].map((n) => [`accent${n}`, n + 3])),
};

/** What the Office theme has for a theme colour name. */
export const officeThemeColor = (name: string): string | undefined =>
	Object.hasOwn(PLACES, name) ? OFFICE_COLORS[PLACES[name]!] : undefined;

/** A stop's colour as `RRGGBB`, a theme colour as the Office theme has it and without its changes. */
export const officeWordArtColor: WordArtColors = ({ kind, value }) =>
	(kind === 'srgb' ? value : officeThemeColor(value)) ?? '000000';
