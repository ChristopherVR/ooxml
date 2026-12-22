import type { DrawingColorTheme } from './drawing-color';
import { OFFICE_COLORS } from './office-theme-colors';

/** Every theme colour name with its place among the Office theme's colours. */
const PLACES: Readonly<Record<string, number>> = {
	...{ bg1: 0, lt1: 0, tx1: 1, dk1: 1, bg2: 2, lt2: 2, tx2: 3, dk2: 3, hlink: 10, folHlink: 11 },
	...Object.fromEntries([1, 2, 3, 4, 5, 6].map((n) => [`accent${n}`, n + 3])),
};

/** `theme` for WordArt's colours, with the Office theme's for a name it lacks. */
export const wordArtTheme = (theme?: DrawingColorTheme): DrawingColorTheme => ({
	scheme: (name) =>
		Object.hasOwn(PLACES, name) ? (theme?.scheme(name) ?? OFFICE_COLORS[PLACES[name]!]) : undefined,
});
