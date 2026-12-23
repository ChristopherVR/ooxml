/**
 * Rectangles turned about a point, and the turn of a label in a turned shape. Free of the SmartArt
 * engine, so Word and Excel can use it without loading that with every document.
 *
 * A SmartArt label (`dsp:txXfrm`) gives its rectangle on the canvas, unturned about its own centre,
 * and a `rot` relative to the shape's: the label of a shape turned by 270 degrees with a `rot` of
 * 90 is upright.
 */
interface Rect {
	x: number;
	y: number;
	width: number;
	height: number;
}

/** `degrees` in [0, 360); 0 for a value that is not finite. */
export function normalTurn(degrees: number): number {
	const turn = Number.isFinite(degrees) ? ((degrees % 360) + 360) % 360 : 0;
	return turn < 1e-6 || turn > 360 - 1e-6 ? 0 : turn;
}

/** The turn of the label on the canvas, `undefined` when it is upright. */
export function labelTurn(shapeRotation = 0, labelRotation = 0): number | undefined {
	return normalTurn(shapeRotation + labelRotation) || undefined;
}

/** `rect` turned by `degrees` about the centre of `about`; its sides keep their lengths. */
export function turnedAbout<T extends Rect>(rect: T, about: Rect, degrees: number): T {
	if (normalTurn(degrees) === 0) return rect;
	const angle = (degrees * Math.PI) / 180;
	const [sin, cos] = [Math.sin(angle), Math.cos(angle)];
	const [cx, cy] = [about.x + about.width / 2, about.y + about.height / 2];
	const dx = rect.x + rect.width / 2 - cx;
	const dy = rect.y + rect.height / 2 - cy;
	return {
		...rect,
		x: cx + dx * cos - dy * sin - rect.width / 2,
		y: cy + dx * sin + dy * cos - rect.height / 2,
	};
}

/** The upright box around `rect` turned by `degrees` about its own centre. */
export function turnedBounds(rect: Rect, degrees = 0): Rect {
	if (normalTurn(degrees) % 180 === 0) return rect;
	const angle = (degrees * Math.PI) / 180;
	const [sin, cos] = [Math.abs(Math.sin(angle)), Math.abs(Math.cos(angle))];
	const width = rect.width * cos + rect.height * sin;
	const height = rect.width * sin + rect.height * cos;
	return {
		x: rect.x + (rect.width - width) / 2,
		y: rect.y + (rect.height - height) / 2,
		width,
		height,
	};
}
