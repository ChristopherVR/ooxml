/**
 * The eyedropper for browsers without the EyeDropper API (Firefox, Safari): the next press samples
 * what the page shows under the pointer. It reads the page, not the screen, so it cannot leave the
 * window, and it takes the plain colour of an object rather than one point of its gradient.
 */

/** A sampled colour, as hex plus its RGB channels. */
export interface EyedropperResult {
	hex: string;
	r: number;
	g: number;
	b: number;
}

function result(r: number, g: number, b: number): EyedropperResult {
	const hex = [r, g, b].map((channel) => channel.toString(16).padStart(2, '0')).join('');
	return { r, g, b, hex: `#${hex}` };
}

/** A computed `rgb()` / `rgba()` colour, or null for another one and for a transparent one. */
function parseComputed(color: string | undefined): EyedropperResult | null {
	if (!color?.startsWith('rgb')) return null;
	const [r, g, b, alpha = 1] = (color.match(/[\d.]+/gu) ?? []).map(Number);
	if (r === undefined || g === undefined || b === undefined || alpha === 0) return null;
	return [r, g, b].every((channel) => channel <= 255)
		? result(Math.round(r), Math.round(g), Math.round(b))
		: null;
}

/** The pixel of a canvas or a picture; null where it is transparent or the browser will not tell. */
function samplePixel(element: Element, x: number, y: number): EyedropperResult | null {
	if (element.localName !== 'canvas' && element.localName !== 'img') return null;
	const source = element as HTMLCanvasElement | HTMLImageElement;
	const [width, height] =
		'naturalWidth' in source
			? [source.naturalWidth, source.naturalHeight]
			: [source.width, source.height];
	const rect = source.getBoundingClientRect();
	if (!width || !height || !rect.width || !rect.height) return null;
	const probe = source.ownerDocument.createElement('canvas');
	probe.width = 1;
	probe.height = 1;
	try {
		const context = probe.getContext('2d');
		if (!context) return null;
		context.drawImage(
			source,
			-Math.floor(((x - rect.left) * width) / rect.width),
			-Math.floor(((y - rect.top) * height) / rect.height),
		);
		const [r = 0, g = 0, b = 0, alpha = 0] = context.getImageData(0, 0, 1, 1).data;
		return alpha === 0 ? null : result(r, g, b);
	} catch {
		// A picture from another site: its pixels are not readable.
		return null;
	}
}

/** What paints its `fill`. Every other element, an HTML one too, computes a black it never paints. */
const SVG_SHAPES = new Set([
	'path',
	'rect',
	'circle',
	'ellipse',
	'polygon',
	'polyline',
	'text',
	'tspan',
]);

/**
 * The colour shown at a client-space point: the pixel of a canvas or a picture, else the
 * background or SVG fill of the topmost element, or of the nearest one around it that has one,
 * else the text colour. Null when nothing there has a colour.
 */
export function sampleColorFromSlide(clientX: number, clientY: number): EyedropperResult | null {
	const target =
		typeof document === 'undefined' ? null : document.elementFromPoint(clientX, clientY);
	if (!(target instanceof Element)) return null;
	for (let element: Element | null = target; element; element = element.parentElement) {
		const style = getComputedStyle(element);
		const painted =
			samplePixel(element, clientX, clientY) ??
			parseComputed(style.backgroundColor) ??
			(SVG_SHAPES.has(element.localName)
				? (parseComputed(style.fill) ?? parseComputed(style.stroke))
				: null);
		if (painted) return painted;
	}
	return parseComputed(getComputedStyle(target).color);
}

/** Keep the click that ends a press from reaching the page: the press only sampled a colour. */
function swallowNextClick(): void {
	const stop = (event: Event): void => {
		if (event.type === 'click') {
			event.preventDefault();
			event.stopPropagation();
		}
		document.removeEventListener('click', stop, true);
		document.removeEventListener('pointerdown', stop, true);
	};
	document.addEventListener('click', stop, true);
	// A press that ended elsewhere makes no click; the next press then ends the wait.
	document.addEventListener('pointerdown', stop, true);
}

/**
 * Wait for the next press and resolve with the hex colour under it, or with null when Escape is
 * pressed or nothing there has a colour. Neither the press nor its click reaches the page, so the
 * selection the colour is meant for stays.
 */
export function pickColorByClickFallback(): Promise<string | null> {
	if (typeof document === 'undefined') return Promise.resolve(null);
	const { style } = document.documentElement;
	const cursor = style.cursor;
	style.cursor = 'crosshair';
	return new Promise<string | null>((resolve) => {
		const finish = (color: string | null): void => {
			document.removeEventListener('pointerdown', onPointerDown, true);
			document.removeEventListener('keydown', onKeyDown, true);
			style.cursor = cursor;
			resolve(color);
		};
		const onPointerDown = (event: PointerEvent): void => {
			event.preventDefault();
			event.stopPropagation();
			swallowNextClick();
			finish(sampleColorFromSlide(event.clientX, event.clientY)?.hex ?? null);
		};
		const onKeyDown = (event: KeyboardEvent): void => {
			if (event.key !== 'Escape') return;
			event.preventDefault();
			event.stopPropagation();
			finish(null);
		};
		document.addEventListener('pointerdown', onPointerDown, true);
		document.addEventListener('keydown', onKeyDown, true);
	});
}
