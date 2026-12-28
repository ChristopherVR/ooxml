import { DEVICE_PIXEL_RATIO_VAR, watchDevicePixelRatio } from '../device-pixel-ratio';

/**
 * Tells the thin lines of a drawing (`render-svg.ts`, `zoomed`) how large a pixel of the screen is, for
 * an inch of the drawing that is `inch` CSS pixels long. It follows the screen and the browser's zoom.
 */
export function setScreenPixel(svg: SVGSVGElement, inch: number): void {
	watchDevicePixelRatio();
	const ratio = `var(${DEVICE_PIXEL_RATIO_VAR}, 1)`;
	svg.style.setProperty('--vv-hairline', `calc(1 / (${inch} * ${ratio}))`);
	svg.style.setProperty('--vv-pixel', `calc(1px / ${ratio})`);
}
