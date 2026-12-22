/** The pictures of slides in a print document: captures, and notes in place of a lost slide. */
import { escapeXml, sanitizePixelDimension } from './svg-print';

/** Takes a slide as a `data:image/...` URL; nothing when it cannot. */
export type SlideCapture = (slideIndex: number) => Promise<string | null | undefined>;

/** Why slides are not in a print: one could not be drawn or captured, or no room was left. */
export type PrintFailure = 'failed' | 'tooLarge';

/** The translation keys of the notes; both take the slide number as `{{slide}}`. */
export const PRINT_FAILURE_KEYS: Readonly<Record<PrintFailure, string>> = {
	failed: 'pptx.print.slideNotPrinted',
	tooLarge: 'pptx.print.stoppedTooLarge',
};

/** The capture of a slide. A canvas without a size, or past the browser's limit, gives `data:,`. */
export async function takeSlidePicture(
	capture: SlideCapture,
	slideIndex: number,
): Promise<string | undefined> {
	const dataUrl = await capture(slideIndex);
	return dataUrl?.startsWith('data:image/') ? dataUrl : undefined;
}

/** A picture the size of a slide that shows `text`. */
export function notePicture(text: string, size: { width: number; height: number }): string {
	const width = sanitizePixelDimension(size.width);
	const height = sanitizePixelDimension(size.height);
	const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${width} ${height}" width="${width}" height="${height}"><rect width="100%" height="100%" fill="#fff"/><text x="50%" y="50%" text-anchor="middle" font-family="sans-serif" font-size="${width / 60}">${escapeXml(text)}</text></svg>`;
	return `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
}
