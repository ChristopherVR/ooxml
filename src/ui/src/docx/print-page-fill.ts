// A gradient, texture, picture or pattern page fill (Design > Page Color > Fill Effects) on the Print
// Layout pages, over the page colour. The pages read it from custom properties on their container.
import type { DocumentModel } from 'ooxml-core/docx';
import { pageGradientSvg, pagePatternSvg } from 'ooxml-core/docx/ui';
import type { PictureUrl } from './print-picture';

const PROPERTIES = ['--dve-page-image', '--dve-page-image-size', '--dve-page-image-repeat'];

const cssUrl = (url: string) => `url("${url.replace(/["\\\n]/g, (c) => `\\${c}`)}")`;

/** Sets or clears the page fill properties on `element` (the pages container). */
export function applyPrintPageFill(
	element: HTMLElement,
	model: DocumentModel,
	pictureUrl?: PictureUrl,
): void {
	const fill = model.pageFill;
	let image: string | undefined;
	if (fill?.kind === 'gradient') {
		// A unit box stretched over each page, as Word stretches the gradient over the page.
		const svg = pageGradientSvg(fill.gradient, 100, 100);
		image = cssUrl(`data:image/svg+xml,${encodeURIComponent(svg)}`);
	} else if (fill?.kind === 'pattern') {
		// One tile at a CSS pixel per bitmap pixel, repeated over each page as Word repeats it.
		image = cssUrl(`data:image/svg+xml,${encodeURIComponent(pagePatternSvg(fill))}`);
	} else if (fill?.kind === 'picture') {
		const url = pictureUrl?.(fill.partName, fill.contentType);
		if (url) image = cssUrl(url);
	}
	if (!image || !fill) {
		for (const name of PROPERTIES) element.style.removeProperty(name);
		return;
	}
	const tile = fill.kind === 'pattern' || (fill.kind === 'picture' && fill.tile);
	element.style.setProperty('--dve-page-image', image);
	element.style.setProperty('--dve-page-image-size', tile ? 'auto' : '100% 100%');
	element.style.setProperty('--dve-page-image-repeat', tile ? 'repeat' : 'no-repeat');
}
