import type { PptxSlide } from 'ooxml-core/pptx';

import { remapZoomTargets } from './slide-operations';
import type { SlidePackageClipboardSnapshot } from './slide-package-clipboard';
import type { TemplateElementPartition } from './template-editing';

/**
 * The importer does not rewrite destination slide parts. Adopt only the slides it created,
 * by package path, and retain the authoritative room models for every destination slide.
 * Reloaded destination URLs are for the archive, not new media to share with the room.
 */
export function mergeRoomSlideImport(
	destination: readonly PptxSlide[],
	templates: SlidePackageClipboardSnapshot['templateElementsBySlideId'],
	imported: TemplateElementPartition,
	paths: readonly string[],
	insertAt: number,
): TemplateElementPartition {
	const byPath = new Map(imported.slides.map((slide) => [slide.id, slide]));
	const additions = paths.map((path) => {
		const slide = byPath.get(path);
		if (!slide) throw new Error('An imported slide is missing from the presentation');
		return slide;
	});
	const slides = [...destination];
	// Imported Zoom targets already use the combined archive order. Rebase only the live
	// destination's targets, whose indexes still refer to the former room order.
	slides.splice(insertAt, 0, ...additions.map((slide) => ({ ...slide, elements: [] })));
	const rebased = remapZoomTargets(destination, slides);
	rebased.splice(insertAt, additions.length, ...additions);
	return {
		slides: rebased.map((slide, index) =>
			slide.slideNumber === index + 1 ? slide : { ...slide, slideNumber: index + 1 },
		),
		templateElementsBySlideId: {
			...Object.fromEntries(Object.entries(templates).map(([id, elements]) => [id, [...elements]])),
			...imported.templateElementsBySlideId,
		},
	};
}
