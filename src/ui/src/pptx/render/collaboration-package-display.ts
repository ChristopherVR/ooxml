import { createPackagePictureDisplay } from 'ooxml-core/pptx/editor/render/collaboration-sync';
import type { PptxSlide } from 'ooxml-core/pptx';

/**
 * One paint-only display session per backing handler, shared by the separately shipped bindings.
 * Reactive bindings subscribe in their effects and read only the current slide snapshot.
 * @internal
 */
export function createPackageSlideDisplay(handler: {
	getImageData(path: string): Promise<string | undefined>;
}) {
	const display = createPackagePictureDisplay((path) => handler.getImageData(path));
	let current: { source: PptxSlide[]; view: PptxSlide[] } | undefined;
	return {
		read(slides: PptxSlide[]): PptxSlide[] {
			return current?.source === slides ? current.view : display.project(slides);
		},
		// Other paint surfaces can use the same resolved cache without changing the watched deck.
		project: display.project,
		watch(slides: PptxSlide[], onChange: () => void): () => void {
			const request = { source: slides, view: display.project(slides) };
			current = request;
			const binding = display.bindDisplay((view) => {
				if (current === request && view !== request.view) {
					request.view = view;
					onChange();
				}
			});
			void binding.show(slides);
			return () => binding.dispose();
		},
	};
}
