import { PptxHandler } from 'ooxml-core/pptx';

/** The collaboration demo's test-only gate holds the first completed artwork response. */
export function holdLayoutArtwork(layoutPath: string, state: HTMLElement): () => void {
	const proto = PptxHandler.prototype;
	const apply = proto.applyLayoutToSlide;
	const getArtwork = proto.getTemplateElementsForSlide;
	let heldSlide: string | undefined;
	let held = false;
	let release: (() => void) | undefined;
	const finish = () => release?.();
	document.addEventListener('ooxml-e2e-release-layout-artwork', finish);
	proto.applyLayoutToSlide = async function (index, path, slides) {
		const updated = await apply.call(this, index, path, slides);
		if (path === layoutPath && !held) heldSlide = updated.id;
		return updated;
	};
	proto.getTemplateElementsForSlide = async function (id) {
		const result = await getArtwork.call(this, id);
		if (!held && id === heldSlide) {
			held = true;
			await new Promise<void>((resolve) => {
				release = resolve;
				state.dataset.e2eLayoutArtwork = 'held';
			});
			// Wait until the viewer's completion microtask has been dispatched before reporting.
			requestAnimationFrame(() => {
				state.dataset.e2eLayoutArtwork = 'released';
			});
		}
		return result;
	};
	return () => {
		finish();
		proto.applyLayoutToSlide = apply;
		proto.getTemplateElementsForSlide = getArtwork;
		document.removeEventListener('ooxml-e2e-release-layout-artwork', finish);
	};
}
