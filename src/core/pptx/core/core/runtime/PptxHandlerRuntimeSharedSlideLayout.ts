import type { PptxElement } from '../../types';
import { partRelsPath } from '../../utils/part-rels-path';
import { slideBackgroundOrigin } from './authored-slide-background';
import { PptxHandlerRuntime as PptxHandlerRuntimeBase } from './PptxHandlerRuntimeLoadPipeline';
import { resolveTemplateImages } from './resolve-template-images';
import { pointSlideAtLayout } from './slide-layout-relationship';

const LAYOUT_PART = /^ppt\/slideLayouts\/[\w.-]{1,200}\.xml$/u;

/**
 * The layout of a slide that somebody else changed in a shared session. The room carries the
 * slide's own shapes and the path of its layout, so the layout's pictures and shapes come from this
 * package.
 */
export class PptxHandlerRuntime extends PptxHandlerRuntimeBase {
	/** The layout this package has recorded for a slide, or undefined for one it does not know. */
	public slideLayoutPath(slideId: string): string | undefined {
		return this.findLayoutPathForSlide(this.slideParts.partOf(slideId));
	}

	/**
	 * Record that a slide now has the layout at `layoutPath`, and read that layout's artwork. Only
	 * what this package knows about the slide changes, never the slide itself. Both values come from
	 * another person: a path that is not a layout of this package gives no artwork, and an id that
	 * names some other part records nothing.
	 */
	public async followSlideLayout(slideId: string, layoutPath: string): Promise<PptxElement[]> {
		if (!(await this.isLayoutPart(layoutPath))) {
			return [];
		}
		const slidePath = this.slideParts.partOf(slideId);
		if (!slidePath.startsWith('ppt/') || slidePath.startsWith('ppt/slides/')) {
			const relationships = this.slideRelsMap.get(slidePath) ?? new Map<string, string>();
			pointSlideAtLayout(relationships, `/${layoutPath}`);
			this.slideRelsMap.set(slidePath, relationships);
		}
		// The master, and with it the theme, is found through the layout's own relationships.
		await this.loadSlideRelationships(layoutPath, partRelsPath(layoutPath));
		await this.followedBackgroundOrigin(slidePath, slideBackgroundOrigin(this, slidePath));
		const artwork = await this.withMasterThemeState(
			this.resolveMasterPathForLayout(layoutPath),
			() => this.getLayoutElementsByPath(layoutPath),
		);
		return resolveTemplateImages(artwork, (path) => this.getImageData(path));
	}

	/** Every layout a master lists is known once the deck is loaded; one read later is looked up. */
	private async isLayoutPart(path: string): Promise<boolean> {
		if (!this.layoutXmlMap.has(path) && !LAYOUT_PART.test(path)) {
			return false;
		}
		return Boolean((await this.resolveCachedLayoutXml(path))?.['p:sldLayout']);
	}
}
