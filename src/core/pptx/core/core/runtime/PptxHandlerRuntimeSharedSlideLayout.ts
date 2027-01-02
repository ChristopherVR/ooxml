import { deepEqual } from '../../../../opc/model-equality';
import type { LayoutTexts } from '../../carried/layout-chain';
import type { ListEntry } from '../../carried/place-layout';
import type { PptxElement, PptxSlide, XmlObject } from '../../types';
import { partRelsPath } from '../../utils/part-rels-path';
import { isSharedSlide } from '../../utils/shared-model';
import {
	backgroundOnLayout,
	key as colourKey,
	rememberSlideBackgroundOrigin,
	slideBackgroundOrigin,
} from './authored-slide-background';
import type { AuthoredSlideBackground } from './authored-slide-background';
import { PptxHandlerRuntime as PptxHandlerRuntimeBase } from './PptxHandlerRuntimeLoadPipeline';
import { resolveTemplateImages } from './resolve-template-images';
import { pointSlideAtLayout } from './slide-layout-relationship';

const LAYOUT_PART = /^ppt\/slideLayouts\/[\w.-]{1,200}\.xml$/u;

const isXmlObject = (value: unknown): value is XmlObject =>
	typeof value === 'object' && value !== null && !Array.isArray(value);

const withOneMore = (list: XmlObject[string], entry: XmlObject): XmlObject[] => [
	...[list].flat().filter(isXmlObject),
	entry,
];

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
		// A slide that was never read here is judged by its own XML, when it is saved.
		const recorded = slideBackgroundOrigin(this, slidePath);
		if (recorded) await this.originOnItsLayout(slidePath, recorded);
		const artwork = await this.withMasterThemeState(
			this.resolveMasterPathForLayout(layoutPath),
			() => this.getLayoutElementsByPath(layoutPath),
		);
		return resolveTemplateImages(artwork, (path) => this.getImageData(path));
	}

	protected override async takeSharedLayout(sent: LayoutTexts): Promise<string | undefined> {
		// Cleared by `dispose`.
		if (!(this.zip as unknown) || this.loadUnfinished || this.selectedSlidePositions)
			return undefined;
		const masters = this.masterIds();
		if (!masters) return undefined;
		const { placeSharedLayout } = await import('../../carried/insert');
		const placed = await placeSharedLayout(this.zip, sent);
		if (!placed || typeof placed === 'string') return placed;
		const { layout, master, layoutEntry, masterEntry } = placed;
		const entryOf = ({ id, relationship }: ListEntry): XmlObject => ({
			'@_id': id,
			'@_r:id': relationship,
		});
		if (masterEntry) {
			masters['p:sldMasterId'] = withOneMore(masters['p:sldMasterId'], entryOf(masterEntry));
			await this.readNewMasterTheme(master);
			await this.enrichSlideMastersWithTxStyles([{ path: master }]);
		} else {
			// The parsed master can have edits that the package gets with the next save.
			const cached = this.masterXmlMap.get(master)?.['p:sldMaster'] as XmlObject | undefined;
			const list = cached?.['p:sldLayoutIdLst'] as XmlObject | undefined;
			if (isXmlObject(list))
				list['p:sldLayoutId'] = withOneMore(list['p:sldLayoutId'], entryOf(layoutEntry));
			else this.masterXmlMap.delete(master);
		}
		for (const part of [master, layout])
			await this.loadSlideRelationships(part, partRelsPath(part));
		await this.resolveCachedLayoutXml(layout);
		return layout;
	}

	/** The list of masters in the parsed presentation, which a save writes. */
	private masterIds(): XmlObject | undefined {
		const presentation = this.presentationData?.['p:presentation'] as XmlObject | undefined;
		const list = presentation?.['p:sldMasterIdLst'];
		return isXmlObject(list) ? list : undefined;
	}

	/** The record of a slide as it is on the layout it has now. */
	private async originOnItsLayout(
		slidePath: string,
		recorded: AuthoredSlideBackground | undefined,
	): Promise<AuthoredSlideBackground | undefined> {
		const layoutPath = this.findLayoutPathForSlide(slidePath);
		if (!layoutPath || recorded?.layoutPath === layoutPath) return recorded;
		const origin = backgroundOnLayout(
			recorded,
			await this.inheritedSlideBackground(slidePath, layoutPath),
		);
		rememberSlideBackgroundOrigin(this, slidePath, origin);
		return origin;
	}

	/**
	 * A picture that cannot be shown here (a linked one) has the colour of the layout in its place. The
	 * theme and the layout can change that colour, and then nobody chose it for this slide.
	 */
	private async originUnderStandIn(
		slide: PptxSlide,
		origin: AuthoredSlideBackground | undefined,
	): Promise<AuthoredSlideBackground | undefined> {
		const { backgroundColor } = slide;
		if (!origin?.rawBgPr?.['a:blipFill'] || origin.image) return origin;
		if (colourKey(backgroundColor) === colourKey(origin.color)) return origin;
		const layoutPath = this.findLayoutPathForSlide(slide.id);
		if (!layoutPath) return origin;
		const { color } = await this.inheritedSlideBackground(slide.id, layoutPath);
		return colourKey(backgroundColor) === colourKey(color)
			? { ...origin, color: backgroundColor }
			: origin;
	}

	protected override async followedBackgroundOrigin(
		slide: PptxSlide,
		recorded: AuthoredSlideBackground | undefined,
	): Promise<AuthoredSlideBackground | undefined> {
		if (recorded)
			return this.originUnderStandIn(slide, await this.originOnItsLayout(slide.id, recorded));
		const { rawXml, sourceSlideId, backgroundImage } = slide;
		const rawBgPr = rawXml && this.extractOwnBackgroundNode(rawXml);
		const rawBgRef = rawXml && this.extractOwnBackgroundRefNode(rawXml);
		// A copy of a slide of this deck, with the background that one was read with.
		const source =
			sourceSlideId === undefined
				? undefined
				: slideBackgroundOrigin(this, this.slideParts.partOf(sourceSlideId));
		if (source && deepEqual(source.rawBgPr, rawBgPr) && deepEqual(source.rawBgRef, rawBgRef)) {
			// The copy can have a part of its own for the picture. Without its relationships, or with
			// a picture that is not known to be another one, its own XML is what there is to keep.
			const pictureTargets = rawBgPr && this.backgroundPictureTargets(slide.id, rawBgPr);
			const known = !backgroundImage || backgroundImage === source.image;
			if (pictureTargets?.size === 0 || !(known || backgroundImage.startsWith('data:')))
				return undefined;
			const origin = { ...source, pictureTargets };
			if (pictureTargets) origin.imagePath = slide.backgroundImagePath ?? source.imagePath;
			rememberSlideBackgroundOrigin(this, slide.id, origin);
			return this.originUnderStandIn(slide, await this.originOnItsLayout(slide.id, origin));
		}
		if (!rawXml || !this.hasOwnBackground(rawXml)) {
			// Without a record the values of a slide that was built here are what it is to have.
			return isSharedSlide(slide) ? this.originOnItsLayout(slide.id, undefined) : undefined;
		}
		// A picture of another deck is embedded again, see `ownsBackgroundImage` of the builder.
		if (rawBgPr?.['a:blipFill']) return undefined;
		const layoutPath = this.findLayoutPathForSlide(slide.id);
		const origin = await this.withMasterThemeState(
			layoutPath && this.resolveMasterPathForLayout(layoutPath),
			async (): Promise<AuthoredSlideBackground> => ({
				authored: true,
				layoutPath,
				color: this.extractBackgroundColor(rawXml),
				gradient: this.extractBackgroundGradient(rawXml) || undefined,
				// A reference can name a picture of this deck's theme.
				image: (await this.extractBackgroundImage(rawXml, slide.id)) || undefined,
				rawBgPr,
				rawBgRef,
			}),
		);
		rememberSlideBackgroundOrigin(this, slide.id, origin);
		return origin;
	}

	/** Every layout a master lists is known once the deck is loaded; one read later is looked up. */
	private async isLayoutPart(path: string): Promise<boolean> {
		if (!this.layoutXmlMap.has(path) && !LAYOUT_PART.test(path)) {
			return false;
		}
		return Boolean((await this.resolveCachedLayoutXml(path))?.['p:sldLayout']);
	}
}
