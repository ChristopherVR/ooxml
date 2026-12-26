import type JSZip from 'jszip';

import { PptxXmlBuilder } from '../../builders/fluent';
import type { AdoptedElements } from '../../carried/adopt';
import type { Allowance } from '../../carried/display';
import {
	continueDeck,
	createCopySource,
	deckRecord,
	type ElementCopySource,
} from '../../carried/copy-source';
import type { HostTableStyles } from '../../carried/table-styles';
import {
	PptxData,
	PptxEmbeddedFont,
	PptxSlide,
	PptxSlideMaster,
	PptxCompatibilityWarning,
	PptxElement,
	XmlObject,
} from '../../types';
import type { PptxSection, PptxLayoutOption } from '../../types';
import { parseEmbeddedFontList } from '../../utils/embedded-font-list';
import { parsePresentationDrawingGuides } from '../../utils/guide-utils';
import { resolveLayoutDisplayName } from '../../utils/layout-display-name';
import { continueNewPictureParts } from '../../utils/new-picture-parts';
import { partRelsPath } from '../../utils/part-rels-path';
import { loadThemeVariants } from '../../utils/theme-variants';
import { parsePresentationSmartTags } from '../../utils/smart-tags-parser';
import { stripParentDirSegments } from '../../utils/strip-parent-dir-segments';
import { PptxLoadDataBuilder } from '../builders';
import { PptxLoadLimitError } from '../load-limits';
import type { IPptxHandlerRuntime, PptxDeckSettings, PptxHandlerLoadOptions } from '../types';
import {
	rememberSlideBackgroundOrigin,
	backgroundOnLayout,
	slideBackgroundIsPurelyInherited,
	slideBackgroundOrigin,
} from './authored-slide-background';
import type { AuthoredSlideBackground } from './authored-slide-background';
import { enrichEmptyPlaceholderPrompts } from './layout-switch-placeholder-prompts';
import type { LoadPartReader } from './load-part-reader';
import { continueMasterPartBackgrounds } from './master-part-background-cache';
import { pointSlideAtLayout } from './slide-layout-relationship';
import { forgetTemplateShapeOrder } from './template-sp-tree-order';
import { PptxHandlerRuntime as PptxHandlerRuntimeBase } from './PptxHandlerRuntimeLoadSession';
import { maxElementId } from './max-element-id';
import { refusedPartWarning } from './refused-parts';
import { resolveTemplateImages } from './resolve-template-images';
import { SharedPresentationSave } from './shared-presentation-save';
import { slideIdEntries } from '../../services/PptxSlideLoaderService';
import { createPictureLookup } from './shared-pictures';
import { recordSlideFingerprints } from './slide-fingerprint';
import { packageFingerprint, stampPackageFingerprint } from '../../utils/package-fingerprint';
import { isFiniteNumber } from '../../../../units/finite';

const isLostTriggerWarning = ({ code, slideId }: PptxCompatibilityWarning, part: string) =>
	code === 'SAVE_ANIMATION_TRIGGER_REMOVED' && slideId === part;

export class PptxHandlerRuntime extends PptxHandlerRuntimeBase {
	/**
	 * Point colour and font resolution at a notes or handout master's own theme and colour map.
	 * They are independent of every slide master: a dark deck normally still has white notes pages.
	 * The caller puts the deck-wide state back once the part's shapes are read.
	 */
	protected override async applyAuxiliaryMasterThemeState(
		path: string,
		clrMap: Record<string, string> | undefined,
	): Promise<void> {
		this.applyMasterThemeState(undefined);
		this.currentMasterClrMap = clrMap ?? null;
		const themePath = await this.resolveThemePathForMaster(path);
		const theme = themePath ? await this.parseThemePart(themePath) : null;
		if (theme) {
			this.themeColorMap = { ...theme.colorMap };
			this.themeFontMap = { ...theme.fontMap };
			this.themeFormatScheme = theme.formatScheme ?? this.themeFormatScheme;
		}
	}

	/**
	 * The deck-wide parts a user can change without a slide: read before the slides when a host
	 * edits them as they arrive, so that it starts from the file's values and never replaces its own.
	 */
	protected async parseDeckSettings(sections: PptxSection[]): Promise<PptxDeckSettings> {
		const [presentationProperties, viewProperties, custom, coreProperties, appProperties] =
			await Promise.all([
				this.parsePresentationProperties(),
				this.parseViewProperties(),
				this.parseCustomProperties(),
				this.parseCoreProperties(),
				this.parseAppProperties(),
			]);
		const guides = this.presentationData
			? parsePresentationDrawingGuides(this.presentationData)
			: [];
		return {
			sections: sections.length > 0 ? sections : undefined,
			customShows: this.parseCustomShows(),
			presentationProperties,
			viewProperties,
			headerFooter: this.extractHeaderFooter(),
			mruColors: presentationProperties?.mruColors,
			presentationGuides: guides.length > 0 ? guides : undefined,
			coreProperties,
			appProperties,
			customProperties: custom.length > 0 ? custom : undefined,
		};
	}

	protected async buildLoadData(
		presentationState: {
			width: number;
			height: number;
			notesWidthEmu: number;
			notesHeightEmu: number;
			orderedSections: PptxSection[];
		},
		slidesWithWarnings: PptxSlide[],
		slideMasters: PptxSlideMaster[],
		embedded: {
			list: ReturnType<typeof parseEmbeddedFontList>;
			fonts: PptxEmbeddedFont[];
		},
		settings?: PptxDeckSettings,
	): Promise<PptxData> {
		const [
			{
				headerFooter,
				presentationProperties,
				viewProperties,
				customShows,
				presentationGuides = [],
				customProperties = [],
				coreProperties,
				appProperties,
			},
			tableStyleMap,
			themeOptions,
		] = await Promise.all([
			settings ?? this.parseDeckSettings(presentationState.orderedSections),
			this.parseTableStyles(),
			this.parseThemeOptions(),
		]);
		// Preserve for automatic re-emission during save (issue #90).
		this.loadedViewProperties = viewProperties;
		const tableStylesDefaultId = this.loadedTableStylesDefaultId;
		this.loadedTableStyles = tableStyleMap;
		const { list: embeddedFontList, fonts: embeddedFonts } = embedded;
		// Preserve for automatic re-embedding during save
		this.loadedEmbeddedFonts = embeddedFonts;
		this.loadedEmbeddedFontList = embeddedFontList;
		// Each parse leaves that master's own theme active for the shapes read right after it.
		const notesMaster = await this.parseNotesMaster();
		await this.enrichAuxiliaryMasterElements(notesMaster, 'p:notesMaster');
		const handoutMaster = await this.parseHandoutMaster();
		const handoutMatch =
			presentationProperties?.printProperties?.printWhat?.match(/^handouts([123469])$/u);
		if (handoutMaster && handoutMatch) {
			handoutMaster.slidesPerPage = Number.parseInt(handoutMatch[1] ?? '', 10);
		}
		await this.enrichAuxiliaryMasterElements(handoutMaster, 'p:handoutMaster');
		// Slide masters and their layouts get the same treatment: View >
		// Slide Master renders `PptxSlideMaster.elements` /
		// `PptxSlideLayout.elements` directly, and until these were populated
		// the Slides tab was a bare background in all five bindings. A load of selected slides
		// cannot show or save that view, and a master's own shape tree resolves its placeholders
		// through layouts the selection skips, so it leaves those fields undefined. The deck-wide
		// data below reads the deck's theme, not the last parsed part's master.
		if (!this.selectedSlidePositions) {
			await this.enrichSlideMasterElements(slideMasters);
		}
		this.applyMasterThemeState(undefined);
		const [themeVariants, tags, smartTags, customerData, thumbnailData] = await Promise.all([
			loadThemeVariants(
				this.zip,
				(xml) => this.parser.parse(xml) as XmlObject,
				this.rawSlideWidthEmu,
				(path) => this.compatibilityService.reportWarning(refusedPartWarning(path, 'load')),
			),
			// Tags are found by reading every relationships part of the package, which grows with the
			// deck, and nothing draws them, so a load of selected slides leaves them out.
			this.selectedSlidePositions ? Promise.resolve([]) : this.parseTags(),
			parsePresentationSmartTags(
				this.zip,
				(xml) => this.parser.parse(xml) as XmlObject,
				this.presentationData,
			),
			this.parsePresentationCustomerData(),
			this.parseThumbnail(),
		]);
		this.loadedThemeVariants = themeVariants;
		const photoAlbum = this.extractPhotoAlbum();
		const modifyVerifier = this.extractModifyVerifier();
		const kinsoku = this.extractKinsoku();
		this.thumbnailData = thumbnailData ?? null;
		const embedTrueTypeFonts = this.extractEmbedTrueTypeFonts();
		const defaultTextStyle = this.presentationDefaultTextStyle?.levelStyles;

		return new PptxLoadDataBuilder()
			.withDimensions(
				presentationState.width,
				presentationState.height,
				this.rawSlideWidthEmu,
				this.rawSlideHeightEmu,
			)
			.withNotesDimensions(presentationState.notesWidthEmu, presentationState.notesHeightEmu)
			.withSlides(slidesWithWarnings)
			.withLayoutOptions(this.getLayoutOptions())
			.withHeaderFooter(headerFooter)
			.withPresentationProperties(presentationProperties)
			.withViewProperties(viewProperties)
			.withCustomShows(customShows)
			.withSections(
				presentationState.orderedSections.length > 0
					? presentationState.orderedSections
					: undefined,
			)
			.withWarnings(this.compatibilityService.getWarnings())
			.withThemeColorMap({ ...this.themeColorMap })
			.withTheme(this.buildThemeObject())
			.withThemeOptions(themeOptions.length > 0 ? themeOptions : undefined)
			.withThemeVariants(themeVariants.length > 0 ? themeVariants : undefined)
			.withTableStyleMap(tableStyleMap)
			.withTableStylesDefaultId(tableStylesDefaultId)
			.withEmbeddedFonts(embeddedFonts.length > 0 ? embeddedFonts : undefined)
			.withEmbeddedFontList(embeddedFontList)
			.withMruColors(presentationProperties?.mruColors)
			.withNotesMaster(notesMaster)
			.withHandoutMaster(handoutMaster)
			.withSlideMasters(slideMasters.length > 0 ? slideMasters : undefined)
			.withTags(tags.length > 0 ? tags : undefined)
			.withCustomProperties(customProperties.length > 0 ? customProperties : undefined)
			.withCoreProperties(coreProperties)
			.withAppProperties(appProperties)
			.withHasMacros(this.vbaProjectBin !== null ? true : undefined)
			.withVba(this.vbaDescriptor)
			.withHasDigitalSignatures(this.signatureDetection?.hasSignatures || undefined)
			.withSignatures(this.signatureSummary)
			.withDigitalSignatureCount(
				this.signatureDetection?.signatureCount && this.signatureDetection.signatureCount > 0
					? this.signatureDetection.signatureCount
					: undefined,
			)
			.withPresentationGuides(presentationGuides.length > 0 ? presentationGuides : undefined)
			.withPhotoAlbum(photoAlbum)
			.withKinsoku(kinsoku)
			.withModifyVerifier(modifyVerifier)
			.withSmartTags(smartTags)
			.withCustomXmlParts(this.customXmlParts.length > 0 ? this.customXmlParts : undefined)
			.withCustomerData(customerData.length > 0 ? customerData : undefined)
			.withSlideSizeType(this.rawSlideSizeType)
			.withThumbnailData(this.thumbnailData ?? undefined)
			.withCommentAuthors(
				this.commentAuthorDetails.size > 0
					? Array.from(this.commentAuthorDetails.values())
					: undefined,
			)
			.withModernCommentAuthors(
				this.modernCommentAuthors.size > 0
					? Array.from(this.modernCommentAuthors.values())
					: undefined,
			)
			.withConformance(this.isStrictOoxml ? 'strict' : 'transitional')
			.withEmbedTrueTypeFonts(embedTrueTypeFonts)
			.withFirstSlideNumber(this.extractFirstSlideNumber())
			.withDefaultTextStyle(defaultTextStyle)
			.build();
	}

	protected attachSlideWarnings(slides: PptxSlide[]): PptxSlide[] {
		const warnings = this.compatibilityService.getWarnings();
		const warningsBySlide = new Map<string, PptxCompatibilityWarning[]>();
		for (const warning of warnings) {
			if (!warning.slideId) {
				continue;
			}
			const slideWarnings = warningsBySlide.get(warning.slideId);
			if (slideWarnings) {
				slideWarnings.push(warning);
			} else {
				warningsBySlide.set(warning.slideId, [warning]);
			}
		}
		return slides.map((slide) => ({
			...slide,
			warnings: warningsBySlide.get(slide.id) ?? [],
		}));
	}

	/**
	 * Revoke all Blob URLs created during image loading.
	 * Safe to call in non-browser environments (no-op).
	 */
	revokeBlobUrls(): void {
		if (typeof globalThis.URL?.revokeObjectURL === 'function' && this.blobUrlCache.size > 0) {
			for (const url of this.blobUrlCache) {
				if (!this.borrowedUrls.has(url)) URL.revokeObjectURL(url);
			}
			this.blobUrlCache.clear();
			this.borrowedUrls.clear();
		}
	}

	/**
	 * Release all resources held by this handler instance.
	 *
	 * - Revokes every Blob URL created for images/media.
	 * - Clears all in-memory caches (image data, XML trees, relationships).
	 * - Nulls out the in-memory ZIP archive (largest single allocation).
	 *
	 * After calling `dispose()`, the handler cannot load new data, save,
	 * or resolve images.  Create a new `PptxHandler` instance instead.
	 */
	dispose(): void {
		this.endPartReads();
		this.revokeBlobUrls();
		this.imageDataCache.clear();
		this.slideMap.clear();
		this.savedSlideFingerprints.clear();
		this.relaidSlides.clear();
		this.shownPictures.clear();
		this.slideShapeIds.clear();
		this.slidesWithSavedTransition.clear();
		this.slidesWithSavedTiming.clear();
		this.readNotesParts.clear();
		this.slideParts.clear();
		this.reportedLostTriggers.clear();
		this.unreadLostTriggers.clear();
		this.chartDataBaselines.clear();
		this.parsedParts.clear();
		this.chartWorkbookDataBaselines.clear();
		this.chartPartRevisions.clear();
		this.chartDataSheets.clear();
		this.pendingChartUpdates = undefined;
		this.slideRelsMap.clear();
		this.externalRelsMap.clear();
		this.layoutCache.clear();
		this.masterCache.clear();
		this.templateElementBaselines.reset();
		this.addedTemplateShapes.reset();
		forgetTemplateShapeOrder(this);
		this.layoutXmlMap.clear();
		this.masterXmlMap.clear();
		this.dirtyTemplatePaths.clear();
		this.masterTxStylesCache.clear();
		this.layoutPlaceholderDefaultsCache.clear();
		this.masterPlaceholderDefaultsCache.clear();
		this.themeOverrideCache.clear();
		this.commentAuthorMap.clear();
		this.commentAuthorDetails.clear();
		this.vbaRelatedParts.clear();
		this.presentationData = null;
		this.thumbnailData = null;
		this.vbaProjectBin = null;
		this.vbaDescriptor = undefined;
		this.presentationFormat = undefined;
		this.customXmlParts = [];
		this.loadedEmbeddedFonts = [];
		this.loadedEmbeddedFontList = undefined;
		this.loadedViewProperties = undefined;
		this.loadedTableStylesDefaultId = undefined;
		this.orderedSlidePaths = [];
		// Release the ZIP archive — this is typically the largest allocation
		// (the entire PPTX file contents live here). The handler is unusable
		// after dispose(), so dropping the reference is safe.
		this.zip = null as unknown as JSZip;
		this.zipSaveSnapshot = undefined;
	}

	async load(data: ArrayBuffer, options: PptxHandlerLoadOptions = {}): Promise<PptxData> {
		// Each load owns its reader, so a load that settles late never closes the
		// reader of a newer load.
		let reader: LoadPartReader | undefined;
		try {
			await this.initializeLoadSession(data, options);
			this.loadUnfinished = true;
			this.loadFailed = false;
			this.deliveredEditableSlides = false;
			reader = this.beginPartReads();
			try {
				const data = await this.loadInitializedSession(options);
				this.loadUnfinished = false;
				return data;
			} catch (error) {
				this.loadFailed = true;
				// A slide or shape limit stops the load after the session replaced the
				// archive: release what was parsed so far (Blob URLs, caches, the
				// archive) instead of leaving a half-loaded deck behind. A host that let the user
				// edit the slides so far may still write them to a copy, and disposes the handler.
				if (error instanceof PptxLoadLimitError && !this.deliveredEditableSlides) {
					this.dispose();
				}
				throw error;
			}
		} finally {
			this.endPartReads(reader);
		}
	}

	private async loadInitializedSession({
		slideIndices,
		onSlidesParsed,
		onSlideLoaded,
		editableSlides,
	}: PptxHandlerLoadOptions): Promise<PptxData> {
		await this.detectAndPreserveVbaProject();
		await this.detectDigitalSignatureParts();
		await this.verifySignedPackage();
		await this.parseCustomXmlParts();
		const presentationState = await this.loadPresentationState(slideIndices);
		const slideMasters = await this.parseSlideMasters(await this.selectedTemplateParts());
		await this.enrichSlideMastersWithTxStyles(slideMasters);
		const { width, height, sectionBySlideId } = presentationState;
		const theme = onSlideLoaded ? this.buildThemeObject() : undefined;
		const settings =
			onSlideLoaded && editableSlides
				? await this.parseDeckSettings(presentationState.orderedSections)
				: undefined;
		const readOnlyMarks = settings && {
			modifyVerifier: this.extractModifyVerifier(),
			customProperties: settings.customProperties,
		};
		const outline = settings && {
			settings,
			slides: slideIdEntries(this.presentationData).map((entry) => ({
				rId: String(entry['@_r:id'] ?? '').trim(),
				slideId: String(entry['@_id'] ?? '').trim(),
			})),
		};
		const slides = await this.loadSlidesForPresentation(
			sectionBySlideId,
			onSlideLoaded &&
				((slide, index, total) => {
					if (editableSlides) this.recordSlideAsLoaded([slide]);
					this.deliveredEditableSlides ||= editableSlides === true;
					return onSlideLoaded({
						slide,
						index,
						total,
						width,
						height,
						theme,
						readOnlyMarks,
						outline,
					});
				}),
		);
		const slidesWithWarnings = this.attachSlideWarnings(slides);
		this.elementXmlBuilder.resetIdCounter(maxElementId(slides) + 1);
		// Taken from the slides the CALLER receives. A host that edits slides as they arrive has
		// had them recorded one by one, before its first edit could reach them.
		if (!(onSlideLoaded && editableSlides)) this.recordSlideAsLoaded(slidesWithWarnings);
		// Read here rather than with the rest of the deck so a host's
		// `onSlidesParsed` sees which families the deck embeds.
		const embeddedFontList = parseEmbeddedFontList(this.presentationData);
		const embeddedFonts = await this.getEmbeddedFonts(embeddedFontList);
		onSlidesParsed?.({ slides: slidesWithWarnings, embeddedFonts });
		const data = await this.buildLoadData(
			presentationState,
			slidesWithWarnings,
			slideMasters,
			{
				list: embeddedFontList,
				fonts: embeddedFonts,
			},
			settings,
		);
		if (this.selectedSlidePositions) {
			data.totalSlideCount = presentationState.slideCount;
		}
		return data;
	}

	/** Mark `slides` as what the archive now holds, before a host can change them. */
	private recordSlideAsLoaded(slides: PptxSlide[]): void {
		// Names the package these paths belong to. Stamped before the baseline below, so
		// handing the slides straight back to `save()` still fingerprints identically.
		if (this.zipSaveSnapshot) stampPackageFingerprint(slides, this.zipSaveSnapshot.base);
		// Baseline for the save pipeline's "this slide still matches the bytes in the archive" check.
		recordSlideFingerprints(this.savedSlideFingerprints, slides);
	}

	/**
	 * Retrieve the current background colour for a layout or master.
	 */
	getTemplateBackgroundColor(path: string): string | undefined {
		return this.templateBackgroundService.getBackgroundColor(
			{
				layoutXmlMap: this.layoutXmlMap,
				masterXmlMap: this.masterXmlMap,
			},
			path,
			(xmlObj, rootTag) => this.extractBackgroundColor(xmlObj, rootTag),
		);
	}

	/**
	 * Update the background colour of a slide layout or slide master XML node.
	 *
	 * @param path - The archive path of the layout or master
	 *               (e.g. `ppt/slideLayouts/slideLayout1.xml`)
	 * @param backgroundColor - Hex colour string (e.g. `#FF0000`) or
	 *                          `undefined` / empty to remove background.
	 */
	setTemplateBackground(path: string, backgroundColor: string | undefined): void {
		this.templateBackgroundService.setBackground(
			{
				layoutXmlMap: this.layoutXmlMap,
				masterXmlMap: this.masterXmlMap,
			},
			path,
			backgroundColor,
		);
		this.dirtyTemplatePaths.add(path);
	}

	public createXmlBuilder(data: PptxData): PptxXmlBuilder {
		return new PptxXmlBuilder(data);
	}

	public Builder(data: PptxData): PptxXmlBuilder {
		return this.createXmlBuilder(data);
	}

	continueFrom(previous: IPptxHandlerRuntime): void {
		if (!(previous instanceof PptxHandlerRuntime)) return;
		const { slideMap } = previous;
		const isNew = (part: string) => this.slideMap.has(part) && !slideMap.has(part);
		this.slideParts.continueFrom(previous.slideParts, isNew);
		for (const [part, ids] of previous.shownPictures)
			if (!isNew(part) && this.zip.file(part)) this.shownPictures.set(part, new Set(ids));
		SharedPresentationSave.continueFrom(previous.zip, this.zip);
		continueNewPictureParts(previous.zip, this.zip);
		continueDeck(previous.zip, this.zip);
		continueMasterPartBackgrounds(previous, this);
		this.compatibilityService.continueFrom(previous.compatibilityService);
		// The editor's notes objects have the names and the history of the previous handler.
		for (const [part, notes] of previous.readNotesParts) {
			const read = this.readNotesParts.get(part);
			if (!read || read.xml === notes.xml) this.readNotesParts.set(part, notes);
		}
		for (const [part, lost] of previous.reportedLostTriggers)
			this.reportedLostTriggers.set(part, lost);
		for (const [part, lost] of previous.unreadLostTriggers) this.unreadLostTriggers.set(part, lost);
	}

	sharePictures(previous: IPptxHandlerRuntime): void {
		if (!(previous instanceof PptxHandlerRuntime) || !(previous.zip as unknown)) return;
		this.sharedPictureUrl = createPictureLookup({
			zip: previous.zip,
			urls: previous.imageDataCache,
		});
	}

	continueInVersion(
		previous: IPptxHandlerRuntime,
		parts: ReadonlyMap<string, string>,
		slides: readonly PptxSlide[],
	): void {
		this.slideParts.nameSlides(parts);
		// The editor's slides are not the objects that were read, but they show the same.
		this.savedSlideFingerprints.clear();
		recordSlideFingerprints(
			this.savedSlideFingerprints,
			slides.flatMap((slide) => {
				const part = parts.get(slide.id);
				return part === undefined ? [] : { ...slide, id: part };
			}),
		);
		this.sharedPictureUrl = undefined;
		if (!(previous instanceof PptxHandlerRuntime)) return;
		this.compatibilityService.continueFrom(previous.compatibilityService);
		// Undo steps still show pictures that only the version before has.
		for (const url of previous.blobUrlCache) this.blobUrlCache.add(url);
		this.borrowedUrls = previous.borrowedUrls;
		previous.blobUrlCache = new Set();
		previous.borrowedUrls = new Set();
	}

	slidePart(slideId: string): string {
		return this.slideParts.partOf(slideId);
	}

	copySource(): ElementCopySource | undefined {
		// Cleared by `dispose`.
		if (!(this.zip as unknown)) return undefined;
		return createCopySource({
			zip: this.zip,
			removed: this.slideParts.removedRelationships(),
			pictures: this.imageDataCache,
			charts: this.chartDataBaselines,
			tableStyles: this.loadedTableStyles,
		});
	}

	ownsCopySource(source: ElementCopySource): boolean {
		return Boolean(this.zip as unknown) && source.deck === deckRecord(this.zip);
	}

	async adoptElements(
		elements: readonly PptxElement[],
		source: ElementCopySource,
		room?: Allowance,
		styles?: HostTableStyles,
	): Promise<AdoptedElements> {
		const { adoptElements } = await import('../../carried/adopt');
		const tableStyles = {
			loaded: this.loadedTableStyles,
			read: async () => (this.loadedTableStyles = await this.parseTableStyles()),
		};
		const pictureUrl = (part: string) => this.getImageData(part);
		return adoptElements(
			elements,
			source,
			{ zip: this.zip, pictureUrl, tableStyles },
			room,
			styles,
		);
	}

	markCompatibilityWarningsRead(told: readonly PptxCompatibilityWarning[]): void {
		// The other way round than in `getCompatibilityWarnings`.
		this.markRead(
			told.map((warning) => ({
				...warning,
				slideId: warning.slideId && this.slideParts.partOf(warning.slideId),
			})),
		);
	}

	private markRead(told?: readonly PptxCompatibilityWarning[]): void {
		this.compatibilityService.markWarningsRead(told);
		for (const [slideId, lost] of this.unreadLostTriggers) {
			const read = !told || told.some((warning) => isLostTriggerWarning(warning, slideId));
			if (!read) continue;
			this.reportedLostTriggers.set(slideId, lost);
			this.unreadLostTriggers.delete(slideId);
		}
	}

	getCompatibilityWarnings(options?: { peek?: boolean }): PptxCompatibilityWarning[] {
		if (!options?.peek) this.markRead();
		// The editor knows a slide by its own id, a save by its part.
		return this.compatibilityService.getWarnings().map((warning) => {
			const id = warning.slideId && this.slideParts.idOf(warning.slideId);
			return id && id !== warning.slideId ? { ...warning, slideId: id } : warning;
		});
	}

	// ── Layout switching (GAP-E4) ──────────────────────────────────────

	/**
	 * Find the master path that a given layout belongs to by scanning
	 * the layout's own `.rels` file for a `slideMaster` relationship.
	 */
	protected findMasterPathForLayout(layoutPath: string): string | undefined {
		const layoutRels = this.slideRelsMap.get(layoutPath);
		if (!layoutRels) {
			return undefined;
		}
		for (const [, target] of layoutRels.entries()) {
			if (target.includes('slideMaster')) {
				const layoutDir = layoutPath.substring(0, layoutPath.lastIndexOf('/') + 1);
				return target.startsWith('/')
					? target.substring(1)
					: target.startsWith('..')
						? this.resolvePath(layoutDir, target)
						: `ppt/${stripParentDirSegments(target)}`;
			}
		}
		return undefined;
	}

	/**
	 * Find the master path for a slide by walking: slide -> layout -> master.
	 */
	protected findMasterPathForSlide(slidePath: string): string | undefined {
		const layoutPath = this.findLayoutPathForSlide(slidePath);
		if (!layoutPath) {
			return undefined;
		}
		return this.findMasterPathForLayout(layoutPath);
	}

	/**
	 * Resolve the editable template (master + layout) elements a slide
	 * inherits, each carrying a `master-` / `layout-` prefixed id.
	 *
	 * This is the canonical entry point for an "edit template/master"
	 * feature: it returns the same decorative master/layout shapes that the
	 * loader already merges in front of slide-authored content (master shapes
	 * behind, layout shapes on top), reusing the cached
	 * {@link getLayoutElements} parse. Resolving a slide that has not been
	 * loaded yet (no relationships cached) yields an empty array.
	 *
	 * Important scope notes for callers:
	 *  - Placeholder shapes (`<p:ph>`) are intentionally excluded; those are
	 *    resolved separately into each slide's own placeholders. Only
	 *    non-placeholder decorations (shapes, pictures, graphic frames) are
	 *    returned, which is exactly what the save writeback path supports.
	 *  - The returned elements are shared by every slide that inherits the
	 *    same layout/master. Editing one element and saving updates the shared
	 *    layout/master part, so the change is visible on all sibling slides.
	 *  - To persist an edit the binding must keep the mutated template element
	 *    inside the `slide.elements` array it passes to {@link save}; the save
	 *    writer reads template elements from `ctx.slide.elements` and writes
	 *    their shape XML back into the owning `p:spTree`.
	 *
	 * @param slideId - The `PptxSlide.id`: the archive path of a loaded slide
	 *   (e.g. `ppt/slides/slide1.xml`), its own id for one made in the editor.
	 * @returns Master + layout elements with prefixed ids (may be empty).
	 */
	async getTemplateElementsForSlide(slideId: string): Promise<PptxElement[]> {
		// A slide with "Hide background graphics" ticked
		// (`p:sld/@showMasterSp="0"`) does not display its inherited
		// decorations, so there is nothing for a template-mode editor to
		// select on it either.
		slideId = this.slideParts.partOf(slideId);
		const slideXml = this.slideMap.get(slideId);
		if (slideXml && this.extractShowMasterShapes(slideXml) === false) {
			return [];
		}
		return resolveTemplateImages(await this.getLayoutElements(slideId), (path) =>
			this.getImageData(path),
		);
	}

	/**
	 * Get layouts available for a specific slide, scoped to that slide's
	 * master. If the slide's master cannot be determined, returns all
	 * known layouts.
	 */
	async getAvailableLayoutsForSlide(
		slideIndex: number,
		slides: PptxSlide[],
	): Promise<PptxLayoutOption[]> {
		const slide = slides[slideIndex];
		if (!slide) {
			return [];
		}

		const slidePath = this.slideParts.partOf(slide.id);
		const masterPath = this.findMasterPathForSlide(slidePath);

		if (!masterPath) {
			// Fallback: return all layout options
			return this.getLayoutOptions();
		}

		// Scan the master's .rels for all slideLayout relationships
		const masterRels = this.slideRelsMap.get(masterPath);
		if (!masterRels) {
			return this.getLayoutOptions();
		}

		const masterLayoutPaths = new Set<string>();
		for (const [, target] of masterRels.entries()) {
			if (target.includes('slideLayout')) {
				const masterDir = masterPath.substring(0, masterPath.lastIndexOf('/') + 1);
				const resolved = target.startsWith('/')
					? target.substring(1)
					: target.startsWith('..')
						? this.resolvePath(masterDir, target)
						: `ppt/${stripParentDirSegments(target)}`;
				masterLayoutPaths.add(resolved);
			}
		}

		// Build layout options from the filtered set
		const options: PptxLayoutOption[] = [];
		for (const lp of masterLayoutPaths) {
			const xmlObj = this.layoutXmlMap.get(lp);
			if (xmlObj) {
				options.push(this.buildLayoutOption(lp, xmlObj as XmlObject));
			} else {
				// Layout not yet in cache -- try to load from ZIP
				try {
					const layoutXmlStr = await this.readPartText(lp);
					if (layoutXmlStr) {
						const layoutXmlObj = this.parser.parse(layoutXmlStr) as XmlObject;
						this.layoutXmlMap.set(lp, layoutXmlObj);
						options.push(this.buildLayoutOption(lp, layoutXmlObj));
					}
				} catch {
					// Skip unreadable layouts
				}
			}
		}
		return options;
	}

	protected buildLayoutOption(path: string, xmlObj: XmlObject): PptxLayoutOption {
		const sldLayout = xmlObj['p:sldLayout'] as XmlObject | undefined;
		const rawName = String((sldLayout?.['p:cSld'] as XmlObject | undefined)?.['@_name'] ?? '');
		const typeAttr = sldLayout?.['@_type'];
		const type = typeAttr !== undefined && typeAttr !== null ? String(typeAttr).trim() : undefined;
		const name = resolveLayoutDisplayName({ name: rawName, type, path });
		const masterPath = this.findMasterPathForLayout(path);
		return {
			path,
			name,
			...(type ? { type } : {}),
			...(masterPath ? { masterPath } : {}),
		};
	}

	/**
	 * Apply a different layout to an existing slide.
	 *
	 * This updates the slide's `.rels` file in the in-memory ZIP so the
	 * `slideLayout` relationship points to the new layout, then refreshes
	 * the slide's layout-derived properties (background, layoutPath,
	 * layoutName).
	 */
	async applyLayoutToSlide(
		slideIndex: number,
		layoutPath: string,
		slides: PptxSlide[],
	): Promise<PptxSlide> {
		const slide = slides[slideIndex];
		if (!slide) {
			throw new Error(`Slide index ${slideIndex} out of range`);
		}

		// Verify the target layout exists
		let layoutXml = this.layoutXmlMap.get(layoutPath);
		if (!layoutXml) {
			const layoutXmlStr = await this.readPartText(layoutPath);
			if (!layoutXmlStr) {
				throw new Error(`Layout not found: ${layoutPath}`);
			}
			layoutXml = this.parser.parse(layoutXmlStr) as XmlObject;
			this.layoutXmlMap.set(layoutPath, layoutXml);
		}

		const slidePath = this.slideParts.partOf(slide.id);

		// ── 1. Update the slide's .rels to point to the new layout ──────
		const relativeTarget = `../slideLayouts/${layoutPath.split('/').pop()}`;
		// Editor-only slide ids have no archive directory for relative targets.
		const relationshipTarget = slidePath.startsWith('ppt/slides/')
			? relativeTarget
			: `/${layoutPath}`;
		const slideRelsPath = `${slidePath.replace('slides/', 'slides/_rels/')}.rels`;
		const relsXml = await this.zip.file(slideRelsPath)?.async('string');
		let layoutRelId: string | undefined;

		if (relsXml) {
			const relsData = this.parser.parse(relsXml);
			const rels = Array.isArray(relsData?.Relationships?.Relationship)
				? relsData.Relationships.Relationship
				: relsData?.Relationships?.Relationship
					? [relsData.Relationships.Relationship]
					: [];

			let found = false;
			for (const r of rels) {
				const relType = String(r['@_Type'] || '');
				if (relType.includes('/slideLayout')) {
					layoutRelId = String(r['@_Id'] || '');
					r['@_Target'] = relativeTarget;
					found = true;
					break;
				}
			}

			if (!found) {
				// No existing layout rel -- add one
				const maxRId = rels.reduce((max: number, r: XmlObject) => {
					const id = parseInt(String(r['@_Id'] || 'rId0').replace('rId', ''), 10);
					return isFiniteNumber(id) && id > max ? id : max;
				}, 0);
				layoutRelId = `rId${maxRId + 1}`;
				rels.push({
					'@_Id': layoutRelId,
					'@_Type':
						'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout',
					'@_Target': relativeTarget,
				});
			}

			relsData.Relationships.Relationship = rels.length === 1 ? rels[0] : rels;
			const updatedRelsXml = this.builder.build(relsData);
			this.zip.file(slideRelsPath, updatedRelsXml);
		}
		// Keep the in-memory relation current even without a .rels part (new
		// slides), or when a new slide changes layouts before it is saved.
		let slideRels = this.slideRelsMap.get(slidePath);
		if (!slideRels) {
			slideRels = new Map();
			this.slideRelsMap.set(slidePath, slideRels);
		}
		pointSlideAtLayout(slideRels, relationshipTarget, layoutRelId);
		this.relaidSlides.add(slidePath);

		// ── 2. Invalidate layout element cache for the old layout ───────
		this.layoutCache.delete(layoutPath);
		// Parse the target layout (and its master) now. Besides the artwork the
		// bindings fetch right after this call, that parse is what fills the
		// placeholder-defaults caches, and a layout no loaded slide had used
		// yet has none: its prompts and fonts would resolve to nothing below.
		await this.getLayoutElements(slidePath);

		// ── 3. Remap placeholder elements to the new layout ─────────────
		// The relationships now point at the new layout, so the empty
		// placeholders the remap fabricated can take their prompt text and
		// inherited font from it; without that they render as nothing.
		const remappedElements = enrichEmptyPlaceholderPrompts(
			this.remapElementsToNewLayout(slide.elements, layoutXml as XmlObject, layoutPath),
			{
				resolveDefaults: (element) => {
					const phInfo = this.getElementPlaceholderInfo(element);
					return phInfo ? this.lookupPlaceholderDefaults(slidePath, phInfo) : undefined;
				},
				placeholderType: (element) => this.getElementPlaceholderInfo(element)?.type,
				applyBodyDefaults: (textStyle, defaults) =>
					this.applyPlaceholderBodyDefaults(textStyle, defaults),
				applyLevelDefaults: (textStyle, level) =>
					this.applyPlaceholderLevelDefaults(textStyle, level),
			},
		);

		// ── 4. Resolve layout name and background ───────────────────────
		const sldLayout = (layoutXml as XmlObject)['p:sldLayout'] as XmlObject | undefined;
		const layoutName =
			String((sldLayout?.['p:cSld'] as XmlObject | undefined)?.['@_name'] ?? '') || layoutPath;

		// ── 5. Update the slide object ──────────────────────────────────
		const updated: PptxSlide = {
			...slide,
			elements: remappedElements,
			layoutPath,
			layoutName,
			isDirty: true,
		};

		// A slide that inherits its background follows the new layout, and all
		// three facets have to move together: the model carries the OLD layout's
		// resolved picture and gradient too, and only swapping the colour left
		// that picture painted under the new layout (or wiped a picture layout to
		// the master's flat colour). A slide that authored its own `p:bg`, or
		// whose background the user changed since load, keeps it.
		const origin = slideBackgroundOrigin(this, slidePath);
		// A room names an unedited loaded picture by its package path instead of its URL.
		const shown =
			!slide.backgroundImage &&
			slide.backgroundImagePath !== undefined &&
			slide.backgroundImagePath === origin?.imagePath
				? { ...slide, backgroundImage: origin.image }
				: slide;
		const inheritsBackground = origin
			? slideBackgroundIsPurelyInherited(origin, shown)
			: !slide.rawXml || !this.hasOwnBackground(slide.rawXml);
		if (inheritsBackground) {
			const inherited = backgroundOnLayout(
				origin,
				await this.inheritedSlideBackground(slidePath, layoutPath),
			);
			const { imagePath } = inherited;
			updated.backgroundColor = inherited.color ?? slide.backgroundColor;
			updated.backgroundGradient = inherited.gradient;
			updated.backgroundImage = inherited.image;
			// The old layout's picture path no longer describes the background.
			if (imagePath) {
				updated.backgroundImagePath = imagePath;
				// A slide made here has no fingerprint, and one from another deck has that deck's.
				if (this.zipSaveSnapshot)
					updated.packageFingerprint = packageFingerprint(this.zipSaveSnapshot.base);
				// Keep a room's form: the path in place of this handler's URL.
				if (shown !== slide) delete updated.backgroundImage;
			} else delete updated.backgroundImagePath;
			// Re-baseline what "inherited" now means, so a save keeps deferring
			// to the layout instead of freezing these values into a slide `p:bg`.
			rememberSlideBackgroundOrigin(this, slidePath, {
				...inherited,
				color: updated.backgroundColor,
			});
		}

		slides[slideIndex] = updated;
		return updated;
	}

	/** What the slide at `slidePath` shows of `layoutPath`, the layout its relationships name now. */
	protected async inheritedSlideBackground(
		slidePath: string,
		layoutPath: string,
	): Promise<AuthoredSlideBackground> {
		// The colour and gradient getters fall back to the master through the
		// LAYOUT's rels, which are only loaded for layouts a parsed slide has
		// already used.
		await this.loadSlideRelationships(layoutPath, partRelsPath(layoutPath));
		return this.withMasterThemeState(this.resolveMasterPathForLayout(layoutPath), async () => {
			const [color, gradient, image] = await Promise.all([
				this.getLayoutBackgroundColor(slidePath),
				this.getLayoutBackgroundGradient(slidePath),
				this.getLayoutBackgroundImage(slidePath),
			]);
			const imagePath = image ? this.backgroundImagePartPath(image) : undefined;
			return {
				authored: false,
				layoutPath,
				color,
				gradient,
				image,
				...(imagePath && { imagePath }),
			};
		});
	}
}
