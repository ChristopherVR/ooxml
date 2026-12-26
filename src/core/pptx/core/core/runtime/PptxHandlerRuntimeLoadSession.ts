import { chartPointBudget } from '../../../../chart/point-limit';
import { isRelationshipsItem, parseRelationshipsPart } from '../../../../opc/relationships';
import { readPptxVbaState } from './vba-project-state';
import { inspectSignatureParts } from '../../../../opc/signature/package';
import { readPartText } from './load-part-reader';
import { openZip } from '../../../../opc/zip-limits';
import { snapshotZipForIncrementalSave } from '../../../../opc/zip-save';

import { XmlObject } from '../../types';
import type { PptxElement, PptxSection, PptxCustomXmlPart } from '../../types';
import { oleBytesToDataUrl, unwrapOleEmbedding } from '../../utils/ole-embedded-extract';
import { oleDownloadName, oleOfficeExtension } from '../../utils/ole-payload-kind';
import { mimeTypeForOleFile } from '../../utils/ole-utils';
import { detectDigitalSignatures } from '../../utils/signature-detection';
import {
	assertPptxSlideCountWithinLimits,
	countPptxShapesWithinLimits,
	createPptxZipBombError,
	DEFAULT_PPTX_LOAD_LIMITS,
	resolvePptxLoadLimits,
} from '../load-limits';
import type { PptxLoadLimits } from '../load-limits';
import type { PptxHandlerLoadOptions } from '../types';
import {
	resolveSlidePartPaths,
	slideIdEntries,
	slidePartRelsPath,
} from '../../services/PptxSlideLoaderService';
import { rememberSlideBackgroundOrigin } from './authored-slide-background';
import { enrichBulletPictureImages } from './bullet-picture-image-enrichment';
import { enrichTextPictureFills } from './text-picture-image-enrichment';
import { forgetTemplateShapeOrder } from './template-sp-tree-order';
import { PptxHandlerRuntime as PptxHandlerRuntimeBase } from './PptxHandlerRuntimeEmbeddedFonts';
import { spTreeOfPartRoot } from './save-structural-id-gate';
import { settleSharedShapeIds } from './shared-shape-ids';
import { selectSlidePositions } from './slide-selection';

/**
 * Per-embedding size cap for eager OLE payload extraction. Embeddings larger
 * than this are left undefined (callers can still re-derive from `oleTarget`)
 * to avoid building a multi-megabyte base64 string on load. The whole-archive
 * zip-bomb guard already bounds total size; this is a finer per-object bound.
 */
const MAX_OLE_EMBEDDING_BYTES = 25 * 1024 * 1024;

export class PptxHandlerRuntime extends PptxHandlerRuntimeBase {
	/** The limits of the load in progress (see `PptxHandlerLoadOptions.limits`). */
	protected loadLimits: Required<PptxLoadLimits> = { ...DEFAULT_PPTX_LOAD_LIMITS };

	/** Slide elements parsed so far by the load in progress, for `maxShapes`. */
	protected loadedShapeCount = 0;

	protected isZipContainer(data: ArrayBuffer): boolean {
		const bytes = new Uint8Array(data);
		if (bytes.byteLength < 4) {
			return false;
		}

		return (
			bytes[0] === 0x50 &&
			bytes[1] === 0x4b &&
			((bytes[2] === 0x03 && bytes[3] === 0x04) ||
				(bytes[2] === 0x05 && bytes[3] === 0x06) ||
				(bytes[2] === 0x07 && bytes[3] === 0x08))
		);
	}

	protected async initializeLoadSession(
		data: ArrayBuffer,
		options: PptxHandlerLoadOptions,
	): Promise<void> {
		// Resolved first: an invalid limit throws before this handler changes.
		const limits = resolvePptxLoadLimits(options);
		this.eagerDecodeImages = options.eagerDecodeImages ?? false;
		this.preferDataUrls = options.preferDataUrls === true;
		this.eagerDecodeEmbeddedFonts = options.eagerDecodeEmbeddedFonts === true;
		this.allowExternalImages = options.allowExternalImages === true;
		if (data.byteLength < 4) {
			throw new Error('Invalid PPTX binary: file is empty or truncated.');
		}
		if (!this.isZipContainer(data)) {
			// This branch used to claim "Legacy .ppt is not supported", which has
			// been false since `core/ppt/` landed: `PptxHandlerCore.load()` sniffs
			// the OLE compound-file signature FIRST and routes a legacy binary
			// .ppt (and an encrypted OOXML package) away from here entirely, so a
			// .ppt can no longer reach this line. What does reach it is input that
			// is neither a ZIP nor an OLE compound file: a truncated or corrupt
			// download, or some other file type handed to the loader by mistake.
			// Telling that user to "convert from .ppt first" sent them chasing the
			// wrong problem.
			throw new Error(
				'Invalid PPTX binary: not a ZIP/OpenXML package. The file is neither an OpenXML ' +
					'archive nor an OLE compound file (which is how legacy .ppt and encrypted ' +
					'presentations arrive), so it is most likely corrupt, truncated, or not a ' +
					'presentation at all.',
			);
		}

		const maxBytes = limits.maxUncompressedBytes;
		// Zip-bomb guard: header sizes are attacker-controlled, so every later read of an entry
		// is streamed and capped by the bytes it actually inflates to (opc/zip-limits). `load()`
		// has already applied `maxInputBytes` with its own error.
		this.zip = await openZip(data, {
			label: 'PPTX',
			maxInputBytes: Number.POSITIVE_INFINITY,
			maxEntries: limits.maxEntries,
			maxEntryBytes: maxBytes,
			maxTotalBytes: maxBytes,
			createError: createPptxZipBombError,
			createOpenError: (cause) => {
				const message = cause instanceof Error ? cause.message : 'Unable to read zip container.';
				return new Error(`Invalid PPTX package: ${message}`, { cause });
			},
		});
		this.zipSaveSnapshot = snapshotZipForIncrementalSave(this.zip, new Uint8Array(data), {
			label: 'PPTX',
			maxInputBytes: Number.POSITIVE_INFINITY,
			maxEntries: limits.maxEntries,
			maxEntryBytes: maxBytes,
			maxTotalBytes: maxBytes,
		});
		this.loadLimits = limits;
		this.loadedShapeCount = 0;
		this.chartPointBudget = chartPointBudget();
		try {
			this.documentPropertiesUpdater = this.dependencyFactory.createDocumentPropertiesUpdater(
				this.zip,
				this.parser,
				this.builder,
			);
		} catch (error) {
			const message = error instanceof Error ? error.message : 'Unable to read zip container.';
			throw new Error(`Invalid PPTX package: ${message}`, { cause: error });
		}

		this.slideRelsMap.clear();
		this.externalRelsMap.clear();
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
		this.layoutCache.clear();
		this.masterCache.clear();
		this.templateElementBaselines.reset();
		this.addedTemplateShapes.reset();
		forgetTemplateShapeOrder(this);
		this.layoutXmlMap.clear();
		this.masterXmlMap.clear();
		this.dirtyTemplatePaths.clear();
		this.masterStyleOverrides.clear();
		this.loadedThemeVariants = [];
		this.masterTxStylesCache.clear();
		// Revoke any Blob URLs from a previous load before clearing cache
		if (typeof globalThis.URL?.revokeObjectURL === 'function' && this.blobUrlCache.size > 0) {
			for (const url of this.blobUrlCache) {
				if (!this.borrowedUrls.has(url)) URL.revokeObjectURL(url);
			}
			this.blobUrlCache.clear();
			this.borrowedUrls.clear();
		}
		this.imageDataCache.clear();
		this.themeColorMap = {};
		this.themeFontMap = {};
		this.masterClrMaps.clear();
		this.masterThemeColorMaps.clear();
		this.masterThemeFontMaps.clear();
		this.masterThemeFormatSchemes.clear();
		this.masterThemePaths.clear();
		this.masterThemeMajorFontScripts.clear();
		this.masterThemeMinorFontScripts.clear();
		this.masterThemeNames.clear();
		this.masterThemeFontSchemeNames.clear();
		this.masterThemeColorSchemeNames.clear();
		this.originalThemeXmlByPath.clear();
		this.dirtyThemePaths.clear();
		this.masterThemeObjectDefaults.clear();
		this.masterThemeExtraClrSchemeLst.clear();
		this.masterThemeCustClrLst.clear();
		this.masterThemeExtLst.clear();
		this.currentMasterClrMap = null;
		this.presentationDefaultTextStyle = undefined;
		this.commentAuthorMap.clear();
		this.commentAuthorDetails.clear();
		this.modernCommentAuthors.clear();
		this.modernCommentAuthorsRootXml = undefined;
		this.modernCommentAuthorsPartPath = undefined;
		this.modernCommentAuthorsRelationshipId = undefined;
		this.modernCommentParts.clear();
		this.hasRefusedParts = false;
		this.thumbnailData = null;
		this.vbaProjectBin = null;
		this.vbaRelatedParts.clear();
		this.vbaDescriptor = undefined;
		this.presentationFormat = undefined;
		this.signatureDetection = null;
		this.customXmlParts = [];
		this.loadedEmbeddedFonts = [];
		this.loadedEmbeddedFontList = undefined;
		this.isStrictOoxml = false;
		this.restoreOriginalParser();
		this.compatibilityService.resetWarnings();
	}

	/**
	 * Detect and preserve VBA macro project data for .pptm round-trip.
	 *
	 * The shared `opc/vba` inspection finds the project through the presentation
	 * part's relationship, with its data and signature parts. A trusted project's
	 * bytes and related parts are kept in runtime state so they can be written
	 * back during save; a project the content type does not declare (suspicious)
	 * is never kept as runnable: the save drops it.
	 */
	protected async detectAndPreserveVbaProject(): Promise<void> {
		this.adoptVbaState(await readPptxVbaState(this.zip));
	}

	/** Protect incomplete signature sets and origins outside the conventional directory too. */
	protected async detectDigitalSignatureParts(): Promise<void> {
		// Through the load's part reader: the VBA check has already read the content types and root
		// relationships, so they are not inflated a second time.
		const inspected = await inspectSignatureParts({
			names: Object.keys(this.zip.files).filter((name) => !this.zip.files[name]?.dir),
			text: (name) => readPartText(this.zip, name),
		});
		this.signatureDetection = {
			...detectDigitalSignatures([...inspected.parts]),
			hasSignatures: inspected.hasSignatures,
		};
	}

	/**
	 * Verifies a signed package's signatures, and has the load read its relationships through the
	 * strict reader the verifier uses when every relationships part passes it, so a verified
	 * package loads exactly the relationships its verifier read. A part the strict reader rejects
	 * cannot be part of a verified signature (the verifier reports the signature as not verified),
	 * so such a package loads like an unsigned one and is never shown as signed.
	 */
	protected async verifySignedPackage(): Promise<void> {
		this.signatureSummary = undefined;
		if (!this.signatureDetection?.hasSignatures) {
			return;
		}
		// The verifier (XML canonicalisation, X.509, RSA) loads only for a signed package.
		const { verifySignedPackage } = await import('../../../../opc/signature/verify/inspect');
		this.signatureSummary = await verifySignedPackage(this.zip);
		const relationshipParts: string[] = [];
		this.zip.forEach((relativePath, file) => {
			if (!file.dir && isRelationshipsItem(relativePath)) {
				relationshipParts.push(relativePath);
			}
		});
		for (const path of relationshipParts) {
			try {
				parseRelationshipsPart((await this.readPartText(path)) ?? '');
			} catch {
				return;
			}
		}
		this.loadPartReader?.useStrictRelationships();
	}

	/**
	 * Scan ZIP entries for `customXml/item*.xml` parts and their associated
	 * `itemProps*.xml` property files. Parsed parts are stored in
	 * `this.customXmlParts` for round-trip preservation.
	 */
	protected async parseCustomXmlParts(): Promise<void> {
		const parts: PptxCustomXmlPart[] = [];
		const itemPattern = /^customXml\/item(?<index>\d+)\.xml$/iu;

		const entries: string[] = [];
		this.zip.forEach((relativePath) => {
			entries.push(relativePath);
		});

		for (const entry of entries) {
			const match = entry.match(itemPattern);
			if (!match) {
				continue;
			}

			// The item-number group is required, so it is a string once the pattern matched.
			const itemId = match[1] ?? '';
			const file = this.zip.file(entry);
			if (!file) {
				continue;
			}

			// Kept as it is, whatever an application stored: nothing is drawn from it.
			const data = (await this.readPartText(entry, true)) ?? '';

			// Try to read associated itemProps file
			const propsPath = `customXml/itemProps${itemId}.xml`;
			const propsFile = this.zip.file(propsPath);
			let properties: string | undefined;
			let schemaUri: string | undefined;

			if (propsFile) {
				properties = (await this.readPartText(propsPath, true)) ?? '';
				// Extract schema URI from ds:schemaRef if present
				try {
					const propsData = this.parser.parse(properties) as XmlObject;
					const schemaRefs = (
						(propsData?.['ds:datastoreItem'] as XmlObject | undefined)?.['ds:schemaRefs'] as
							| XmlObject
							| undefined
					)?.['ds:schemaRef'];
					if (schemaRefs) {
						const refs = Array.isArray(schemaRefs) ? schemaRefs : [schemaRefs];
						const ref = refs[0] as XmlObject | undefined;
						if (ref?.['@_ds:uri']) {
							schemaUri = String(ref['@_ds:uri']);
						} else if (ref?.['@_uri']) {
							schemaUri = String(ref['@_uri']);
						}
					}
				} catch {
					// Ignore schema parse errors — properties string is still preserved
				}
			}

			// Try to read associated relationship file
			const relsPath = `customXml/_rels/item${itemId}.xml.rels`;
			const relsFile = this.zip.file(relsPath);
			let rels: string | undefined;
			if (relsFile) {
				rels = await this.readPartText(relsPath, true);
			}

			parts.push({
				id: itemId,
				data,
				...(schemaUri !== undefined && { schemaUri }),
				...(properties !== undefined && { properties }),
				...(rels !== undefined && { rels }),
			});
		}

		this.customXmlParts = parts;
	}

	protected async loadPresentationState(slideIndices?: readonly number[]): Promise<{
		width: number;
		height: number;
		notesWidthEmu: number;
		notesHeightEmu: number;
		slideCount: number;
		sectionBySlideId: Map<string, { sectionId: string; sectionName: string }>;
		orderedSections: PptxSection[];
	}> {
		const presentationXml = await this.readPartText('ppt/presentation.xml');
		if (!presentationXml) {
			throw new Error('Invalid PPTX: presentation.xml not found');
		}

		this.presentationData = this.parser.parse(presentationXml);

		// Detect Strict Open XML conformance from the presentation root element.
		// If detected, this normalizes the already-parsed presentation data in
		// place and wraps this.parser with a Proxy so that all subsequent
		// this.parser.parse() calls auto-normalize Strict namespace URIs to
		// their Transitional equivalents (covering all 50+ call sites).
		this.detectAndSetStrictConformance(this.presentationData!);

		const slideCount = slideIdEntries(this.presentationData).length;
		this.selectedSlidePositions = slideIndices && selectSlidePositions(slideIndices, slideCount);
		// `maxSlides`: counted from p:sldIdLst (the selected slides only, with `slideIndices`)
		// before themes, masters or any slide are parsed.
		assertPptxSlideCountWithinLimits(
			this.selectedSlidePositions?.length ?? slideCount,
			this.loadLimits,
		);

		await this.loadThemeData();
		this.parsePresentationDefaultTextStyle();
		await this.loadCommentAuthors();
		await this.loadModernCommentAuthors();

		const { sectionBySlideId, orderedSections } = this.extractSectionMap();
		this.compatibilityService.inspectPresentationCompatibility(this.presentationData ?? undefined);

		const presentationNode = this.presentationData?.['p:presentation'] as XmlObject | undefined;
		const sldSz = (presentationNode?.['p:sldSz'] || {}) as XmlObject;
		this.rawSlideWidthEmu = parseInt(String(sldSz['@_cx'])) || 0;
		this.rawSlideHeightEmu = parseInt(String(sldSz['@_cy'])) || 0;
		const sldSzType = sldSz['@_type'] as string | undefined;
		if (sldSzType) {
			this.rawSlideSizeType = sldSzType;
		}
		const notesSz = (presentationNode?.['p:notesSz'] || {}) as XmlObject;
		const notesWidthEmu = parseInt(String(notesSz['@_cx'])) || 0;
		const notesHeightEmu = parseInt(String(notesSz['@_cy'])) || 0;
		const width = Math.round(this.rawSlideWidthEmu / PptxHandlerRuntime.EMU_PER_PX);
		const height = Math.round(this.rawSlideHeightEmu / PptxHandlerRuntime.EMU_PER_PX);

		return {
			width,
			height,
			notesWidthEmu,
			notesHeightEmu,
			slideCount,
			sectionBySlideId,
			orderedSections,
		};
	}

	/**
	 * The slide layouts and masters the selected slides are drawn from, so a load with
	 * `slideIndices` parses only those; `undefined` on a load of the whole deck (every part).
	 */
	protected async selectedTemplateParts(): Promise<ReadonlySet<string> | undefined> {
		if (!this.selectedSlidePositions || !this.presentationData) {
			return undefined;
		}
		const parts = new Set<string>();
		const slidePaths = await resolveSlidePartPaths(
			{ presentationData: this.presentationData, parser: this.parser, zip: this.zip },
			this.selectedSlidePositions,
		);
		for (const slidePath of slidePaths) {
			await this.loadSlideRelationships(slidePath, slidePartRelsPath(slidePath));
			const layoutPath = this.findLayoutPathForSlide(slidePath);
			if (!layoutPath) {
				continue;
			}
			parts.add(layoutPath);
			await this.loadPartRelationships(layoutPath);
			const masterPath = this.findMasterPathForLayoutBase(layoutPath);
			if (masterPath) {
				parts.add(masterPath);
			}
		}
		return parts;
	}

	/**
	 * Recover and attach the real embedded binary for each OLE element on a
	 * slide so callers can download / open the inner file.
	 *
	 * For each embedded (non-linked) OLE object: resolve its relationship
	 * target to a zip path (same resolution as images), read the bytes, unwrap
	 * a generic "Package" wrapper (recovering the original file name) when
	 * present, derive a MIME type, and expose the payload as a data-URL on the
	 * element. Linked objects, missing targets, oversized payloads, and parse
	 * failures are skipped silently so existing behaviour is preserved.
	 */
	protected async enrichOleElementsWithEmbeddedData(
		elements: PptxElement[],
		slidePath: string,
		depth: number = 0,
	): Promise<void> {
		const MAX_OLE_DEPTH = 32;
		if (depth > MAX_OLE_DEPTH) {
			return;
		}
		for (const el of elements) {
			if (el.type === 'group' && el.children) {
				await this.enrichOleElementsWithEmbeddedData(el.children, slidePath, depth + 1);
				continue;
			}
			if (el.type !== 'ole') {
				continue;
			}
			// Resolve the authored preview image (the picture the OLE object
			// shows in the deck) to its archive path, and decode it into a URL
			// the renderers can use as an <img src> when images are decoded
			// eagerly. Otherwise the host resolves it like a picture
			// (`collectImagePaths`), so a headless load never converts an EMF
			// preview it does not draw. Independent of the embedded-payload
			// recovery below, so linked objects still get their preview.
			if (el.previewImage && !el.previewImageData) {
				try {
					const previewPath = this.resolveImagePath(slidePath, el.previewImage);
					if (previewPath) {
						el.previewImagePath = previewPath;
						const previewData = this.eagerDecodeImages
							? await this.getImageData(previewPath)
							: undefined;
						if (previewData) {
							el.previewImageData = previewData;
						}
					}
				} catch {
					// Non-critical: fall back to the type-badge placeholder.
				}
			}
			if (el.isLinked || !el.oleTarget) {
				continue;
			}
			try {
				const embeddingPath = this.resolveImagePath(slidePath, el.oleTarget);
				if (!embeddingPath) {
					continue;
				}
				const file = this.zip.file(embeddingPath);
				if (!file) {
					continue;
				}
				const buffer = await file.async('arraybuffer');
				if (buffer.byteLength === 0 || buffer.byteLength > MAX_OLE_EMBEDDING_BYTES) {
					continue;
				}
				const unwrapped = unwrapOleEmbedding(new Uint8Array(buffer));
				if (unwrapped.data.length === 0) {
					continue;
				}
				// Prefer the recovered inner file name; otherwise synthesise one
				// from the element name and detected extension.
				const originalName =
					unwrapped.fileName ??
					el.fileName ??
					(el.oleName && el.oleFileExtension ? `${el.oleName}.${el.oleFileExtension}` : undefined);
				const declared = await oleOfficeExtension(unwrapped.data);
				const fileName = declared
					? oleDownloadName(originalName ?? el.oleName, declared)
					: originalName;
				if (declared) el.oleFileExtension = declared;
				const mimeType = mimeTypeForOleFile(fileName ?? `x.${el.oleFileExtension ?? 'bin'}`);
				el.oleEmbeddedData = oleBytesToDataUrl(unwrapped.data, mimeType);
				el.oleEmbeddedByteSize = unwrapped.data.length;
				el.oleEmbeddedMimeType = mimeType;
				if (fileName) {
					el.oleEmbeddedFileName = fileName;
				}
			} catch {
				// Non-critical: leave OLE embedding fields undefined on failure.
			}
		}
	}

	/** Thin instance-bound wrapper: the pictures of bullets, and those that fill text when wanted. */
	protected async enrichBulletPictureElementsWithEmbeddedData(
		elements: PptxElement[],
		slidePath: string,
	): Promise<void> {
		await enrichBulletPictureImages(elements, slidePath, {
			slideRelsMap: this.slideRelsMap,
			allowExternalImages: this.allowExternalImages === true,
			resolveImagePath: (path, target) => this.resolveImagePath(path, target),
			getImageData: (imagePath) => this.getImageData(imagePath),
		});
		if (this.eagerDecodeImages)
			await enrichTextPictureFills(elements, (imagePath) => this.getImageData(imagePath));
	}

	protected async loadSlidesForPresentation(
		sectionBySlideId: Map<string, { sectionId: string; sectionName: string }>,
		onSlideLoaded?: Parameters<typeof this.slideLoaderService.loadSlides>[0]['onSlideLoaded'],
	): Promise<import('../../types').PptxSlide[]> {
		if (!this.presentationData) {
			return [];
		}

		return this.slideLoaderService.loadSlides({
			onSlideLoaded,
			slidePositions: this.selectedSlidePositions,
			presentationData: this.presentationData,
			parser: this.parser,
			zip: this.zip,
			mediaEntrySize: (path) => this.zipSaveSnapshot?.base.entries.get(path)?.uncompressedSize,
			compatibilityService: this.compatibilityService,
			slideMap: this.slideMap,
			sectionBySlideId,
			setOrderedSlidePaths: (paths) => {
				this.orderedSlidePaths = paths;
			},
			loadSlideRelationships: (slidePath, slideRelsPath) =>
				this.loadSlideRelationships(slidePath, slideRelsPath),
			parseSlideClrMapOverride: (slideXml) => this.parseSlideClrMapOverride(slideXml),
			setCurrentSlideClrMapOverride: (override) => {
				this.currentSlideClrMapOverride = override;
			},
			setActiveMasterForSlide: (slidePath) => this.setActiveMasterForSlide(slidePath),
			findLayoutPathForSlide: (slidePath) => this.findLayoutPathForSlide(slidePath),
			loadThemeOverride: (partBasePath) => this.loadThemeOverride(partBasePath),
			applyThemeOverrideState: (override) => this.applyThemeOverrideState(override),
			getLayoutElements: (slidePath) => this.getLayoutElements(slidePath),
			// `maxShapes`: each slide's own elements are counted as soon as they are
			// parsed, before that slide's media is resolved and before the next slide.
			parseSlide: async (slideXml, slidePath) => {
				const elements = await this.parseSlide(slideXml, slidePath);
				const spTree = spTreeOfPartRoot(slideXml['p:sld'] as XmlObject | undefined);
				const settled =
					spTree && settleSharedShapeIds(elements, spTree, this.alternateContentBlockByRawXml);
				if (settled) this.settledShapeIds.set(slideXml, settled);
				this.loadedShapeCount = countPptxShapesWithinLimits(
					this.loadedShapeCount,
					elements,
					this.loadLimits,
				);
				return elements;
			},
			extractMediaTimingMap: (slideXml, slidePath) =>
				this.extractMediaTimingMap(slideXml, slidePath),
			enrichMediaElementsWithTiming: (elements, timingMap) =>
				this.enrichMediaElementsWithTiming(elements, timingMap),
			enrichOleElementsWithEmbeddedData: (elements, slidePath) =>
				this.enrichOleElementsWithEmbeddedData(elements, slidePath),
			enrichBulletPictureElementsWithEmbeddedData: (elements, slidePath) =>
				this.enrichBulletPictureElementsWithEmbeddedData(elements, slidePath),
			extractBackgroundColor: (slideXml) => this.extractBackgroundColor(slideXml),
			extractOwnBackgroundNode: (slideXml) => this.extractOwnBackgroundNode(slideXml),
			extractOwnBackgroundRefNode: (slideXml) => this.extractOwnBackgroundRefNode(slideXml),
			getLayoutBackgroundColor: (slidePath) => this.getLayoutBackgroundColor(slidePath),
			extractBackgroundGradient: (slideXml) => this.extractBackgroundGradient(slideXml),
			getLayoutBackgroundGradient: (slidePath) => this.getLayoutBackgroundGradient(slidePath),
			backgroundImagePath: (url) => this.backgroundImagePartPath(url),
			extractBackgroundImage: (slideXml, slidePath) =>
				this.extractBackgroundImage(slideXml, slidePath),
			extractBackgroundImageProperties: (slideXml, rootElement) =>
				this.extractBackgroundImageProperties(slideXml, rootElement),
			getLayoutBackgroundImage: (slidePath) => this.getLayoutBackgroundImage(slidePath),
			getLayoutBackgroundImageProperties: (slidePath) =>
				this.getLayoutBackgroundImageProperties(slidePath),
			rememberSlideBackgroundOrigin: (slidePath, origin) => {
				const pictureTargets =
					origin.rawBgPr && this.backgroundPictureTargets(slidePath, origin.rawBgPr);
				const layoutPath = this.findLayoutPathForSlide(slidePath);
				rememberSlideBackgroundOrigin(this, slidePath, { ...origin, pictureTargets, layoutPath });
			},
			extractSlideNotes: (slidePath) => this.extractSlideNotes(slidePath),
			extractSlideComments: (slidePath) => this.extractSlideComments(slidePath),
			extractModernSlideComments: (slidePath) => this.extractModernSlideComments(slidePath),
			getModernCommentPart: (slidePath) => this.modernCommentParts.get(slidePath),
			extractBackgroundPattern: (slideXml) => this.extractBackgroundPattern(slideXml),
			extractBackgroundShadeToTitle: (slideXml) => this.extractBackgroundShadeToTitle(slideXml),
			extractBackgroundShowAnimation: (slideXml) => this.extractBackgroundShowAnimation(slideXml),
			extractShowMasterShapes: (slideXml) => this.extractShowMasterShapes(slideXml),
			extractShowMasterPhAnim: (slideXml) => this.extractShowMasterPhAnim(slideXml),
			isSlideHidden: (slideXml, slideIdEntry) => this.isSlideHidden(slideXml, slideIdEntry),
			parseSlideTransition: (slideXml, slidePath) => this.parseSlideTransition(slideXml, slidePath),
			parseEditorAnimations: (slideXml) => this.parseEditorAnimations(slideXml),
			parseNativeAnimations: (slideXml, slidePath) =>
				this.parseNativeAnimations(slideXml, slidePath),
			getSmartArtDataForGraphicFrame: (slidePath, graphicFrame) =>
				this.getSmartArtDataForGraphicFrame(slidePath, graphicFrame),
			getChartDataForGraphicFrame: (slidePath, graphicFrame) =>
				this.getChartDataForGraphicFrame(slidePath, graphicFrame),
			rememberChartDataBaseline: (chartData) => this.rememberChartDataBaseline(chartData),
			rememberInheritedElement: (element) =>
				this.templateElementBaselines.completeBaseline(element),
			parseSlideCustomerData: (slideXml, slidePath) =>
				this.parseSlideCustomerData(slideXml, slidePath),
			parseSlideActiveXControls: (slideXml) => this.parseSlideActiveXControls(slideXml),
		});
	}
}
