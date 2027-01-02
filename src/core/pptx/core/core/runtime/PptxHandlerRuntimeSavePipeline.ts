import {
	generateZipIncremental,
	keepCompressedMedia,
	writeZipText,
} from '../../../../opc/zip-save';
import { captureVbaOptions } from '../../../../opc/vba-sign';
import { nextRelationshipId } from '../../../../opc/relationships';
import {
	bindSaveEnvironment,
	dateZipEntries,
	saveEnvironment,
	saveEnvironmentOf,
	seededIdSource,
	type ReproducibleSaveOptions,
} from '../../../../opc/reproducible';
import { XmlObject, PptxElement, PptxSlide } from '../../types';
import type { PptxHeaderFooter, PptxSlideSize } from '../../types';
import type { OoxmlConformanceClass } from '../../utils';
import { persistModernCommentPackage } from '../../utils/modern-comment-package';
import { packageFingerprint } from '../../utils/package-fingerprint';
import { xmlChild } from '../../utils/xml-access';
import { PptxSaveStateBuilder, type PptxSaveState } from '../builders';
import { createPptxSaveConstants } from '../factories';
import type { PptxHandlerSaveOptions } from '../types';
import { withValidCustomShowIds } from './custom-show-save-ids';
import {
	detachBorrowedElements,
	readElementSourceRelationships,
	type ElementPart,
} from './element-part-binding';
import { inheritedElementParts } from './inherited-element-parts';
import { masterPartElementsChanged } from './master-part-element-signature';
import {
	beginStandInPictures,
	removeStandInPictures,
	standInForMissingPictures,
	standInPictureWarnings,
} from './missing-pictures';
import { shouldKeepSourceCommentAuthors } from './comment-authors-retention';
import { refreshZoomPreviews } from './refresh-zoom-previews';
import { isRefusedPart, keepRefusedCommentParts, refusedPartWarning } from './refused-parts';
import { selectedSlidesError, unfinishedLoadError } from './slide-selection';
import { applyHeaderFooterToMaster } from './header-footer-parts';
import { slidesPerPageToPrintOutput } from './pptx-print-properties';
import { maxElementId } from './max-element-id';
import { PptxHandlerRuntime as PptxHandlerRuntimeBase } from './PptxHandlerRuntimeSaveStructuralIds';
import { validateElementGeometry, validateSlideGeometry } from './save-geometry-validation';
import { archiveWithEditedPictures } from './save-picture-media';
import { SlideFingerprintPass } from './slide-fingerprint';
import type { SlidePartPlan } from './slide-part-registry';
import { clipParts, inkParts } from '../../utils/new-picture-parts';
import { REMOTE_VALUE_REJECTED } from '../../utils/remote-value-code';
import { chartDataFromBaseline, matchesChartDataBaseline } from './chart-data-baseline';
import {
	anyNeedsPlacing,
	CARRIED_PART_LEFT_OUT,
	createCopySource,
	deckRecord,
	type ElementCopySource,
} from '../../carried/copy-source';
import type { LayoutTexts } from '../../carried/layout-chain';
import type { SharedParts } from '../../utils/shared-model';
import { SharedPresentationSave } from './shared-presentation-save';

export class PptxHandlerRuntime extends PptxHandlerRuntimeBase {
	/**
	 * Resolve the effective conformance class for this save operation.
	 *
	 * - `'preserve'` (default): use the conformance detected at load time
	 * - `'strict'` / `'transitional'`: force that conformance class
	 */
	private resolveEffectiveConformance(
		option: 'strict' | 'transitional' | 'preserve' | undefined,
	): OoxmlConformanceClass {
		if (option === 'strict' || option === 'transitional') {
			return option;
		}
		// 'preserve' or undefined → use source conformance
		return this.isStrictOoxml ? 'strict' : 'transitional';
	}

	/** The save running now, or the last one: see {@link save}. */
	private saveQueue: Promise<unknown> = Promise.resolve();

	/**
	 * Saves run one at a time. A save rewrites `this.zip` in place across many awaits and moves
	 * per-part baselines (slide fingerprints, chart data, pending chart updates) while it runs, so
	 * a second save that starts mid-way (a viewer's autosave snapshot firing during the user's own
	 * save) read half-written state: it skipped the slide as unchanged and wrote the chart part's
	 * original XML back over the edit, in both outputs. Each save now waits for the one before it;
	 * one that fails does not hold up the next.
	 */
	async save(slides: PptxSlide[], options?: PptxHandlerSaveOptions): Promise<Uint8Array> {
		return this.saveWithEnvelope(slides, options);
	}

	async saveWithEnvelope(
		slides: PptxSlide[],
		options: PptxHandlerSaveOptions | undefined,
		wrap?: (bytes: Uint8Array) => Promise<Uint8Array>,
	): Promise<Uint8Array> {
		// The archive still holds every slide, but the model holds only the selected ones, so the
		// save would drop the rest.
		if (this.loadUnfinished && !(options?.incompleteCopy && this.loadFailed && this.zip)) {
			throw unfinishedLoadError('save');
		}
		if (this.selectedSlidePositions) throw selectedSlidesError('save');
		if (options) options = captureVbaOptions(options);
		// A load that failed never got to raise the id counter over the slides it had read.
		if (this.loadUnfinished) {
			this.elementXmlBuilder.resetIdCounter(maxElementId(slides) + 1);
		}
		const shared = SharedPresentationSave.capture(this.zip, slides);
		// `saveQueue` never rejects (the catch below), so a failed save does not hold up this one.
		const run = this.saveQueue.then(async () => {
			let plan: SlidePartPlan | undefined;
			try {
				await shared?.complete(
					this.copySource(),
					options?.replacesSharedFile === true,
					// This save has the package to itself already.
					(layout) => this.takeSharedLayout(layout),
				);
				await shared?.guard((xml) => this.parser.parse(xml) as XmlObject);
				// Before the names of an earlier save are given back, which are found by these parts.
				if (shared) await this.placeCarriedParts(shared.slides, true, shared.parts);
				shared?.prepare(this.slideMap);
				const valid = withValidCustomShowIds(shared?.slides ?? slides, options);
				// Every slide gets its part as its id, on a view: the editor's slides keep their ids.
				plan = await this.slideParts.plan(this.slidePartStore, valid.slides, shared?.submittedIds);
				if (!shared) await this.placeCarriedParts(plan.slides, false);
				const bytes = await this.saveNow(plan.slides, valid.options, shared, wrap);
				this.finishOleChanges(true);
				shared?.commit(plan.slides);
				return bytes;
			} catch (error) {
				this.finishOleChanges(false);
				throw error;
			} finally {
				plan?.finish();
			}
		});
		this.saveQueue = run.catch(() => undefined);
		return run;
	}

	/**
	 * Put a layout that somebody in a shared session sent, with its master and theme, into the package
	 * of the open deck, between two saves. Gives the name of its part, also when it is there already;
	 * `undefined` when it is not what it is said to be or the deck is still being opened.
	 */
	addSharedLayout(sent: LayoutTexts): Promise<string | undefined> {
		const run = this.saveQueue.then(() => this.takeSharedLayout(sent));
		this.saveQueue = run.catch(() => undefined);
		return run;
	}

	/** {@link addSharedLayout} for a caller that has the package to itself. */
	protected async takeSharedLayout(_sent: LayoutTexts): Promise<string | undefined> {
		return undefined;
	}

	copySource(): ElementCopySource | undefined {
		// Cleared by `dispose`.
		if (!(this.zip as unknown)) return undefined;
		return createCopySource({
			zip: this.zip,
			fingerprint: this.zipSaveSnapshot ? packageFingerprint(this.zipSaveSnapshot.base) : undefined,
			removed: this.slideParts.removedRelationships(),
			pictures: this.imageDataCache,
			charts: this.chartDataBaselines,
			tableStyles: this.loadedTableStyles,
		});
	}

	/** Pasted elements of which something could not be placed; {@link saveNow} tells about them. */
	private unplaced: { slideId: string; elementId: string }[] = [];

	/** Give the parts that elements bring from other files a place in this package. */
	private async placeCarriedParts(
		holders: readonly { id?: string; path?: string; elements?: PptxElement[] | undefined }[],
		shared: boolean,
		parts?: SharedParts,
	): Promise<void> {
		for (const holder of holders) {
			const { elements } = holder;
			if (!elements || !anyNeedsPlacing(elements, this.zip)) continue;
			const { placeCarriedParts } = await import('../../carried/insert');
			const placed = await placeCarriedParts(elements, {
				zip: this.zip,
				shared,
				onChart: (data) => {
					const baseline = this.chartDataBaselines.get(data.chartPartPath ?? '');
					if (!baseline) return this.rememberChartDataBaseline(data);
					// A room hands out the same chart again: it still is what an earlier save wrote.
					const { savedRevision } = chartDataFromBaseline(baseline);
					const { savedRevision: _own, ...rest } = data;
					const saved = savedRevision ? { ...rest, savedRevision } : rest;
					if (savedRevision && matchesChartDataBaseline(baseline, saved))
						data.savedRevision = savedRevision;
				},
				onLeftOut: (element) => {
					if (!parts?.leftOut(element))
						this.unplaced.push({ slideId: holder.id ?? holder.path ?? '', elementId: element.id });
				},
			});
			if (placed !== elements) holder.elements = placed;
		}
	}

	/** One save, with the package to itself; callers go through {@link save}. */
	private async saveNow(
		slides: PptxSlide[],
		options?: PptxHandlerSaveOptions,
		shared?: SharedPresentationSave,
		wrap?: (bytes: Uint8Array) => Promise<Uint8Array>,
	): Promise<Uint8Array> {
		validateSlideGeometry(slides);
		for (const slide of slides) this.markRestoredObjects(slide.elements, slide.id);
		this.saveFixedDate = validFixedDate(options?.fixedDate);
		this.saveReproducible = Boolean(this.saveFixedDate || options?.ids);
		this.saveSharedSession = options?.sharedSession === true;
		beginStandInPictures(this.zip, this.saveSharedSession, options?.replacesSharedFile === true);
		// Every writer of this save reads its clock and id source from the package
		// (`saveEnvironmentOf(this.zip)`); `fixedDate` is shorthand for all three.
		const minorFont = this.resolveThemeTypeface('+mn-lt');
		bindSaveEnvironment(this.zip, {
			...saveEnvironment(reproducibleOptions(options, this.saveFixedDate)),
			...(minorFont && minorFont !== '+mn-lt' ? { minorFont } : {}),
		});
		const templates = [
			...(options?.slideMasters ?? []),
			...(options?.slideMasters?.flatMap((master) => master.layouts ?? []) ?? []),
			...(options?.slideLayouts ?? []),
			...(options?.notesMaster ? [options.notesMaster] : []),
			...(options?.handoutMaster ? [options.handoutMaster] : []),
		];
		await this.placeCarriedParts(templates, false);
		for (const template of templates) {
			for (const element of template.elements ?? []) {
				validateElementGeometry(element, `Template (${template.path})`);
			}
		}
		// A legacy binary `.ppt` is not an OOXML ZIP package: bypass the whole
		// pipeline below (it builds/mutates `this.zip`) rather than converting
		// an already-produced .pptx. See `PptxHandlerRuntimeSaveLegacyPpt`.
		if (options?.outputFormat === 'ppt') {
			// Already inside the queue: the inner OOXML save must not wait for this one.
			// The copy used for shape fallbacks must never replace or remove the live project.
			const fallback: PptxHandlerSaveOptions = {
				...options,
				outputFormat: 'pptx',
				conformance: 'transitional',
			};
			delete fallback.pptPassword;
			delete fallback.vbaProject;
			delete fallback.vbaBindings;
			const legacy = await this.saveAsLegacyPpt(slides, options, () =>
				this.saveNow(slides, fallback, shared),
			);
			return wrap ? wrap(legacy) : legacy;
		}
		if (options?.renderZoomPreview) {
			const emu = PptxHandlerRuntime.EMU_PER_PX;
			const width = (options.slideSize?.widthEmu || this.rawSlideWidthEmu) / emu;
			const height = (options.slideSize?.heightEmu || this.rawSlideHeightEmu) / emu;
			if (width > 0 && height > 0) {
				const render = options.renderZoomPreview;
				const resized =
					width * emu !== this.rawSlideWidthEmu || height * emu !== this.rawSlideHeightEmu;
				await refreshZoomPreviews(
					slides,
					(slide) => resized || !this.canSkipSlideSave(slide),
					(slide, transparent) => render(slide, width, height, transparent),
				);
			}
		}
		const effectiveConformance = this.resolveEffectiveConformance(options?.conformance);
		const saveConstants = createPptxSaveConstants(effectiveConformance);
		const {
			slideRelationshipType,
			slideLayoutRelationshipType,
			relationshipsNamespace,
			slideContentType,
			commentContentType,
			commentAuthorContentType,
			commentAuthorsPartName,
		} = saveConstants;
		this.compatibilityService.beginSave();
		this.compatibilityService.repeatUnread({ code: 'SAVE_SIGNATURES_STRIPPED' });
		for (const { slideId, elementId, field } of shared?.leftOut ?? []) {
			this.compatibilityService.reportWarning({
				code: REMOTE_VALUE_REJECTED,
				message: `The ${field} of a shared slide would act outside the presentation, and it is not known who added it, so it was not saved.`,
				scope: 'save',
				slideId,
				elementId,
			});
		}
		for (const place of this.unplaced.splice(0)) {
			this.compatibilityService.reportWarning({
				code: CARRIED_PART_LEFT_OUT,
				message: `Element '${place.elementId}' came from another file, and a part of it could not be saved.`,
				scope: 'save',
				...place,
			});
		}
		const saveSession = new PptxSaveStateBuilder()
			.withZip(this.zip)
			.withCommentAuthorMap(this.commentAuthorMap)
			.withCommentAuthorDetails(this.commentAuthorDetails)
			.withCommentAuthorsRootXml(this.commentAuthorsRootXml)
			.withEmuPerPx(PptxHandlerRuntime.EMU_PER_PX)
			.build();
		// A deleted slide's comment part leaves the package; an undo brings back its relationship.
		for (const target of this.slideParts.removedTargets()) saveSession.reserveCommentTarget(target);
		// Include only edited shape trees. Untouched templates retain their original ZIP
		// entries. An explicit layout takes precedence over its copy nested in a master.
		const editedTemplates = new Map<string, ElementPart>();
		for (const template of templates) {
			if (template.elements && masterPartElementsChanged(this, template.path, template.elements)) {
				template.elements = detachBorrowedElements(template.elements, template.path);
				editedTemplates.set(template.path, {
					id: template.path,
					elements: template.elements,
					template: true,
				});
			}
		}
		for (const slide of slides) {
			slide.elements = detachBorrowedElements(slide.elements, slide.id);
		}
		this.templateElementBaselines.beginSave();
		const parts: ElementPart[] = [
			...slides,
			...editedTemplates.values(),
			...inheritedElementParts(
				slides,
				(slide, elementId) => this.inheritedPartOf(slide, elementId),
				(element) => this.templateElementBaselines.needsWrite(element),
				(part, element) =>
					(this.templateElementBaselines.isAdded(element) ||
						this.addedTemplateShapes.has(part, element.id)) &&
					this.addedTemplateShapes.isCopy(part, element),
				(element) => this.templateElementBaselines.noteCopy(element),
			),
		];
		const elementSources = await readElementSourceRelationships(
			this.zip,
			parts,
			// A slide can be deleted before the session starts, and come back in it.
			new Map([...this.slideParts.removedRelationships(), ...(shared?.sourceRelationships ?? [])]),
			deckRecord(this.zip).carriers,
		);
		const slideReferenceRemap = await this.reconcilePresentationSlidesForSave({
			slides,
			...(shared && { shared }),
			saveSession,
			slideRelationshipType,
			slideLayoutRelationshipType,
			relationshipsNamespace,
		});
		await this.bindSlideElementParts(
			parts,
			elementSources,
			saveConstants.slideImageRelationshipType,
			shared,
		);
		standInForMissingPictures(this.zip, slides);
		await shared?.parts?.placeSounds(this.zip, slides);
		for (const warning of shared?.parts?.warnings ?? [])
			this.compatibilityService.reportWarning(warning);
		// Reconciliation and binding can copy media, ink, chart and comment parts.
		// Reserve their names before new elements allocate parts during this save.
		saveSession.refreshPackageState(this.zip);
		await this.ensureNotesMasterInfrastructure(slides, options?.notesMaster, saveConstants);
		await this.ensureHandoutMasterInfrastructure(options?.handoutMaster, saveConstants);

		// Process each slide (this may embed new media files that register
		// extensions in usedMediaPaths, so content-types must be updated after).
		this.removeUndoneTemplateShapes(slides);
		// Every slide has its part by now (new ones were given theirs above): a slide jump made in
		// the editor resolves its target slide's part from its index.
		const slidePaths = slides.map((slide) => slide.id);
		const fingerprints = new SlideFingerprintPass();
		const skippedTemplateElements: PptxElement[] = [];
		for (const slide of slides) {
			if (this.canSkipSlideSave(slide, fingerprints)) {
				// Its part still has what an earlier save lost, also when nobody saw that notice.
				this.compatibilityService.repeatUnread({ slideId: slide.id });
				if (this.hasRefusedParts) await this.keepRefusedComments(slide.id, saveSession);
				for (const el of slide.elements) {
					if (this.isTemplateElementId(el.id)) skippedTemplateElements.push(el);
				}
				continue;
			}
			// A write mutates the model and yields. The next slide must inspect current values.
			fingerprints.clear();
			await this.processSlideForSave(slide, saveSession, saveConstants, slidePaths);
		}
		fingerprints.clear();
		for (const warning of standInPictureWarnings(this.zip, slides)) {
			this.compatibilityService.reportWarning(warning);
		}
		this.compatibilityService.endSave();
		// The layout/master parts patched above are flushed further down; from
		// here on the copies written this save are what those parts hold.
		this.templateElementBaselines.commitSave(skippedTemplateElements);

		// ── Post-processing ──────────────────────────────────────

		// Clean up removed comment parts
		// A part of threaded comments can have the name of a legacy one, and is not for this pass.
		const threadedPaths = new Set(saveSession.getKeptCommentPaths('modern'));
		for (const { modernCommentPart } of slides) {
			if (modernCommentPart?.path) threadedPaths.add(modernCommentPart.path);
		}
		const existingCommentPaths = [...saveSession.getExistingCommentPaths()].filter(
			(path) => !threadedPaths.has(path),
		);
		for (const existingCommentPath of existingCommentPaths) {
			if (saveSession.isCommentPathActive(existingCommentPath)) {
				continue;
			}
			this.zip.remove(existingCommentPath);
		}

		// Comment authors
		const refusedAuthors = await isRefusedPart(this.zip, 'ppt/commentAuthors.xml');
		const keptUnreadComments = saveSession.getKeptCommentPaths('legacy').size > 0;
		const usesAuthors = saveSession.hasUsedCommentAuthors();
		if (refusedAuthors) {
			this.reportUnsavedAuthors(
				'ppt/commentAuthors.xml',
				saveSession.getUsedCommentAuthors().map((author) => [author.authorId, author.authorName]),
			);
		} else if (keptUnreadComments && usesAuthors) {
			// A comment part that was kept unread can name any author of the list.
			for (const name of [...this.commentAuthorMap.values()])
				saveSession.resolveCommentAuthorId(name);
		}
		const hasUsedCommentAuthors = usesAuthors && !refusedAuthors;
		const authorsPartPresent = this.zip.file('ppt/commentAuthors.xml') !== null;
		const keepSourceAuthors =
			refusedAuthors ||
			(!hasUsedCommentAuthors && authorsPartPresent && keptUnreadComments) ||
			shouldKeepSourceCommentAuthors({
				hasUsedCommentAuthors,
				authorsPartPresent,
				existingLegacyCommentPartCount: existingCommentPaths.length,
			});
		// A kept source part (left exactly as loaded, with its relationship)
		// still needs its content-type override.
		const hasCommentAuthors = hasUsedCommentAuthors || keepSourceAuthors;
		if (hasUsedCommentAuthors) {
			this.zip.file(
				'ppt/commentAuthors.xml',
				this.builder.build(
					this.commentAuthorsXmlFactory.createXmlElement({
						saveState: saveSession,
						conformance: effectiveConformance,
					}),
				),
			);
		} else if (!keepSourceAuthors) {
			this.zip.remove('ppt/commentAuthors.xml');
			// Strip the matching Relationship from presentation.xml.rels; otherwise
			// the dangling reference causes PowerPoint to flag the file as corrupted
			// and prompt the user to repair it on open.
		}
		await this.updatePresentationCommentAuthorsRelationship(
			hasCommentAuthors,
			slideRelationshipType.replace(/\/slide$/, '/commentAuthors'),
		);

		// Update [Content_Types].xml once for slides, media, ink and comments.
		const contentTypesXml = await this.zip.file('[Content_Types].xml')?.async('string');
		if (contentTypesXml) {
			const contentTypesData = this.parser.parse(contentTypesXml) as XmlObject;
			this.contentTypesBuilder.applySlideAndMediaUpdates({
				contentTypesData,
				slidePaths,
				usedMediaPaths: saveSession.getUsedMediaPaths(),
				usedInkPaths: saveSession.getUsedInkPaths(),
				slideContentType,
			});
			this.contentTypesBuilder.applyCommentUpdates({
				contentTypesData,
				activeCommentPaths: saveSession.getActiveCommentPaths(),
				hasCommentAuthors,
				commentContentType,
				commentAuthorContentType,
				commentAuthorsPartName,
			});
			writeZipText(
				this.zip,
				'[Content_Types].xml',
				this.builder.build(contentTypesData),
				contentTypesXml,
			);
		}
		const modernPackage = await persistModernCommentPackage({
			slides,
			zip: this.zip,
			parser: this.parser,
			xmlBuilder: this.builder,
			authors: Array.from(this.modernCommentAuthors.values()),
			authorRoot: this.modernCommentAuthorsRootXml,
			authorPartPath: this.modernCommentAuthorsPartPath,
			authorRelationshipId: this.modernCommentAuthorsRelationshipId,
			keptCommentPaths: saveSession.getKeptCommentPaths('modern'),
		});
		this.modernCommentAuthorsPartPath = modernPackage.authorPartPath;
		if (
			modernPackage.authorPartPath &&
			(await isRefusedPart(this.zip, modernPackage.authorPartPath))
		) {
			this.reportUnsavedAuthors(
				modernPackage.authorPartPath,
				Array.from(this.modernCommentAuthors.values(), (author) => [author.id, author.name]),
			);
		}
		this.modernCommentAuthorsRelationshipId = modernPackage.authorRelationshipId;

		// Apply typed-model mutations to cached master / layout XmlObjects
		// before the passthrough flush. Masters / layouts not listed in the
		// save options keep their original parsed XML and round-trip
		// verbatim. (Slide master / layout writers — ECMA-376 §19.3.1.42 /
		// §19.3.1.40.)
		this.applySlideMasterChanges(options?.slideMasters);
		this.applySlideLayoutChanges(options?.slideLayouts);
		// Header & Footer. Runs AFTER the per-master writer so an explicit
		// `slideMasters[n].headerFooter` stays the more specific instruction
		// only where the dialog said nothing.
		this.applyPresentationHeaderFooter(options?.headerFooter);
		// Slide Master view shape-tree edits. Rewrites only the parts whose
		// element list differs from the one parsed at load, so an untouched
		// master keeps its verbatim passthrough below.
		await this.applySlideMasterElementChanges(
			options?.slideMasters,
			options?.slideLayouts,
			saveSession,
			saveConstants,
			slidePaths,
		);

		// Persist template/master updates. Untouched templates keep their original
		// ZIP bytes verbatim without decompressing or re-serializing on every save.
		for (const [layoutPath, layoutXmlObj] of this.layoutXmlMap.entries()) {
			if (!this.dirtyTemplatePaths.has(layoutPath) && this.zip.file(layoutPath)) {
				continue;
			}
			const source = await this.zip.file(layoutPath)?.async('string');
			const ordered = await this.withTemplateSpTreeOrder(
				layoutPath,
				layoutXmlObj,
				'p:sldLayout',
				source,
			);
			writeZipText(this.zip, layoutPath, this.builder.build(ordered), source);
		}
		for (const [masterPath, masterXmlObj] of this.masterXmlMap.entries()) {
			if (!this.dirtyTemplatePaths.has(masterPath) && this.zip.file(masterPath)) {
				continue;
			}
			const source = await this.zip.file(masterPath)?.async('string');
			const ordered = await this.withTemplateSpTreeOrder(
				masterPath,
				masterXmlObj,
				'p:sldMaster',
				source,
			);
			writeZipText(this.zip, masterPath, this.builder.build(ordered), source);
		}
		this.dirtyTemplatePaths.clear();

		// Theme parts. Re-emit dirty themes from in-memory state; clean themes
		// remain at their original ZIP entries (passthrough). Phase 4 Stream A
		// / C-H3.
		await this.persistThemeParts();

		// Re-embed fonts (must run before presentation XML is serialized
		// because it modifies p:embeddedFontLst on presentationData)
		await this.applyEmbeddedFontPreservation(options?.embeddedFonts, options?.embeddedFontList);

		// Presentation save.
		//
		// A slide-size edit is adopted into the runtime state BEFORE the
		// builder runs, so a second save of the same handler (and every
		// EMU-derived consumer such as the layout previews) sees the new
		// dimensions rather than the ones the file was loaded with.
		if (options?.slideSize) {
			this.adoptSlideSize(options.slideSize);
		}
		if (this.presentationData) {
			this.presentationSaveBuilder.applySaveOptions({
				presentationData: this.presentationData,
				options: {
					headerFooter: options?.headerFooter,
					presentationProperties: options?.presentationProperties,
					customShows: options?.customShows,
					sections: options?.sections,
					photoAlbum: options?.photoAlbum,
					kinsoku: options?.kinsoku,
					modifyVerifier: options?.modifyVerifier,
					slideSize: options?.slideSize,
					embedTrueTypeFonts: options?.embedTrueTypeFonts,
					firstSlideNumber: options?.firstSlideNumber,
					defaultTextStyle: options?.defaultTextStyle,
				},
				rawSlideWidthEmu: this.rawSlideWidthEmu,
				rawSlideHeightEmu: this.rawSlideHeightEmu,
				rawSlideSizeType: this.rawSlideSizeType,
				xmlLookupService: this.xmlLookupService,
				slideReferenceRemap,
			});
			this.deduplicateExtensionLists(this.presentationData);
			// Keep the `conformance` attribute consistent with the effective class.
			// A file loaded as Strict carries conformance="strict" on its root; when
			// the save downgrades to Transitional we must drop it (a Transitional
			// document with conformance="strict" is self-contradictory). The Strict
			// case sets it during convertZipToStrictConformance.
			if (effectiveConformance === 'transitional') {
				const presentationNode = this.presentationData['p:presentation'] as XmlObject | undefined;
				if (presentationNode && '@_conformance' in presentationNode) {
					delete presentationNode['@_conformance'];
				}
			}
			const presentationXml = this.builder.build(this.presentationData);
			this.zip.file('ppt/presentation.xml', presentationXml);
		}
		// Bridge a handout master's slides-per-page into the typed print
		// properties, but only when the caller has not supplied its own
		// `printProperties` (an explicit value, including `null` for removal,
		// always wins over the handout master's inferred layout).
		const handoutSlidesPerPage = options?.handoutMaster?.slidesPerPage;
		const presentationProperties =
			handoutSlidesPerPage !== undefined &&
			options?.presentationProperties?.printProperties === undefined
				? {
						...options?.presentationProperties,
						printProperties: {
							printWhat: slidesPerPageToPrintOutput(handoutSlidesPerPage),
						},
					}
				: options?.presentationProperties;
		await this.applyPresentationPropertiesPart(presentationProperties);
		// Default the view properties from the model parsed at load time (issue
		// #90) so an unmodified load -> save round-trips the typed viewProps and
		// edits still persist when the caller does not override them.
		await this.applyViewPropertiesPart(options?.viewProperties ?? this.loadedViewProperties);
		await this.applyTableStylesPart(
			options?.tableStyles,
			options?.tableStylesDefaultId,
			options?.tableStylesToDelete,
		);

		await this.documentPropertiesUpdater.updateOnSave(slides, {
			coreProperties: options?.coreProperties,
			appProperties: options?.appProperties,
			customProperties: options?.customProperties,
			fixedDate: this.saveFixedDate,
			now: saveEnvironmentOf(this.zip).now,
		});

		await this.applyTagCollectionChanges(options?.tags);
		await this.applyNotesMasterChanges(options?.notesMaster);
		await this.applyNotesMasterStructuralChanges(options?.notesMaster, saveSession, saveConstants);
		await this.applyHandoutMasterChanges(options?.handoutMaster);
		await this.applyHandoutMasterStructuralChanges(
			options?.handoutMaster,
			saveSession,
			saveConstants,
		);
		await this.processPendingChartUpdates([...slides, ...editedTemplates.values()]);
		await this.ensureChartPartContentTypes();
		await this.ensureDiagramPartContentTypes();
		await this.processPendingSmartArtUpdates();
		await this.applyCustomXmlPartsPreservation();

		// Update content types for custom XML parts
		if (this.customXmlParts.length > 0) {
			const contentTypesXmlForCustomXml = await this.zip
				.file('[Content_Types].xml')
				?.async('string');
			if (contentTypesXmlForCustomXml) {
				const contentTypesData = this.parser.parse(contentTypesXmlForCustomXml) as XmlObject;
				this.contentTypesBuilder.applyCustomXmlUpdates({
					contentTypesData,
					customXmlParts: this.customXmlParts,
				});
				this.zip.file('[Content_Types].xml', this.builder.build(contentTypesData));
			}
		}
		await this.applyCustomerDataChanges(options?.customerData, slides);

		await this.applyThumbnailPreservation();
		const outputFormat = options?.outputFormat ?? this.presentationFormat ?? 'pptx';
		await this.applyVbaProjectPreservation(outputFormat);
		await this.stripDigitalSignatures();
		await this.repairStructuralIdsBeforeExport(slides);
		this.reportLostTriggers(slides);
		// Stage object metadata against the live format. A macro-free export
		// must never feed its content type manifest back into the original.
		const staged = await this.stageOleUpdates(this.zip);
		const { archive, commit } = await this.prepareOutputArchive(
			options?.outputFormat,
			options?.vbaProject,
			staged,
			options?.vbaBindings,
		);

		// ── Strict conformance conversion ────────────────────────
		// If the effective conformance is Strict, we need to convert all
		// the XML parts in the ZIP from Transitional namespace URIs back
		// to Strict URIs before generating the final output.
		if (effectiveConformance === 'strict') {
			await this.convertZipToStrictConformance(archive);
		}

		// Strip ZIP directory/folder entries. JSZip auto-creates a `dir: true`
		// entry for every intermediate path segment whenever `.file('a/b/c', …)`
		// is called, but ISO/IEC 29500-2 §10.1.1 states that a ZIP item
		// representing an OPC part must map one-to-one to a part URI — folder
		// entries are not parts. PowerPoint's OPC loader rejects them and
		// triggers the file-corruption / repair dialog on open, even though
		// schema validation passes (validators iterate logical parts, so they
		// never see directory entries).
		for (const name of Object.keys(archive.files)) {
			if (archive.files[name]?.dir) {
				delete archive.files[name];
			}
		}

		// Keep existing compressed media and avoid deflating newly embedded compressed formats.
		// New and edited parts use level 6, zlib's default: PowerPoint DEFLATEs its own packages, so
		// a saved deck stays the size of the one the user opened. Unchanged parts keep their bytes.
		keepCompressedMedia(archive);
		// Every ZIP entry gets one date (1980-01-01 by default, as PowerPoint
		// writes), not the time each part was last written.
		// A room names its pictures by part: a colleague who opens this file needs them for an undo.
		// It carries a new sound or video itself, so what was undone or cleared there goes.
		const inRoom = this.saveSharedSession || shared !== undefined;
		const output = options?.keepUnusedPictures
			? archive
			: await archiveWithEditedPictures(
					archive,
					slides,
					inRoom
						? {
								shown: this.shownPictures,
								removed: new Map(),
								only: clipParts(this.zip),
								ink: inkParts(this.zip),
							}
						: { shown: this.shownPictures, removed: this.slideParts.removedRelationships() },
				);
		dateZipEntries(output, saveEnvironmentOf(this.zip).zipDate);
		const bytes = await generateZipIncremental(output, this.zipSaveSnapshot, {
			date: saveEnvironmentOf(this.zip).zipDate,
			level: 3,
		});
		removeStandInPictures(this.zip);
		const result = wrap ? await wrap(bytes) : bytes;
		commit?.();
		return result;
	}

	/**
	 * Apply the Header & Footer dialog's state to every slide master.
	 *
	 * `p:hf` is not a legal child of `p:presentation`, so the option used to
	 * be dropped on the floor and the dialog was decorative. "Apply to All"
	 * means the slide masters, which is where PowerPoint keeps both the flags
	 * and the footer/date text.
	 */
	private applyPresentationHeaderFooter(headerFooter: PptxHeaderFooter | undefined): void {
		if (!headerFooter || Object.keys(headerFooter).length === 0) {
			return;
		}
		for (const [masterPath, masterXmlObj] of this.masterXmlMap.entries()) {
			const root = masterXmlObj['p:sldMaster'];
			if (typeof root !== 'object' || root === null) {
				continue;
			}
			if (applyHeaderFooterToMaster(root as XmlObject, headerFooter)) {
				this.masterXmlMap.set(masterPath, masterXmlObj);
				this.dirtyTemplatePaths.add(masterPath);
			}
		}
	}

	/**
	 * Adopt a requested `p:sldSz` into the runtime's load-time state.
	 *
	 * `rawSlideWidthEmu` / `rawSlideHeightEmu` / `rawSlideSizeType` used to be
	 * write-once-at-load, which is why a Slide Size edit could never reach the
	 * file: the builder wrote the load-time values straight back.
	 */
	private adoptSlideSize(slideSize: PptxSlideSize): void {
		if (slideSize.widthEmu !== undefined && slideSize.widthEmu > 0) {
			this.rawSlideWidthEmu = slideSize.widthEmu;
		}
		if (slideSize.heightEmu !== undefined && slideSize.heightEmu > 0) {
			this.rawSlideHeightEmu = slideSize.heightEmu;
		}
		if (slideSize.type !== undefined) {
			this.rawSlideSizeType = slideSize.type.length > 0 ? slideSize.type : undefined;
		}
	}

	/** An unread author list is kept, so it cannot take the name of a new author. */
	private reportUnsavedAuthors(path: string, authors: [id: string, name: string][]): void {
		if (authors.some(([id, name]) => name !== `Author ${id}`))
			this.compatibilityService.reportWarning(refusedPartWarning(path, 'save'));
	}

	/** Keeps the unread comment parts of a slide that this save does not write. */
	private async keepRefusedComments(slidePath: string, saveSession: PptxSaveState): Promise<void> {
		const relsData = await this.readPartXml(this.toSlideRelsPath(slidePath));
		await keepRefusedCommentParts(
			this.zip,
			this.ensureArray(xmlChild(relsData, 'Relationships')?.Relationship) as XmlObject[],
			(target) => this.resolveImagePath(slidePath, target),
			saveSession,
		);
	}

	/**
	 * Keep the authors part linked, or remove its relationship with the part.
	 */
	private async updatePresentationCommentAuthorsRelationship(
		hasAuthors: boolean,
		relationshipType: string,
	): Promise<void> {
		const relsPath = 'ppt/_rels/presentation.xml.rels';
		const relsXml = await this.zip.file(relsPath)?.async('string');
		if (!relsXml) {
			return;
		}
		const relsData = this.parser.parse(relsXml) as XmlObject;
		const root = relsData['Relationships'] as XmlObject | undefined;
		if (!root) {
			return;
		}
		const relationships = this.ensureArray(root['Relationship']) as XmlObject[];
		const filtered = relationships.filter((relationship) => {
			const type = String(relationship?.['@_Type'] ?? '');
			return (
				type !==
					'http://schemas.openxmlformats.org/officeDocument/2006/relationships/commentAuthors' &&
				type !== 'http://purl.oclc.org/ooxml/officeDocument/relationships/commentAuthors'
			);
		});
		if (hasAuthors) {
			if (filtered.length === relationships.length) {
				const usedIds = new Set(relationships.map((rel) => String(rel['@_Id'] ?? '')));
				relationships.push({
					'@_Id': nextRelationshipId(usedIds),
					'@_Type': relationshipType,
					'@_Target': 'commentAuthors.xml',
				});
				root['Relationship'] = relationships;
				this.zip.file(relsPath, this.builder.build(relsData));
			}
			return;
		}
		if (filtered.length === relationships.length) {
			return;
		}
		root['Relationship'] = filtered;
		this.zip.file(relsPath, this.builder.build(relsData));
	}
}

/** The clock, id source and ZIP date of a save; `fixedDate` stands in for any not given. */
function reproducibleOptions(
	options: PptxHandlerSaveOptions | undefined,
	fixedDate: Date | undefined,
): ReproducibleSaveOptions {
	const now = options?.now ?? fixedDate;
	const ids = options?.ids ?? (fixedDate ? seededIdSource(0) : undefined);
	const zipDate = options?.zipDate ?? fixedDate;
	return { ...(now && { now }), ...(ids && { ids }), ...(zipDate && { zipDate }) };
}

/** `fixedDate` when it is a valid date; an invalid one throws rather than saving a broken date. */
function validFixedDate(date: Date | undefined): Date | undefined {
	if (date === undefined) {
		return undefined;
	}
	if (!(date instanceof Date) || Number.isNaN(date.getTime())) {
		throw new RangeError('PptxHandlerSaveOptions.fixedDate must be a valid Date');
	}
	return date;
}
