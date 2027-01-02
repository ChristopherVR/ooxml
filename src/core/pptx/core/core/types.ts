import type { ReproducibleSaveOptions } from '../../../opc/reproducible';
import type { PptxXmlBuilder } from '../builders/fluent';
import type { AdoptedElements } from '../carried/adopt';
import type { Allowance } from '../carried/display';
import type { ElementCopySource } from '../carried/copy-source';
import type { LayoutTexts } from '../carried/layout-chain';
import type { HostTableStyles } from '../carried/table-styles';
import type { PptxSvgRasterizer } from './svg-rasterizer';
import type {
	PptxAppProperties,
	PptxCoreProperties,
	PptxCustomProperty,
	PptxCustomerData,
	PptxChartData,
	PptxCompatibilityWarning,
	PptxCustomShow,
	PptxEmbeddedFont,
	PptxEmbeddedFontList,
	PptxExportOptions,
	PptxHandoutMaster,
	PptxLayoutOption,
	PptxLayoutPreview,
	PptxData,
	PptxElement,
	PptxHeaderFooter,
	PptxKinsoku,
	PptxModifyVerifier,
	PptxNotesMaster,
	PptxPhotoAlbum,
	PptxPresentationProperties,
	PptxSection,
	PptxSlide,
	PptxSlideLayout,
	PptxSlideMaster,
	PptxSlideSize,
	PptxSmartArtData,
	PptxTagCollection,
	PptxTextStyleLevels,
	PptxThemeColorScheme,
	PptxThemeFontScheme,
	PptxThemeFormatScheme,
	PptxThemePartSchemes,
	PptxThemeVariant,
	PptxViewProperties,
	ParsedTableStyleMap,
	XmlObject,
	ResolvedStyleMatrix,
} from '../types';

import type {
	BackgroundStyleApplication,
	BackgroundStyleScope,
	StyleReferenceReResolution,
} from './handler-result-types';
import type { PptxLoadLimits } from './load-limits';

export interface PptxHandlerLoadOptions {
	/** A recovery snapshot may omit content carried only by the original source. */
	recoveryCopy?: boolean | undefined;
	eagerDecodeImages?: boolean | undefined;
	/** Use reproducible data URLs for decoded package pictures instead of page-local blob URLs. */
	preferDataUrls?: boolean | undefined;
	/**
	 * Parse only these slides: zero-based positions in `p:sldIdLst` (deck order), as
	 * `PptxExportOptions.slideIndices` names slides. For a host that draws a few slides, such as a
	 * file thumbnail, without parsing the rest of the deck. Omitted, every slide is parsed.
	 *
	 * `slides` then holds the selected slides in deck order, each once; an index that names no
	 * slide (negative, fractional or past the last) is ignored, so `[0]` on an empty deck gives
	 * no slides. Each slide keeps its deck identity: `id`, `slideId`, `slideNumber` (so a slide
	 * number field on slide 7 still shows 7), section and notes. `totalSlideCount` gives the deck's
	 * slide count. Only the slide masters and layouts the selected slides use are parsed, so
	 * `slideMasters` holds just those masters, each with just those `layouts`, and `layoutOptions`
	 * just those layouts. What only View > Slide Master uses is left out: each master's and
	 * layout's `elements`, `backgroundColor`, `backgroundImage` and `backgroundImageProperties`
	 * stay undefined (the slides carry their inherited shapes and background). `tags` are not read
	 * (finding them reads every relationships part of the package). `onSlideLoaded` reports each
	 * selected slide with its deck position as `index` and the deck's slide count as `total`.
	 *
	 * Such a handler holds part of the deck, so its `save()`, `saveEncrypted()` and `exportSlides()`
	 * reject, and so do the writers of a whole presentation given its data: the JSON document,
	 * `exportPptxPdf`, `PptxMarkdownConverter` and `SvgExporter.exportAll` (each would drop the
	 * other slides or number the selected ones by position). `SvgExporter.exportSlide` draws one
	 * of its slides. Applies to `.pptx` packages:
	 * a `pptx-viewer-json` document is imported whole.
	 */
	slideIndices?: readonly number[] | undefined;
	/**
	 * When `false` (default), embedded font variants are returned without
	 * decompressing or de-obfuscating their parts: each variant's `dataUrl`,
	 * `format` and `rawFontData` are decoded on first read or on
	 * `PptxEmbeddedFont.load()`. Set to `true` to decode every variant during
	 * `load()` and omit the ones that fail to decode.
	 */
	eagerDecodeEmbeddedFonts?: boolean;
	password?: string;
	/**
	 * Maximum total uncompressed bytes accepted from the input ZIP archive.
	 * Defaults to 500 MiB. When the sum of `_data.uncompressedSize` across
	 * all archive entries exceeds this cap, `load()` rejects with a
	 * {@link ZipBombError}. A hard cap of 65 536 archive entries also
	 * applies. `limits.maxUncompressedBytes` takes precedence when set.
	 */
	maxUncompressedBytes?: number;
	/**
	 * Bounds on the work this load may do, for hosts that open untrusted
	 * decks. Every field left out keeps its default, so omitting `limits`
	 * changes nothing: 500 MiB inflated, 65,536 ZIP entries, and no limit on
	 * input size, slides or shapes. Each limit is checked before the work it
	 * bounds (the input size before the archive is opened, the slide count
	 * before any slide is parsed, the shape count as each slide is parsed).
	 * `maxInputBytes`, `maxSlides` and `maxShapes` reject with
	 * `PptxLoadLimitError` (code `PPTX_LOAD_LIMIT`); `maxUncompressedBytes`
	 * and `maxEntries` reject with {@link ZipBombError} as before.
	 * `getPptxLoadLimitViolation` reads the limit and observed value from
	 * either. An invalid value (not a positive finite number, or `maxEntries`
	 * above 65,536) throws `RangeError` before any work. `PptxHandler.loadFromJson`
	 * applies the same limits, `maxInputBytes` to the UTF-8 size of its text.
	 */
	limits?: PptxLoadLimits | undefined;
	/**
	 * Called once every slide is parsed, before the rest of the deck (notes
	 * and handout masters, theme variants, document properties, thumbnail)
	 * is read, so a host can start work that needs only the slides, such as
	 * downloading the webfonts they draw, while `load()` finishes. `slides`
	 * hold the same parsed content `load()` resolves with; `embeddedFonts` are
	 * the deck's embedded font variants. Not called by `loadFromJson`.
	 */
	onSlidesParsed?: (parsed: {
		slides: readonly PptxSlide[];
		embeddedFonts: readonly PptxEmbeddedFont[];
	}) => void;
	/** Observe each parsed slide before the parser advances. The host can await
	 * a paint or idle turn. Wait for `load()` before saving, and before editing
	 * unless `editableSlides` is set. */
	onSlideLoaded?: (progress: {
		slide: Readonly<PptxSlide>;
		index: number;
		total: number;
		width: number;
		height: number;
		theme: PptxData['theme'];
		/**
		 * What asks for the deck to be opened read-only (a modify password, "Mark as Final"),
		 * with `editableSlides`: a host reads it before it lets the user edit.
		 */
		readOnlyMarks?: Pick<PptxData, 'modifyVerifier' | 'customProperties'> | undefined;
		/**
		 * With `editableSlides`: how `p:sldIdLst` names every slide of the deck, by index, and the
		 * deck-wide settings a user may change before the last slide arrives. `load()` resolves
		 * with the same settings, so a host that installed these leaves them alone then.
		 */
		outline?: PptxDeckOutline | undefined;
	}) => void | Promise<void>;
	/**
	 * Set when the host lets the user edit the slides `onSlideLoaded` delivers while the rest of
	 * the deck still parses. Each slide's "unchanged since load" record is then taken before the
	 * host sees it, so an edit made before `load()` resolves is saved like any later one. The
	 * slides `load()` resolves with differ from the delivered ones only in `warnings`. Saving
	 * and exporting still reject until `load()` has resolved.
	 */
	editableSlides?: boolean;
	/**
	 * When `false` (default), relationship targets that resolve to
	 * `http://` or `https://` URLs are dropped from rendered slides
	 * (image, picture, background). Set to `true` to allow external image
	 * URLs to flow through to `<img src>`.
	 *
	 * Disabled by default to mitigate SSRF / privacy-leak vectors in
	 * server-side rendering and headless export pipelines.
	 */
	allowExternalImages?: boolean;
}

export { DEFAULT_MAX_UNCOMPRESSED_BYTES, MAX_ZIP_ENTRY_COUNT, ZipBombError } from './zip-bomb';

/** Output format for the save pipeline. */
export type PptxSaveFormat = 'pptx' | 'ppsx' | 'potx' | 'pptm' | 'ppsm' | 'potm' | 'ppam' | 'ppt';

export type { PptxSvgRasterizer } from './svg-rasterizer';

/** The deck-wide parts that a user can change without touching a slide. */
export type PptxDeckSettings = Pick<
	PptxData,
	| 'sections'
	| 'customShows'
	| 'presentationProperties'
	| 'viewProperties'
	| 'headerFooter'
	| 'mruColors'
	| 'presentationGuides'
	| 'coreProperties'
	| 'appProperties'
	| 'customProperties'
>;

/** What is known of a deck before its slides are parsed (`PptxHandlerLoadOptions.onSlideLoaded`). */
export interface PptxDeckOutline {
	slides: readonly { rId: string; slideId: string }[];
	settings: PptxDeckSettings;
}

/**
 * `now`, `ids` and `zipDate` (`ReproducibleSaveOptions`, shared by every
 * product's writer) fix the time the save stamps as `dcterms:modified`, the
 * source of the ids PowerPoint draws at random (table `a16:colId`, SmartArt
 * model ids, chart series ids, comment author ids) and the date of every ZIP
 * entry (1980-01-01 by default, as PowerPoint writes).
 */
export interface PptxHandlerSaveOptions extends ReproducibleSaveOptions {
	/**
	 * Allow a save after `load()` rejected, to rescue the slides a host was given to edit
	 * (`editableSlides`): the slides passed are written and every other slide is left out. The
	 * result is an incomplete deck. Write it to a new file, never over the source.
	 */
	incompleteCopy?: boolean;
	/**
	 * A reproducible save in one option: `dcterms:created` / `dcterms:modified`
	 * are this date (unless `coreProperties` gives them), `cp:revision` is
	 * `coreProperties.revision` or 1 instead of the next count, ids come from a
	 * seeded source (unless `ids` is given) and every ZIP entry is dated this
	 * date (unless `zipDate` is given). Two saves of the same input then
	 * produce the same bytes.
	 */
	fixedDate?: Date;
	/**
	 * The deck is open in a shared session. A chart whose groups this save joins then keeps the
	 * series order it has in memory (the file lists them group by group), so the save publishes no
	 * new order to peers that still save from the file they opened. Absent, a save puts the chart's
	 * series in the order of the file.
	 */
	sharedSession?: boolean;
	/**
	 * The bytes take the place of the file that everybody in the shared session works on. When the
	 * original data of an object from a file did not reach this person, and their own file has nothing in
	 * its place, such a save fails and names the object. Any other save, and a picture that was too large
	 * to share, leaves that data out and reports `SAVE_SHARED_PART_LEFT_OUT`.
	 */
	replacesSharedFile?: boolean;
	/**
	 * Keep the pictures and clips that nothing shows any more. For bytes that another handler opens to go on
	 * with the same deck (`continueFrom`): an undo there can still bring them back. A
	 * save with `sharedSession` keeps them too.
	 */
	keepUnusedPictures?: boolean;
	headerFooter?: PptxHeaderFooter | undefined;
	presentationProperties?: PptxPresentationProperties | undefined;
	customShows?: PptxCustomShow[] | undefined;
	sections?: PptxSection[] | undefined;
	coreProperties?: PptxCoreProperties;
	appProperties?: PptxAppProperties;
	customProperties?: PptxCustomProperty[];
	/** Updated notes master data to save back to notesMaster1.xml. */
	notesMaster?: PptxNotesMaster;
	/** Updated handout master data to save back to handoutMaster1.xml. */
	handoutMaster?: PptxHandoutMaster;
	/**
	 * Updated slide masters to save back to ppt/slideMasters/slideMaster*.xml.
	 * Each entry in the array applies typed mutations (clrMap, hf flags,
	 * background) to the master at its `path`. Masters not listed here pass
	 * through verbatim from the original load.
	 */
	slideMasters?: PptxSlideMaster[] | undefined;
	/**
	 * Updated slide layouts to save back to ppt/slideLayouts/slideLayout*.xml.
	 * Each entry applies typed mutations (clrMapOverride, attrs, hf flags,
	 * background) to the layout at its `path`. Layouts not listed here pass
	 * through verbatim from the original load.
	 */
	slideLayouts?: PptxSlideLayout[] | undefined;
	/** Updated tag collections to save back to ppt/tags/tag*.xml. */
	tags?: PptxTagCollection[];
	/** Presentation-level customer data references to author or update. */
	customerData?: PptxCustomerData[];
	/** Photo album metadata to save back to `p:photoAlbum`. */
	photoAlbum?: PptxPhotoAlbum;
	/**
	 * Slide dimensions to write back to `p:sldSz`.
	 *
	 * Omitting the option preserves the load-time dimensions verbatim, which
	 * is why an edit made through a viewer's Slide Size control has to reach
	 * the save call: nothing else in the pipeline can observe it.
	 *
	 * PowerPoint derives `Presentation.PageSetup.SlideSize` from `@cx`/`@cy`
	 * alone (verified by COM: an A4-typed `p:sldSz` carrying 4:3 dimensions
	 * still reports `ppSlideSizeCustom`), so `type` is written for fidelity
	 * but the dimensions are what actually decide the reported preset.
	 */
	slideSize?: PptxSlideSize;
	/** East Asian line-break settings to save back to `p:kinsoku`. */
	kinsoku?: PptxKinsoku | null;
	/** Write-protection verifier. Set to `null` to remove, `undefined` to preserve existing. */
	modifyVerifier?: PptxModifyVerifier | null;
	/**
	 * `p:presentation/@embedTrueTypeFonts` to write. `undefined` preserves
	 * whatever was loaded (or omits the attribute for a brand-new deck);
	 * purely declarative here, see {@link PptxData.embedTrueTypeFonts}.
	 */
	embedTrueTypeFonts?: boolean;
	/**
	 * `p:presentation/@firstSlideNum` to write: the number the first slide's
	 * slide-number field shows (PowerPoint's Slide Size > Number slides from).
	 * A whole number in the `xsd:int` range writes it; `null` removes it, which
	 * means the schema default, 1; `undefined` preserves whatever was loaded.
	 * Any other number is ignored, keeping the loaded value.
	 */
	firstSlideNumber?: number | null;
	/**
	 * Presentation-level default text style edits to save back to
	 * `p:defaultTextStyle`. Only the levels present in the map are touched;
	 * omitted levels and any unmodelled XML on an edited level survive
	 * untouched. See {@link PptxData.defaultTextStyle}.
	 */
	defaultTextStyle?: PptxTextStyleLevels;
	/** View properties to save back to ppt/viewProps.xml. */
	viewProperties?: PptxViewProperties;
	/**
	 * Table style edits to save back to `ppt/tableStyles.xml`. Pass the
	 * `tableStyleMap` from `PptxData` (optionally with edited entries)
	 * to persist user edits. The `def` GUID and any unmodelled XML are
	 * preserved verbatim. Omitting the option round-trips the original
	 * part untouched.
	 */
	tableStyles?: ParsedTableStyleMap | undefined;
	/**
	 * Set `ppt/tableStyles.xml`'s `<a:tblStyleLst @def>` to this style GUID
	 * (normalised to uppercase-with-braces). `undefined` preserves the
	 * existing default; there is no removal form (`@def` is required by the
	 * schema and PowerPoint always points it at a real style). No-op when the
	 * archive has no `ppt/tableStyles.xml`, same as {@link tableStyles}.
	 */
	tableStylesDefaultId?: string;
	/**
	 * Style GUIDs to remove from `ppt/tableStyles.xml` entirely, kept as a
	 * separate opt-in list rather than inferred from omission on
	 * {@link tableStyles}: that map is documented as safe to pass a PARTIAL
	 * edit (only the entries a caller actually touched), so treating every
	 * GUID missing from it as "delete this" would silently destroy untouched
	 * styles on an ordinary targeted edit. A GUID here that is also the
	 * current (or newly requested) default is left in place and skipped.
	 */
	tableStylesToDelete?: string[];
	/**
	 * Target output format.
	 * - Omitted keeps the loaded package kind. `'pptx'` writes a standard presentation.
	 * - `'ppsx'`: Slide-show file (opens in presentation mode).
	 * - `'potx'`: Presentation template.
	 * - `'pptm'`, `'ppsm'`, `'potm'`, `'ppam'`: Macro-enabled presentation, show, template or add-in.
	 * - `'ppt'`: Legacy binary PowerPoint 97-2003 presentation. Bypasses the
	 *   OOXML ZIP pipeline entirely; see `PptxHandlerRuntimeSaveLegacyPpt`.
	 *   Elements with no binary equivalent (charts, SmartArt, media, OLE, ink,
	 *   3D models) are degraded to a rasterised preview picture or a labelled
	 *   placeholder, each reported via a `scope: 'save'`-adjacent
	 *   `PptxCompatibilityWarning`.
	 */
	outputFormat?: PptxSaveFormat;
	/**
	 * Replaces (bytes), adds (bytes, to a deck without a project) or removes (`null`) the VBA
	 * project. Bytes make the file macro-enabled in the kind {@link outputFormat} gives
	 * (`.pptm`, `.ppsm`, `.potm`) and drop the project's signatures, which no longer match; `null`
	 * makes it macro-free. Absent keeps a trusted project byte for byte (never run); a project the
	 * content type does not declare is never saved. Ignored for a `'ppt'` save.
	 */
	vbaProject?: Uint8Array | null;
	/** Paired with the replacement by preparePresentationProject. Resolves
	 * local ribbon bindings against the project actually present at save time. */
	vbaBindings?: (
		current: Uint8Array | null,
		replacement: Uint8Array,
	) => {
		readonly renames: ReadonlyMap<string, string>;
		commit(): void;
	};
	/**
	 * Password for RC4 CryptoAPI encryption of a `'ppt'`-format save. Ignored
	 * for every other {@link outputFormat}; encrypting a `.pptx`/`.ppsx`/`.pptm`
	 * save uses {@link IPptxHandlerRuntime.saveEncrypted}'s separate AES/Agile
	 * OLE2 wrapping instead, since the legacy binary format's own encryption
	 * scheme is embedded directly in the `.ppt` stream rather than wrapping an
	 * already-produced package.
	 */
	pptPassword?: string | undefined;
	/**
	 * Decode embedded non-WAV audio for a PowerPoint 97-2003 copy. Return a complete PCM
	 * WAV file within the supplied byte budget, or undefined for an unsupported clip.
	 * Linked audio is never fetched. The original media stays in the OOXML presentation.
	 */
	pptAudioToWav?: (bytes: Uint8Array, maxBytes: number) => Promise<Uint8Array | undefined>;
	/**
	 * Rasteriser for SVG pictures with no raster fallback in a `'ppt'`-format
	 * save; ignored for every other {@link outputFormat}. When omitted the
	 * writer uses the DOM's own SVG renderer, and in a runtime without one
	 * (Node.js) writes a placeholder with a `ppt-image-format-unsupported`
	 * warning. In Node.js pass `rasterizeSvgInNode` from
	 * `ooxml-core/pptx/node` (it needs the optional Node canvas peer).
	 */
	rasterizeSvg?: PptxSvgRasterizer;
	/** Render a destination slide to an embedded PNG when its Zoom preview needs refreshing. */
	renderZoomPreview?: (
		slide: PptxSlide,
		width: number,
		height: number,
		transparent: boolean,
	) => Promise<string | undefined>;
	/**
	 * Embedded fonts to write back (or add) to the saved PPTX.
	 *
	 * Pass the `embeddedFonts` array from `PptxData` to preserve existing
	 * embedded fonts during save. You can also add new fonts by including
	 * entries with `rawFontData` populated.
	 *
	 * When omitted, the save pipeline will automatically re-embed any
	 * fonts that were loaded from the original PPTX and have `rawFontData`
	 * preserved (i.e. the default is lossless round-trip).
	 */
	embeddedFonts?: PptxEmbeddedFont[];
	/** Typed embedded-font list metadata. Set to null to remove fonts and relationships. */
	embeddedFontList?: PptxEmbeddedFontList | null;
	/**
	 * OOXML conformance class for the saved output.
	 * - `'preserve'` (default): use the same conformance as the loaded file.
	 * - `'strict'`: force Strict Open XML (ISO/IEC 29500) namespace URIs.
	 * - `'transitional'`: force Transitional (ECMA-376) namespace URIs.
	 */
	conformance?: 'strict' | 'transitional' | 'preserve';
}

export interface IPptxHandlerRuntime {
	/**
	 * Release all resources held by this runtime (Blob URLs, caches, ZIP).
	 * After calling, the runtime cannot be used further.
	 */
	dispose(): void;

	/**
	 * Revoke all Blob URLs created during image loading.
	 */
	revokeBlobUrls(): void;

	getCompatibilityWarnings(options?: { peek?: boolean }): PptxCompatibilityWarning[];
	/** Somebody was told these warnings of {@link getCompatibilityWarnings}. */
	markCompatibilityWarningsRead?(told: readonly PptxCompatibilityWarning[]): void;
	/**
	 * Take over what `previous` knows about the open deck but its package does not hold: which part
	 * has which slide of the editor, and save warnings that nobody was told yet.
	 */
	continueFrom?(previous: IPptxHandlerRuntime): void;
	/** See `PptxHandlerCore.sharePictures`. */
	sharePictures?(previous: IPptxHandlerRuntime): void;
	/** See `PptxHandlerCore.continueInVersion`. */
	continueInVersion?(
		previous: IPptxHandlerRuntime,
		parts: ReadonlyMap<string, string>,
		slides: readonly PptxSlide[],
	): void;
	/** See `PptxHandlerCore.slidePart`. */
	slidePart?(slideId: string): string;
	/** See `PptxHandlerCore.copySource`. */
	copySource?(): ElementCopySource | undefined;
	/** See `PptxHandlerCore.ownsCopySource`. */
	ownsCopySource?(source: ElementCopySource): boolean;
	/** See `PptxHandlerCore.adoptElements`. */
	adoptElements?(
		elements: readonly PptxElement[],
		source: ElementCopySource,
		room?: Allowance,
		styles?: HostTableStyles,
	): Promise<AdoptedElements>;
	/** The bytes of the trusted VBA project as loaded or last saved, if any. Never parsed or run. */
	getVbaProject?(): Uint8Array | undefined;
	getVbaDescriptor?(): import('../../../opc/vba-part').VbaDescriptor | undefined;
	getPresentationFormat?(): PptxSaveFormat | undefined;
	getLayoutOptions(): PptxLayoutOption[];
	/** Resolve SDK text through the same placeholder cascade as loaded shapes. */
	createPlaceholderElement?(
		layoutPath: string,
		input: PptxElement,
		type: string,
		options: { idx?: number; x?: number; y?: number; width?: number; height?: number },
	): PptxElement;
	getLayoutPreview(layoutPath: string): Promise<PptxLayoutPreview | null>;
	getLayoutPreviews(layoutPaths?: readonly string[]): Promise<PptxLayoutPreview[]>;
	createXmlBuilder(data: PptxData): PptxXmlBuilder;
	Builder(data: PptxData): PptxXmlBuilder;
	setTemplateBackground(path: string, backgroundColor: string | undefined): void;
	setPresentationTheme(themePath: string, applyToAllMasters?: boolean): Promise<void>;
	setSlideMasterTheme(masterPath: string, themePath: string): Promise<void>;
	getThemePartSchemes(themePath: string): Promise<PptxThemePartSchemes | undefined>;
	getTemplateBackgroundColor(path: string): string | undefined;
	/** Scheme edits write every part a slide master uses, or only `themePaths`. */
	updateThemeColorScheme(
		colorScheme: PptxThemeColorScheme,
		themePaths?: readonly string[],
	): Promise<void>;
	updateThemeFontScheme(
		fontScheme: PptxThemeFontScheme,
		themePaths?: readonly string[],
	): Promise<void>;
	updateThemeName(name: string, themePaths?: readonly string[]): Promise<void>;
	/** Resolve a `<p:style>` node against the loaded theme (see PptxHandlerRuntimeStyleMatrixResolve). */
	resolveStyleMatrixReferences(styleXml: XmlObject, effectSchemeId?: string): ResolvedStyleMatrix;
	/** Write a built-in effect scheme (`a:fmtScheme`) into the theme parts. */
	applyThemeEffectScheme(id: string): Promise<PptxThemeFormatScheme | undefined>;
	applyThemeFormatSchemeXml(fmtSchemeXml: string): Promise<PptxThemeFormatScheme | undefined>;
	/** Put back a format scheme a theme part held before (Undo of an Effects pick). */
	restoreThemeFormatScheme(
		scheme: PptxThemeFormatScheme,
		themePaths?: readonly string[],
	): Promise<PptxThemeFormatScheme | undefined>;
	getThemeFormatScheme(): PptxThemeFormatScheme | undefined;
	getThemeVariants(): PptxThemeVariant[];
	reResolveThemeStyleReferences(
		slides: readonly PptxSlide[],
		templateElementsBySlideId: Readonly<Record<string, PptxElement[]>>,
		effectSchemeId?: string,
	): StyleReferenceReResolution;
	applyBackgroundStyleToSlides(
		slides: readonly PptxSlide[],
		templateElementsBySlideId: Readonly<Record<string, PptxElement[]>>,
		index: number,
		scope: BackgroundStyleScope,
	): BackgroundStyleApplication | undefined;
	commitMasterBackgroundStyle(index: number): Promise<boolean>;
	updateExtraColorScheme(
		target: number | string,
		colorScheme: PptxThemeColorScheme,
		options?: { name?: string; themePaths?: readonly string[] },
	): Promise<boolean>;
	updateLayoutThemeOverride(
		overridePath: string,
		patch: {
			colorScheme?: PptxThemeColorScheme;
			fontScheme?: PptxThemeFontScheme;
		},
	): Promise<boolean>;
	updateSmartTagTypes(types: readonly import('../types').PptxSmartTagType[]): Promise<void>;
	applyTheme(
		colorScheme: PptxThemeColorScheme,
		fontScheme: PptxThemeFontScheme,
		themeName?: string,
	): Promise<void>;
	load(data: ArrayBuffer, options?: PptxHandlerLoadOptions): Promise<PptxData>;
	getChartDataForGraphicFrame(
		slidePath: string,
		graphicFrame: XmlObject | undefined,
	): Promise<PptxChartData | undefined>;
	getSmartArtDataForGraphicFrame(
		slidePath: string,
		graphicFrame: XmlObject | undefined,
	): Promise<PptxSmartArtData | undefined>;
	getImageData(imagePath: string): Promise<string | undefined>;
	/**
	 * Extract a media file from the PPTX archive as an ArrayBuffer.
	 * Returns undefined if the file is not found.
	 */
	getMediaArrayBuffer(mediaPath: string): Promise<ArrayBuffer | undefined>;
	save(slides: PptxSlide[], options?: PptxHandlerSaveOptions): Promise<Uint8Array>;
	/** Finish wrapping a generated package before committing its changed project. */
	saveWithEnvelope?(
		slides: PptxSlide[],
		options: PptxHandlerSaveOptions | undefined,
		wrap: (bytes: Uint8Array) => Promise<Uint8Array>,
	): Promise<Uint8Array>;
	exportSlides(slides: PptxSlide[], options: PptxExportOptions): Promise<Map<number, Uint8Array>>;
	/**
	 * Get the available slide layouts for a specific slide, based on the
	 * slide's master. Scans the slide master's relationships to find all
	 * layouts that belong to it.
	 *
	 * @param slideIndex - Zero-based slide index.
	 * @param slides - Current slides array.
	 * @returns Array of layout options belonging to the same slide master.
	 */
	getAvailableLayoutsForSlide(slideIndex: number, slides: PptxSlide[]): Promise<PptxLayoutOption[]>;
	/**
	 * Resolve the editable template (master + layout) elements a slide
	 * inherits, each carrying a `master-` / `layout-` prefixed id. Excludes
	 * placeholders; returns only decorative shapes/pictures/graphic frames.
	 *
	 * @param slideId - The slide's archive path (`PptxSlide.id`).
	 */
	getTemplateElementsForSlide(slideId: string): Promise<PptxElement[]>;
	/** The layout recorded for a slide, or undefined for a slide this package does not know. */
	slideLayoutPath(slideId: string): string | undefined;
	/** Record a layout a co-author gave a slide and read its artwork (none for an unknown layout). */
	followSlideLayout(slideId: string, layoutPath: string): Promise<PptxElement[]>;
	/** Put a layout that came through a shared session into the package, or find it there. */
	addSharedLayout(sent: LayoutTexts): Promise<string | undefined>;
	/**
	 * Scan the loaded PPTX archive for all theme parts.
	 */
	getAvailableThemes(): Promise<Array<{ path: string; name?: string | undefined }>>;
	/**
	 * Apply a different layout to an existing slide by updating the slide's
	 * relationship to point to the new layout and re-parsing layout
	 * placeholders / background.
	 *
	 * @param slideIndex - Zero-based slide index.
	 * @param layoutPath - Archive path of the target layout
	 *                     (e.g. `ppt/slideLayouts/slideLayout2.xml`).
	 * @param slides - Current slides array.
	 * @returns The updated slide with new layout path, name, and background.
	 */
	applyLayoutToSlide(
		slideIndex: number,
		layoutPath: string,
		slides: PptxSlide[],
	): Promise<PptxSlide>;
}
