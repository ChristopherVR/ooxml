import { hasSignatureMetadata, isSignatureRelationship } from '../opc/signature/detection';
import type { SignatureSummary } from '../opc/signature/state';
import type { VisioMetafileTreeConverter } from './convert-metafile';
import { connections, indexedPart, related, validateBackgrounds, visioXml } from './parts';
import { prepareImages } from './prepare-images';
import type { VisioImageOptions } from './media';
import { createLayerBudget, indexLayers, pageLayers } from './layers';
import { visioPageTheme, visioPageThemeSchemes } from './page-theme';
import type { Resources } from './style';
import { elements } from '../xml/index';
import { DRAWING_MAIN_TYPES, STENCIL_MAIN_TYPES } from './package-kind';
import { readVisioVba } from './vba';
import type { VisioDocument, VisioMaster, VisioPage } from './model';
import { diagnosticCollector } from './diagnostics';
import {
	type DocumentLevel,
	type VisioDocumentCache,
	cacheMatches,
	optionsKey,
	readDocumentLevel,
} from './document-level';
import { readVisioAnnotations, readVisioComments, type VisioComment } from './comments';
import { readVisioValidation, type VisioValidation } from './validation';
import { metadata } from './metadata';
import { loadOnDemand } from './load-on-demand';
import { polylineBudget } from './polyline-budget';
import { measureRunFonts } from './run-measures';
import {
	alternativeTextMetadata,
	createMetadataBudget,
	type VisioMetadataOptions,
} from './shape-metadata';
import { readDataRecordsets, type VisioDataRecordset } from './data-recordsets';
import { VisioPackage, VisioPackageError, type VisioPackageLimits } from './package';
import { pictureMemory, usePictureCache } from './picture-memory';
import {
	editCellCount,
	editSizeRefusal,
	FormulaHeap,
	MODEL_HEAP,
	withOperationMemory,
} from './memory-budget';
import { DEFAULTS } from './package-common';
import {
	VISIO_MAX_GEOMETRY_COMMANDS,
	VISIO_MAX_POLYLINE_VERTICES,
	VISIO_MAX_SHAPES,
} from './scene-limits';
import { normalizeShapes, type ShapeContext } from './shapes';
import { normalizeVisioPageGeometry, visioPageGeometryScale } from './page-scale';
import { readVisioPageSetup } from './page-setup';
import { readVisioPageLayout } from './page-layout';
import { readVisioDocumentProtection } from './document-protection';
import { readVisioSnapGlue } from './snap-glue';
import { pageThemeCells } from './style-inheritance';
import {
	attribute,
	child,
	children,
	number,
	readShapes,
	readSheet,
	reportCachedErrors,
	yes,
	type Report,
	type RawShape,
} from './sheet';
import { listVisioMasters } from './master-list';
import { adoptSwimlaneContents } from './swimlane-membership';
import { limitMetafileDrawing } from './metafile-drawing';
import { readVisioStencilWindows } from './stencil-windows';
import { readVisioFieldProperties } from './text-field-context';
import { visioWallClock } from './text-fields';

export interface ParseVsdxOptions {
	/**
	 * Trusted converter package injection. Only supply inside a disposable, externally timed worker:
	 * its time does not count towards `limits.maxRuntimeMs`, so a read may take up to 90% longer.
	 */
	metafileConverter?: VisioMetafileTreeConverter;
	limits?: Partial<VisioPackageLimits>;
	images?: VisioImageOptions;
	metadata?: VisioMetadataOptions;
	maxShapes?: number;
	maxShapeDepth?: number;
	/**
	 * The language of the reader (BCP 47, such as `navigator.language`) for the numbers and short dates
	 * that fields write here, as Visio follows the settings of the PC. Default US English. A text that
	 * Visio saved for its value stays as it is.
	 */
	locale?: string;
	/** Work on reading and sampling all curves together. Those that find none left are left out, with a notice. */
	maxCurveWork?: number;
	maxGeometryCommands?: number;
	maxTextCharacters?: number;
	maxTextRuns?: number;
	maxParagraphs?: number;
	maxDiagnostics?: number;
	/**
	 * Read a stencil or template package (.vssx, .vstx) for its masters: its main part may carry
	 * the stencil or template content type (macro-enabled or not), and a missing pages part means
	 * no pages.
	 */
	stencil?: boolean;
	/**
	 * Read only the pages with these ids (every other page is skipped after its id is checked).
	 * The result lists just those pages and leaves out what is not per page (comments, data
	 * recordsets, stencil windows, background validation); {@link mergeVisioPages} splices it into
	 * the document read earlier from a package in which only those page parts changed.
	 */
	pages?: readonly string[];
	/**
	 * Reuse the styles, themes and masters of an earlier read of this drawing when none of the
	 * parts they were read from changed (see {@link VisioDocumentCache}). The result is the one a
	 * read without it gives.
	 */
	documentCache?: VisioDocumentCache;
	/**
	 * The memory budget edits of this drawing have where it is below the one of this read
	 * (`limits.maxXmlHeapBytes`): `edit-size-limit` goes by the lower of the two.
	 */
	editXmlHeapBytes?: number;
}

function option(value: number | undefined, fallback: number): number {
	if (value === undefined) return fallback;
	if (!Number.isSafeInteger(value) || value <= 0)
		throw new VisioPackageError('INVALID_LIMIT', 'Parser limits must be positive safe integers.');
	return value;
}
/** Read-only VSDX import. This uses cached ShapeSheet values, not a formula engine. */
export async function parseVsdx(
	input: Uint8Array | ArrayBuffer,
	options: ParseVsdxOptions = {},
): Promise<VisioDocument> {
	return parseVsdxWithSheets(input, options);
}

/**
 * The shapes that decide one shape's sheet: the shape itself and the groups around it, whose
 * masters it may inherit from. An inherited member (`5:master:7`) needs its instance whole.
 */
function shapesAround(shapes: readonly RawShape[], id: string): RawShape[] {
	for (const shape of shapes) {
		if (shape.id === id) return [{ ...shape, children: [] }];
		if (id.startsWith(`${shape.id}:master:`)) return [shape];
		const children = shapesAround(shape.children, id);
		if (children.length) return [{ ...shape, children }];
	}
	return [];
}

/**
 * Optional source inspection during the same bounded read, before page scaling. With `sheetOf`
 * only the sheets of that shape's path (or of the page alone) are resolved: the master previews,
 * the pictures and every other shape are left out, and the returned document is not complete.
 */
export async function parseVsdxWithSheets(
	input: Uint8Array | ArrayBuffer,
	options: ParseVsdxOptions,
	visitSheet?: ShapeContext['visitSheet'],
	sheetOf?: { shapeId: string | undefined },
): Promise<VisioDocument> {
	const deadline = Date.now() + (options.limits?.maxRuntimeMs ?? 10_000);
	const checkTime = () => {
		if (Date.now() >= deadline + pkg.pausedMs)
			throw new VisioPackageError('LIMIT_RUNTIME', 'Visio parsing deadline exceeded.');
	};
	const maxShapes = option(options.maxShapes, VISIO_MAX_SHAPES),
		maxShapeDepth = option(options.maxShapeDepth, 64);
	const maxCurveWork = option(options.maxCurveWork, 20_000_000);
	let curveWork = 0;
	const maxGeometry = option(options.maxGeometryCommands, VISIO_MAX_GEOMETRY_COMMANDS),
		maxText = option(options.maxTextCharacters, 5_000_000);
	const maxDiagnostics = option(options.maxDiagnostics, 2_000);
	const maxRuns = option(options.maxTextRuns, 100_000),
		maxParagraphs = option(options.maxParagraphs, 50_000);
	const diagnosticState = diagnosticCollector(maxDiagnostics);
	const report = diagnosticState.report;
	// One budget for the package and the model: a read inside an edit shares the edit's.
	const pkg = await VisioPackage.openReadOnly(
		input,
		withOperationMemory(options.limits, input.byteLength, 'open'),
	);
	const chargeHeap = (bytes: number) => pkg.memory.charge(bytes);
	const types = await pkg.readXml('[Content_Types].xml', 'Types');
	if (types.namespaceURI !== 'http://schemas.openxmlformats.org/package/2006/content-types')
		throw new VisioPackageError('INVALID_CONTENT_TYPES', 'Invalid content type namespace.');
	const documentPart = await related(pkg, '', 'document');
	if (!documentPart)
		throw new VisioPackageError('INVALID_DOCUMENT', 'Missing Visio document part.');
	const documentType = elements(types)
		.find(
			(node) => node.localName === 'Override' && attribute(node, 'PartName') === `/${documentPart}`,
		)
		?.getAttribute('ContentType');
	const allowed = options.stencil ? STENCIL_MAIN_TYPES : DRAWING_MAIN_TYPES;
	if (!documentType || !allowed.has(documentType))
		throw new VisioPackageError(
			'UNSUPPORTED_FORMAT',
			'Expected a VSDX, VSDM, VSTX, VSTM, VSSX or VSSM package. Use loadVisio for VSD and VDX previews.',
		);
	// A project the file type does not declare is never run, nor edited (unless removed).
	const { vba, warning } = await readVisioVba(pkg, documentType, documentPart, types);
	if (warning)
		report(vba?.suspicious ? 'macros-untrusted' : 'macros-not-run', warning, {
			severity: vba?.suspicious ? 'warning' : 'info',
		});
	// Validate every relationship part, including unused ones; never dereference external URLs.
	const relTargets: { path: string; source: string }[] = [];
	for (const path of pkg.paths()) {
		if (path !== '_rels/.rels' && !/(^|\/)_rels\/[^/]+\.rels$/.test(path)) continue;
		const source =
			path === '_rels/.rels' ? '' : path.replace(/(^|\/)_rels\/([^/]+)\.rels$/, '$1$2');
		relTargets.push({ path, source });
	}
	const relMaps = await Promise.all(relTargets.map(({ source }) => pkg.relationships(source)));
	let signatureRelationship = false;
	for (let i = 0; i < relTargets.length; i++) {
		const path = relTargets[i]!.path;
		for (const rel of relMaps[i]!.values()) {
			if (isSignatureRelationship(rel.type)) signatureRelationship = true;
			if (rel.mode === 'External')
				report(
					'external-resource-ignored',
					'External relationships are retained only as metadata and are never loaded.',
					{ part: path },
				);
		}
	}
	const cache = options.documentCache;
	if (cache && !sheetOf) usePictureCache(pkg, (cache.pictures ??= {}));
	if (options.pages) pictureMemory(pkg).pages = options.pages;
	const cached = cacheMatches(cache?.entry, pkg, options) ? cache!.entry : undefined;
	const stopRecording = cache && !cached ? pkg.record() : undefined;
	let level: DocumentLevel;
	if (cached) {
		level = cached.level;
		for (const args of level.reports) report(...args);
	} else level = await readDocumentLevel(pkg, documentPart, options, checkTime, report);
	const { documentRoot, styles, readPrintSettings, masters, masterRecords } = level;
	const resources: Resources = { ...level.resources, masterTextRows: new WeakMap() };
	delete resources.pageCells;
	delete resources.fieldContext;
	let geometryCount = 0,
		textCount = 0,
		expansionCount = 0,
		textRuns = 0,
		paragraphCount = 0;
	const polylines = polylineBudget(
		Math.min(maxGeometry / 2, VISIO_MAX_POLYLINE_VERTICES),
		(vertices) => {
			checkTime();
			chargeHeap(vertices * MODEL_HEAP.geometry);
		},
	);
	const context: ShapeContext = {
		metadataBudget: createMetadataBudget(options.metadata),
		layerBudget: createLayerBudget(),
		masters,
		layers: new Map(),
		styles,
		styleCache: new Map(),
		defaultStyles: new Map(
			['LineStyle', 'FillStyle', 'TextStyle'].flatMap((category) => {
				const id =
					attribute(child(documentRoot, 'DocumentSheet'), category) ??
					(styles.has('0') ? '0' : undefined);
				return id === undefined ? [] : [[category, id]];
			}),
		),
		resources,
		report,
		maxShapes,
		maxShapeDepth,
		shapeCount: 0,
		chargeHeap,
		checkTime,
		consumeExpansion: () => {
			checkTime();
			if (++expansionCount > maxShapes)
				throw new VisioPackageError('SHAPE_LIMIT', 'Inherited shape expansion limit exceeded.');
		},
		consumeCurveWork: (units) => {
			checkTime();
			// The curve is left out then, with a notice, and not the whole drawing.
			if (curveWork + units > maxCurveWork) return false;
			curveWork += units;
			return true;
		},
		consumeGeometry: () => {
			checkTime();
			if (++geometryCount > maxGeometry)
				throw new VisioPackageError('GEOMETRY_LIMIT', 'Geometry command limit exceeded.');
			chargeHeap(MODEL_HEAP.geometry);
		},
		polylines,
		consumeParagraph: () => {
			checkTime();
			if (++paragraphCount > maxParagraphs)
				throw new VisioPackageError('PARAGRAPH_LIMIT', 'Paragraph count limit exceeded.');
			chargeHeap(MODEL_HEAP.paragraph);
		},
		consumeText: (length) => {
			checkTime();
			if (++textRuns > maxRuns)
				throw new VisioPackageError('TEXT_RUN_LIMIT', 'Text run count limit exceeded.');
			textCount += length;
			if (textCount > maxText)
				throw new VisioPackageError('TEXT_LIMIT', 'Text character limit exceeded.');
			chargeHeap(MODEL_HEAP.run + length * MODEL_HEAP.char);
		},
	};
	let documentMasters: VisioMaster[];
	if (cached) {
		const { counters } = cached.listed;
		curveWork = counters.curveWork;
		geometryCount = counters.geometry;
		textCount = counters.text;
		expansionCount = counters.expansion;
		textRuns = counters.textRuns;
		paragraphCount = counters.paragraphs;
		context.shapeCount = counters.shapes;
		context.metadataBudget.restore(counters.metadata);
		context.layerBudget.restore(counters.layers);
		documentMasters = cached.listed.documentMasters;
	} else if (sheetOf) documentMasters = [];
	else {
		documentMasters = listVisioMasters(masterRecords, context, {
			metadataBudget: createMetadataBudget(options.metadata),
			layerBudget: createLayerBudget(),
		});
		const reads = stopRecording?.();
		const { open } = pictureMemory(pkg);
		// A master whose picture the next read tries again is read again with it.
		if (cache && reads && !reads.some(([part]) => open?.has(part)))
			cache.entry = {
				options: optionsKey(options),
				converter: options.metafileConverter,
				reads,
				level: { ...level, resources: { ...resources } },
				listed: {
					documentMasters,
					counters: {
						curveWork,
						geometry: geometryCount,
						text: textCount,
						expansion: expansionCount,
						textRuns,
						paragraphs: paragraphCount,
						shapes: context.shapeCount,
						metadata: context.metadataBudget.state(),
						layers: context.layerBudget.state(),
					},
				},
			};
	}
	const pagesPart = await related(pkg, documentPart, 'pages', !options.stencil);
	if (!pagesPart && !options.stencil)
		throw new VisioPackageError('INVALID_DOCUMENT', 'Missing Visio pages part.');
	const pages: VisioPage[] = [],
		pageIds = new Set<string>();
	const comments: VisioComment[] = [];
	const only = options.pages ? new Set(options.pages) : undefined;
	const pageList = pagesPart ? await visioXml(pkg, pagesPart, 'Pages') : undefined;
	const pageNodes = children(pageList, 'Page');
	const pageContents = new Map<string, Element>();
	const foreground = pageNodes.filter((page) => !yes(attribute(page, 'Background')));
	const fieldProperties = await readVisioFieldProperties(pkg);
	const now = visioWallClock(new Date());
	let editCells = 0;
	const editFormulas = new FormulaHeap();
	const patterned: import('./custom-patterns').PatternedPage[] = [];
	for (const page of pageNodes) {
		const id = metadata(attribute(page, 'ID') ?? '', 256, 'Page ID');
		if (!id || pageIds.has(id))
			throw new VisioPackageError('INVALID_PAGE_ID', 'Page IDs must be present and unique.');
		pageIds.add(id);
		if (only && !only.has(id)) continue;
		const part = await indexedPart(pkg, pagesPart!, page, 'page');
		const root = await visioXml(pkg, part, 'PageContents');
		pageContents.set(id, root);
		editCells += editCellCount(root, editFormulas);
		const localReport: Report = (code, message, extra) =>
			report(code, message, { part, pageId: id, ...extra });
		context.report = localReport;
		const sheet = readSheet(child(page, 'PageSheet'));
		reportCachedErrors(sheet, localReport);
		resources.pageCells = pageThemeCells(child(page, 'PageSheet'), sheet.cells, context);
		const theme = visioPageTheme(resources.themes, resources.pageCells);
		const themeSchemes = visioPageThemeSchemes(resources.themes, resources.pageCells);
		comments.push(...readVisioAnnotations(sheet, id));
		const pageNumber = foreground.indexOf(page) + 1;
		const lengthUnit = sheet.cells.get('DrawingScale')?.unit;
		resources.fieldContext = {
			pageName: attribute(page, 'Name') ?? attribute(page, 'NameU') ?? `Page ${id}`,
			...(pageNumber ? { pageNumber } : {}),
			pageCount: foreground.length,
			...(lengthUnit ? { lengthUnit } : {}),
			...(options.locale ? { locale: options.locale } : {}),
			properties: fieldProperties,
			now,
		};
		const layers = pageLayers(sheet, resources, localReport);
		context.layers = indexLayers(layers);
		const drawingToPageScale = visioPageGeometryScale(sheet.cells, localReport);
		const pageWidth = number(sheet.cells, 'PageWidth', 8.5, localReport),
			pageHeight = number(sheet.cells, 'PageHeight', 11, localReport);
		const width = pageWidth * drawingToPageScale,
			height = pageHeight * drawingToPageScale;
		if (!Number.isFinite(width) || !Number.isFinite(height) || width <= 0 || height <= 0)
			throw new VisioPackageError('INVALID_PAGE_SIZE', 'Page dimensions must be positive.');
		// Shape geometry is still in drawing units here; normalizeVisioPageGeometry scales it later.
		context.pageSize = { width: pageWidth, height: pageHeight };
		const backgroundPageId = attribute(page, 'BackPage');
		if (backgroundPageId !== undefined) metadata(backgroundPageId, 256, 'Background page ID');
		const allShapes = readShapes(root);
		const rawShapes = !sheetOf
			? allShapes
			: sheetOf.shapeId === undefined
				? []
				: shapesAround(allShapes, sheetOf.shapeId);
		if (!sheetOf)
			await prepareImages(
				rawShapes,
				pkg,
				part,
				localReport,
				options.images,
				options.metafileConverter,
			);
		if (visitSheet) {
			visitSheet(undefined, sheet, sheet);
			// A member of a master instance arrives merged with its master's shape; its own cells are
			// those written on the page. A part only the master has is not on the page at all.
			const onPage = new Map<string, (typeof rawShapes)[number]>();
			for (const pending = [...rawShapes]; pending.length;) {
				const shape = pending.pop()!;
				if (!onPage.has(shape.id)) onPage.set(shape.id, shape);
				for (const member of shape.children) pending.push(member);
			}
			context.visitSheet = (id, effective, _own, source) =>
				visitSheet(id, effective, id === undefined ? undefined : onPage.get(id), source);
		}
		context.patterned = new Map();
		const shapes = normalizeShapes(rawShapes, context);
		delete context.visitSheet;
		normalizeVisioPageGeometry(shapes, drawingToPageScale, checkTime);
		adoptSwimlaneContents(shapes);
		limitMetafileDrawing(shapes, localReport);
		const seen = new Set<string>();
		const visit = (items: typeof shapes): void => {
			for (const shape of items) {
				if (!shape.id || seen.has(shape.id))
					throw new VisioPackageError(
						'INVALID_SHAPE_ID',
						'Shape IDs must be present and unique on a page.',
					);
				seen.add(shape.id);
				visit(shape.children);
			}
		};
		visit(shapes);
		const connectors = connections(root, localReport);
		const pageModes: Pick<VisioPage, 'drawingSizeType' | 'drawingResizeType'> = {};
		for (const [name, key] of [
			['DrawingSizeType', 'drawingSizeType'],
			['DrawingResizeType', 'drawingResizeType'],
		] as const) {
			const source = sheet.cells.get(name);
			if (
				!source ||
				source.error !== undefined ||
				source.formula === 'Inh' ||
				(source.unit !== undefined && !['NUM', 'BOOL'].includes(source.unit))
			)
				continue;
			const value = number(sheet.cells, name, Number.NaN, localReport);
			if (Number.isSafeInteger(value) && value >= 0 && value <= 255) pageModes[key] = value;
		}
		const { paperKind, printPageOrientation, margins, printZoom, ...countMetadata } =
			readPrintSettings(children(page, 'PageSheet'));
		const pageSetup = {
			...readVisioPageSetup(sheet.cells),
			...countMetadata,
			printCountSettings: {
				...(paperKind === undefined ? {} : { paperKind }),
				...(printPageOrientation === undefined ? {} : { printPageOrientation }),
				...(margins === undefined ? {} : { margins }),
				...(printZoom === undefined ? {} : { printZoom }),
			},
		};
		const layout = readVisioPageLayout(sheet.cells);
		const localName = attribute(page, 'Name');
		const universalName = attribute(page, 'NameU');
		for (const connection of connectors)
			if (!seen.has(connection.fromShapeId) || !seen.has(connection.toShapeId))
				localReport('dangling-connection', 'A connection references a missing shape.');
		const result: VisioPage = {
			id,
			...alternativeTextMetadata(sheet, localReport, context.metadataBudget),
			...pageModes,
			...(drawingToPageScale === 1 ? {} : { drawingToPageScale }),
			...(pageSetup ? { pageSetup } : {}),
			...(layout ? { layout } : {}),
			name: metadata(localName ?? universalName ?? `Page ${id}`, 4096, 'Page name'),
			...(universalName &&
				localName &&
				universalName !== localName && {
					nameU: metadata(universalName, 4096, 'Universal page name'),
				}),
			width,
			height,
			isBackground: yes(attribute(page, 'Background')),
			...(backgroundPageId && backgroundPageId !== '-1' ? { backgroundPageId } : {}),
			shapes,
			connectors,
			layers,
			...(theme ? { theme } : {}),
			...(themeSchemes ? { themeSchemes } : {}),
		};
		pages.push(result);
		if (context.patterned?.size && !sheetOf) {
			const later = diagnosticState.later();
			patterned.push({
				page: result,
				cells: context.patterned,
				report: (code, message, extra) => later(code, message, { part, pageId: id, ...extra }),
			});
		}
	}
	checkTime();
	if (!only) validateBackgrounds(pages, report);
	if (polylines.omitted())
		report(
			'geometry-limit',
			`The long polylines of this drawing exceed the safe limit. Left out, with their geometry sections: ${polylines.omitted()}.`,
		);
	const tooLargeToEdit = only
		? undefined
		: editSizeRefusal(
				pkg.xmlHeap,
				editCells,
				Math.min(
					options.limits?.maxXmlHeapBytes ?? DEFAULTS.maxXmlHeapBytes,
					options.editXmlHeapBytes ?? Infinity,
				),
				options.limits?.maxRuntimeMs,
				editFormulas.used,
			);
	try {
		if (!only) comments.push(...(await readVisioComments(pkg, documentPart, report)));
	} catch (error) {
		if (!(error instanceof VisioPackageError) || error.code === 'LIMIT_RUNTIME') throw error;
		report('invalid-comments', 'The comments part could not be read; comments are not shown.');
	}
	let validation: VisioValidation | undefined;
	try {
		if (!only) validation = await readVisioValidation(pkg, documentPart, report);
	} catch (error) {
		if (!(error instanceof VisioPackageError) || error.code === 'LIMIT_RUNTIME') throw error;
		report(
			'invalid-validation',
			'The Check Diagram rule sets could not be read; they are kept unchanged and not listed.',
		);
	}
	let dataRecordsets: VisioDataRecordset[] = [];
	try {
		if (!only) dataRecordsets = await readDataRecordsets(pkg, documentPart, checkTime);
	} catch (error) {
		if (error instanceof VisioPackageError && error.code === 'LIMIT_RUNTIME') throw error;
		report(
			'unsupported-data-recordsets',
			`Saved external data could not be read and is preserved unchanged: ${error instanceof Error ? error.message : String(error)}`,
		);
	}
	const stencils = only ? [] : await readVisioStencilWindows(pkg, documentPart);
	report(
		'cached-values-only',
		'ShapeSheet formulas, automatic connector routing, and external data are not evaluated; saved cached values and supported theme records are used.',
		{ severity: 'info' },
	);
	const snapGlue = readVisioSnapGlue(documentRoot);
	const protection = readVisioDocumentProtection(children(documentRoot, 'DocumentSettings')[0]);
	const signatures =
		!sheetOf &&
		(signatureRelationship ||
			hasSignatureMetadata(
				pkg.paths(),
				elements(types).map((node) => node.getAttribute('ContentType') ?? ''),
				[],
			))
			? await verifyVisioSignatures(pkg)
			: undefined;
	if (patterned.length) {
		const load = await loadOnDemand().catch(() => undefined);
		if (load) {
			// A pattern can name a shape on a later page. Only consult parts already read.
			load.namePatterns(patterned, pageList!, pageContents, documentRoot, context);
			load.drawCustomPatterns(patterned, pages, masterRecords, context);
		} else
			for (const { report: onPage } of patterned)
				onPage(
					'unsupported-custom-pattern',
					'Custom patterns are not drawn: that part of the app could not be loaded.',
				);
	}
	if (!(await measureRunFonts([...pages, ...documentMasters], checkTime)))
		report(
			'font-measures-unavailable',
			'Lines that mix fonts can be too low: that part of the app could not be loaded.',
		);
	// The caller keeps the model, not the XML, unless a document cache holds on to its parts.
	if (!cache) pkg.releaseXml();
	return {
		format: 'vsdx',
		...(snapGlue ? { snapGlue } : {}),
		...(protection ? { protection } : {}),
		pages,
		...(documentMasters.length ? { masters: documentMasters } : {}),
		...(stencils.length ? { stencils } : {}),
		// First and never dropped: a viewer opens such a drawing read-only.
		diagnostics: diagnosticState.finish(
			tooLargeToEdit
				? { code: 'edit-size-limit', severity: 'info', message: tooLargeToEdit }
				: undefined,
		),
		...(dataRecordsets.length ? { dataRecordsets } : {}),
		fontFamilies: [...new Set(resources.fonts.values())],
		...(comments.length ? { comments } : {}),
		...(validation ? { validation } : {}),
		...(signatures ? { signatures } : {}),
		...(vba ? { vba } : {}),
	};
}

/** The verified state of a signed drawing's signatures, read through the package limits. */
async function verifyVisioSignatures(pkg: VisioPackage): Promise<SignatureSummary> {
	// The verifier (XML canonicalisation, X.509, RSA) loads only for a signed drawing.
	const { verifySignedPackage } = await import('../opc/signature/verify/inspect');
	const paths = pkg.paths();
	const parts = new Map<string, Uint8Array>();
	for (const path of paths) parts.set(path, await pkg.readBytes(path));
	return verifySignedPackage(parts);
}

/** Backgrounds first, selected page last. Missing pages and cycles are safe. */
export function getVisioPageLayers(document: VisioDocument, pageId: string): VisioPage[] {
	const result: VisioPage[] = [],
		seen = new Set<string>();
	const pages = new Map(document.pages.map((page) => [page.id, page]));
	let current = pages.get(pageId);
	while (current && !seen.has(current.id)) {
		seen.add(current.id);
		result.push(current);
		current =
			current.backgroundPageId === undefined ? undefined : pages.get(current.backgroundPageId);
	}
	return result.reverse();
}
