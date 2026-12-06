import {
	RELATIONSHIP_TYPES,
	isOversizedPropertyPart,
	oversizedPropertyPartWarning,
} from '../../opc/index';
import { resolveWorkbookInk } from './ink';
import { loadXlsxChartEngine, packageHasCharts } from '../chart-engine';
import { prepareXlsxGeometryEngine } from '../geometry-engine';
import { detectDigitalSignatures } from '../../opc/signature/detection';
import { isVbaProjectPartName, mayBeMacroEnabledType } from '../../opc/vba-content-types';
import { readFilteredRows } from '../filter-rows';
import { prepareWorkbookFormulas } from '../formula/prepare-filterxml';
import type { Workbook, Worksheet } from '../model';
import { createWorksheet } from '../workbook';
import { readPivotTables } from '../pivot/read';
import { readSlicers, settleSlicers } from '../slicer/read';
import { parsePersons } from './comments';
import { resolveLoadLimits, type XlsxLoadLimits } from './limits';
import { CONTENT_TYPES, SourceIndex, readZipPackage } from './package';
import { parseDynamicArrayMetadata } from './metadata';
import { RICH_PARTS } from '../rich-values';
import { parseSharedStrings } from './shared-strings';
import { parseStyles } from './styles';
import { parseTheme } from './theme';
import { parseWorkbookPart } from './workbook-part';
import { liftPrintAreas, readProperties } from './book-finish';
import { resolveSmartArt } from './smart-art';
import { parseWorksheet, type SheetContext } from './worksheet';

const MACRO_TYPES = new Set<string>([CONTENT_TYPES.workbookMacro, CONTENT_TYPES.templateMacro]);
export interface LoadXlsxOptions {
	/**
	 * Size limits on the package and its parts (see {@link XlsxLoadLimits}). The defaults guard
	 * against zip bombs; raise one only for workbooks expected to be that large. A package over a
	 * limit throws `WorkbookTooLargeError` naming it (`code: 'workbook-too-large'`; test it with
	 * `isWorkbookTooLargeError`, which also matches errors from other entry points).
	 */
	limits?: XlsxLoadLimits;
}

/**
 * Reads an `.xlsx`, `.xlsm` or `.xltx` package into the workbook model. Parts the model does not
 * represent stay in `workbook.source.parts` and are written back by `saveXlsx`.
 */
export async function loadXlsx(
	input: Uint8Array | ArrayBuffer,
	options: LoadXlsxOptions = {},
): Promise<Workbook> {
	const limits = resolveLoadLimits(options.limits);
	const { parts, archive } = await readZipPackage(input, limits);
	const source = new SourceIndex(parts, archive);
	const workbookPart = source.workbookPart();
	if (!workbookPart) throw new Error('XLSX package has no workbook part (xl/workbook.xml)');
	const workbookXml = source.text(workbookPart) ?? '';
	const book = parseWorkbookPart(workbookXml);
	const warnings: string[] = [];
	const warn = (message: string) => {
		if (!warnings.includes(message)) warnings.push(message);
	};
	const partOf = (type: string) => source.targetOfType(workbookPart, type);
	const stylesPart = partOf(RELATIONSHIP_TYPES.styles);
	const styles = parseStyles(stylesPart ? source.text(stylesPart) : undefined, warnings);
	const themePart = partOf(RELATIONSHIP_TYPES.theme);
	const stringsPart = partOf(RELATIONSHIP_TYPES.sharedStrings);
	const personsPart = partOf(RELATIONSHIP_TYPES.person);
	const metadataPart = partOf(RELATIONSHIP_TYPES.sheetMetadata);
	const richDataPart =
		metadataPart &&
		(partOf(RICH_PARTS.data.rel) ?? source.targetOfType(metadataPart, RICH_PARTS.data.rel));
	const richValues = richDataPart
		? (await import('./rich-values')).readRichValues(
				source,
				workbookPart,
				metadataPart,
				limits.maxXmlElements,
				warn,
			)
		: undefined;
	const ctx: SheetContext = {
		source,
		...(richValues ? { richValues } : {}),
		sharedStrings: parseSharedStrings(
			stringsPart ? source.text(stringsPart) : undefined,
			styles.palette,
			limits.maxXmlElements,
		),
		xfMap: styles.xfMap,
		date1904: book.date1904,
		palette: styles.palette,
		dxfs: styles.dxfs,
		persons: parsePersons(personsPart ? source.text(personsPart) : undefined),
		dynamicCells: parseDynamicArrayMetadata(metadataPart ? source.text(metadataPart) : undefined),
		warn,
		maxXmlElements: limits.maxXmlElements,
	};
	// The chart engine loads only for a package with a chart, before the sheets that draw it.
	if (packageHasCharts(parts.keys(), (name) => source.text(name))) await loadXlsxChartEngine();
	const rels = source.rels(workbookPart);
	const sheets: Worksheet[] = book.sheets.map((entry) => {
		const rel = rels.get(entry.relId);
		const target = rel ? source.target(workbookPart, rel) : undefined;
		let sheet: Worksheet;
		if (rel?.type === RELATIONSHIP_TYPES.worksheet && target) {
			sheet = parseWorksheet(ctx, target, entry.name, entry.sheetId);
		} else {
			sheet = createWorksheet(entry.name, entry.sheetId);
			if (target) sheet.partName = target;
			const kind = rel?.type.split('/').pop() ?? 'sheet';
			warn(`Sheet "${entry.name}" is a ${kind}; it is kept on save but cannot be shown or edited.`);
		}
		sheet.state = entry.state;
		return sheet;
	});
	await resolveWorkbookInk(source, sheets);
	const contentType = source.contentType(workbookPart) ?? CONTENT_TYPES.workbook;
	// The macros are read (and `opc/vba` loaded) only when there is a sign of them, so a plain
	// workbook parses and downloads nothing more.
	const vba =
		mayBeMacroEnabledType(contentType) ||
		partOf(RELATIONSHIP_TYPES.vbaProject) ||
		partOf(RELATIONSHIP_TYPES.xlMacrosheet) ||
		[...parts.keys()].some(isVbaProjectPartName)
			? await import('../../opc/vba').then((opc) =>
					opc.inspectVbaPackage(opc.mapPackageReader(parts)).then(opc.vbaDescriptor),
				)
			: undefined;
	if (vba?.suspicious)
		warn(
			'The workbook contains VBA code its file type does not declare; it is never run and is not saved.',
		);
	else if (vba?.hasProject)
		warn('The workbook contains VBA macros; they are kept on save but never run.');
	const hasExternalLinks = !!partOf(RELATIONSHIP_TYPES.externalLink);
	if (hasExternalLinks)
		warn('External workbook links keep their cached values until Data > Edit Links updates them.');
	const signed = detectDigitalSignatures([...parts.keys()]).hasSignatures;
	const corePart = source.targetOfType('', RELATIONSHIP_TYPES.coreProperties);
	const appPart = source.targetOfType('', RELATIONSHIP_TYPES.extendedProperties);
	const customPart = source.targetOfType('', RELATIONSHIP_TYPES.customProperties);
	const appTooLarge = !!appPart && isOversizedPropertyPart(source.byteLength(appPart) ?? 0);
	if (appTooLarge) warn(oversizedPropertyPartWarning(appPart));
	const properties = readProperties(
		corePart ? source.text(corePart) : undefined,
		appPart && !appTooLarge ? source.text(appPart) : undefined,
		customPart ? source.text(customPart) : undefined,
		warn,
	);
	const workbook: Workbook = {
		sheets,
		styles: styles.styles,
		...(styles.customTableStyles ? { customTableStyles: styles.customTableStyles } : {}),
		namedStyles: styles.namedStyles,
		definedNames: book.definedNames,
		theme: parseTheme(themePart ? source.text(themePart) : undefined),
		activeSheet: Math.min(Math.max(0, book.activeTab), Math.max(0, sheets.length - 1)),
		date1904: book.date1904,
		properties,
		source: archive ? { parts, archive } : { parts },
		format: MACRO_TYPES.has(contentType) ? 'xlsm' : 'xlsx',
		warnings,
	};
	if (vba) workbook.vba = vba;
	if (book.fullCalcOnLoad) workbook.fullCalcOnLoad = true;
	if (richValues) workbook.richValues = richValues;
	if (book.structureLocked) workbook.structureLocked = true;
	if (book.workbookPasswordHash) workbook.workbookPasswordHash = book.workbookPasswordHash;
	if (book.workbookModernHash) workbook.workbookModernHash = book.workbookModernHash;
	if (book.oleSize) workbook.oleSize = book.oleSize;
	if (book.customViews) workbook.customViews = book.customViews;
	if (book.calcMode) workbook.calcMode = book.calcMode;
	if (book.iterate) workbook.iterate = book.iterate;
	// Read now so the calculation engine can answer external references from the cached values.
	if (hasExternalLinks) {
		const { readExternalLinks } = await import('../links/external-read');
		workbook.externalLinks = [...readExternalLinks(workbook)];
	}
	if (signed) {
		// The verifier (XML canonicalisation, X.509, RSA) loads only for a signed package.
		const { verifySignedPackage } = await import('../../opc/signature/verify/inspect');
		workbook.signatures = await verifySignedPackage(parts);
	}
	if (!sheets.length) throw new Error('XLSX workbook has no sheets');
	await resolveSmartArt(sheets, source, warn);
	liftPrintAreas(workbook);
	readFilteredRows(workbook);
	const slicerRefs = readSlicers(workbook, source);
	readPivotTables(workbook, source, warn, slicerRefs);
	settleSlicers(workbook, warn);
	const prepared = prepareWorkbookFormulas(workbook);
	if (prepared) await prepared;
	// Shapes, SmartArt and shaped pictures are drawn with the preset geometry: it loads only here.
	await prepareXlsxGeometryEngine(workbook);
	return workbook;
}
