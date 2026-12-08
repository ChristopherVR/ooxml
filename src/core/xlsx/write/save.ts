import { pendingXPath } from '#xpath-runtime';
import type { VbaEditNotice } from '../../opc/vba-edit-plan';
import { editVbaLazily } from '../../opc/vba-sign';
import { CompressedPartMemo, RELATIONSHIP_TYPES } from '../../opc/index';
import { DIGITAL_SIGNATURE_ORIGIN_REL_TYPE } from '../../opc/signature/constants';
import { isSignaturePart } from '../../opc/signature/detection';
import { mapStrictPackageParts } from '../../opc/strict-markup';
import type { Workbook } from '../model';
import { inkPartOwners } from './ink';
import { parsePersons } from '../read/comments';
import { CONTENT_TYPES, SourceIndex } from '../read/package';
import { PersonRegistry } from './comments';
import { relativeTarget } from './drawing';
import { prepareXlsxChartEngine } from '../chart-engine';
import { prepareXlsxSmartArtEngine } from '../smart-art-engine';
import { patchCarriedParts, workbookRefEdits } from './carried-refs';
import { MetadataPlan, writeMetadataPart } from './metadata';
import { PackageWriter, RelationshipSet } from './package-writer';
import { xlsxPackageExtension } from './vba';
import { SharedStringTable } from './shared-strings';
import { StyleWriter } from './styles';
import { themePart } from './theme';
import { regeneratesRootRel, writeDocProps } from './doc-props';
import { workbookXml, type SheetRef } from './workbook-part';
import { writeWorksheet, type SaveContext } from './worksheet';
import { PivotWritePlan } from '../pivot/write';
import { SlicerWritePlan } from '../slicer/write-plan';

async function loadLinkWriters() {
	const [links, connections] = await Promise.all([
		import('../links/external-write'),
		import('../links/connections-write'),
	]);
	return { ...links, ...connections };
}

/** Raw part bytes one open workbook may keep for re-saves (the compressed copies add to it). */
const MAX_MEMO_BYTES = 32 * 1024 * 1024;
/** Compressed parts of each workbook's last saves, so a re-save copies the sheets that did not change. */
const compressedParts = new WeakMap<Workbook, CompressedPartMemo>();

const WORKBOOK_CONTENT_TYPE = {
	xlsx: CONTENT_TYPES.workbook,
	xlsm: CONTENT_TYPES.workbookMacro,
	xltx: CONTENT_TYPES.template,
	xltm: CONTENT_TYPES.templateMacro,
} as const;

const INTL_MACROSHEET = 'http://schemas.microsoft.com/office/2006/relationships/xlIntlMacrosheet';

/** Workbook relationships regenerated on save (everything else in the source is kept). */
const REGENERATED = new Set<string>([
	RELATIONSHIP_TYPES.worksheet,
	RELATIONSHIP_TYPES.chartsheet,
	RELATIONSHIP_TYPES.dialogsheet,
	RELATIONSHIP_TYPES.xlMacrosheet,
	INTL_MACROSHEET,
	RELATIONSHIP_TYPES.styles,
	RELATIONSHIP_TYPES.sharedStrings,
	RELATIONSHIP_TYPES.theme,
	RELATIONSHIP_TYPES.calcChain,
	RELATIONSHIP_TYPES.person,
	RELATIONSHIP_TYPES.sheetMetadata,
	RELATIONSHIP_TYPES.pivotCacheDefinition,
]);

const SHEET_TYPES: Record<string, string> = {
	[CONTENT_TYPES.chartsheet]: RELATIONSHIP_TYPES.chartsheet,
	'application/vnd.openxmlformats-officedocument.spreadsheetml.dialogsheet+xml':
		RELATIONSHIP_TYPES.dialogsheet,
	'application/vnd.ms-excel.macrosheet+xml': RELATIONSHIP_TYPES.xlMacrosheet,
	'application/vnd.ms-excel.intlmacrosheet+xml': INTL_MACROSHEET,
};

/** The relationship type of a real special sheet type; `constructor` has none. */
const sheetTypeRel = (type: string | undefined): string | undefined =>
	type !== undefined && Object.hasOwn(SHEET_TYPES, type) ? SHEET_TYPES[type] : undefined;

const ROOT_REGENERATED = new Set<string>([
	RELATIONSHIP_TYPES.officeDocument,
	RELATIONSHIP_TYPES.coreProperties,
	RELATIONSHIP_TYPES.extendedProperties,
]);

export interface SaveXlsxOptions {
	/** Choose the workbook or template family without changing the VBA policy. Defaults to the source family. */
	packageKind?: 'workbook' | 'template';
	/**
	 * Replaces (bytes), adds (bytes, to a workbook without a project) or removes (`null`) the VBA
	 * project. Bytes make the file macro-enabled (`.xlsm` or `.xltm`) and drop its signatures, which
	 * no longer match; `null` makes it macro-free. Absent keeps what was loaded (see `saveXlsx`).
	 * `xlsxSaveExtension` names the extension the saved file needs.
	 */
	vbaProject?: Uint8Array | null;
	/**
	 * Called, for a save with `vbaProject`, with what the change did that the user should be told:
	 * `signatures-removed` above all (see `VbaEditNotice` in `ooxml-core/opc/vba`).
	 */
	onVbaNotices?: (notices: readonly VbaEditNotice[]) => void;
}

/**
 * Writes a workbook as `.xlsx` or `.xlsm`, or preserves its `.xltx` or `.xltm` template kind.
 * Workbook, sheet, style, string, table, comment and property parts are regenerated from
 * the model; other referenced source parts are copied unchanged. A VBA project
 * is kept byte for byte (never run) only when the workbook was loaded as macro-enabled.
 */
export async function saveXlsx(
	workbook: Workbook,
	options: SaveXlsxOptions = {},
): Promise<Uint8Array> {
	const project = options.vbaProject;
	const xpath = pendingXPath(workbook);
	if (xpath) await xpath;
	if (!workbook.sheets.length) throw new Error('A workbook needs at least one sheet');
	// The chart writer loads only for a workbook with a chart, or one loaded with chart parts, and
	// the SmartArt writer only for an edited or inserted diagram.
	await Promise.all([prepareXlsxChartEngine(workbook), prepareXlsxSmartArtEngine(workbook)]);
	const source = workbook.source
		? new SourceIndex(workbook.source.parts, workbook.source.archive)
		: undefined;
	const writer = new PackageWriter(source);
	let memo = compressedParts.get(workbook);
	if (!memo) compressedParts.set(workbook, (memo = new CompressedPartMemo(MAX_MEMO_BYTES)));
	writer.compressedParts = memo;
	if (workbook.sheets.some((sheet) => sheet.drawings.some((drawing) => drawing.kind === 'ink'))) {
		writer.inkml = await import('#inkml-runtime');
		writer.inkOwners = inkPartOwners(workbook, writer);
	}
	const sourceBook = source?.workbookPart();
	const bookPart = sourceBook ?? 'xl/workbook.xml';
	const strict = source?.strict ?? false;
	const reserved = new Set(source?.parts.keys() ?? []);
	const sourcePart = (type: string) =>
		source && sourceBook ? source.targetOfType(sourceBook, type) : undefined;
	const stylesPart = sourcePart(RELATIONSHIP_TYPES.styles);
	const personsSource = sourcePart(RELATIONSHIP_TYPES.person);
	const metadataSource = sourcePart(RELATIONSHIP_TYPES.sheetMetadata);
	const metadata = new MetadataPlan(metadataSource ? source?.text(metadataSource) : undefined);
	const { RichValueWritePlan } = await import('./rich-values');
	const richValues = new RichValueWritePlan(
		writer,
		source,
		bookPart,
		metadataSource,
		metadata,
		reserved,
	);
	const ctx: SaveContext = {
		writer,
		workbook,
		source,
		styles: new StyleWriter(workbook, stylesPart ? source?.text(stylesPart) : undefined),
		strings: new SharedStringTable(),
		persons: new PersonRegistry(
			parsePersons(personsSource ? source?.text(personsSource) : undefined),
			personsSource ? source?.text(personsSource) : undefined,
		),
		reserved,
		tableIds: new Set(),
		threaded: { used: false },
		dynamicArrays: { used: false },
		metadata,
		richValues,
	};
	const rels = new RelationshipSet();
	// One decision, taken when the package was loaded: only a trusted project, and macro sheets of
	// a package that was macro-enabled, are kept as runnable; a macro sheet of a package that did
	// not declare macros is written as a plain worksheet. File names and `format` play no part.
	const vba = workbook.vba;
	let keptVba = false;
	const specialSheetRel = (type: string | undefined) => {
		const rel = sheetTypeRel(type);
		return rel?.endsWith('Macrosheet') && !vba?.macroEnabled ? undefined : rel;
	};
	// Edited links and connections are written by modules loaded only when the workbook has edits.
	const edited =
		workbook.dataLinks || workbook.dataConnections ? await loadLinkWriters() : undefined;
	const droppedLinks = edited?.removedLinkRelIds(workbook, source, sourceBook) ?? new Set<string>();
	const connections = edited?.planConnections(workbook, source, sourceBook);
	if (source && sourceBook) {
		for (const [id, rel] of source.rels(sourceBook)) {
			if (REGENERATED.has(rel.type) || droppedLinks.has(id)) continue;
			if (connections?.empty && source.target(sourceBook, rel) === connections.part) continue;
			if (workbook.slicers?.removedParts?.includes(source.target(sourceBook, rel) ?? '')) continue;
			if (rel.type === RELATIONSHIP_TYPES.vbaProject) {
				// Only the trusted project is carried (a change to it is made by the shared transform
				// below); an untrusted, external or dangling one is dropped.
				if (!vba?.trusted || source.target(sourceBook, rel) !== vba.partName) continue;
				keptVba = true;
			}
			rels.keep(id, rel);
			const target = source.target(sourceBook, rel);
			if (target) writer.carry(target);
		}
	}

	ctx.pivots = new PivotWritePlan(writer, workbook, source, bookPart, rels, reserved, (code) =>
		ctx.styles.numFmtId(code),
	);
	ctx.slicers = new SlicerWritePlan(writer, workbook, source, bookPart, rels, reserved);
	// Excel refuses a workbook whose sheets are all hidden.
	const states = workbook.sheets.map((sheet) => sheet.state);
	if (!states.includes('visible')) states[0] = 'visible';
	let activeTab = Math.min(Math.max(0, workbook.activeSheet), workbook.sheets.length - 1);
	if (states[activeTab] !== 'visible') activeTab = states.indexOf('visible');

	const claimed = new Set<string>();
	const partNames = workbook.sheets.map((sheet) => {
		const own = sheet.partName;
		if (
			own &&
			!claimed.has(own) &&
			(!source ||
				!source.has(own) ||
				source.contentType(own) === CONTENT_TYPES.worksheet ||
				specialSheetRel(source.contentType(own)))
		) {
			claimed.add(own);
			return own;
		}
		return undefined;
	});
	const sheetRefs: SheetRef[] = [];
	workbook.sheets.forEach((sheet, index) => {
		let partName = partNames[index];
		const sourceType = partName && source?.has(partName) ? source.contentType(partName) : undefined;
		const special = specialSheetRel(sourceType);
		if (special?.endsWith('Macrosheet')) keptVba = true;
		if (!partName) {
			partName = writer.uniqueName(
				(n) => `xl/worksheets/sheet${n}.xml`,
				new Set([...reserved, ...claimed]),
			);
			claimed.add(partName);
		}
		if (special) writer.carry(partName);
		else writeWorksheet(ctx, sheet, index, partName);
		sheetRefs.push({
			name: sheet.name,
			sheetId: sheet.sheetId,
			state: states[index] ?? 'visible',
			relId: rels.add(special ?? RELATIONSHIP_TYPES.worksheet, relativeTarget(bookPart, partName)),
		});
	});

	const stringsPart = sourcePart(RELATIONSHIP_TYPES.sharedStrings) ?? 'xl/sharedStrings.xml';
	if (ctx.strings.size) {
		writer.add(stringsPart, ctx.strings.xml(), CONTENT_TYPES.sharedStrings);
		rels.add(RELATIONSHIP_TYPES.sharedStrings, relativeTarget(bookPart, stringsPart));
	}
	const outStyles = stylesPart ?? 'xl/styles.xml';
	writer.add(outStyles, ctx.styles.xml(), CONTENT_TYPES.styles);
	rels.add(RELATIONSHIP_TYPES.styles, relativeTarget(bookPart, outStyles));
	const sourceTheme = sourcePart(RELATIONSHIP_TYPES.theme);
	const theme = themePart(workbook.theme, sourceTheme ? source?.text(sourceTheme) : undefined);
	const outTheme = sourceTheme ?? 'xl/theme/theme1.xml';
	if (theme === undefined && sourceTheme) writer.carry(sourceTheme);
	else writer.add(outTheme, theme ?? '', CONTENT_TYPES.theme);
	rels.add(RELATIONSHIP_TYPES.theme, relativeTarget(bookPart, outTheme));
	if (ctx.threaded.used) {
		const personsPart = personsSource ?? 'xl/persons/person.xml';
		if (personsSource) writer.carry(personsSource);
		if (!personsSource || ctx.persons.changed)
			writer.add(personsPart, ctx.persons.xml(), CONTENT_TYPES.persons);
		rels.add(RELATIONSHIP_TYPES.person, relativeTarget(bookPart, personsPart));
	}

	writeMetadataPart(
		writer,
		rels,
		bookPart,
		metadata,
		ctx.dynamicArrays?.used ?? false,
		metadataSource,
		reserved,
	);
	richValues.write(rels);

	const sourceXml = sourceBook ? source?.text(sourceBook) : undefined;
	writer.add(
		bookPart,
		ctx.slicers.patchWorkbook(
			workbookXml(
				workbook,
				sheetRefs,
				Math.max(0, activeTab),
				sourceXml,
				ctx.pivots.cachesXml,
				strict,
				{ dropRelIds: droppedLinks, updateLinks: workbook.dataLinks?.startupPrompt },
			),
			rels,
		),
		WORKBOOK_CONTENT_TYPE[xlsxPackageExtension(workbook, keptVba, options.packageKind)],
	);
	writer.rels(bookPart, rels);
	edited?.writeEditedLinks(writer, workbook, source);
	if (connections && !connections.empty)
		writer.add(connections.part, connections.xml, source?.contentType(connections.part));
	edited?.writeQueryTables(writer, workbook, source);

	const root = new RelationshipSet();
	root.add(RELATIONSHIP_TYPES.officeDocument, bookPart);
	root.add(RELATIONSHIP_TYPES.coreProperties, 'docProps/core.xml');
	root.add(RELATIONSHIP_TYPES.extendedProperties, 'docProps/app.xml');
	if (source) {
		for (const rel of source.rels('').values()) {
			if (ROOT_REGENERATED.has(rel.type) || regeneratesRootRel(workbook, rel.type)) continue;
			const target = source.target('', rel);
			// A regenerated package invalidates any digital signature (Excel drops it too), so the
			// origin, the signatures, their relationships and content types are never carried.
			if (rel.type === DIGITAL_SIGNATURE_ORIGIN_REL_TYPE || (target && isSignaturePart(target)))
				continue;
			if (target && target !== 'docProps/core.xml' && target !== 'docProps/app.xml') {
				root.add(rel.type, rel.target, rel.mode === 'External');
				writer.carry(target);
			}
		}
	}
	writeDocProps(writer, root, workbook, source);
	writer.rels('', root);
	// Carried parts (pivot caches, chartsheet charts) follow sheet renames and deletions.
	patchCarriedParts(writer, workbookRefEdits(workbook, source));
	if (project !== undefined) writer.finish((zip) => editVbaLazily(zip, project, options));
	if (strict) writer.finish((zip) => mapStrictPackageParts(zip, bookPart, 'write'));
	return writer.build();
}
