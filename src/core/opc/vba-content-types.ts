/**
 * Content types and relationship types of macro-enabled Office packages: the VBA project part and
 * the parts the project relates to ([MS-OFFMACRO2] 2.1.1, 2.2.1, 2.3.1; [MS-VSDX] for Visio), and the
 * main-part content type of every Office document kind with its macro-enabled and macro-free
 * counterparts (ECMA-376 Part 1, 11.3.10, 12.3.23, 13.3.6). DOM-free and format-neutral.
 */
import { RELATIONSHIP_TYPES } from './relationship-types';

/** Relationship types of the VBA project and the parts related to it. */
export const VBA_RELATIONSHIP_TYPES = {
	/** Main part to the VBA project part. */
	vbaProject: RELATIONSHIP_TYPES.vbaProject,
	/** Word: VBA project part to the VBA supplemental data part (`vbaData.xml`). */
	wordVbaData: RELATIONSHIP_TYPES.wordVbaData,
	/** VBA project part to its legacy signature part. */
	vbaProjectSignature: RELATIONSHIP_TYPES.vbaProjectSignature,
	/** VBA project part to its agile signature part. */
	vbaProjectSignatureAgile: RELATIONSHIP_TYPES.vbaProjectSignatureAgile,
	/** VBA project part to its V3 signature part. */
	vbaProjectSignatureV3: RELATIONSHIP_TYPES.vbaProjectSignatureV3,
	/** Excel: workbook part to an Excel 4.0 macro sheet. */
	xlMacrosheet: RELATIONSHIP_TYPES.xlMacrosheet,
	/** Excel: workbook part to an international (US English) Excel 4.0 macro sheet. */
	xlIntlMacrosheet: RELATIONSHIP_TYPES.xlIntlMacrosheet,
} as const;

/** Content types of the VBA project and the parts related to it. */
export const VBA_CONTENT_TYPES = {
	vbaProject: 'application/vnd.ms-office.vbaProject',
	wordVbaData: 'application/vnd.ms-word.vbaData+xml',
	vbaProjectSignature: 'application/vnd.ms-office.vbaProjectSignature',
	vbaProjectSignatureAgile: 'application/vnd.ms-office.vbaProjectSignatureAgile',
	vbaProjectSignatureV3: 'application/vnd.ms-office.vbaProjectSignatureV3',
	xlMacrosheet: 'application/vnd.ms-excel.macrosheet+xml',
	xlIntlMacrosheet: 'application/vnd.ms-excel.intlmacrosheet+xml',
} as const;

const SIGNATURE_RELATIONSHIPS: ReadonlySet<string> = /* @__PURE__ */ new Set([
	VBA_RELATIONSHIP_TYPES.vbaProjectSignature,
	VBA_RELATIONSHIP_TYPES.vbaProjectSignatureAgile,
	VBA_RELATIONSHIP_TYPES.vbaProjectSignatureV3,
]);

/** Whether a relationship type relates a VBA project to one of its signatures. */
export const isVbaSignatureRelationship = (type: string): boolean =>
	SIGNATURE_RELATIONSHIPS.has(type);

/** Whether a relationship type relates a workbook to an Excel 4.0 macro sheet. */
export const isMacroSheetRelationship = (type: string): boolean =>
	type === VBA_RELATIONSHIP_TYPES.xlMacrosheet || type === VBA_RELATIONSHIP_TYPES.xlIntlMacrosheet;

/** Whether a ZIP item or part name is named like a VBA project part (`.../vbaProject.bin`). */
export const isVbaProjectPartName = (name: string): boolean =>
	/(?:^|\/)vbaProject\.bin$/i.test(name);

/**
 * A cheap first test for a main-part content type that may be macro-enabled: every Office
 * macro-enabled type, and none of the macro-free ones, contains `macroEnabled`. Loaders use it to
 * decide whether to load the exact inspection (`opc/vba`) at all; `isMacroEnabledMainType` decides.
 */
export const mayBeMacroEnabledType = (contentType: string | undefined): boolean =>
	contentType !== undefined && /macroenabled/i.test(contentType);

/** The Office application a package belongs to, read from its main part content type. */
export type OfficeProduct = 'word' | 'excel' | 'powerpoint' | 'visio';
/** What a package is: a document (workbook, presentation, drawing), template, add-in, show or stencil. */
export type OfficeDocumentKind = 'document' | 'template' | 'addin' | 'show' | 'stencil';

/** One main-part content type of an Office package kind. */
export interface OfficeMainType {
	readonly product: OfficeProduct;
	readonly kind: OfficeDocumentKind;
	readonly macroEnabled: boolean;
	/** The file extension Office gives the kind (no dot). */
	readonly extension: string;
	/** The content type of the same kind with macros (itself when macro-enabled). */
	readonly macroType: string;
	/** The content type of the same kind without macros; absent for add-ins, which have none. */
	readonly macroFreeType?: string;
}

const OOXML = 'application/vnd.openxmlformats-officedocument';

/** [product, kind, macro-free type or undefined, macro type, macro-free extension, macro extension]. */
const KINDS: readonly [
	OfficeProduct,
	OfficeDocumentKind,
	string | undefined,
	string,
	string,
	string,
][] = [
	[
		'word',
		'document',
		`${OOXML}.wordprocessingml.document.main+xml`,
		'application/vnd.ms-word.document.macroEnabled.main+xml',
		'docx',
		'docm',
	],
	[
		'word',
		'template',
		`${OOXML}.wordprocessingml.template.main+xml`,
		'application/vnd.ms-word.template.macroEnabledTemplate.main+xml',
		'dotx',
		'dotm',
	],
	[
		'excel',
		'document',
		`${OOXML}.spreadsheetml.sheet.main+xml`,
		'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
		'xlsx',
		'xlsm',
	],
	[
		'excel',
		'template',
		`${OOXML}.spreadsheetml.template.main+xml`,
		'application/vnd.ms-excel.template.macroEnabled.main+xml',
		'xltx',
		'xltm',
	],
	['excel', 'addin', undefined, 'application/vnd.ms-excel.addin.macroEnabled.main+xml', '', 'xlam'],
	[
		'powerpoint',
		'document',
		`${OOXML}.presentationml.presentation.main+xml`,
		'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml',
		'pptx',
		'pptm',
	],
	[
		'powerpoint',
		'show',
		`${OOXML}.presentationml.slideshow.main+xml`,
		'application/vnd.ms-powerpoint.slideshow.macroEnabled.main+xml',
		'ppsx',
		'ppsm',
	],
	[
		'powerpoint',
		'template',
		`${OOXML}.presentationml.template.main+xml`,
		'application/vnd.ms-powerpoint.template.macroEnabled.main+xml',
		'potx',
		'potm',
	],
	[
		'powerpoint',
		'addin',
		undefined,
		'application/vnd.ms-powerpoint.addin.macroEnabled.main+xml',
		'',
		'ppam',
	],
	[
		'visio',
		'document',
		'application/vnd.ms-visio.drawing.main+xml',
		'application/vnd.ms-visio.drawing.macroEnabled.main+xml',
		'vsdx',
		'vsdm',
	],
	[
		'visio',
		'template',
		'application/vnd.ms-visio.template.main+xml',
		'application/vnd.ms-visio.template.macroEnabled.main+xml',
		'vstx',
		'vstm',
	],
	[
		'visio',
		'stencil',
		'application/vnd.ms-visio.stencil.main+xml',
		'application/vnd.ms-visio.stencil.macroEnabled.main+xml',
		'vssx',
		'vssm',
	],
];

let mainTypes: ReadonlyMap<string, OfficeMainType> | undefined;
/** The table by content type, built on first use so an importer of the small helpers drops it. */
const MAIN_TYPES = (): ReadonlyMap<string, OfficeMainType> =>
	(mainTypes ??= new Map(
		KINDS.flatMap(([product, kind, free, macro, freeExtension, macroExtension]) => {
			const shared = { product, kind, macroType: macro, ...(free ? { macroFreeType: free } : {}) };
			const entries: [string, OfficeMainType][] = [
				[macro, { ...shared, macroEnabled: true, extension: macroExtension }],
			];
			if (free) entries.push([free, { ...shared, macroEnabled: false, extension: freeExtension }]);
			return entries;
		}),
	));

/** What a main-part content type says about its package; undefined for a type Office does not define. */
export const officeMainType = (contentType: string | undefined): OfficeMainType | undefined =>
	contentType === undefined ? undefined : MAIN_TYPES().get(contentType);

/** Whether a main-part content type is one of the macro-enabled Office types. */
export const isMacroEnabledMainType = (contentType: string | undefined): boolean =>
	officeMainType(contentType)?.macroEnabled === true;

/** The file extension (no dot) Office gives a package with this main-part content type. */
export const officeFileExtension = (contentType: string | undefined): string | undefined =>
	officeMainType(contentType)?.extension;
