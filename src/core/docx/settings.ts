import { MAPPING_KEYS, TOKEN_TO_SLOT } from './theme';
import type { ThemeCatalog } from './theme-model';
import { first } from './xml';
import { orderChildren } from './element-order';
// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import { onOffElement, parseOnOff } from './simple-types';
import { isStDocProtect } from './generated/wml-simple-types';
import type { DocumentProtection } from './form-field-model';
import { readProtectionPassword } from './protection-read';
import type JSZip from 'jszip';
import {
	buildXml,
	children,
	getW,
	makeW,
	parseReadOnly,
	parseXml,
	type XmlElement,
	WORD_NS,
} from './xml';
import { ensureContentTypeOverride, ensureDocumentRelationship } from './zip-parts';
import { WORD_COMPAT_URI } from './compatibility';

import { relatedDocumentPart } from './package-parts';

const SETTINGS_PATH = 'word/settings.xml';
const settingsPart = (zip: JSZip) => relatedDocumentPart(zip, 'settings', SETTINGS_PATH);
export const SETTINGS_CONTENT_TYPE =
	'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml';
const SETTINGS_RELATIONSHIP_TYPE =
	'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings';

/** The leading part of CT_Settings' element sequence, used to insert flags in schema order. */
const SETTINGS_ORDER = [
	'writeProtection',
	'view',
	'zoom',
	'removePersonalInformation',
	'removeDateAndTime',
	'doNotDisplayPageBoundaries',
	'displayBackgroundShape',
	'printPostScriptOverText',
	'printFractionalCharacterWidth',
	'printFormsData',
	'embedTrueTypeFonts',
	'embedSystemFonts',
	'saveSubsetFonts',
	'saveFormsData',
	'mirrorMargins',
	'alignBordersAndEdges',
	'bordersDoNotSurroundHeader',
	'bordersDoNotSurroundFooter',
	'gutterAtTop',
	'hideSpellingErrors',
	'hideGrammaticalErrors',
	'activeWritingStyle',
	'proofState',
	'formsDesign',
	'attachedTemplate',
	'linkStyles',
	'stylePaneFormatFilter',
	'stylePaneSortMethod',
	'documentType',
	'mailMerge',
	'revisionView',
	'trackRevisions',
	'doNotTrackMoves',
	'doNotTrackFormatting',
	'documentProtection',
	'autoFormatOverride',
	'styleLockTheme',
	'styleLockQFSet',
	'defaultTabStop',
	'autoHyphenation',
	'consecutiveHyphenLimit',
	'hyphenationZone',
	'doNotHyphenateCaps',
	'showEnvelope',
	'summaryLength',
	'clickAndTypeStyle',
	'defaultTableStyle',
	'evenAndOddHeaders',
	'bookFoldRevPrinting',
	'bookFoldPrinting',
	'bookFoldPrintingSheets',
	'drawingGridHorizontalSpacing',
	'drawingGridVerticalSpacing',
	'displayHorizontalDrawingGridEvery',
	'displayVerticalDrawingGridEvery',
	'doNotUseMarginsForDrawingGridOrigin',
	'drawingGridHorizontalOrigin',
	'drawingGridVerticalOrigin',
	'doNotShadeFormData',
	'noPunctuationKerning',
	'characterSpacingControl',
	'printTwoOnOne',
	'strictFirstAndLastChars',
	'noLineBreaksAfter',
	'noLineBreaksBefore',
	'savePreviewPicture',
	'doNotValidateAgainstSchema',
	'saveInvalidXml',
	'ignoreMixedContent',
	'alwaysShowPlaceholderText',
	'doNotDemarcateInvalidXml',
	'saveXmlDataOnly',
	'useXSLTWhenSaving',
	'saveThroughXslt',
	'showXMLTags',
	'alwaysMergeEmptyNamespace',
	'updateFields',
	'hdrShapeDefaults',
	'footnotePr',
	'endnotePr',
	'compat',
	'docVars',
	'rsids',
	'mathPr',
	'attachedSchema',
	'themeFontLang',
	'clrSchemeMapping',
	'doNotIncludeSubdocsInStats',
	'doNotAutoCompressPictures',
	'forceUpgrade',
	'captions',
	'readModeInkLockDown',
	'smartTagType',
	'schemaLibrary',
	'shapeDefaults',
	'doNotEmbedSmartTags',
	'decimalSymbol',
	'listSeparator',
];

/** Reads Word's Track Changes toggle (`w:trackRevisions`; `w:trackChanges` is accepted too). */
export function parseTrackChangesFromRoot(root: XmlElement | null): boolean {
	if (!root) return false;
	return (
		onOffElement(children(root, 'trackRevisions')[0] ?? children(root, 'trackChanges')[0]) === true
	);
}

/** Reads Word's Track Changes toggle (`w:trackRevisions`; `w:trackChanges` is accepted too). */
export function parseTrackChangesSetting(xml: string): boolean {
	return parseTrackChangesFromRoot(parseReadOnly(xml).documentElement as XmlElement | null);
}

/**
 * `w:documentProtection` (what a user may change, and whether it is enforced) and
 * `w:doNotShadeFormData`. Saving writes the protection back when it changed (`applyDocumentProtection`).
 */
export function parseFormSettingsFromRoot(root: XmlElement | null): {
	protection?: DocumentProtection;
	formFieldShading?: false;
} {
	if (!root) return {};
	const protect = children(root, 'documentProtection')[0];
	const edit = protect && getW(protect, 'edit');
	const secret = protect && readProtectionPassword(protect);
	return {
		...(protect && {
			protection: {
				edit: isStDocProtect(edit) ? edit : 'none',
				...(parseOnOff(getW(protect, 'formatting')) === true && { formatting: true }),
				...(secret?.password && { password: secret.password }),
				...(secret?.unverifiable && { unverifiablePassword: true }),
				// Word enforces the protection unless `w:enforcement` turns it off ([MS-OE376]
				// 2.1.410), where ECMA-376 would ignore it when the attribute is missing.
				enforced: parseOnOff(getW(protect, 'enforcement')) !== false,
			},
		}),
		...(onOffElement(children(root, 'doNotShadeFormData')[0]) && {
			formFieldShading: false as const,
		}),
	};
}

/**
 * `w:documentProtection` (what a user may change, and whether it is enforced) and
 * `w:doNotShadeFormData`. Saving writes the protection back when it changed (`applyDocumentProtection`).
 */
export function parseFormSettings(xml: string): {
	protection?: DocumentProtection;
	formFieldShading?: false;
} {
	return parseFormSettingsFromRoot(parseReadOnly(xml).documentElement as XmlElement | null);
}

/** Word's negative flags disable individual revision kinds while text tracking stays enabled. */
export function parseReviewPreferencesFromRoot(root: XmlElement | null): {
	trackFormatting: boolean;
	trackMoves: boolean;
} {
	if (!root) return { trackFormatting: true, trackMoves: true };
	return {
		trackFormatting: onOffElement(children(root, 'doNotTrackFormatting')[0]) !== true,
		trackMoves: onOffElement(children(root, 'doNotTrackMoves')[0]) !== true,
	};
}

/** Word's negative flags disable individual revision kinds while text tracking stays enabled. */
export function parseReviewPreferences(xml: string): {
	trackFormatting: boolean;
	trackMoves: boolean;
} {
	return parseReviewPreferencesFromRoot(parseReadOnly(xml).documentElement as XmlElement | null);
}

/**
 * Sets or clears an on/off element in settings.xml, inserting it in schema order. Creates the
 * settings part (with its relationship and content type) the first time it's needed.
 */
export async function applySettingsFlag(zip: JSZip, name: string, enabled: boolean): Promise<void> {
	const path = await settingsPart(zip);
	const file = zip.file(path);
	if (!file && !enabled) return;
	const xml =
		(await file?.async('string')) ??
		`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="${WORD_NS}"></w:settings>`;
	const doc = parseXml(xml);
	const root = doc.documentElement as XmlElement;
	for (const element of children(root, name)) root.removeChild(element);
	if (enabled) insertSetting(root, makeW(doc, name));
	zip.file(path, buildXml(doc));
	if (!file) {
		await ensureContentTypeOverride(zip, path, SETTINGS_CONTENT_TYPE);
		if (path === SETTINGS_PATH)
			await ensureDocumentRelationship(zip, SETTINGS_RELATIONSHIP_TYPE, 'settings.xml');
	}
}

/** Inserts an element in CT_Settings sequence order without rearranging the source. */
export function insertSetting(root: XmlElement, setting: XmlElement): void {
	const rank = SETTINGS_ORDER.indexOf(setting.localName);
	const after = Array.from(root.childNodes).find(
		(node) => node.nodeType === 1 && SETTINGS_ORDER.indexOf((node as XmlElement).localName) > rank,
	);
	root.insertBefore(setting, after ?? null);
}

/** Word's Review > Track Changes toggle, written as `w:trackRevisions`. */
export async function applyTrackChangesSetting(zip: JSZip, enabled: boolean): Promise<void> {
	const path = await settingsPart(zip);
	const file = zip.file(path);
	// Remove the non-standard element earlier versions of this editor wrote.
	if (file) {
		const doc = parseXml(await file.async('string'));
		const root = doc.documentElement as XmlElement;
		const legacy = children(root, 'trackChanges');
		if (legacy.length) {
			for (const element of legacy) root.removeChild(element);
			zip.file(path, buildXml(doc));
		}
	}
	await applySettingsFlag(zip, 'trackRevisions', enabled);
}

/** Changes only the compatibility-mode setting, preserving other compatibility flags. */
export async function applyCompatibilityMode(zip: JSZip, mode: number | undefined): Promise<void> {
	if (mode !== undefined && (!Number.isInteger(mode) || mode <= 0 || mode > 2147483647))
		throw new RangeError('Compatibility mode must be a positive integer.');
	await applyCompatSetting(zip, 'compatibilityMode', mode === undefined ? undefined : String(mode));
}

export async function applyCompatSetting(
	zip: JSZip,
	name:
		| 'compatibilityMode'
		| 'enableOpenTypeFeatures'
		| 'overrideTableStyleFontSizeAndJustification'
		| 'useWord2013TrackBottomHyphenation'
		| 'allowHyphenationAtTrackBottom',
	value: string | undefined,
): Promise<void> {
	const path = await settingsPart(zip);
	const file = zip.file(path);
	if (!file && value === undefined) return;
	const doc = parseXml(
		(await file?.async('string')) ??
			`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="${WORD_NS}"/>`,
	);
	const root = doc.documentElement as XmlElement;
	let compat = children(root, 'compat')[0];
	if (!compat && value !== undefined) {
		compat = makeW(doc, 'compat');
		const rank = SETTINGS_ORDER.indexOf('compat');
		const after = Array.from(root.childNodes).find(
			(node) =>
				node.nodeType === 1 && SETTINGS_ORDER.indexOf((node as XmlElement).localName ?? '') > rank,
		);
		root.insertBefore(compat, after ?? null);
	}
	if (compat) {
		for (const setting of children(compat, 'compatSetting'))
			if (
				setting.getAttributeNS(WORD_NS, 'name') === name &&
				setting.getAttributeNS(WORD_NS, 'uri') === WORD_COMPAT_URI
			)
				compat.removeChild(setting);
		if (value !== undefined) {
			const setting = makeW(doc, 'compatSetting');
			setting.setAttributeNS(WORD_NS, 'w:name', name);
			setting.setAttributeNS(WORD_NS, 'w:uri', WORD_COMPAT_URI);
			setting.setAttributeNS(WORD_NS, 'w:val', value);
			compat.appendChild(setting);
		}
	}
	zip.file(path, buildXml(doc));
	if (!file) {
		await ensureContentTypeOverride(zip, path, SETTINGS_CONTENT_TYPE);
		if (path === SETTINGS_PATH)
			await ensureDocumentRelationship(zip, SETTINGS_RELATIONSHIP_TYPE, 'settings.xml');
	}
}

/** The `w:documentProtection` element for a protection, attributes in the order Word writes them. */
function protectionElement(doc: ReturnType<typeof parseXml>, protection: DocumentProtection) {
	const element = makeW(doc, 'documentProtection');
	const set = (name: string, value: string | number) =>
		element.setAttributeNS(WORD_NS, `w:${name}`, String(value));
	set('edit', protection.edit);
	if (protection.formatting) set('formatting', 1);
	set('enforcement', protection.enforced ? 1 : 0);
	const secret = protection.password;
	if (secret?.word) {
		set('cryptProviderType', 'rsaAES');
		set('cryptAlgorithmClass', 'hash');
		set('cryptAlgorithmType', 'typeAny');
		set('cryptAlgorithmSid', secret.word.algorithmSid);
		if (secret.spinCount !== undefined) set('cryptSpinCount', secret.spinCount);
		set('hash', secret.hashValue);
		set('salt', secret.saltValue);
	} else if (secret) {
		set('algorithmName', secret.algorithmName);
		set('hashValue', secret.hashValue);
		set('saltValue', secret.saltValue);
		if (secret.spinCount !== undefined) set('spinCount', secret.spinCount);
	}
	return element;
}

/**
 * Writes Review > Restrict Editing: replaces `w:documentProtection` in settings.xml with the
 * model's protection, or removes it when the protection was stopped. Call it for a changed one.
 */
export async function applyDocumentProtection(
	zip: JSZip,
	protection: DocumentProtection | undefined,
): Promise<void> {
	const path = await settingsPart(zip);
	const file = zip.file(path);
	if (!file && !protection) return;
	const doc = parseXml(
		(await file?.async('string')) ??
			`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="${WORD_NS}"></w:settings>`,
	);
	const root = doc.documentElement as XmlElement;
	for (const element of children(root, 'documentProtection')) root.removeChild(element);
	if (protection) {
		const rank = SETTINGS_ORDER.indexOf('documentProtection');
		const after = Array.from(root.childNodes).find((node) => {
			const index = SETTINGS_ORDER.indexOf((node as XmlElement).localName ?? '');
			return node.nodeType === 1 && index > rank;
		});
		root.insertBefore(protectionElement(doc, protection), after ?? null);
	}
	zip.file(path, buildXml(doc));
	if (!file) {
		await ensureContentTypeOverride(zip, path, SETTINGS_CONTENT_TYPE);
		if (path === SETTINGS_PATH)
			await ensureDocumentRelationship(zip, SETTINGS_RELATIONSHIP_TYPE, 'settings.xml');
	}
}

export async function applyColorSchemeMapping(
	zip: JSZip,
	next: ThemeCatalog['colorMapping'],
	base: ThemeCatalog['colorMapping'] = {},
	relatedPath?: string,
): Promise<void> {
	if (MAPPING_KEYS.every((key) => next[key] === base[key])) return;
	const path = relatedPath || SETTINGS_PATH;
	const file = zip.file(path);
	const doc = parseXml((await file?.async('string')) ?? `<w:settings xmlns:w="${WORD_NS}"/>`);
	const root = doc.documentElement;
	const mapping = first(root, 'clrSchemeMapping') ?? makeW(doc, 'clrSchemeMapping');
	for (const key of MAPPING_KEYS) {
		if (next[key] === base[key]) continue;
		const token = Object.entries(TOKEN_TO_SLOT).find(([, slot]) => slot === next[key])?.[0];
		if (token) mapping.setAttributeNS(WORD_NS, `w:${key}`, token);
		else mapping.removeAttributeNS(WORD_NS, key);
	}
	if (mapping.attributes.length || mapping.childNodes.length) {
		if (!mapping.parentNode) root.appendChild(mapping);
	} else if (mapping.parentNode) root.removeChild(mapping);
	orderChildren(root, SETTINGS_ORDER);
	zip.file(path, buildXml(doc));
	if (!file) {
		await ensureContentTypeOverride(zip, path, SETTINGS_CONTENT_TYPE);
		if (!relatedPath)
			await ensureDocumentRelationship(zip, SETTINGS_RELATIONSHIP_TYPE, 'settings.xml');
	}
}
