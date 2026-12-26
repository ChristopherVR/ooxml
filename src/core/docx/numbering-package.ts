// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import type JSZip from 'jszip';
import { deepEqual } from './deep-equal';
import type { DocumentModel, PendingMediaPart } from './model';
import { addedPictureBullets, writePictureBullets } from './numbering-picture-save';
import type {
	AbstractNumDefinition,
	NumberingCatalog,
	NumberingLevelDefinition,
	NumDefinition,
} from './numbering-model';
import {
	buildXml,
	children,
	makeW,
	parseXml,
	type XmlDocument,
	type XmlElement,
	WORD_NS,
} from './xml';
import { DEFAULT_NUMBERING_PART, registerNumberingPart } from './numbering-parts';
import { relatedDocumentPart } from './package-parts';
import { numberingStartChanges, patchNumberingStarts } from './numbering-start-patch';
import { declareIgnorableExtension, WORD_2010_NS } from './ligatures';

const addedAbstractIds = (
	prior: { abstractNums: Record<string, unknown> } | undefined,
	next: { abstractNums: Record<string, unknown> },
): string[] => Object.keys(next.abstractNums).filter((id) => !prior?.abstractNums[id]);

function setAttribute(element: XmlElement, local: string, value: string): void {
	element.setAttributeNS(WORD_NS, `w:${local}`, value);
}
function valueElement(doc: XmlDocument, local: string, value: string): XmlElement {
	const element = makeW(doc, local);
	setAttribute(element, 'val', value);
	return element;
}

const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

/**
 * `w:numFmt`. A `custom` level is written as Word writes it (MS-DOCX 2.4): the custom format in a
 * `w14` choice of `mc:AlternateContent`, with a `decimal` fallback for older consumers.
 */
function numberFormatElement(doc: XmlDocument, def: NumberingLevelDefinition): XmlElement {
	if (def.numFmt !== 'custom' || def.numFmtFormat === undefined)
		return valueElement(doc, 'numFmt', def.numFmt === 'custom' ? 'decimal' : def.numFmt);
	const w14 = declareIgnorableExtension(doc, WORD_2010_NS, 'w14');
	const mc = doc.documentElement.lookupPrefix(MC_NS) ?? 'mc';
	const content = doc.createElementNS(MC_NS, `${mc}:AlternateContent`);
	const choice = doc.createElementNS(MC_NS, `${mc}:Choice`);
	choice.setAttribute('Requires', w14);
	const custom = valueElement(doc, 'numFmt', 'custom');
	setAttribute(custom, 'format', def.numFmtFormat);
	choice.appendChild(custom);
	const fallback = doc.createElementNS(MC_NS, `${mc}:Fallback`);
	fallback.appendChild(valueElement(doc, 'numFmt', 'decimal'));
	content.appendChild(choice);
	content.appendChild(fallback);
	return content;
}

function buildLevelElement(doc: XmlDocument, def: NumberingLevelDefinition): XmlElement {
	const lvl = makeW(doc, 'lvl');
	setAttribute(lvl, 'ilvl', String(def.level));
	// CT_Lvl order: start, numFmt, lvlRestart, pStyle, isLgl, suff, lvlText, lvlPicBulletId, legacy, lvlJc, pPr, rPr.
	if (!def.startWasOmitted || def.start !== 1)
		lvl.appendChild(valueElement(doc, 'start', String(def.start)));
	lvl.appendChild(numberFormatElement(doc, def));
	if (def.lvlRestart !== undefined)
		lvl.appendChild(valueElement(doc, 'lvlRestart', String(def.lvlRestart)));
	if (def.paragraphStyleId) lvl.appendChild(valueElement(doc, 'pStyle', def.paragraphStyleId));
	if (def.isLgl) lvl.appendChild(makeW(doc, 'isLgl'));
	lvl.appendChild(
		valueElement(
			doc,
			'suff',
			def.suffix === 'space' ? 'space' : def.suffix === 'none' ? 'nothing' : 'tab',
		),
	);
	lvl.appendChild(valueElement(doc, 'lvlText', def.lvlText));
	if (def.pictureBulletId !== undefined)
		lvl.appendChild(valueElement(doc, 'lvlPicBulletId', def.pictureBulletId));
	if (def.legacy) {
		const legacy = makeW(doc, 'legacy');
		setAttribute(legacy, 'legacy', def.legacy.enabled ? '1' : '0');
		if (def.legacy.spaceTwips !== undefined)
			setAttribute(legacy, 'legacySpace', String(def.legacy.spaceTwips));
		if (def.legacy.indentTwips !== undefined)
			setAttribute(legacy, 'legacyIndent', String(def.legacy.indentTwips));
		lvl.appendChild(legacy);
	}
	if (def.lvlJc) lvl.appendChild(valueElement(doc, 'lvlJc', def.lvlJc));
	if (
		def.tabStopTwips !== undefined ||
		def.indentLeftTwips !== undefined ||
		def.hangingTwips !== undefined ||
		def.firstLineTwips !== undefined
	) {
		const pPr = makeW(doc, 'pPr');
		if (def.tabStopTwips !== undefined) {
			const tabs = makeW(doc, 'tabs');
			const tab = makeW(doc, 'tab');
			setAttribute(tab, 'val', 'num');
			setAttribute(tab, 'pos', String(def.tabStopTwips));
			tabs.appendChild(tab);
			pPr.appendChild(tabs);
		}
		const ind = makeW(doc, 'ind');
		if (def.indentLeftTwips !== undefined) setAttribute(ind, 'left', String(def.indentLeftTwips));
		if (def.hangingTwips !== undefined) setAttribute(ind, 'hanging', String(def.hangingTwips));
		if (def.firstLineTwips !== undefined)
			setAttribute(ind, 'firstLine', String(def.firstLineTwips));
		if (ind.attributes.length) pPr.appendChild(ind);
		lvl.appendChild(pPr);
	}
	const marker = def.markerFormat;
	if (marker && Object.keys(marker).length) {
		// CT_RPr order: rFonts, b, i, caps, strike, dstrike, color, sz, u.
		const rPr = makeW(doc, 'rPr');
		const toggle = (local: string, on: boolean | undefined) => {
			if (on !== undefined) rPr.appendChild(on ? makeW(doc, local) : valueElement(doc, local, '0'));
		};
		if (marker.fontFamily) {
			const fonts = makeW(doc, 'rFonts');
			setAttribute(fonts, 'ascii', marker.fontFamily);
			setAttribute(fonts, 'hAnsi', marker.fontFamily);
			rPr.appendChild(fonts);
		}
		if (marker.bold !== undefined)
			rPr.appendChild(marker.bold ? makeW(doc, 'b') : valueElement(doc, 'b', '0'));
		if (marker.italic !== undefined)
			rPr.appendChild(marker.italic ? makeW(doc, 'i') : valueElement(doc, 'i', '0'));
		toggle('caps', marker.caps);
		toggle('strike', marker.strike);
		toggle('dstrike', marker.doubleStrike);
		if (marker.color)
			rPr.appendChild(valueElement(doc, 'color', marker.color.slice(1).toUpperCase()));
		if (marker.fontSizeHalfPoints)
			rPr.appendChild(valueElement(doc, 'sz', String(marker.fontSizeHalfPoints)));
		if (marker.underline !== undefined)
			rPr.appendChild(valueElement(doc, 'u', marker.underline ? 'single' : 'none'));
		lvl.appendChild(rPr);
	}
	return lvl;
}

function buildAbstractNumElement(doc: XmlDocument, def: AbstractNumDefinition): XmlElement {
	const element = makeW(doc, 'abstractNum');
	setAttribute(element, 'abstractNumId', def.id);
	element.appendChild(
		valueElement(doc, 'multiLevelType', def.singleLevel ? 'singleLevel' : 'hybridMultilevel'),
	);
	if (def.name) element.appendChild(valueElement(doc, 'name', def.name));
	for (const level of Object.values(def.levels).sort((a, b) => a.level - b.level))
		element.appendChild(buildLevelElement(doc, level));
	return element;
}

function buildNumElement(doc: XmlDocument, def: NumDefinition): XmlElement {
	const element = makeW(doc, 'num');
	setAttribute(element, 'numId', def.id);
	element.appendChild(valueElement(doc, 'abstractNumId', def.abstractNumId));
	for (const [level, override] of Object.entries(def.levelOverrides ?? {})) {
		const lvlOverride = makeW(doc, 'lvlOverride');
		setAttribute(lvlOverride, 'ilvl', level);
		if (override.startOverride !== undefined)
			lvlOverride.appendChild(valueElement(doc, 'startOverride', String(override.startOverride)));
		if (override.lvl) lvlOverride.appendChild(buildLevelElement(doc, override.lvl));
		element.appendChild(lvlOverride);
	}
	return element;
}

/** Adds the definitions and lists that `next` has and `prior` has not to a numbering part. */
export function appendDefinitions(
	doc: XmlDocument,
	prior: NumberingCatalog | undefined,
	next: NumberingCatalog,
): void {
	const root = doc.documentElement;
	const cleanup = children(root, 'numIdMacAtCleanup')[0] ?? null;
	// CT_Numbering: abstractNum* precede num*, which precede numIdMacAtCleanup.
	const firstNum = children(root, 'num')[0] ?? cleanup;
	for (const id of addedAbstractIds(prior, next)) {
		const abstractNum = next.abstractNums[id];
		if (abstractNum) root.insertBefore(buildAbstractNumElement(doc, abstractNum), firstNum);
	}
	for (const [id, num] of Object.entries(next.nums))
		if (!prior?.nums[id]) root.insertBefore(buildNumElement(doc, num), cleanup);
}

/**
 * Applies additive definitions and supported instance start changes to `word/numbering.xml`.
 * Existing abstract definitions and full level overrides remain read-only. Other mutations are
 * rejected before patching the original XML. New entries are appended in schema order and the
 * part/relationship/content-type are created the first time a document gains numbering, which
 * includes a new document saved without a source package (`binding` undefined).
 */
export async function applyNumberingCatalog(
	zip: JSZip,
	model: DocumentModel,
	binding: { base: DocumentModel } | undefined,
	pendingMedia?: ReadonlyMap<string, PendingMediaPart>,
): Promise<void> {
	const next = model.numberingCatalog;
	const prior = binding?.base.numberingCatalog;
	// A file is read with the properties of a level in another order than they were made in.
	if (deepEqual(next, prior)) return;
	if (!next)
		throw new Error(
			'Removing the numbering catalog is not supported; the source numbering.xml is preserved unchanged.',
		);
	const addedPictures = addedPictureBullets(prior, next);
	for (const level of addedAbstractIds(prior, next).flatMap((id) =>
		Object.values(next.abstractNums[id]?.levels ?? {}),
	))
		if (level.pictureBulletId !== undefined && !next.pictureBullets?.[level.pictureBulletId])
			throw new Error(
				`Level ${level.level} references picture bullet "${level.pictureBulletId}", which the numbering part does not define.`,
			);
	for (const id of Object.keys(prior?.abstractNums ?? {}))
		if (!deepEqual(next.abstractNums[id], prior?.abstractNums[id]))
			throw new Error(
				`Cannot edit numbering definition abstractNum "${id}"; the original numbering.xml is preserved unchanged.`,
			);
	const startChanges = numberingStartChanges(prior, next);
	const newAbstractIds = Object.keys(next.abstractNums).filter((id) => !prior?.abstractNums[id]);
	const newNumIds = Object.keys(next.nums).filter((id) => !prior?.nums[id]);
	if (!newAbstractIds.length && !newNumIds.length && !startChanges.length && !addedPictures.length)
		return;
	const numberingPart = await relatedDocumentPart(zip, 'numbering', DEFAULT_NUMBERING_PART);
	const existingFile = zip.file(numberingPart);
	const doc: XmlDocument = existingFile
		? parseXml(await existingFile.async('string'))
		: parseXml(`<w:numbering xmlns:w="${WORD_NS}"/>`);
	const root = doc.documentElement;
	patchNumberingStarts(doc, startChanges);
	const cleanup = children(root, 'numIdMacAtCleanup')[0] ?? null;
	// CT_Numbering: numPicBullet* come first, then abstractNum*.
	await writePictureBullets(
		zip,
		doc,
		addedPictures,
		children(root, 'abstractNum')[0] ?? children(root, 'num')[0] ?? cleanup,
		pendingMedia,
	);
	appendDefinitions(doc, prior, next);
	zip.file(numberingPart, buildXml(doc));
	if (!existingFile) await registerNumberingPart(zip, numberingPart);
}
