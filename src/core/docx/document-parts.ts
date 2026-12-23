// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Orchestrates section, header/footer and footnote/endnote parsing on top of block-parser.ts,
// sections.ts and notes.ts. Kept out of parse.ts so the hub file only needs one hook call.
import { fieldNotice } from './field-notice';
import type JSZip from 'jszip';
import type { Block, HeaderFooterSlots, Note, SectionProperties } from './model';
import type { Twips } from './units';
import { first, getW, parseReadOnly, type XmlElement } from './xml';
import { readMathDisplayAlignment, type MathDisplayAlignment } from './equation';
import {
	readCompatibilitySettings,
	readPunctuationCompression,
	type CompatibilitySettings,
	type PunctuationCompression,
} from './compatibility';
import { onOffElement, parseTwips, parseUnsignedInteger } from './simple-types';
import { parseKinsokuSettings } from './kinsoku-settings';
import type { KinsokuSettings } from '../text/kinsoku';
import { isStNumberFormat, type StNumberFormat } from './generated/wml-simple-types';
import { enumValue, withParseWarnings } from './parse-diagnostics';
import { relationshipsPartFor, resolvePartPath, type Relationship } from '../opc/index';
import { parseRawSections, type RawHeaderFooterRef } from './sections';
import { parseFootnoteSeparators, parseNotesPart } from './notes';
import { parseBlocksFromContainer } from './block-parser';
import { resolveBookmarkAnchors } from './bookmark-anchors';
import { blockBookmarkTargets } from './block-bookmarks';
import type { DrawingContext } from './drawing';
import { readTiledPictureSizes } from './vml-tile';
import {
	documentPartPath,
	documentRelationshipsPart,
	mainDocumentPart,
	storyRelationships,
} from './package-parts';

/** A part's own relationships (word/_rels/<part>.rels) for resolving its pictures and links. */
async function partContext(
	zip: JSZip,
	path: string,
	base: DrawingContext | undefined,
	xml: string | undefined,
): Promise<DrawingContext | undefined> {
	if (!base) return undefined;
	const context = {
		...base,
		rels: storyRelationships(await readPart(zip, relationshipsPartFor(path)), path),
	};
	await readTiledPictureSizes(zip, xml, context);
	return context;
}

async function readPart(zip: JSZip, path: string): Promise<string | undefined> {
	return zip.file(path)?.async('string');
}

interface SettingsInfo extends CompatibilitySettings {
	evenAndOddHeaders: boolean;
	gutterAtTop?: boolean;
	styleLockTheme?: boolean;
	styleLockQFSet?: boolean;
	autoHyphenation: boolean;
	hideSpellingErrors?: boolean;
	hideGrammaticalErrors?: boolean;
	hyphenationZoneTwips?: Twips;
	consecutiveHyphenLimit?: number;
	doNotHyphenateCaps?: boolean;
	kinsoku?: KinsokuSettings;
	characterSpacingControl?: PunctuationCompression;
	mathDisplayAlignment?: MathDisplayAlignment | false;
	footnoteNumFmt?: StNumberFormat;
	endnoteNumFmt?: StNumberFormat;
	endnotePosition?: 'sectEnd' | 'docEnd';
}
function parseSettingsFromRoot(root: XmlElement | null | undefined): SettingsInfo {
	if (!root) return { evenAndOddHeaders: false, autoHyphenation: false };
	const footnoteNumFmt = enumValue(
		isStNumberFormat,
		getW(first(first(root, 'footnotePr'), 'numFmt'), 'val'),
		'w:footnotePr/w:numFmt',
	);
	const endnoteNumFmt = enumValue(
		isStNumberFormat,
		getW(first(first(root, 'endnotePr'), 'numFmt'), 'val'),
		'w:endnotePr/w:numFmt',
	);
	const endnotePos = getW(first(first(root, 'endnotePr'), 'pos'), 'val');
	const endnotePosition =
		endnotePos === 'sectEnd' || endnotePos === 'docEnd' ? endnotePos : undefined;
	const kinsoku = parseKinsokuSettings(root);
	const characterSpacingControl = readPunctuationCompression(root);
	const mathDisplayAlignment = readMathDisplayAlignment(root);
	const hyphenationZoneTwips = parseTwips(getW(first(root, 'hyphenationZone'), 'val'));
	const consecutiveHyphenLimit = parseUnsignedInteger(
		getW(first(root, 'consecutiveHyphenLimit'), 'val'),
	);
	const doNotHyphenateCaps = onOffElement(first(root, 'doNotHyphenateCaps')) === true;
	return {
		...readCompatibilitySettings(first(root, 'compat')),
		...(kinsoku ? { kinsoku } : {}),
		...(characterSpacingControl ? { characterSpacingControl } : {}),
		...(mathDisplayAlignment === undefined ? {} : { mathDisplayAlignment }),
		evenAndOddHeaders: onOffElement(first(root, 'evenAndOddHeaders')) === true,
		...(onOffElement(first(root, 'gutterAtTop')) === true ? { gutterAtTop: true } : {}),
		...(onOffElement(first(root, 'styleLockTheme')) === true ? { styleLockTheme: true } : {}),
		...(onOffElement(first(root, 'styleLockQFSet')) === true ? { styleLockQFSet: true } : {}),
		autoHyphenation: onOffElement(first(root, 'autoHyphenation')) === true,
		hideSpellingErrors: onOffElement(first(root, 'hideSpellingErrors')) === true,
		hideGrammaticalErrors: onOffElement(first(root, 'hideGrammaticalErrors')) === true,
		...(hyphenationZoneTwips !== undefined ? { hyphenationZoneTwips } : {}),
		...(consecutiveHyphenLimit !== undefined ? { consecutiveHyphenLimit } : {}),
		...(doNotHyphenateCaps ? { doNotHyphenateCaps: true } : {}),
		...(footnoteNumFmt ? { footnoteNumFmt } : {}),
		...(endnoteNumFmt ? { endnoteNumFmt } : {}),
		...(endnotePosition ? { endnotePosition } : {}),
	};
}

function parseSettings(xml: string | undefined): SettingsInfo {
	if (!xml) return { evenAndOddHeaders: false, autoHyphenation: false };
	return parseSettingsFromRoot(parseReadOnly(xml).documentElement);
}

/** Parses the blocks of one header, footer or note, with its bookmarks at their characters. */
function parseStory(
	container: XmlElement,
	prefix: string,
	context: DrawingContext | undefined,
	sink: string[],
): Block[] {
	const blocks = withParseWarnings(sink, () =>
		parseBlocksFromContainer(container, prefix, context),
	);
	const starts = container.getElementsByTagNameNS('*', 'bookmarkStart');
	if (starts.length)
		resolveBookmarkAnchors(blocks, Array.from(starts), blockBookmarkTargets(blocks));
	return blocks;
}

function parseHeaderFooter(
	xml: string,
	path: string,
	context: DrawingContext | undefined,
	sink: string[],
): Block[] {
	const root = parseReadOnly(xml).documentElement;
	return parseStory(root, `${path.replace(/[^a-z0-9]+/gi, '')}-`, context, sink);
}

async function resolveSlots(
	zip: JSZip,
	relationships: Map<string, Relationship>,
	refs: RawHeaderFooterRef[],
	cache: Map<string, Block[]>,
	drawings: DrawingContext | undefined,
	sink: string[],
): Promise<HeaderFooterSlots | undefined> {
	if (!refs.length) return undefined;
	const slots: HeaderFooterSlots = {};
	for (const ref of refs) {
		const relationship = relationships.get(ref.rId);
		if (!relationship || relationship.mode === 'External') continue;
		const path = resolvePartPath(mainDocumentPart(zip), relationship.target);
		let blocks = cache.get(path);
		if (!blocks) {
			const xml = await readPart(zip, path);
			if (xml === undefined) continue;
			const context = await partContext(zip, path, drawings, xml);
			blocks = parseHeaderFooter(xml, path, context, sink);
			cache.set(path, blocks);
		}
		slots[ref.slot] = { blocks, partName: path };
	}
	return Object.keys(slots).length ? slots : undefined;
}

export interface DocumentPartsResult extends CompatibilitySettings {
	mathDisplayAlignment?: MathDisplayAlignment | false;
	sections: SectionProperties[];
	footnotes?: Note[];
	footnoteSeparators?: import('./model').DocumentModel['footnoteSeparators'];
	endnotes?: Note[];
	endnoteSeparators?: import('./model').DocumentModel['endnoteSeparators'];
	kinsoku?: KinsokuSettings;
	characterSpacingControl?: PunctuationCompression;
	footnoteNumFmt?: StNumberFormat;
	endnoteNumFmt?: StNumberFormat;
	endnotePosition?: 'sectEnd' | 'docEnd';
	evenAndOddHeaders?: boolean;
	gutterAtTop?: boolean;
	styleLockTheme?: boolean;
	styleLockQFSet?: boolean;
	autoHyphenation?: boolean;
	hideSpellingErrors?: boolean;
	hideGrammaticalErrors?: boolean;
	hyphenationZoneTwips?: Twips;
	consecutiveHyphenLimit?: number;
	doNotHyphenateCaps?: boolean;
	/** A header, footer or note may hold a `w:altChunk`. */
	altChunks: boolean;
	warnings: string[];
}

/** Pre-read package parts passed from `readPackage` to avoid redundant ZIP inflation and XML parsing. */
export interface PreloadedDocumentParts {
	relsXml?: string;
	settingsXml?: string;
	settingsRoot?: XmlElement | null;
}

/** Resolves sections (with header/footer content) and footnotes/endnotes for a loaded package. */
export async function parseDocumentParts(
	zip: JSZip,
	body: XmlElement,
	blocks: Block[],
	drawings?: DrawingContext,
	preloaded?: PreloadedDocumentParts,
): Promise<DocumentPartsResult> {
	const warnings: string[] = [];
	const raw = withParseWarnings(warnings, () => parseRawSections(body, blocks));
	const relsXml =
		preloaded && 'relsXml' in preloaded
			? preloaded.relsXml
			: await readPart(zip, documentRelationshipsPart(zip));
	const relationships = storyRelationships(relsXml, mainDocumentPart(zip));
	const settingsXml =
		preloaded && ('settingsRoot' in preloaded || 'settingsXml' in preloaded)
			? preloaded.settingsXml
			: await readPart(zip, documentPartPath(relationships, 'settings', 'word/settings.xml'));
	const settings = withParseWarnings(warnings, () =>
		preloaded && 'settingsRoot' in preloaded
			? parseSettingsFromRoot(preloaded.settingsRoot)
			: parseSettings(settingsXml),
	);
	const cache = new Map<string, Block[]>();
	// Pre-read all unique header/footer parts and footnotes/endnotes in parallel.
	const mainPart = mainDocumentPart(zip);
	const uniqueSlotPaths = new Set<string>();
	for (const { headerRefs, footerRefs } of raw) {
		for (const ref of [...headerRefs, ...footerRefs]) {
			const rel = relationships.get(ref.rId);
			if (!rel || rel.mode === 'External') continue;
			uniqueSlotPaths.add(resolvePartPath(mainPart, rel.target));
		}
	}
	const footnotesPath = documentPartPath(relationships, 'footnotes', 'word/footnotes.xml');
	const endnotesPath = documentPartPath(relationships, 'endnotes', 'word/endnotes.xml');
	const slotPathList = [...uniqueSlotPaths];
	const [slotReads, footnotesXml, endnotesXml] = await Promise.all([
		Promise.all(
			slotPathList.map(async (path) => {
				const xml = await readPart(zip, path);
				return { path, xml, context: await partContext(zip, path, drawings, xml) };
			}),
		),
		readPart(zip, footnotesPath),
		readPart(zip, endnotesPath),
	]);
	for (const { path, xml, context } of slotReads) {
		if (xml === undefined) continue;
		cache.set(path, parseHeaderFooter(xml, path, context, warnings));
	}
	const sections: SectionProperties[] = [];
	for (const { headerRefs, footerRefs, ...rest } of raw) {
		const headers = await resolveSlots(zip, relationships, headerRefs, cache, drawings, warnings);
		const footers = await resolveSlots(zip, relationships, footerRefs, cache, drawings, warnings);
		sections.push({ ...rest, ...(headers ? { headers } : {}), ...(footers ? { footers } : {}) });
	}
	const notesParser = async (path: string, xml: string) => {
		const context = await partContext(zip, path, drawings, xml);
		return (container: XmlElement, prefix: string) =>
			parseStory(container, prefix, context, warnings);
	};
	const footnotesParse = footnotesXml ? await notesParser(footnotesPath, footnotesXml) : undefined;
	const footnotes =
		footnotesXml && footnotesParse
			? parseNotesPart(footnotesXml, 'footnote', footnotesParse)
			: undefined;
	const footnoteSeparators =
		footnotesXml && footnotesParse
			? parseFootnoteSeparators(footnotesXml, footnotesParse)
			: undefined;
	const endnotesParse = endnotesXml ? await notesParser(endnotesPath, endnotesXml) : undefined;
	const endnotes =
		endnotesXml && endnotesParse
			? parseNotesPart(endnotesXml, 'endnote', endnotesParse)
			: undefined;
	const endnoteSeparators =
		endnotesXml && endnotesParse
			? parseFootnoteSeparators(endnotesXml, endnotesParse, 'endnote')
			: undefined;

	if (sections.some((section) => section.columns.count > 1))
		warnings.push(
			'Columns render in Print Layout and, for single-section documents, on the editing surface; column breaks balance approximately.',
		);
	const altChunks = [footnotesXml, endnotesXml, ...slotReads.map(({ xml }) => xml)].some((xml) =>
		xml?.includes('altChunk'),
	);
	const fields = fieldNotice([
		blocks,
		...cache.values(),
		...[...(footnotes ?? []), ...(endnotes ?? [])].map((note) => note.blocks),
	]);
	if (fields) warnings.push(fields);
	return {
		sections,
		altChunks,
		...(settings.compatibilityMode !== undefined
			? { compatibilityMode: settings.compatibilityMode }
			: {}),
		...(settings.enableOpenTypeFeatures !== undefined
			? { enableOpenTypeFeatures: settings.enableOpenTypeFeatures }
			: {}),
		...(settings.overrideTableStyleFontSizeAndJustification === undefined
			? {}
			: {
					overrideTableStyleFontSizeAndJustification:
						settings.overrideTableStyleFontSizeAndJustification,
				}),
		...(settings.doNotUseHtmlParagraphAutoSpacing
			? { doNotUseHtmlParagraphAutoSpacing: true }
			: {}),
		...(settings.doNotExpandShiftReturn ? { doNotExpandShiftReturn: true } : {}),
		...(settings.noLeading ? { noLeading: true } : {}),
		...(settings.adjustLineHeightInTable ? { adjustLineHeightInTable: true } : {}),
		...(settings.forgetLastTabAlignment ? { forgetLastTabAlignment: true } : {}),
		...(settings.splitPageBreakAndParagraphMark ? { splitPageBreakAndParagraphMark: true } : {}),
		...(settings.doNotBreakWrappedTables ? { doNotBreakWrappedTables: true } : {}),
		...(settings.useWord2013TrackBottomHyphenation !== undefined
			? { useWord2013TrackBottomHyphenation: settings.useWord2013TrackBottomHyphenation }
			: {}),
		...(settings.allowHyphenationAtTrackBottom !== undefined
			? { allowHyphenationAtTrackBottom: settings.allowHyphenationAtTrackBottom }
			: {}),
		...(settings.kinsoku ? { kinsoku: settings.kinsoku } : {}),
		...(settings.characterSpacingControl
			? { characterSpacingControl: settings.characterSpacingControl }
			: {}),
		...(settings.mathDisplayAlignment === undefined
			? {}
			: { mathDisplayAlignment: settings.mathDisplayAlignment }),
		...(footnotes ? { footnotes } : {}),
		...(footnoteSeparators ? { footnoteSeparators } : {}),
		...(endnotes ? { endnotes } : {}),
		...(endnoteSeparators?.separator ? { endnoteSeparators } : {}),
		...(settings.footnoteNumFmt ? { footnoteNumFmt: settings.footnoteNumFmt } : {}),
		...(settings.endnoteNumFmt ? { endnoteNumFmt: settings.endnoteNumFmt } : {}),
		...(settings.endnotePosition ? { endnotePosition: settings.endnotePosition } : {}),
		...(settings.evenAndOddHeaders ? { evenAndOddHeaders: true } : {}),
		...(settings.balanceSingleByteDoubleByteWidth
			? { balanceSingleByteDoubleByteWidth: true }
			: {}),
		...(settings.gutterAtTop ? { gutterAtTop: true } : {}),
		...(settings.styleLockTheme ? { styleLockTheme: true } : {}),
		...(settings.styleLockQFSet ? { styleLockQFSet: true } : {}),
		...(settings.autoHyphenation ? { autoHyphenation: true } : {}),
		...(settings.hideSpellingErrors ? { hideSpellingErrors: true } : {}),
		...(settings.hideGrammaticalErrors ? { hideGrammaticalErrors: true } : {}),
		...(settings.hyphenationZoneTwips !== undefined
			? { hyphenationZoneTwips: settings.hyphenationZoneTwips }
			: {}),
		...(settings.consecutiveHyphenLimit !== undefined
			? { consecutiveHyphenLimit: settings.consecutiveHyphenLimit }
			: {}),
		...(settings.doNotHyphenateCaps ? { doNotHyphenateCaps: true } : {}),
		warnings,
	};
}
