// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import type {
	AbstractNumDefinition,
	NumberingCatalog,
	NumberingLevelDefinition,
	NumberingMarkerFormat,
	NumberingPictureBullet,
	NumDefinition,
	NumLevelOverride,
} from './numbering-model';
import { parseNumberingPictureBullets, type NumberingRelationships } from './numbering-picture';
import { children, elements, first, getW, named, parseReadOnly, type XmlElement } from './xml';
import { isStNumberFormat } from './generated/wml-simple-types';
import { enumValue } from './parse-diagnostics';
import { onOffElement, parseInteger, parseSignedTwips, parseTwips } from './simple-types';
import { signedTwips, twips } from './units';
import { parseTextScene3d } from './run-properties';
import { parseOpenTypeRunProperties, type NumberTypography } from './number-typography';

const integer = (value: string | undefined, fallback: number): number =>
	parseInteger(value) ?? fallback;
/**
 * Signed 32-bit range Word accepts for a list start (`w:start`, `w:startOverride`); the repo's
 * boundary tests pin 2147483647 as valid. Labels stay bounded at format time, see `letterLabel`.
 */
export const MIN_LIST_START = -2147483648;
export const MAX_LIST_START = 2147483647;
const clampStart = (value: number): number =>
	Math.min(Math.max(value, MIN_LIST_START), MAX_LIST_START);
/** Null-prototype map so ids such as `constructor` or `__proto__` are plain keys. */
const dictionary = <T>(): Record<string, T> => Object.create(null) as Record<string, T>;
/** The entry for `key` when it is an own property, so inherited names never resolve. */
const own = <T>(map: Record<string, T>, key: string): T | undefined =>
	Object.prototype.hasOwnProperty.call(map, key) ? map[key] : undefined;
const flag = (element: XmlElement | undefined): boolean => onOffElement(element) === true;
function byName(root: XmlElement, local: string): XmlElement[] {
	return Array.from(root.getElementsByTagName('*')).filter(
		(node): node is XmlElement => node.nodeType === 1 && named(node as XmlElement, local),
	);
}

function parseMarkerFormat(rPr: XmlElement | undefined): NumberingMarkerFormat | undefined {
	if (!rPr) return undefined;
	const format: NumberingMarkerFormat = {};
	const family = getW(first(rPr, 'rFonts'), 'ascii');
	if (family) format.fontFamily = family;
	const size = parseInteger(getW(first(rPr, 'sz'), 'val'));
	if (size !== undefined && size > 0) format.fontSizeHalfPoints = size;
	const bold = onOffElement(first(rPr, 'b'));
	const italic = onOffElement(first(rPr, 'i'));
	if (bold !== undefined) format.bold = bold;
	if (italic !== undefined) format.italic = italic;
	const color = getW(first(rPr, 'color'), 'val');
	if (color && /^[0-9a-f]{6}$/i.test(color)) format.color = `#${color.toLowerCase()}`;
	const u = getW(first(rPr, 'u'), 'val');
	if (first(rPr, 'u')) format.underline = u !== 'none';
	for (const [local, key] of [
		['strike', 'strike'],
		['dstrike', 'doubleStrike'],
		['caps', 'caps'],
	] as const) {
		const on = onOffElement(first(rPr, local));
		if (on !== undefined) format[key] = on;
	}
	const textScene = parseTextScene3d(rPr);
	if (textScene) format.textScene3d = textScene;
	// `w14:numSpacing` and `w14:numForm` of the level win over the paragraph's (measured, Word 16).
	const figures: NumberTypography = {};
	parseOpenTypeRunProperties(rPr, figures);
	if (figures.numSpacing) format.numSpacing = figures.numSpacing;
	if (figures.numForm) format.numForm = figures.numForm;
	return Object.keys(format).length ? format : undefined;
}

const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

/**
 * A level's `w:numFmt`. Word writes a `custom` format (MS-DOCX 2.4) inside `mc:AlternateContent`:
 * the `w14` choice holds it and the fallback a `decimal` format, so the choice is read first.
 */
function numberFormatElement(lvl: XmlElement): XmlElement | undefined {
	const direct = first(lvl, 'numFmt');
	if (direct) return direct;
	for (const content of elements(lvl)) {
		if (content.namespaceURI !== MC_NS || content.localName !== 'AlternateContent') continue;
		for (const branch of elements(content)) {
			const format = branch.namespaceURI === MC_NS ? first(branch, 'numFmt') : undefined;
			if (format) return format;
		}
	}
	return undefined;
}

export function parseNumberingLevel(lvl: XmlElement): NumberingLevelDefinition {
	const level = integer(getW(lvl, 'ilvl'), 0);
	const start = clampStart(integer(getW(first(lvl, 'start'), 'val'), 1));
	const formatElement = numberFormatElement(lvl);
	const numFmt = enumValue(isStNumberFormat, getW(formatElement, 'val'), 'w:numFmt') ?? 'decimal';
	const customFormat = numFmt === 'custom' ? getW(formatElement, 'format') : undefined;
	const lvlText = getW(first(lvl, 'lvlText'), 'val') ?? '';
	const jc = getW(first(lvl, 'lvlJc'), 'val');
	const ind = first(first(lvl, 'pPr'), 'ind');
	const suffRaw = getW(first(lvl, 'suff'), 'val');
	const result: NumberingLevelDefinition = { level, start, numFmt, lvlText };
	if (customFormat !== undefined) result.numFmtFormat = customFormat;
	if (!first(lvl, 'start')) result.startWasOmitted = true;
	const paragraphStyleId = getW(first(lvl, 'pStyle'), 'val');
	if (paragraphStyleId) result.paragraphStyleId = paragraphStyleId;
	if (jc === 'left' || jc === 'center' || jc === 'right') result.lvlJc = jc;
	const left = getW(ind, 'left') ?? getW(ind, 'start');
	if (left !== undefined) result.indentLeftTwips = parseSignedTwips(left) ?? signedTwips(0);
	const hanging = getW(ind, 'hanging');
	if (hanging !== undefined) result.hangingTwips = parseTwips(hanging) ?? twips(0);
	const firstLine = getW(ind, 'firstLine');
	if (firstLine !== undefined) result.firstLineTwips = parseTwips(firstLine) ?? twips(0);
	const tabs = first(first(lvl, 'pPr'), 'tabs');
	const tab = tabs
		? children(tabs, 'tab').find((stop) => getW(stop, 'val') !== 'clear')
		: undefined;
	const tabPos = tab ? parseTwips(getW(tab, 'pos')) : undefined;
	if (tabPos !== undefined) result.tabStopTwips = tabPos;
	const legacy = first(lvl, 'legacy');
	if (legacy) {
		const indent = parseTwips(getW(legacy, 'legacyIndent'));
		const space = parseTwips(getW(legacy, 'legacySpace'));
		result.legacy = {
			...(['1', 'true', 'on'].includes(getW(legacy, 'legacy') ?? '')
				? { enabled: true as const }
				: {}),
			...(indent !== undefined ? { indentTwips: indent } : {}),
			...(space !== undefined ? { spaceTwips: space } : {}),
		};
	}
	if (flag(first(lvl, 'isLgl'))) result.isLgl = true;
	const restart = getW(first(lvl, 'lvlRestart'), 'val');
	if (restart !== undefined) result.lvlRestart = integer(restart, 0);
	const pictureBulletId = getW(first(lvl, 'lvlPicBulletId'), 'val');
	if (pictureBulletId !== undefined) result.pictureBulletId = pictureBulletId;
	const marker = parseMarkerFormat(first(lvl, 'rPr'));
	if (marker) result.markerFormat = marker;
	result.suffix = suffRaw === 'space' ? 'space' : suffRaw === 'nothing' ? 'none' : 'tab';
	return result;
}

function parseAbstractNum(element: XmlElement): AbstractNumDefinition | undefined {
	const id = getW(element, 'abstractNumId');
	if (!id) return undefined;
	const levels: Record<number, NumberingLevelDefinition> = dictionary();
	for (const lvl of children(element, 'lvl')) {
		const parsed = parseNumberingLevel(lvl);
		levels[parsed.level] = parsed;
	}
	const name = getW(first(element, 'name'), 'val');
	const numStyleLink = getW(first(element, 'numStyleLink'), 'val');
	const styleLink = getW(first(element, 'styleLink'), 'val');
	const singleLevel = getW(first(element, 'multiLevelType'), 'val') === 'singleLevel';
	return {
		id,
		...(name ? { name } : {}),
		levels,
		...(singleLevel ? { singleLevel: true as const } : {}),
		...(numStyleLink ? { numStyleLink } : {}),
		...(styleLink ? { styleLink } : {}),
	};
}

function parseNum(element: XmlElement): NumDefinition | undefined {
	const id = getW(element, 'numId');
	if (!id) return undefined;
	const abstractNumId = getW(first(element, 'abstractNumId'), 'val') ?? '';
	const levelOverrides: Record<number, NumLevelOverride> = dictionary();
	for (const override of children(element, 'lvlOverride')) {
		const level = integer(getW(override, 'ilvl'), 0);
		const entry: NumLevelOverride = {};
		const startOverride = getW(first(override, 'startOverride'), 'val');
		if (startOverride !== undefined) entry.startOverride = clampStart(integer(startOverride, 1));
		const lvl = first(override, 'lvl');
		if (lvl) entry.lvl = parseNumberingLevel(lvl);
		if (Object.keys(entry).length) levelOverrides[level] = entry;
	}
	return {
		id,
		abstractNumId,
		...(Object.keys(levelOverrides).length ? { levelOverrides } : {}),
	};
}

/** Parses `word/numbering.xml` into a read-only catalog; editing existing entries is not supported. */
export function parseNumberingCatalog(
	xml: string,
	relationships?: NumberingRelationships,
): NumberingCatalog {
	const document = parseReadOnly(xml);
	const root = document.documentElement;
	const abstractNums = dictionary<AbstractNumDefinition>();
	const warnings: string[] = [];
	for (const element of byName(root, 'abstractNum')) {
		const parsed = parseAbstractNum(element);
		if (!parsed) continue;
		abstractNums[parsed.id] = parsed;
	}
	const pictureBullets: Record<string, NumberingPictureBullet> = parseNumberingPictureBullets(
		root,
		relationships,
	);
	for (const element of byName(root, 'abstractNum'))
		for (const ref of byName(element, 'lvlPicBulletId')) {
			const id = getW(ref, 'val');
			if (id !== undefined && !own(pictureBullets, id))
				warnings.push(
					`Numbering definition abstractNum ${getW(element, 'abstractNumId')} uses picture bullet ${id}, whose image could not be resolved; the level falls back to its bullet glyph.`,
				);
		}
	const nums = dictionary<NumDefinition>();
	for (const element of byName(root, 'num')) {
		const parsed = parseNum(element);
		if (parsed) nums[parsed.id] = parsed;
	}
	return {
		abstractNums,
		nums,
		...(Object.keys(pictureBullets).length ? { pictureBullets } : {}),
		warnings: [...new Set(warnings)],
	};
}

/**
 * The definition whose levels list `abstractNumId` draws: itself, or for a `w:numStyleLink`
 * definition the list of the numbering style it links to (ECMA-376 17.9.21), followed through at
 * most eight links. The counters stay with `abstractNumId` itself, as Word keeps them.
 */
export function levelSource(
	catalog: NumberingCatalog,
	abstractNumId: string,
): AbstractNumDefinition | undefined {
	let abstract = own(catalog.abstractNums, abstractNumId);
	for (let hop = 0; hop < 8 && abstract?.linkedNumId !== undefined; hop++) {
		const next = own(catalog.nums, abstract.linkedNumId)?.abstractNumId;
		const target = next === undefined ? undefined : own(catalog.abstractNums, next);
		if (!target || target === abstract) break;
		abstract = target;
	}
	return abstract;
}

/** Resolves the effective level definition for a `numId`, applying any `lvlOverride`. */
export function resolveNumberingLevel(
	catalog: NumberingCatalog,
	numId: string,
	level: number,
): NumberingLevelDefinition | undefined {
	const num = own(catalog.nums, numId);
	if (!num) return undefined;
	const override = num.levelOverrides?.[level];
	const sourceAbstract = levelSource(catalog, num.abstractNumId)?.levels[level];
	// An omitted abstract start displays zero in Word; keep raw parser provenance unchanged.
	const abstract =
		sourceAbstract?.startWasOmitted && sourceAbstract.start === 1
			? { ...sourceAbstract, start: 0 }
			: sourceAbstract;
	let base = override?.lvl ?? abstract;
	if (!base) return undefined;
	if (override?.lvl) {
		// Word ignores lvlRestart in a level override (MS-OI29500 17.9.10).
		// Retain the source definition in the catalog, but resolve the abstract policy.
		const { lvlRestart: _ignored, ...properties } = base;
		base = {
			...properties,
			...(abstract?.lvlRestart !== undefined ? { lvlRestart: abstract.lvlRestart } : {}),
		};
	}
	let start = override?.startOverride ?? base.start;
	if (override?.lvl) {
		// Native Word 16.0.20430 gives an explicit full-level start precedence over
		// startOverride. A missing full-level start leaves startOverride effective.
		if (abstract?.lvlRestart === 0 && override.startOverride === undefined) start = abstract.start;
		else if (!override.lvl.startWasOmitted || override.lvl.start !== 1) start = override.lvl.start;
		else start = override.startOverride ?? 0;
	}
	return start !== base.start ? { ...base, start } : base;
}
