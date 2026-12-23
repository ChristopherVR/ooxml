/** The markup of a deck in the conformance class, Strict or Transitional, of the deck it joins. */
import type JSZip from 'jszip';
import { ATTRIBUTE, mapStartTags, mapStrictPackageParts } from '../../../../opc/strict-markup';

const STRICT_PRESENTATION = 'http://purl.oclc.org/ooxml/presentationml/main';

const words = (text: string) => text.split(' ');
const table = (entries: readonly (readonly [elements: string, attributes: string])[]) =>
	new Map(
		entries.flatMap(([elements, attributes]) =>
			words(elements).map((element) => [element, new Set(words(attributes))] as const),
		),
	);

/** Attributes Strict writes as `50%` and Transitional in thousandths of a percent, `50000`. */
const THOUSANDTHS = table([
	['tint', 'val amt'],
	['shade alpha alphaOff alphaMod hueMod sat satOff satMod', 'val'],
	['red redOff redMod green greenOff greenMod blue blueOff blueMod', 'val'],
	['spcPct buSzPct tmPct lumOff lumMod', 'val'],
	['lum', 'val bright contrast'],
	['scrgbClr', 'r g b'],
	['hslClr hsl', 'sat lum'],
	['gs', 'pos'],
	['srcRect fillRect fillToRect tileRect', 'l t r b'],
	['tile outerShdw xfrm', 'sx sy'],
	['reflection', 'sx sy stA stPos endA endPos'],
	['alphaModFix', 'amt'],
	['alphaBiLevel biLevel', 'thresh'],
	['alphaRepl', 'a'],
	['relOff', 'tx ty'],
	['ds', 'd sp'],
	['miter', 'lim'],
	['normAutofit', 'fontScale lnSpcReduction'],
	['rPr defRPr endParaRPr', 'baseline'],
	['cTn', 'spd'],
	['cMediaNode', 'vol'],
	['by from to', 'x y'],
	[
		'prSet',
		'custScaleX custScaleY custLinFactX custLinFactY custLinFactNeighborX custLinFactNeighborY custRadScaleRad custRadScaleInc',
	],
]);
/** Chart attributes Strict writes as `50%` and Transitional as `50`. */
const WHOLE = table([
	[
		'gapWidth gapDepth overlap holeSize secondPieSize hPercent depthPercent lblOffset bubbleScale thickness',
		'val',
	],
]);

const PERCENT = /^[+-]?\d{1,9}(?:\.\d{1,9})?%$/;
const TAG_NAME = /^<(?:[^\s/>:]+:)?([^\s/>:]+)/;

/** The percentages of Strict markup in the numbers Transitional readers of every age know. */
export function decimalPercentages(xml: string): string {
	if (!/%["']/.test(xml)) return xml;
	return mapStartTags(xml, (tag) => {
		if (!tag.includes('%')) return tag;
		const name = TAG_NAME.exec(tag)?.[1] ?? '';
		const thousandths = THOUSANDTHS.get(name);
		const whole = WHOLE.get(name);
		if (!thousandths && !whole) return tag;
		return tag.replace(
			ATTRIBUTE,
			(
				attribute,
				before: string,
				key: string,
				equals: string,
				double?: string,
				single?: string,
			) => {
				const value = double ?? single ?? '';
				const factor = thousandths?.has(key) ? 1000 : whole?.has(key) ? 1 : 0;
				if (!factor || !PERCENT.test(value)) return attribute;
				return `${before}${key}${equals}"${Math.round(Number(value.slice(0, -1)) * factor)}"`;
			},
		);
	});
}

/**
 * Rewrites the parts of `zip` for a deck whose presentation part has the root namespace
 * `presentationNs`. Embedded documents are packages of their own and stay as they are.
 */
export async function matchConformance(
	zip: JSZip,
	presentationPath: string,
	presentationNs: string,
): Promise<void> {
	const toStrict = presentationNs === STRICT_PRESENTATION;
	await mapStrictPackageParts(zip, presentationPath, toStrict ? 'write' : 'read');
	if (toStrict) return;
	for (const file of Object.values(zip.files)) {
		if (file.dir || !/^ppt\/.*\.xml$/i.test(file.name)) continue;
		const source = await file.async('string');
		const changed = decimalPercentages(source);
		if (changed !== source) zip.file(file.name, changed);
	}
}
