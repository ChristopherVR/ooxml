/**
 * Whether equation markup, as the parser's object form, is only a formula: math, the text of its
 * runs and how they look. For markup someone else sent (a collaborator), which is written into a
 * document as it is and must not bring a link that acts or name a part of the package.
 *
 * `docx/equation-content` answers the same for WordprocessingML, where a formula can hold more.
 *
 * @module math/plain-equation
 */

const names = (list: string): ReadonlySet<string> => new Set(list.split(' '));

/** What the prefixes below have to mean where the markup declares them itself. */
const NAMESPACES: Readonly<Record<string, readonly string[]>> = {
	m: [
		'http://schemas.openxmlformats.org/officeDocument/2006/math',
		'http://purl.oclc.org/ooxml/officeDocument/math',
	],
	a: [
		'http://schemas.openxmlformats.org/drawingml/2006/main',
		'http://purl.oclc.org/ooxml/drawingml/main',
	],
	a14: ['http://schemas.microsoft.com/office/drawing/2010/main'],
	w: [
		'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
		'http://purl.oclc.org/ooxml/wordprocessingml/main',
	],
	mc: ['http://schemas.openxmlformats.org/markup-compatibility/2006'],
};

/**
 * The look of a run (ECMA-376 Part 1, 21.1.2.3.9) and what its fills, lines and effects hold.
 * Without links, sounds, pictures and extensions: those act, or name another part.
 */
const DRAWING = names(
	'ln noFill solidFill gradFill pattFill grpFill effectLst highlight uLnTx uLn uFillTx uFill ' +
		'latin ea cs sym rtl gsLst gs lin path fillToRect tileRect fgClr bgClr prstDash custDash ds ' +
		'round bevel miter headEnd tailEnd blur glow innerShdw outerShdw prstShdw reflection softEdge ' +
		'srgbClr schemeClr sysClr prstClr hslClr scrgbClr tint shade comp inv gray alpha alphaOff ' +
		'alphaMod hue hueOff hueMod sat satOff satMod lum lumOff lumMod red redOff redMod green ' +
		'greenOff greenMod blue blueOff blueMod gamma invGamma',
);
/** The properties of a Word run (17.3.2.28), which a formula pasted from Word can keep. */
const WORD = names(
	'rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof ' +
		'snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd ' +
		'fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath',
);

type Place = 'formula' | 'choice' | 'fallback' | 'drawing' | 'word' | 'leaf';

/** The place inside the element `tag` found in `place`; `undefined` when it does not belong there. */
function inside(tag: string, place: Place): Place | undefined {
	const colon = tag.indexOf(':');
	const [prefix, name] = [tag.slice(0, Math.max(colon, 0)), tag.slice(colon + 1)];
	switch (place) {
		case 'formula':
			if (prefix === 'm' || tag === 'a14:m') return 'formula';
			if (tag === 'mc:AlternateContent') return 'choice';
			if (tag === 'a:rPr') return 'drawing';
			return tag === 'w:rPr' ? 'word' : undefined;
		case 'choice':
			if (tag === 'mc:Choice') return 'formula';
			return tag === 'mc:Fallback' ? 'fallback' : undefined;
		case 'fallback':
			if (tag === 'a:rPr') return 'drawing';
			return tag === 'a:r' ? 'fallback' : tag === 'a:t' ? 'leaf' : undefined;
		case 'drawing':
			return prefix === 'a' && DRAWING.has(name) ? 'drawing' : undefined;
		case 'word':
			return prefix === 'w' && WORD.has(name) ? 'leaf' : undefined;
		default:
			return undefined;
	}
}

/** Whether an attribute means the same in any document: none that names a relationship. */
function ownAttribute(name: string, value: unknown): boolean {
	if (typeof value === 'object') return false;
	const colon = name.indexOf(':');
	if (colon < 0) return true;
	const prefix = name.slice(0, colon);
	if (prefix === 'xmlns') {
		const local = name.slice(colon + 1);
		return !Object.hasOwn(NAMESPACES, local) || NAMESPACES[local]!.includes(String(value));
	}
	return prefix === 'xml' || prefix === 'm' || prefix === 'w';
}

export function isPlainEquation(markup: unknown): boolean {
	if (typeof markup !== 'object' || markup === null || Array.isArray(markup)) return false;
	const open: { node: unknown; place: Place }[] = [{ node: markup, place: 'formula' }];
	for (let next = open.pop(); next; next = open.pop()) {
		const { node, place } = next;
		if (typeof node !== 'object' || node === null) continue;
		if (Array.isArray(node)) {
			for (const item of node) open.push({ node: item, place });
			continue;
		}
		for (const [key, value] of Object.entries(node)) {
			if (key.startsWith('@_')) {
				if (!ownAttribute(key.slice(2), value)) return false;
			} else if (key === '#text') {
				if (typeof value === 'object') return false;
			} else {
				const child = inside(key, place);
				if (!child) return false;
				open.push({ node: value, place: child });
			}
		}
	}
	return true;
}
