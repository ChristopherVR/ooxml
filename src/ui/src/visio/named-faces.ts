/**
 * Fonts that Windows lists under the name of one of their styles, as Visio saves them: `Gill Sans
 * Ultra Bold`, `Bahnschrift Light Condensed`. A browser groups such styles in one family and finds
 * most of these names only as the full name of a face, which is what `local()` in `@font-face`
 * asks for. So the drawing's family is followed by a face of our own that names it. The letters then
 * have the widths they have in Windows, and the lines break as in Visio.
 */

/** Words that name a weight or a width. Only names with one of them, after a first word, get a face. */
const STYLE_WORD =
	/ (?:thin|light|book|medium|demi|semi\w*|bold|heavy|black|ultra|extra|ext|poster|narrow|cond\w*|compressed)\b/iu;
/** The name goes into a style sheet, so it may hold nothing that ends a string there. */
const PLAIN_NAME = /^[\p{L}\p{N}][\p{L}\p{N} .&_-]{0,62}$/u;
const MAX_FACES = 256;

/**
 * Fonts that Windows or Office brings, with their width in percent of a font that nearly every
 * device has, in regular and in bold (measured on Windows 11 with Office). A reader without such a
 * font gets that common one in this width, so the text takes about the room it was given and breaks
 * about where it does in Visio. Other fonts are drawn in Calibri, as in Visio. A `-` is a font with
 * Western letters only.
 */
const WIDTHS: readonly (readonly [common: readonly string[], widths: string])[] = [
	[
		['Arial', 'Arimo', 'Liberation Sans', 'Helvetica', 'Roboto'],
		'calibri 90 87,calibri light 89 84,segoe ui 98 99,segoe ui light 94 88,' +
			'segoe ui semilight 96 90,segoe ui semibold 101 95,segoe ui black 110 103,' +
			'comic sans ms 106 104,ms pgothic 94 92,ms ui gothic 94 92,yu gothic ui 98 95,' +
			'arial black 122 115,arial narrow 82 82,arial rounded mt bold 108 101-,tahoma 99 106,' +
			'verdana 113 119,trebuchet ms 100 99,century gothic 107 101,franklin gothic book 94 89,' +
			'franklin gothic medium 98 92,franklin gothic demi 98 92,franklin gothic heavy 104 98,' +
			'franklin gothic medium cond 81 76,franklin gothic demi cond 84 79,bahnschrift 99 94,' +
			'bahnschrift condensed 86 81,berlin sans fb 92 98-,britannic bold 100 94-,agency fb 70 72-,' +
			'bauhaus 93 99 93-,candara 94 89,corbel 91 90,gill sans mt 93 99-,' +
			'gill sans mt condensed 67 63-,gill sans ultra bold 140 132-,tw cen mt 90 88-,' +
			'tw cen mt condensed 66 73-,lucida sans 109 109-,lucida sans unicode 109 103,' +
			'eras medium itc 99 93-,impact 89 84,haettenschweiler 69 65,' +
			'copperplate gothic light 124 117-,copperplate gothic bold 128 120-,kristen itc 110 103-,' +
			'bradley hand itc 93 88-,segoe print 116 109,segoe script 121 114,' +
			'microsoft sans serif 100 94',
	],
	[
		['Times New Roman', 'Tinos', 'Liberation Serif', 'Times'],
		'cambria 104 106,georgia 108 119,garamond 97 98,book antiqua 109 106,' +
			'palatino linotype 108 105,bookman old style 120 122,century 113 107,' +
			'century schoolbook 113 120,constantia 105 107,baskerville old face 99 94-,' +
			'bell mt 101 103-,bodoni mt 102 95-,bodoni mt black 125 119-,bodoni mt condensed 68 76-,' +
			'bodoni mt poster compressed 58 55-,bernard mt condensed 93 88-,broadway 129 123-,' +
			'algerian 128 121-,calisto mt 105 102-,cooper black 124 118-,elephant 123 117-,' +
			'rockwell 112 113-,rockwell condensed 80 92-,rockwell extra bold 144 136-,perpetua 90 98-,' +
			'sylfaen 103 98,castellar 153 145-,high tower text 103 98-,blackadder itc 80 76-,' +
			'brush script mt 81 76-',
	],
	[
		['Courier New', 'Cousine', 'Liberation Mono', 'Courier'],
		'consolas 92 92,lucida console 100 103,lucida sans typewriter 100 100-,' +
			'cascadia mono 98 98,ocr a extended 101 101-',
	],
];
const STAND_INS = new Map<
	string,
	readonly [common: readonly string[], widths: readonly string[], letters: string]
>();
/**
 * The characters a stand-in is for: those its font has. Where the font is there, the others come from
 * Calibri, as in Visio, and not from the stand-in.
 */
const WESTERN = 'U+0-AE,U+B0-B6,U+B8-FF,U+2013-2026,U+20AC,U+2122';
const EUROPEAN = 'U+0-17F,U+370-491,U+2010-2044,U+20AC,U+2122';
for (const [common, widths] of WIDTHS)
	for (const [, name, regular, bold, western] of widths.matchAll(/([^,]+) (\d+) (\d+)(-?)/gu))
		STAND_INS.set(name!, [common, [regular!, bold!], western ? WESTERN : EUROPEAN]);

interface NamedFace {
	/** The family the face is painted with, behind the drawing's own. */
	family: string;
	source: string;
	descriptors: { weight?: string; stretch?: string; sizeAdjust?: string; unicodeRange?: string };
	/** The browser finds the name, but draws it with the wrong width. */
	first?: boolean;
}

/** Bahnschrift is one variable font: `local()` finds it whole, and the face says which part of it. */
function variablePart(family: string): NamedFace['descriptors'] | undefined {
	const [, weight = '', width = ''] =
		/^Bahnschrift(?: (SemiLight|Light|SemiBold|Bold))?(?: (SemiCond\w*|Cond\w*))?$/iu.exec(
			family,
		) ?? [];
	if (!weight && !width) return undefined;
	const weights: Record<string, string> = { light: '300', semilight: '350', semibold: '600' };
	return {
		weight: weight ? (weights[weight.toLowerCase()] ?? '700') : '400',
		stretch: !width ? '100%' : /^semi/iu.test(width) ? '87.5%' : '75%',
	};
}

/** The face for a family that is named after one of its styles; undefined for any other. */
export function namedFace(family: string): NamedFace | undefined {
	const name = family.trim();
	if (!PLAIN_NAME.test(name) || !STYLE_WORD.test(name)) return undefined;
	const part = variablePart(name);
	return {
		family: `${name} (face)`,
		source: `local("${part ? 'Bahnschrift' : name}")`,
		descriptors: part ?? {},
		...(part ? { first: true } : {}),
	};
}

/**
 * A common font in the width of `family`, regular and bold, for a reader who does not have it. The
 * plain names after the bold ones are for WebKit: its `local()` finds a family, not the name of its
 * bold face, and takes the bold of that family by itself.
 */
export function standInFaces(family: string): NamedFace[] {
	const name = family.trim();
	const [common, widths, unicodeRange = ''] = STAND_INS.get(name.toLowerCase()) ?? [];
	return (widths ?? []).map((width, bold) => ({
		family: `${name} (like)`,
		source: [...(bold ? common!.map((font) => `${font} Bold`) : []), ...common!]
			.map((font) => `local("${font}")`)
			.join(', '),
		descriptors: { weight: bold ? 'bold' : 'normal', sizeAdjust: `${width}%`, unicodeRange },
	}));
}

const registered = new Set<string>();

/** Adds faces of one family to the page once, so that the canvas text is measured with has them too. */
function register(faces: readonly NamedFace[]): void {
	const family = faces[0]?.family;
	if (
		!family ||
		registered.has(family) ||
		registered.size >= MAX_FACES ||
		typeof FontFace === 'undefined' ||
		typeof document === 'undefined'
	)
		return;
	registered.add(family);
	for (const { source, descriptors } of faces)
		document.fonts?.add?.(new FontFace(family, source, descriptors));
}

/**
 * The family to paint `family` with where the browser does not find it by name. A local face is
 * there at once, also in a shadow root; one that is not installed fails, and the next is taken.
 */
export function useNamedFace(family: string): NamedFace | undefined {
	const face = namedFace(family);
	if (face) register([face]);
	return face;
}

/** The family to paint `family` with where the reader does not have it, nor a free copy of it. */
export function useStandIn(family: string): string | undefined {
	const faces = standInFaces(family);
	register(faces);
	return faces[0]?.family;
}

/** The `@font-face` rules of the faces that `families`, painted font lists, use: for a picture on its own. */
export function namedFaceRules(families: Iterable<string>): string {
	const rules = new Set<string>();
	for (const list of families)
		for (const [, name, kind] of list.matchAll(/"([^"]+) \((face|like)\)"/gu)) {
			const face = kind === 'face' ? namedFace(name!) : undefined;
			for (const { family, source, descriptors } of face ? [face] : standInFaces(name!)) {
				const { weight, stretch, sizeAdjust, unicodeRange } = descriptors;
				rules.add(
					`@font-face{font-family:"${family}";src:${source}${weight ? `;font-weight:${weight}` : ''}${stretch ? `;font-stretch:${stretch}` : ''}${sizeAdjust ? `;size-adjust:${sizeAdjust};unicode-range:${unicodeRange}` : ''}}`,
				);
			}
		}
	return [...rules].join('');
}
