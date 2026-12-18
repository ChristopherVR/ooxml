// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import { keptAlternates } from './alternate-text';
import { writeRuby } from './ruby';
import { orderChildren, RPR_ORDER } from './element-order';
import { writeLigatures } from './ligatures';
import { writeNumberTypography } from './number-typography';
import { TEXT_EFFECT_KEYS, writeTextEffects } from './text-effects';
import type { ParagraphStyleCatalog, TextRun } from './model';
import {
	children,
	first,
	importElement,
	makeW,
	type XmlDocument,
	type XmlElement,
	WORD_NS,
} from './xml';
import { writeBorderSide } from './table-defaults';
import { setExtendedRunProperties } from './write-run-extra';
import { fractionToThemeByte } from './theme-color';
import { THEME_FONT_ATTRIBUTES } from './theme-model';
import { createImageRun } from './write-drawing';
import type { RelationshipAllocator } from './relationship-allocator';
import { writeRunFormatRevision } from './write-revisions';
import { parseRunPropertiesSnapshot } from './restore-run-format';
import { parseDirectRunProperties, runPropertyChanged } from './run-properties';
import { writeFieldFlags } from './field-flags';
import { writeFormFieldData } from './form-fields';
import { isLiteralSoftHyphen } from './literal-soft-hyphens';
import {
	NON_BREAKING_HYPHEN,
	SOFT_HYPHEN,
	specialCharacterElement,
	symbolCharacter,
	symbolsByCharacter,
} from './special-characters';

function setAttribute(element: XmlElement, local: string, value: string): void {
	element.setAttributeNS(WORD_NS, `w:${local}`, value);
}
function removeChildren(element: XmlElement, local: string): void {
	for (const child of children(element, local)) element.removeChild(child);
}
/** Writes a toggle property: on, explicitly off (`w:val="0"`, which cancels a style), or absent. */
export function setToggle(
	doc: XmlDocument,
	props: XmlElement,
	local: string,
	value: boolean | undefined,
): void {
	removeChildren(props, local);
	if (value === undefined) return;
	const element = makeW(doc, local);
	if (!value) setAttribute(element, 'val', '0');
	props.appendChild(element);
}

function setBooleanAttribute(
	doc: XmlDocument,
	props: XmlElement,
	local: string,
	value: boolean | undefined,
): void {
	let element = first(props, local);
	if (value === undefined) {
		removeChildren(props, local);
		return;
	}
	if (!element) {
		element = makeW(doc, local);
		props.appendChild(element);
	}
	setAttribute(element, 'val', value ? '1' : '0');
}

function setLanguageAttribute(
	doc: XmlDocument,
	props: XmlElement,
	attribute: 'val' | 'eastAsia' | 'bidi',
	value: string | undefined,
): void {
	let language = first(props, 'lang');
	if (value === undefined || value === '') {
		if (!language) return;
		language.removeAttributeNS(WORD_NS, attribute);
	} else {
		if (!language) {
			language = makeW(doc, 'lang');
			props.appendChild(language);
		}
		setAttribute(language, attribute, value);
	}
	if (language && !language.attributes.length && !language.childNodes.length)
		props.removeChild(language);
}

export function setRunProperties(
	doc: XmlDocument,
	runNode: XmlElement,
	run: TextRun,
	base?: TextRun,
	updateRevision = true,
): void {
	let props = first(runNode, 'rPr');
	const changed = (key: keyof TextRun): boolean => runPropertyChanged(run, base, key);
	if (
		!props &&
		(run.formatRevision?.kind === 'formatChange' ||
			run.revision?.kind === 'formatChange' ||
			[
				run.bold,
				run.italic,
				run.underline,
				run.strike,
				run.caps,
				run.smallCaps,
				run.doubleStrike,
				run.outline,
				run.shadow,
				run.emboss,
				run.imprint,
				run.vanish,
				run.noProof,
			].some((value) => value !== undefined) ||
			run.highlight ||
			run.verticalAlign ||
			run.language !== undefined ||
			run.eastAsiaLanguage !== undefined ||
			run.bidiLanguage !== undefined ||
			run.rtl !== undefined ||
			run.fontSize ||
			run.fontFamily ||
			run.fontFamilyHAnsi ||
			run.fontFamilyEastAsia ||
			run.fontHint ||
			run.fontFamilyComplexScript ||
			run.fontSizeComplexScript !== undefined ||
			run.boldComplexScript !== undefined ||
			run.italicComplexScript !== undefined ||
			run.forceComplexScript !== undefined ||
			run.color ||
			run.colorTheme ||
			run.style ||
			run.caps ||
			run.smallCaps ||
			run.doubleStrike ||
			run.vanish ||
			run.underlineStyle ||
			run.characterSpacingTwips !== undefined ||
			run.textScalePercent !== undefined ||
			run.fitText !== undefined ||
			run.emphasis !== undefined ||
			run.eastAsianLayout !== undefined ||
			run.ligatures !== undefined ||
			run.numSpacing !== undefined ||
			run.numForm !== undefined ||
			TEXT_EFFECT_KEYS.some((key) => run[key] !== undefined) ||
			run.kerningHalfPoints !== undefined ||
			run.positionHalfPoints !== undefined ||
			run.textBorder ||
			run.shadingFill ||
			run.shadingThemeFill ||
			run.fontTheme)
	) {
		props = makeW(doc, 'rPr');
		runNode.insertBefore(props, runNode.firstChild);
	}
	if (!props) return;
	if (updateRevision) writeRunFormatRevision(doc, props, run.formatRevision ?? run.revision);
	if (changed('bold')) setToggle(doc, props, 'b', run.bold);
	if (changed('italic')) setToggle(doc, props, 'i', run.italic);
	if (changed('boldComplexScript')) setToggle(doc, props, 'bCs', run.boldComplexScript);
	if (changed('italicComplexScript')) setToggle(doc, props, 'iCs', run.italicComplexScript);
	if (changed('forceComplexScript')) setToggle(doc, props, 'cs', run.forceComplexScript);
	if (changed('fontSizeComplexScript')) {
		removeChildren(props, 'szCs');
		if (run.fontSizeComplexScript !== undefined) {
			const size = makeW(doc, 'szCs');
			setAttribute(size, 'val', String(Math.round(run.fontSizeComplexScript * 2)));
			props.appendChild(size);
		}
	}
	if (changed('strike')) {
		setToggle(doc, props, 'strike', run.strike);
		// Single and double strikethrough are exclusive in Word's UI.
		if (run.strike && !run.doubleStrike) removeChildren(props, 'dstrike');
	}
	if (changed('noProof')) setToggle(doc, props, 'noProof', run.noProof);
	if (
		changed('underline') ||
		changed('underlineStyle') ||
		changed('underlineColor') ||
		changed('underlineColorTheme')
	) {
		removeChildren(props, 'u');
		if (run.underline === false) {
			const none = makeW(doc, 'u');
			setAttribute(none, 'val', 'none');
			props.appendChild(none);
		} else if (run.underline) {
			const underline = makeW(doc, 'u');
			setAttribute(underline, 'val', run.underlineStyle ?? 'single');
			if (run.underlineColor)
				setAttribute(underline, 'color', run.underlineColor.replace(/^#/, ''));
			const theme = run.underlineColorTheme;
			if (theme) {
				if (!run.underlineColor) setAttribute(underline, 'color', 'auto');
				setAttribute(underline, 'themeColor', theme.token);
				if (theme.tint !== undefined)
					setAttribute(underline, 'themeTint', fractionToThemeByte(theme.tint));
				if (theme.shade !== undefined)
					setAttribute(underline, 'themeShade', fractionToThemeByte(theme.shade));
			}
			props.appendChild(underline);
		}
	}
	if (changed('highlight')) {
		removeChildren(props, 'highlight');
		if (run.highlight) {
			const highlight = makeW(doc, 'highlight');
			setAttribute(highlight, 'val', run.highlight);
			props.appendChild(highlight);
		}
	}
	if (changed('verticalAlign')) {
		removeChildren(props, 'vertAlign');
		if (run.verticalAlign) {
			const verticalAlign = makeW(doc, 'vertAlign');
			setAttribute(verticalAlign, 'val', run.verticalAlign);
			props.appendChild(verticalAlign);
		}
	}
	if (changed('language')) setLanguageAttribute(doc, props, 'val', run.language);
	if (changed('eastAsiaLanguage'))
		setLanguageAttribute(doc, props, 'eastAsia', run.eastAsiaLanguage);
	if (changed('bidiLanguage')) setLanguageAttribute(doc, props, 'bidi', run.bidiLanguage);
	if (changed('rtl')) setBooleanAttribute(doc, props, 'rtl', run.rtl);
	if (changed('fontSize')) {
		removeChildren(props, 'sz');
		if (run.fontSize !== undefined) {
			const size = makeW(doc, 'sz');
			setAttribute(size, 'val', String(Math.round(run.fontSize * 2)));
			props.appendChild(size);
		}
	}
	if (
		changed('fontFamily') ||
		changed('fontFamilyHAnsi') ||
		changed('fontTheme') ||
		changed('fontFamilyEastAsia') ||
		changed('fontFamilyComplexScript') ||
		changed('fontHint')
	) {
		removeChildren(props, 'rFonts');
		if (
			run.fontFamily ||
			run.fontTheme ||
			run.fontFamilyEastAsia ||
			run.fontFamilyComplexScript ||
			run.fontHint
		) {
			const fonts = makeW(doc, 'rFonts');
			if (run.fontFamily) {
				setAttribute(fonts, 'ascii', run.fontFamily);
				setAttribute(fonts, 'hAnsi', run.fontFamilyHAnsi ?? run.fontFamily);
			}
			if (run.fontFamilyEastAsia) setAttribute(fonts, 'eastAsia', run.fontFamilyEastAsia);
			if (run.fontFamilyComplexScript) setAttribute(fonts, 'cs', run.fontFamilyComplexScript);
			if (run.fontHint) setAttribute(fonts, 'hint', run.fontHint);
			for (const script of ['ascii', 'hAnsi', 'eastAsia', 'cs'] as const) {
				const ref = run.fontTheme?.[script];
				const [attribute, suffix] = THEME_FONT_ATTRIBUTES[script];
				if (ref) {
					const name = ref === 'major' || ref === 'minor' ? `${ref}${suffix}` : ref;
					setAttribute(fonts, attribute, name);
				}
			}
			props.appendChild(fonts);
		}
	}
	if (changed('color') || changed('colorTheme')) {
		removeChildren(props, 'color');
		// `w:color/@w:val` must be RRGGBB or `auto`; anything else (e.g. a CSS rgb()) is not written.
		const hex = run.color && /^#?([0-9a-f]{6})$/i.exec(run.color)?.[1];
		if (hex || run.color === 'auto' || run.colorTheme) {
			const color = makeW(doc, 'color');
			setAttribute(color, 'val', hex || 'auto');
			if (run.colorTheme) {
				setAttribute(color, 'themeColor', run.colorTheme.token);
				if (run.colorTheme.tint !== undefined)
					setAttribute(color, 'themeTint', fractionToThemeByte(run.colorTheme.tint));
				if (run.colorTheme.shade !== undefined)
					setAttribute(color, 'themeShade', fractionToThemeByte(run.colorTheme.shade));
			}
			props.appendChild(color);
		}
	}
	if (changed('textBorder')) {
		removeChildren(props, 'bdr');
		if (run.textBorder) {
			const edge = makeW(doc, 'bdr');
			writeBorderSide(edge, run.textBorder);
			props.appendChild(edge);
		}
	}
	setExtendedRunProperties(doc, props, run, base);
	orderChildren(props, RPR_ORDER);
	// w14:* run properties (MS-DOCX CT_RPr) come after the ECMA-376 w:* sequence.
	if (changed('ligatures')) writeLigatures(doc, props, run.ligatures);
	writeNumberTypography(doc, props, run, changed);
	writeTextEffects(doc, props, run, changed);
	if (!props.childNodes.length && !props.attributes.length) runNode.removeChild(props);
}

/** A run's text as ordinary stretches and the single characters Word stores as elements. */
function textPieces(run: TextRun): { text: string; special?: true }[] {
	const symbol = run.symbol && symbolCharacter(run.symbol.char, run.symbol.font);
	// A run Word wrote with different symbols: each symbol's character is written back as its own.
	const symbols = !run.symbol ? symbolsByCharacter(run.symbols) : undefined;
	const special = new Set([
		'\n',
		'\t',
		SOFT_HYPHEN,
		NON_BREAKING_HYPHEN,
		...(symbol ? [symbol] : []),
		...(symbols?.keys() ?? []),
	]);
	const pieces: { text: string; special?: true }[] = [];
	let text = '';
	let softHyphen = 0;
	for (const character of run.text) {
		const literal = character === SOFT_HYPHEN && isLiteralSoftHyphen(run, softHyphen++);
		if (literal || !special.has(character)) {
			text += character;
			continue;
		}
		if (text) pieces.push({ text });
		pieces.push({ text: character, special: true });
		text = '';
	}
	if (text) pieces.push({ text });
	return pieces;
}

export function createRun(
	doc: XmlDocument,
	run: TextRun,
	base?: TextRun,
	old?: XmlElement,
	allocator?: RelationshipAllocator,
	styles?: ParagraphStyleCatalog,
): XmlElement {
	const node = run.image
		? createImageRun(doc, run.image, base?.image, old, allocator, styles)
		: (old ?? makeW(doc, 'r'));
	if (!old || run.revisionSessionId !== base?.revisionSessionId) {
		if (run.revisionSessionId) setAttribute(node, 'rsidR', run.revisionSessionId);
		else node.removeAttributeNS(WORD_NS, 'rsidR');
	}
	if (!old || run.formattingSessionId !== base?.formattingSessionId) {
		if (run.formattingSessionId) setAttribute(node, 'rsidRPr', run.formattingSessionId);
		else node.removeAttributeNS(WORD_NS, 'rsidRPr');
	}
	writeRunPropertiesOf(doc, node, run, base, old);
	if (run.image) return node;
	return writeRunContent(doc, node, run, old);
}

/**
 * Writes the `w:rPr` of `run` into `node`: its kept source or restored properties, then the
 * model's formatting. Kept apart from `createRun` so a properties-only caller (the formatting
 * revision snapshot) does not reach the drawing and body writers.
 */
export function writeRunPropertiesOf(
	doc: XmlDocument,
	node: XmlElement,
	run: TextRun,
	base?: TextRun,
	old?: XmlElement,
): void {
	const propertiesXml = run.restoredRunPropertiesXml ?? run.sourceRunPropertiesXml;
	if (
		propertiesXml &&
		(run.sourceRunPropertiesXml ||
			!old ||
			run.restoredRunPropertiesXml !== base?.restoredRunPropertiesXml)
	) {
		const restored = parseRunPropertiesSnapshot(propertiesXml);
		const props = first(node, 'rPr');
		if (props) node.removeChild(props);
		node.insertBefore(importElement(doc, restored), node.firstChild);
		base = { text: run.text, ...parseDirectRunProperties(restored) };
	}
	setRunProperties(doc, node, run, base);
}

/** A line break, with the side past floating objects where Word restarts the text. */
function lineBreak(doc: XmlDocument, run: TextRun): XmlElement {
	const br = makeW(doc, 'br');
	if (run.breakClear) setAttribute(br, 'clear', run.breakClear);
	return br;
}

/**
 * Text that needs `xml:space="preserve"`: XML white space at an edge (a no-break space is text,
 * and Word writes `<w:t>Erreur\u00a0</w:t>` and `<w:instrText>PAGE</w:instrText>` without it).
 */
const EDGE_SPACE = /^[ \t\r\n]|[ \t\r\n]$/;

/** A run of text alone: no break, field part, note mark, symbol, tab or deletion. */
function isPlainText(run: TextRun): boolean {
	return (
		!run.break &&
		!run.fieldChar &&
		run.fieldCode === undefined &&
		!run.noteReference &&
		!run.noteMark &&
		!run.noteSeparator &&
		!run.ruby &&
		!run.symbol &&
		!run.symbols &&
		!run.positionalTab &&
		run.revision?.kind !== 'delete'
	);
}

/** The run's content after its `w:rPr`: text, a break, a field character, a note mark. */
function writeRunContent(
	doc: XmlDocument,
	node: XmlElement,
	run: TextRun,
	old?: XmlElement,
): XmlElement {
	// A form field's own data element, kept so an unchanged field is written back byte for byte.
	const formData = run.formField ? first(first(node, 'fldChar'), 'ffData') : undefined;
	// A field's private data (`w:fldData`: an EndNote citation's record), which the model does not
	// hold: kept from the source marker.
	const fieldData =
		run.fieldChar === 'begin' ? first(first(node, 'fldChar'), 'fldData') : undefined;
	// A source run with nothing but its properties (Word leaves them inside fields) stays so.
	const empty =
		old !== undefined &&
		!Array.from(node.childNodes).some(
			(child) => child.nodeType === 1 && (child as XmlElement).localName !== 'rPr',
		);
	// Emoji Word wrote with an alternative (`w16se:symEx`), put back where their text is unchanged.
	const alternates = isPlainText(run) ? keptAlternates(node, run.text) : undefined;
	for (const child of Array.from(node.childNodes))
		if (child.nodeType !== 1 || (child as XmlElement).localName !== 'rPr') node.removeChild(child);
	if (run.ruby) {
		if (run.text) throw new Error('A phonetic guide must occupy its own run.');
		node.appendChild(writeRuby(doc, run.ruby));
		return node;
	}
	if (run.break) {
		const br = makeW(doc, 'br');
		setAttribute(br, 'type', run.break);
		if (run.breakClear) setAttribute(br, 'clear', run.breakClear);
		node.appendChild(br);
		return node;
	}
	if (run.fieldChar) {
		const marker = makeW(doc, 'fldChar');
		setAttribute(marker, 'fldCharType', run.fieldChar);
		writeFieldFlags(marker, run.fieldFlags);
		if (run.fieldChar === 'begin' && run.formField)
			marker.appendChild(writeFormFieldData(doc, run.formField, formData));
		else if (fieldData) marker.appendChild(fieldData);
		node.appendChild(marker);
		return node;
	}
	if (run.fieldCode !== undefined) {
		for (const part of run.fieldCode.split(/([\r\n])/)) {
			if (part === '\r' || part === '\n') {
				node.appendChild(makeW(doc, part === '\r' ? 'cr' : 'br'));
				continue;
			}
			if (!part && run.fieldCode) continue;
			const code = makeW(doc, 'instrText');
			if (EDGE_SPACE.test(part))
				code.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
			code.appendChild(doc.createTextNode(part));
			node.appendChild(code);
		}
		return node;
	}
	if (run.noteSeparator) {
		node.appendChild(makeW(doc, run.noteSeparator));
		return node;
	}
	if (run.noteMark) {
		node.appendChild(makeW(doc, run.noteMark === 'footnote' ? 'footnoteRef' : 'endnoteRef'));
		return node;
	}
	if (run.noteReference) {
		const reference = makeW(
			doc,
			run.noteReference.kind === 'footnote' ? 'footnoteReference' : 'endnoteReference',
		);
		setAttribute(reference, 'id', run.noteReference.id);
		const mark = run.noteReference.customMark;
		if (mark !== undefined) setAttribute(reference, 'customMarkFollows', '1');
		node.appendChild(reference);
		if (mark !== undefined) {
			const text = makeW(doc, 't');
			if (/^\s|\s$/.test(mark))
				text.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
			text.appendChild(doc.createTextNode(mark));
			node.appendChild(text);
		}
		return node;
	}
	let at = 0;
	for (const alternate of alternates ?? []) {
		appendTextPieces(doc, node, run, at, alternate.start);
		node.appendChild(alternate.element);
		at = alternate.end;
	}
	appendTextPieces(doc, node, run, at, run.text.length);
	if (!run.text && !empty) node.appendChild(makeW(doc, 't'));
	return node;
}

/** The run's text from `from` to `to` (UTF-16 offsets) as `w:t` and its special characters. */
function appendTextPieces(
	doc: XmlDocument,
	node: XmlElement,
	run: TextRun,
	from: number,
	to: number,
): void {
	let offset = 0;
	for (const { text: whole, special: isSpecial } of textPieces(run)) {
		const start = offset;
		offset += whole.length;
		if (offset <= from || start >= to) continue;
		const piece = isSpecial ? whole : whole.slice(Math.max(0, from - start), to - start);
		const special = isSpecial
			? piece === '\n'
				? lineBreak(doc, run)
				: (specialCharacterElement(doc, run, piece) ??
					(piece === '\t' ? makeW(doc, 'tab') : undefined))
			: undefined;
		if (special) node.appendChild(special);
		else if (piece) {
			const text = makeW(doc, 't');
			if (EDGE_SPACE.test(piece))
				text.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
			text.appendChild(doc.createTextNode(piece));
			node.appendChild(text);
		}
	}
}
