// Changes WordArt made in Excel in its own markup: only what the WordArt commands changed is
// written, on every run, so its font, size, widths, dashes, other effects and extensions stay.
import type { DrawingColorTheme } from '../../drawingml/drawing-color';
import { lineSources } from '../../drawingml/text-lines';
import { spreadText } from '../../drawingml/text-spread';
import {
	WORD_ART_OUTLINE_EMU,
	WORD_ART_REFLECTION_ATTRIBUTES,
	wordArtRgb,
	type WordArtStyle,
	type WordArtText,
} from '../../drawingml/word-art';
import {
	applyWordArtWarp,
	keepGradientFrame,
	wordArtFillElement,
	wordArtGlowElement,
	wordArtReflectionElement,
	wordArtShadowElement,
} from '../../drawingml/word-art-write';
import { NS, buildXml, elements, first, parseXml, type XmlElement } from '../../xml/index';
import type { ShapeNode } from '../model-shapes';
import { officeWordArtStyle, readOfficeWordArt, textRuns } from '../office-word-art';
import { parseDrawingTextBody } from '../../drawingml/drawing-text';

/** The children of `a:rPr` and of `a:effectLst`, in the order the schema has them. */
const ORDER = (
	'ln noFill solidFill gradFill blipFill pattFill grpFill effectLst effectDag highlight uLnTx uLn ' +
	'uFillTx uFill latin ea cs sym hlinkClick hlinkMouseOver rtl extLst ' +
	'blur fillOverlay glow innerShdw outerShdw prstShdw reflection softEdge'
).split(' ');
const FILLS = ['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'];
const SHADOWS = ['outerShdw', 'innerShdw', 'prstShdw'];

const a = (parent: XmlElement | undefined, name: string) => first(parent, name, NS.a);
const make = (parent: XmlElement, name: string) =>
	parent.ownerDocument.createElementNS(NS.a, `a:${name}`);
const oneOf = (parent: XmlElement | undefined, names: readonly string[]) =>
	parent && elements(parent).find((node) => names.includes(node.localName));

function insert(parent: XmlElement, node: XmlElement): XmlElement {
	const rank = ORDER.indexOf(node.localName);
	const next = elements(parent).find((item) => ORDER.indexOf(item.localName) > rank);
	parent.insertBefore(node, next ?? null);
	return node;
}

/** Puts `next` in place of the children named `names`. */
function replace(parent: XmlElement, names: readonly string[], next?: XmlElement): void {
	const old = elements(parent).filter((node) => names.includes(node.localName));
	if (next && old[0]) parent.replaceChild(next, old.shift()!);
	else if (next) insert(parent, next);
	for (const node of old) parent.removeChild(node);
}

/** The run properties of a run or paragraph end, made when it has none. */
function propsOf(run: XmlElement): XmlElement {
	return a(run, 'rPr') ?? run.insertBefore(make(run, 'rPr'), run.firstChild);
}

/** Gives the colour of `holder` another value; its opacity stays. */
function recolor(holder: XmlElement, value: string): void {
	const old = elements(holder).find((node) => node.localName.endsWith('Clr'));
	const next = make(holder, 'srgbClr');
	next.setAttribute('val', value);
	const alpha = a(old, 'alpha');
	if (alpha) next.appendChild(alpha);
	if (old) holder.replaceChild(next, old);
	else holder.appendChild(next);
}

function outlineRun(props: XmlElement, color: string | undefined): void {
	const line = a(props, 'ln');
	if (!color) {
		if (line) replace(line, FILLS, make(line, 'noFill'));
		return;
	}
	const next = line ?? insert(props, make(props, 'ln'));
	if (!line) next.setAttribute('w', String(WORD_ART_OUTLINE_EMU));
	const old = oneOf(next, FILLS);
	if (old?.localName === 'solidFill') return recolor(old, color);
	const fill = make(next, 'solidFill');
	recolor(fill, color);
	if (old) next.replaceChild(fill, old);
	else next.insertBefore(fill, next.firstChild);
}

function effectRun(
	props: XmlElement,
	names: readonly string[],
	next: XmlElement | undefined,
	keep: (old: XmlElement) => boolean,
): void {
	const list = a(props, 'effectLst');
	const old = oneOf(list, names);
	if (next && old && keep(old)) return;
	// Effects drawn as a graph are left alone: the two are never both there.
	if (a(props, 'effectDag') || (!next && !old)) return;
	replace(list ?? insert(props, make(props, 'effectLst')), names, next);
}

const same = (x: unknown, y: unknown) => JSON.stringify(x) === JSON.stringify(y);
const fillOf = ({ fill, fillColor, gradient }: WordArtStyle) => [
	gradient ? (gradient.stops ?? fill) : (fillColor ?? fill),
	gradient,
];

/** Writes the parts of `next` that are in none of `priors`: the same WordArt, in two themes. */
function restyle(body: XmlElement, next: WordArtStyle, priors: readonly WordArtStyle[]): void {
	const doc = body.ownerDocument;
	const changed = (read: (style: WordArtStyle) => unknown) =>
		!priors.some((prior) => same(read(prior), read(next)));
	const runs = textRuns(body);
	const ends = elements(body).flatMap((node) => a(node, 'endParaRPr') ?? []);
	const all = [...runs.map(propsOf), ...ends];
	const { outline, glow, reflection } = next;
	const shadow = wordArtRgb(next.shadow);
	for (const props of all) {
		if (changed(fillOf)) {
			const fill = wordArtFillElement(doc, next, NS.a, 'a');
			keepGradientFrame(fill, a(props, 'gradFill'));
			replace(props, FILLS, fill);
		}
		if (changed((style) => style.outline)) outlineRun(props, wordArtRgb(outline));
		if (changed((style) => style.shadow))
			effectRun(
				props,
				SHADOWS,
				shadow ? wordArtShadowElement(doc, shadow, NS.a, 'a') : undefined,
				(old) => {
					recolor(old, shadow!);
					return true;
				},
			);
		if (changed((style) => style.glow))
			effectRun(props, ['glow'], glow && wordArtGlowElement(doc, glow, NS.a, 'a'), () => false);
		if (changed((style) => style.reflection))
			effectRun(
				props,
				['reflection'],
				reflection && wordArtReflectionElement(doc, reflection, NS.a, 'a'),
				(old) => {
					for (const [key, name] of WORD_ART_REFLECTION_ATTRIBUTES)
						if (reflection![key] !== undefined) old.setAttribute(name, String(reflection![key]));
					return true;
				},
			);
	}
	const properties = a(body, 'bodyPr');
	if (properties && changed((style) => style.warp)) applyWordArtWarp(properties, next.warp);
}

interface Line {
	paragraph: XmlElement;
	runs: XmlElement[];
	/** The break that ends it, when the paragraph goes on. */
	end?: XmlElement;
}

/** The lines of a body: its paragraphs, and what their breaks part. */
const linesOf = (body: XmlElement): Line[] =>
	elements(body)
		.filter((node) => node.localName === 'p')
		.flatMap((paragraph) => {
			const lines: Line[] = [{ paragraph, runs: [] }];
			for (const node of elements(paragraph))
				if (node.localName === 'br') {
					lines.at(-1)!.end = node;
					lines.push({ paragraph, runs: [] });
				} else if (/^(?:r|fld)$/.test(node.localName)) lines.at(-1)!.runs.push(node);
			return lines;
		});

const textOf = (run: XmlElement) => a(run, 't')?.textContent ?? '';

function setText(run: XmlElement, text: string): void {
	const node = a(run, 't') ?? run.appendChild(make(run, 't'));
	node.textContent = text;
}

/** Changes the text run by run: what stays keeps its look, and a new line takes that of its source. */
function rewrite(shape: XmlElement, body: XmlElement, text: string): void {
	const next = text.split(/\r\n|\r|\n/u);
	const old = linesOf(body);
	const before = old.map(({ runs }) => runs.map(textOf).join(''));
	let lines = old;
	if (next.length !== old.length) {
		// Another number of lines: each is a paragraph from now on, like the one it comes from.
		lines = lineSources(next, before).map((source): Line => {
			const from = old[source ?? 0];
			const paragraph = make(body, 'p');
			const add = (node: XmlElement | undefined) =>
				node && paragraph.appendChild(node.cloneNode(true) as XmlElement);
			add(a(from?.paragraph, 'pPr'));
			const runs = (from?.runs ?? []).map((run) => add(run)!);
			add(a(from?.paragraph, 'endParaRPr'));
			return { paragraph, runs };
		});
		for (const paragraph of new Set(old.map((line) => line.paragraph))) body.removeChild(paragraph);
		for (const { paragraph } of lines) body.appendChild(paragraph);
	}
	for (const [index, line] of lines.entries()) fillLine(line, next[index]!);
	// The text is its own now, not that of a cell.
	if (shape.getAttribute('textlink')) shape.setAttribute('textlink', '');
}

function fillLine({ paragraph, runs, end }: Line, text: string): void {
	if (!runs.length) {
		if (!text) return;
		// A line that was empty is written as the end of its paragraph is formatted.
		const format = a(paragraph, 'endParaRPr');
		const run = make(paragraph, 'r');
		const props = run.appendChild(make(run, 'rPr'));
		for (const { name, value } of Array.from(format?.attributes ?? []))
			props.setAttribute(name, value);
		for (const child of format ? elements(format) : []) props.appendChild(child.cloneNode(true));
		paragraph.insertBefore(run, end ?? format ?? null);
		return setText(run, text);
	}
	const parts = spreadText(runs.map(textOf), text);
	for (const [index, run] of runs.entries()) {
		const part = parts[index]!;
		if (part === textOf(run)) continue;
		// One run always stays, so an emptied line keeps its look.
		if (!part && (index || parts.some(Boolean))) {
			paragraph.removeChild(run);
			continue;
		}
		let target = run;
		if (run.localName === 'fld') {
			// Typed text is no longer what a field shows.
			target = make(paragraph, 'r');
			for (const child of elements(run)) if (child.localName !== 'pPr') target.appendChild(child);
			paragraph.replaceChild(target, run);
		}
		setText(target, part);
	}
}

/**
 * The markup of a drawing with its WordArt changed from what `shape` shows to `next`, and the shape
 * as it reads then. Undefined when the drawing holds no such text or nothing is different.
 */
export function patchOfficeWordArt(
	xml: string,
	shape: ShapeNode,
	next: WordArtText,
	theme?: DrawingColorTheme,
): { xml: string; shape: ShapeNode } | undefined {
	const doc = parseXml(xml);
	const root = doc.documentElement;
	const node =
		root.localName === 'sp' && root.namespaceURI === NS.xdr ? root : first(root, 'sp', NS.xdr);
	const body = first(node, 'txBody', NS.xdr);
	const look = shape.officeWordArt;
	if (!node || !body || !look) return undefined;
	const before = buildXml(doc);
	if (shape.text?.text !== next.text) rewrite(node, body, next.text);
	restyle(body, next.style, [officeWordArtStyle(look), officeWordArtStyle(look, theme)]);
	if (buildXml(doc) === before) return undefined;
	const color = shape.style?.font?.color;
	let read = readOfficeWordArt(body, color);
	if (!read) {
		// Plain letters now: Office's own mark says that they are WordArt.
		a(body, 'bodyPr')?.setAttribute('fromWordArt', '1');
		read = readOfficeWordArt(body, color);
	}
	const text = parseDrawingTextBody(body, true);
	if (!read || !text) return undefined;
	const wordArt = officeWordArtStyle(read);
	return { xml: buildXml(doc), shape: { ...shape, text, officeWordArt: read, wordArt } };
}
