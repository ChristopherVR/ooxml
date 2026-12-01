import type { DocumentModel, ParagraphFormatting, RunFormatting, TextRun } from '../model';
import { signedTwips, twips } from '../units';
import { ODF_OFFICE } from './odf-mimetype';

export const ODF = {
	office: ODF_OFFICE,
	text: 'urn:oasis:names:tc:opendocument:xmlns:text:1.0',
	style: 'urn:oasis:names:tc:opendocument:xmlns:style:1.0',
	fo: 'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0',
	svg: 'urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0',
	draw: 'urn:oasis:names:tc:opendocument:xmlns:drawing:1.0',
	table: 'urn:oasis:names:tc:opendocument:xmlns:table:1.0',
	xlink: 'http://www.w3.org/1999/xlink',
	dc: 'http://purl.org/dc/elements/1.1/',
	xml: 'http://www.w3.org/XML/1998/namespace',
};

export function fontFamily(face: Element): string | undefined {
	const value = attr(face, ODF.svg, 'font-family') ?? attr(face, ODF.style, 'name');
	return value?.replace(/^(['"])(.*)\1$/, '$2').trim() || undefined;
}

export function elements(parent: Element | undefined): Element[] {
	const result: Element[] = [];
	for (let node = parent?.firstChild; node; node = node.nextSibling)
		if (node.nodeType === 1) result.push(node as Element);
	return result;
}

export const child = (parent: Element | undefined, namespace: string, name: string) =>
	elements(parent).find((el) => el.namespaceURI === namespace && el.localName === name);

export const attr = (node: Element | undefined, ns: string, name: string): string | undefined =>
	node?.getAttributeNS(ns, name) || undefined;

function integer(raw: string | undefined): number | undefined {
	const value = Number(raw);
	return /^\d+$/.test(raw ?? '') && Number.isSafeInteger(value) ? value : undefined;
}

const PX_PER_UNIT: Readonly<Record<string, number>> = {
	in: 96,
	cm: 96 / 2.54,
	mm: 96 / 25.4,
	pt: 96 / 72,
	pc: 16,
	px: 1,
};

export function lengthPx(raw: string | undefined): number | undefined {
	if (raw === '0') return 0;
	const match = /^([+-]?(?:\d+(?:\.\d*)?|\.\d+))(in|cm|mm|pt|pc|px)$/.exec(raw ?? '');
	if (!match) return;
	const px = Number(match[1]) * PX_PER_UNIT[match[2]!]!;
	return Math.abs(px) <= 2112 ? px : undefined;
}

function paragraphFormatting(el: Element | undefined): ParagraphFormatting {
	if (!el) return {};
	const format: ParagraphFormatting = {};
	const alignment = attr(el, ODF.fo, 'text-align');
	if (
		alignment === 'left' ||
		alignment === 'center' ||
		alignment === 'right' ||
		alignment === 'justify'
	)
		format.align = alignment;
	if (alignment === 'start' || alignment === 'end') format.justification = alignment;
	const edges = [
		['margin-top', 'spacingBeforeTwips'],
		['margin-bottom', 'spacingAfterTwips'],
		['margin-left', 'indentLeftTwips'],
		['margin-right', 'indentRightTwips'],
	] as const;
	for (const [name, key] of edges) {
		const px = lengthPx(attr(el, ODF.fo, name) ?? attr(el, ODF.fo, 'margin'));
		if (px === undefined) continue;
		if (key === 'indentLeftTwips' || key === 'indentRightTwips')
			format[key] = signedTwips(Math.round(px * 15));
		else if (px >= 0) format[key] = twips(Math.round(px * 15));
	}
	const indent = lengthPx(attr(el, ODF.fo, 'text-indent'));
	if (indent !== undefined) {
		if (indent >= 0) format.firstLineTwips = twips(Math.round(indent * 15));
		else format.hangingTwips = twips(Math.round(-indent * 15));
	}
	if (attr(el, ODF.fo, 'break-before') === 'page') format.pageBreakBefore = true;
	if (attr(el, ODF.fo, 'keep-with-next') === 'always') format.keepNext = true;
	if (attr(el, ODF.fo, 'keep-together') === 'always') format.keepLines = true;
	const spacing = attr(el, ODF.fo, 'line-height');
	if (spacing && /^\d{1,3}%$/.test(spacing)) {
		format.lineSpacingRule = 'auto';
		format.lineSpacingTwips = signedTwips(Math.round(Number(spacing.slice(0, -1)) * 2.4));
	} else {
		const px = lengthPx(spacing);
		if (px !== undefined && px > 0) {
			format.lineSpacingRule = 'exact';
			format.lineSpacingTwips = signedTwips(Math.round(px * 15));
		}
	}
	return format;
}

function runFormatting(el: Element | undefined, fonts: ReadonlyMap<string, string>): RunFormatting {
	if (!el) return {};
	const format: RunFormatting = {};
	const name = attr(el, ODF.style, 'font-name');
	const family = (name && fonts.get(name)) ?? attr(el, ODF.fo, 'font-family') ?? name;
	if (family) format.fontFamily = family.replace(/^(['"])(.*)\1$/, '$2');
	const asian = attr(el, ODF.style, 'font-name-asian');
	const complex = attr(el, ODF.style, 'font-name-complex');
	if (asian) format.fontFamilyEastAsia = fonts.get(asian) ?? asian;
	if (complex) format.fontFamilyComplexScript = fonts.get(complex) ?? complex;
	const px = lengthPx(attr(el, ODF.fo, 'font-size'));
	if (px !== undefined && px >= 2 / 3 && px <= 2184) format.fontSize = Math.round(px * 1.5) / 2;
	const weight = attr(el, ODF.fo, 'font-weight');
	if (weight) format.bold = weight === 'bold' || Number(weight) >= 600;
	const italic = attr(el, ODF.fo, 'font-style');
	if (italic) format.italic = italic === 'italic' || italic === 'oblique';
	const underline = attr(el, ODF.style, 'text-underline-style');
	if (underline) format.underline = underline !== 'none';
	const strike = attr(el, ODF.style, 'text-line-through-style');
	if (strike) format.strike = strike !== 'none';
	const color = attr(el, ODF.fo, 'color');
	if (color && /^#[0-9a-f]{6}$/i.test(color)) format.color = color;
	const background = attr(el, ODF.fo, 'background-color');
	if (background && /^#[0-9a-f]{6}$/i.test(background)) format.shadingFill = background;
	const position = attr(el, ODF.style, 'text-position')?.split(/\s/)[0];
	if (position === 'super') format.verticalAlign = 'superscript';
	if (position === 'sub') format.verticalAlign = 'subscript';
	return format;
}

export class OdtStyles {
	readonly lists = new Map<string, Element>();
	readonly layouts = new Map<string, Element>();
	readonly masters = new Map<string, Element>();
	private readonly paragraph = new Map<string, Element>();
	private readonly text = new Map<string, Element>();
	private readonly graphics = new Map<string, Element>();
	private readonly styleIds = new Map<Element, string>();
	private readonly fonts = new Map<string, string>();
	private readonly defaultPage: DocumentModel['page'];

	constructor(
		private readonly model: DocumentModel,
		documents: readonly Element[],
	) {
		this.defaultPage = { ...model.page };
		this.model.paragraphStyles!.docDefaults = {};
		this.model.characterStyles!.docDefaults = {};
		let defaults: Element | undefined;
		for (const root of documents) {
			for (const section of elements(root)) {
				if (section.namespaceURI !== ODF.office) continue;
				for (const entry of elements(section)) {
					const name = attr(entry, ODF.style, 'name');
					if (
						entry.namespaceURI === ODF.style &&
						entry.localName === 'default-style' &&
						attr(entry, ODF.style, 'family') === 'paragraph'
					)
						defaults = entry;
					if (!name) continue;
					if (entry.namespaceURI === ODF.text && entry.localName === 'list-style')
						this.lists.set(name, entry);
					if (entry.namespaceURI !== ODF.style) continue;
					switch (entry.localName) {
						case 'style': {
							const family = attr(entry, ODF.style, 'family');
							if (family === 'paragraph') this.paragraph.set(name, entry);
							if (family === 'text') this.text.set(name, entry);
							if (family === 'graphic') this.graphics.set(name, entry);
							break;
						}
						case 'font-face': {
							const family = fontFamily(entry);
							if (family) this.fonts.set(name, family);
							break;
						}
						case 'page-layout':
							this.layouts.set(name, entry);
							break;
						case 'master-page':
							this.masters.set(name, entry);
							break;
					}
				}
			}
		}
		this.model.paragraphStyles!.docDefaults = paragraphFormatting(
			child(defaults, ODF.style, 'paragraph-properties'),
		);
		this.model.characterStyles!.docDefaults = runFormatting(
			child(defaults, ODF.style, 'text-properties'),
			this.fonts,
		);
		this.addStyles(this.paragraph, 'paragraph');
		this.addStyles(this.text, 'character');
	}

	graphicProperties(frame: Element): Element | undefined {
		return child(
			this.graphics.get(attr(frame, ODF.draw, 'style-name') ?? ''),
			ODF.style,
			'graphic-properties',
		);
	}

	private addStyles(styles: ReadonlyMap<string, Element>, type: 'paragraph' | 'character'): void {
		for (const entry of styles.values())
			this.styleIds.set(entry, `OdtStyle${this.styleIds.size + 1}`);
		for (const [sourceName, entry] of styles) {
			const id = this.styleIds.get(entry)!;
			const parent = styles.get(attr(entry, ODF.style, 'parent-style-name') ?? '');
			const basedOn = parent && this.styleIds.get(parent);
			const name = attr(entry, ODF.style, 'display-name') ?? sourceName;
			const metadata = {
				id,
				name,
				customStyle: true,
				...(basedOn && basedOn !== id && { basedOn }),
			};
			const run = runFormatting(child(entry, ODF.style, 'text-properties'), this.fonts);
			this.model.characterStyles!.styles[id] = { ...metadata, type, formatting: run };
			if (type === 'paragraph') {
				const format = paragraphFormatting(child(entry, ODF.style, 'paragraph-properties'));
				const level = integer(attr(entry, ODF.style, 'default-outline-level'));
				if (level !== undefined && level <= 9) format.outlineLevel = level;
				this.model.paragraphStyles!.styles[id] = { ...metadata, formatting: format };
			}
		}
	}

	paragraphId(node: Element): string | undefined {
		const source = this.paragraph.get(attr(node, ODF.text, 'style-name') ?? '');
		const base = source && this.styleIds.get(source);
		if (node.localName !== 'h') return base;
		const level = Math.min(9, integer(attr(node, ODF.text, 'outline-level')) || 1);
		if (base && this.model.paragraphStyles!.styles[base]?.formatting.outlineLevel === level)
			return base;
		if (!base && level <= 3) return `Heading${level}`;
		const id = `OdtHeading${level}${base ?? ''}`;
		this.model.paragraphStyles!.styles[id] ??= {
			id,
			name: `Heading ${level}`,
			...(base && { basedOn: base }),
			formatting: { outlineLevel: level },
		};
		return id;
	}

	characterFormatting(node: Element): Omit<TextRun, 'text'> {
		let entry = this.text.get(attr(node, ODF.text, 'style-name') ?? '');
		if (!entry) return {};
		const style = this.styleIds.get(entry)!;
		const chain: RunFormatting[] = [];
		const visited = new Set<Element>();
		while (entry && !visited.has(entry) && chain.length < 64) {
			visited.add(entry);
			chain.push(this.model.characterStyles!.styles[this.styleIds.get(entry)!]!.formatting);
			entry = this.text.get(attr(entry, ODF.style, 'parent-style-name') ?? '');
		}
		return Object.assign({ style }, ...chain.reverse());
	}

	masterOf(node: Element): Element | undefined {
		let entry = this.paragraph.get(attr(node, ODF.text, 'style-name') ?? '');
		const visited = new Set<Element>();
		while (entry && !visited.has(entry) && visited.size < 64) {
			visited.add(entry);
			const master = attr(entry, ODF.style, 'master-page-name');
			if (master) return this.masters.get(master);
			entry = this.paragraph.get(attr(entry, ODF.style, 'parent-style-name') ?? '');
		}
	}

	page(master: Element): DocumentModel['page'] {
		const layout = this.layouts.get(attr(master, ODF.style, 'page-layout-name') ?? '');
		const props = child(layout, ODF.style, 'page-layout-properties');
		const page = { ...this.defaultPage };
		const mapping = {
			width: 'page-width',
			height: 'page-height',
			marginTop: 'margin-top',
			marginBottom: 'margin-bottom',
			marginLeft: 'margin-left',
			marginRight: 'margin-right',
		} as const;
		for (const key of Object.keys(mapping) as (keyof typeof mapping)[]) {
			const dimension = key === 'width' || key === 'height';
			const px = lengthPx(
				attr(props, ODF.fo, mapping[key]) ??
					(dimension ? undefined : attr(props, ODF.fo, 'margin')),
			);
			if (px !== undefined && (dimension ? px > 0 : px >= 0)) page[key] = px;
		}
		return page;
	}
}
