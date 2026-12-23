/**
 * Writes the reconstructed document as a WordprocessingML package (document, styles, settings,
 * headers and footers, pictures, links and core properties). The package is then opened by the
 * ordinary .docx reader, so the model is exactly the one a .docx gives.
 */
import JSZip from 'jszip';
import { el, esc, ROOT_NAMESPACES, XML_DECLARATION } from '../load/legacy-doc/xml';
import type { ColumnLayout } from './flow';
import type { Fragment } from './lines';
import type { ListDefinition } from './lists';
import { drawingXml } from './package-drawing';
import { numberingXml } from './package-numbering';
import { laterPagesHeader, sectionXml } from './package-section';
import { tableXml } from './package-table';
import {
	bookmarkXml,
	ENDNOTE_STYLES,
	FOOTNOTE_STYLES,
	footnotesXml,
	noteMarkRun,
	noteReferenceRun,
	textBoxXml,
} from './package-extras';
import type { ParagraphBlock } from './paragraphs';
import type { TableBlock } from './tables';

export interface PictureBlock {
	kind: 'picture';
	page: number;
	top: number;
	data: Uint8Array;
	format: 'png' | 'jpeg';
	/** Points. */
	width: number;
	height: number;
	align: 'left' | 'center' | 'right';
	/** Space above the picture, in points. */
	spaceBefore?: number;
	/** Drawn from a shading: it keeps its place on the page, behind the text, as drawings do. */
	artwork?: true;
	/** What the picture hides at each side, as fractions of it (a clipping path in the PDF). */
	crop?: { left: number; top: number; right: number; bottom: number };
	/** Alternate text (a tagged figure's). */
	alt?: string;
	/** Page-anchored placement (`wp:anchor`, relativeFrom="page") instead of inline. */
	anchor?: { x: number; y: number; behindDoc?: boolean };
	/** Start this picture on a new page (`w:pageBreakBefore`, #608). */
	pageBreakBefore?: boolean;
	/** Blank pages (only a header and a footer) that come before this block in the PDF. */
	blankPagesBefore?: number;
}

export interface SectionLayout {
	/** Points. */
	width: number;
	height: number;
	margins: { top: number; right: number; bottom: number; left: number };
	header: number;
	footer: number;
	/** Index of the first block of the section. */
	start: number;
	/** Newspaper columns; one column when unset. */
	columns?: ColumnLayout;
	/** The section starts on the same page as the one before (a column layout change). */
	continuous?: boolean;
	/**
	 * Points from the top of the page to the text of the pages after the section's first, when
	 * page 1's text starts higher (`margins.top`): a different first page (`w:titlePg`) whose
	 * default header reaches down to it (#696).
	 */
	laterTop?: number;
	/** A different first page (`w:titlePg`) for a story shown from page 2 on (#736). */
	titlePage?: true;
}

export interface StoryContent {
	kind: 'header' | 'footer';
	blocks: ParagraphBlock[];
	/** Page-anchored pictures belonging to this header or footer (logos, letterheads). */
	pictures?: PictureBlock[];
	/** The page the story was taken from (1-based) and the page count, for the page fields. */
	pageNumber: number;
	pageCount: number;
	/** Shown from page 2 on: the first page gets an empty story of this kind (#736). */
	laterPages?: true;
}

export interface PackageInput {
	blocks: (ParagraphBlock | PictureBlock | TableBlock)[];
	/** The lists the blocks' `list` refers to. */
	numbering?: ListDefinition[];
	sections: SectionLayout[];
	stories: StoryContent[];
	defaults: { family: string; size: number };
	properties: { title?: string; author?: string; subject?: string; keywords?: string };
	language?: string;
	/** Footnotes, numbered as the references in the blocks give them. */
	footnotes?: NoteInput[];
	/** Endnotes, numbered the same way, shown in `endnoteFormat` (`w:endnotePr/w:numFmt`). */
	endnotes?: NoteInput[];
	endnoteFormat?: string;
	/** Where Word places endnotes (`w:endnotePr/w:pos`): `sectEnd` or default end of document. */
	endnotePosition?: 'docEnd' | 'sectEnd';
	/** Blank pages at the end of the PDF, after the last block. */
	trailingBlankPages?: number;
}

export interface NoteInput {
	id: number;
	blocks: ParagraphBlock[];
	customMark?: string;
}

const twips = (points: number) => Math.round(points * 20);
const halfPoints = (points: number) => Math.max(2, Math.round(points * 2));
/** `a:srcRect` counts in thousandths of a percent. */
function srcRect({ crop }: PictureBlock): string {
	if (!crop) return '';
	const part = (value: number) => Math.round(value * 100_000) || undefined;
	return el('a:srcRect', {
		l: part(crop.left),
		t: part(crop.top),
		r: part(crop.right),
		b: part(crop.bottom),
	});
}

const PIC_URI = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';

export class Part {
	readonly rels: string[] = [];
	link(target: string): string {
		const id = `rId${this.rels.length + 1}`;
		this.rels.push(
			`<Relationship Id="${id}" Type="${REL}/hyperlink" Target="${esc(target)}" TargetMode="External"/>`,
		);
		return id;
	}
	image(target: string): string {
		const id = `rId${this.rels.length + 1}`;
		this.rels.push(`<Relationship Id="${id}" Type="${REL}/image" Target="${esc(target)}"/>`);
		return id;
	}
	xml(): string {
		return `${XML_DECLARATION}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${this.rels.join('')}</Relationships>`;
	}
}

const HIGHLIGHT_NAMES: Record<string, string> = {
	FFFF00: 'yellow',
	'00FF00': 'green',
	'00FFFF': 'cyan',
	FF00FF: 'magenta',
	'0000FF': 'blue',
	FF0000: 'red',
	'000080': 'darkBlue',
	'008080': 'darkCyan',
	'008000': 'darkGreen',
	'800080': 'darkMagenta',
	'800000': 'darkRed',
	'808000': 'darkYellow',
	'808080': 'darkGray',
	C0C0C0: 'lightGray',
};

export class Writer {
	readonly media: { name: string; data: Uint8Array }[] = [];
	readonly #mediaByData = new Map<Uint8Array, string>();
	#drawing = 0;
	readonly #bookmarks = { next: 0 };
	constructor(readonly defaults: PackageInput['defaults']) {}

	runProperties(fragment: Fragment): string {
		const family = fragment.font.family;
		const color = fragment.color.replace('#', '').toUpperCase();
		const shdHex = fragment.shading?.replace('#', '').toUpperCase();
		const highlightName = shdHex ? HIGHLIGHT_NAMES[shdHex] : undefined;
		return el(
			'w:rPr',
			{},
			(family !== this.defaults.family
				? el('w:rFonts', { 'w:ascii': family, 'w:hAnsi': family, 'w:cs': family })
				: '') +
				(fragment.font.bold ? '<w:b/>' : '') +
				(fragment.font.italic ? '<w:i/>' : '') +
				(fragment.strike ? '<w:strike/>' : '') +
				(color !== '000000' ? el('w:color', { 'w:val': color }) : '') +
				(Math.abs(fragment.size - this.defaults.size) >= 0.25
					? el('w:sz', { 'w:val': halfPoints(fragment.size) }) +
						el('w:szCs', { 'w:val': halfPoints(fragment.size) })
					: '') +
				(highlightName ? el('w:highlight', { 'w:val': highlightName }) : '') +
				(fragment.underline ? el('w:u', { 'w:val': 'single' }) : '') +
				(shdHex && !highlightName
					? el('w:shd', { 'w:val': 'clear', 'w:color': 'auto', 'w:fill': shdHex })
					: '') +
				(fragment.script
					? el('w:vertAlign', {
							'w:val': fragment.script === 'super' ? 'superscript' : 'subscript',
						})
					: ''),
		);
	}

	runs(fragments: Fragment[], part: Part, fields?: Map<string, string>): string {
		const merged: Fragment[] = [];
		const target = (fragment: Fragment) =>
			fragment.link
				? `uri:${fragment.link}`
				: fragment.anchor
					? `anchor:${fragment.anchor}`
					: undefined;
		for (const fragment of fragments) {
			const last = merged[merged.length - 1];
			if (
				last &&
				!last.note &&
				!fragment.note &&
				this.runProperties(last) === this.runProperties(fragment) &&
				target(last) === target(fragment)
			)
				last.text += fragment.text;
			else merged.push({ ...fragment });
		}
		let out = '';
		let open: string | undefined;
		for (const fragment of merged) {
			if (target(fragment) !== open) {
				if (open) out += '</w:hyperlink>';
				open = target(fragment);
				if (fragment.link) out += `<w:hyperlink r:id="${part.link(fragment.link)}" w:history="1">`;
				else if (fragment.anchor)
					out += `<w:hyperlink w:anchor="${esc(fragment.anchor)}" w:history="1">`;
			}
			out += fragment.note ? noteReferenceRun(fragment.note) : this.#textRuns(fragment, fields);
		}
		if (open) out += '</w:hyperlink>';
		return out;
	}

	#textRuns(fragment: Fragment, fields?: Map<string, string>): string {
		const rPr = this.runProperties(fragment);
		const pieces = fields ? fragment.text.split(/(\d+)/) : [fragment.text];
		const seen = new Map<string, number>();
		return pieces
			.map((piece) => {
				// A number's second use may have a field of its own ("2 / 2": PAGE, then NUMPAGES).
				const uses = (seen.get(piece) ?? 0) + 1;
				seen.set(piece, uses);
				const field = (uses > 1 && fields?.get(`${piece}#${uses}`)) || fields?.get(piece);
				if (field)
					return (
						`<w:r>${rPr}<w:fldChar w:fldCharType="begin"/></w:r><w:r>${rPr}<w:instrText xml:space="preserve"> ${field} </w:instrText></w:r>` +
						`<w:r>${rPr}<w:fldChar w:fldCharType="separate"/></w:r><w:r>${rPr}<w:t>${piece}</w:t></w:r><w:r>${rPr}<w:fldChar w:fldCharType="end"/></w:r>`
					);
				if (!piece) return '';
				const content = piece
					.split('\t')
					.map((text) => (text ? `<w:t xml:space="preserve">${esc(text)}</w:t>` : ''))
					.join('<w:tab/>');
				return `<w:r>${rPr}${content}</w:r>`;
			})
			.join('');
	}

	paragraph(
		block: ParagraphBlock,
		part: Part,
		fields?: Map<string, string>,
		sectPr = '',
		extra: { style?: string; lead?: string } = {},
	): string {
		const jc = block.align === 'left' ? '' : el('w:jc', { 'w:val': block.align });
		const indent =
			block.indentLeft || block.indentRight || block.firstLine || block.list
				? el('w:ind', {
						'w:left': block.indentLeft || block.list ? twips(block.indentLeft) : undefined,
						'w:right': block.indentRight ? twips(block.indentRight) : undefined,
						// A list item without a hanging indent says so: the level's would apply.
						'w:firstLine':
							block.firstLine > 0 || (block.list && block.firstLine === 0)
								? twips(block.firstLine)
								: undefined,
						'w:hanging': block.firstLine < 0 ? twips(-block.firstLine) : undefined,
					})
				: '';
		const spacing = el('w:spacing', {
			'w:before': block.spaceBefore ? twips(block.spaceBefore) : undefined,
			'w:after': block.spaceAfter ? twips(block.spaceAfter) : 0,
			'w:line': block.exactLineSpacing
				? twips(block.exactLineSpacing)
				: block.lineSpacing !== 1
					? Math.round(block.lineSpacing * 240)
					: undefined,
			'w:lineRule': block.exactLineSpacing ? 'exact' : block.lineSpacing !== 1 ? 'auto' : undefined,
		});
		const styleId = extra.style ?? (block.heading ? `Heading${block.heading}` : undefined);
		const style = styleId ? el('w:pStyle', { 'w:val': styleId }) : '';
		const tabs = block.tabs?.length
			? `<w:tabs>${block.tabs
					.map((tab) =>
						el('w:tab', {
							'w:val': tab.align ?? 'right',
							'w:leader': tab.leader,
							'w:pos': twips(tab.position),
						}),
					)
					.join('')}</w:tabs>`
			: '';
		const numbering = block.list
			? `<w:numPr>${el('w:ilvl', { 'w:val': block.list.level })}${el('w:numId', { 'w:val': block.list.numId })}</w:numPr>`
			: '';
		const pBdr = block.border
			? (() => {
					const sz = Math.max(2, Math.round(block.border.sizePt * 8));
					const color = block.border.color.replace('#', '').toUpperCase();
					const side = (tag: string, space: number) =>
						el(tag, { 'w:val': 'single', 'w:sz': sz, 'w:space': space, 'w:color': color });
					return `<w:pBdr>${side('w:top', block.border.spacePt ?? 1)}${side('w:left', 4)}${side('w:bottom', block.border.spacePt ?? 1)}${side('w:right', 4)}</w:pBdr>`;
				})()
			: '';
		const pageBreak = block.pageBreakBefore ? '<w:pageBreakBefore/>' : '';
		const shd = block.shading
			? el('w:shd', {
					'w:val': 'clear',
					'w:color': 'auto',
					'w:fill': block.shading.replace('#', '').toUpperCase(),
				})
			: '';
		const markProperties = block.list ? this.runProperties(block.list.mark) : '';
		const marks = bookmarkXml(block.bookmarks, this.#bookmarks);
		const floats = (block.floats ?? [])
			.map((float) =>
				textBoxXml(
					float,
					float.blocks.map((inner) => this.paragraph(inner, part)).join('') || '<w:p/>',
					++this.#drawing,
				),
			)
			.join('');
		const drawings = (block.drawings ?? [])
			.map((drawing) => drawingXml(drawing, () => ++this.#drawing))
			.join('');
		const anchoredPics = (block.anchoredPictures ?? [])
			.map((pic) => this.anchoredPictureRun(pic, part))
			.join('');
		const columnBreak = block.columnBreakBefore ? '<w:r><w:br w:type="column"/></w:r>' : '';
		return `<w:p><w:pPr>${style}${pageBreak}${numbering}${pBdr}${shd}${tabs}${spacing}${indent}${jc}${markProperties}${sectPr}</w:pPr>${columnBreak}${marks.start}${anchoredPics}${drawings}${floats}${extra.lead ?? ''}${this.runs(block.fragments, part, fields)}${marks.end}</w:p>`;
	}

	/** The media part of a picture; a picture drawn again shares the part of its first draw. */
	mediaName(block: PictureBlock): string {
		const known = this.#mediaByData.get(block.data);
		if (known) return known;
		const name = `media/pdf-image${this.media.length + 1}.${block.format === 'png' ? 'png' : 'jpeg'}`;
		this.media.push({ name, data: block.data });
		this.#mediaByData.set(block.data, name);
		return name;
	}

	anchoredPictureRun(block: PictureBlock, part: Part): string {
		const name = this.mediaName(block);
		const id = part.image(name);
		const cx = Math.max(1, Math.round(block.width * 12700));
		const cy = Math.max(1, Math.round(block.height * 12700));
		const x = Math.round((block.anchor?.x ?? 0) * 12700);
		const y = Math.round((block.anchor?.y ?? 0) * 12700);
		const behind = block.anchor?.behindDoc ? '1' : '0';
		const docPr = ++this.#drawing;
		return (
			`<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="${docPr}" behindDoc="${behind}" locked="0" layoutInCell="1" allowOverlap="1">` +
			`<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>${x}</wp:posOffset></wp:positionH>` +
			`<wp:positionV relativeFrom="page"><wp:posOffset>${y}</wp:posOffset></wp:positionV>` +
			`<wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>` +
			`<wp:docPr id="${docPr}" name="Picture ${docPr}"${block.alt ? ` descr="${esc(block.alt)}"` : ''}/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
			`<a:graphic><a:graphicData uri="${PIC_URI}"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="Picture ${docPr}"/><pic:cNvPicPr/></pic:nvPicPr>` +
			`<pic:blipFill><a:blip r:embed="${id}"/>${srcRect(block)}<a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
			`<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`
		);
	}

	picture(block: PictureBlock, part: Part, sectPr = ''): string {
		const name = this.mediaName(block);
		const id = part.image(name);
		const cx = Math.max(1, Math.round(block.width * 12700));
		const cy = Math.max(1, Math.round(block.height * 12700));
		const docPr = ++this.#drawing;
		const pageBreak = block.pageBreakBefore ? '<w:pageBreakBefore/>' : '';
		const jc = block.align === 'left' ? '' : el('w:jc', { 'w:val': block.align });
		return (
			`<w:p><w:pPr>${pageBreak}${el('w:spacing', { 'w:before': block.spaceBefore ? twips(block.spaceBefore) : undefined, 'w:after': 0 })}${jc}${sectPr}</w:pPr><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/>` +
			`<wp:docPr id="${docPr}" name="Picture ${docPr}"${block.alt ? ` descr="${esc(block.alt)}"` : ''}/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
			`<a:graphic><a:graphicData uri="${PIC_URI}"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="Picture ${docPr}"/><pic:cNvPicPr/></pic:nvPicPr>` +
			`<pic:blipFill><a:blip r:embed="${id}"/>${srcRect(block)}<a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
			`<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
		);
	}
}

function stylesXml(input: PackageInput): string {
	const { family, size } = input.defaults;
	const lang = input.language ? el('w:lang', { 'w:val': input.language }) : '';
	const heading = (level: number) =>
		`<w:style w:type="paragraph" w:styleId="Heading${level}"><w:name w:val="heading ${level}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:outlineLvl w:val="${level - 1}"/></w:pPr></w:style>`;
	return (
		`${XML_DECLARATION}<w:styles ${ROOT_NAMESPACES}><w:docDefaults><w:rPrDefault><w:rPr>` +
		el('w:rFonts', { 'w:ascii': family, 'w:hAnsi': family, 'w:eastAsia': family, 'w:cs': family }) +
		el('w:sz', { 'w:val': halfPoints(size) }) +
		el('w:szCs', { 'w:val': halfPoints(size) }) +
		lang +
		'</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
		'<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
		[1, 2, 3, 4, 5, 6].map(heading).join('') +
		(input.footnotes?.length ? FOOTNOTE_STYLES : '') +
		(input.endnotes?.length ? ENDNOTE_STYLES : '') +
		'<w:style w:type="paragraph" w:styleId="Header"><w:name w:val="header"/><w:basedOn w:val="Normal"/></w:style>' +
		'<w:style w:type="paragraph" w:styleId="Footer"><w:name w:val="footer"/><w:basedOn w:val="Normal"/></w:style>' +
		'<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>' +
		'</w:styles>'
	);
}

function coreXml(properties: PackageInput['properties']): string {
	const field = (tag: string, value: string | undefined) =>
		value ? `<${tag}>${esc(value)}</${tag}>` : '';
	return (
		`${XML_DECLARATION}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">` +
		field('dc:title', properties.title) +
		field('dc:subject', properties.subject) +
		field('dc:creator', properties.author) +
		field('cp:keywords', properties.keywords) +
		'</cp:coreProperties>'
	);
}

/** The .docx bytes of the reconstruction. */
export async function writePackage(input: PackageInput): Promise<Uint8Array> {
	const zip = new JSZip();
	const writer = new Writer(input.defaults);
	const documentPart = new Part();
	const overrides: [string, string][] = [
		['/word/document.xml', `${WML}.document.main+xml`],
		['/word/styles.xml', `${WML}.styles+xml`],
		['/word/settings.xml', `${WML}.settings+xml`],
		['/docProps/core.xml', 'application/vnd.openxmlformats-package.core-properties+xml'],
	];
	documentPart.rels.push(
		`<Relationship Id="rId1" Type="${REL}/styles" Target="styles.xml"/>`,
		`<Relationship Id="rId2" Type="${REL}/settings" Target="settings.xml"/>`,
	);
	let references = '';
	const parts = { header: 0, footer: 0 };
	const addStory = (
		kind: 'header' | 'footer',
		type: 'default' | 'first',
		body: string,
		rels?: string,
	) => {
		const tag = kind === 'header' ? 'w:hdr' : 'w:ftr';
		const name = `${kind}${++parts[kind]}.xml`;
		zip.file(`word/${name}`, `${XML_DECLARATION}<${tag} ${ROOT_NAMESPACES}>${body}</${tag}>`);
		if (rels) zip.file(`word/_rels/${name}.rels`, rels);
		overrides.push([`/word/${name}`, `${WML}.${kind}+xml`]);
		const id = `rId${documentPart.rels.length + 1}`;
		documentPart.rels.push(`<Relationship Id="${id}" Type="${REL}/${kind}" Target="${name}"/>`);
		references += el(`w:${kind}Reference`, { 'w:type': type, 'r:id': id });
	};
	const laterSection = input.sections.find((section) => section.laterTop !== undefined);
	const titleSection = laterSection ?? input.sections.find((section) => section.titlePage);
	for (const story of input.stories) {
		const part = new Part();
		const fields = new Map<string, string>([[String(story.pageNumber), 'PAGE']]);
		if (story.pageCount !== story.pageNumber) fields.set(String(story.pageCount), 'NUMPAGES');
		else fields.set(`${story.pageCount}#2`, 'NUMPAGES');
		const picRuns = (story.pictures ?? [])
			.map((pic) => writer.anchoredPictureRun(pic, part))
			.join('');
		const body = story.blocks.length
			? story.blocks
					.map((block, index) =>
						writer.paragraph(
							block,
							part,
							fields,
							'',
							index === 0 && picRuns ? { lead: picRuns } : {},
						),
					)
					.join('')
			: picRuns
				? `<w:p>${picRuns}</w:p>`
				: '<w:p/>';
		addStory(story.kind, 'default', body, part.rels.length ? part.xml() : undefined);
		// A different first page (#696, #736) shows the same story on page 1, unless the story is
		// one of the later pages only.
		if (story.laterPages) addStory(story.kind, 'first', '<w:p/>');
		else if (titleSection)
			addStory(story.kind, 'first', body, part.rels.length ? part.xml() : undefined);
	}
	if (laterSection) addStory('header', 'default', laterPagesHeader(laterSection));
	for (const kind of ['footnote', 'endnote'] as const) {
		const list = kind === 'footnote' ? input.footnotes : input.endnotes;
		if (!list?.length) continue;
		const part = new Part();
		const style = `${kind === 'footnote' ? 'Footnote' : 'Endnote'}Text`;
		const notes = list.map((note) => ({
			id: note.id,
			body:
				note.blocks
					.map((block, index) =>
						writer.paragraph(block, part, undefined, '', {
							style,
							...(index === 0 ? { lead: noteMarkRun(note.customMark, kind) } : {}),
						}),
					)
					.join('') ||
				`<w:p><w:pPr><w:pStyle w:val="${style}"/></w:pPr>${noteMarkRun(note.customMark, kind)}</w:p>`,
		}));
		zip.file(`word/${kind}s.xml`, footnotesXml(notes, kind));
		if (part.rels.length) zip.file(`word/_rels/${kind}s.xml.rels`, part.xml());
		overrides.push([`/word/${kind}s.xml`, `${WML}.${kind}s+xml`]);
		documentPart.rels.push(
			`<Relationship Id="rId${documentPart.rels.length + 1}" Type="${REL}/${kind}s" Target="${kind}s.xml"/>`,
		);
	}
	let body = '';
	// A blank page is an empty paragraph that starts a new page.
	const blankPage =
		'<w:p><w:pPr><w:pageBreakBefore/><w:spacing w:before="0" w:after="0"/></w:pPr></w:p>';
	input.blocks.forEach((block, index) => {
		body += blankPage.repeat(block.blankPagesBefore ?? 0);
		// A section ends at the block before the next one starts.
		const ending = input.sections.findIndex((section, at) => at > 0 && section.start === index + 1);
		const sectPr = ending > 0 ? sectionXml(input.sections[ending - 1]!, references) : '';
		if (block.kind === 'table') {
			// A table is followed by a paragraph before a section break, another table or the end.
			const next = input.blocks[index + 1];
			body += tableXml(writer, block, documentPart);
			if (sectPr || !next || next.kind === 'table') body += `<w:p><w:pPr>${sectPr}</w:pPr></w:p>`;
		} else if (
			block.kind === 'paragraph' &&
			block.align === 'both' &&
			sectPr &&
			input.sections[ending - 1]?.columns
		) {
			// Word stretches the last line of a justified paragraph that owns a column break.
			// Give the continuous section boundary its own minimal paragraph.
			body += writer.paragraph(block, documentPart);
			body += `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="1" w:lineRule="exact"/>${sectPr}</w:pPr></w:p>`;
		} else
			body +=
				block.kind === 'picture'
					? writer.picture(block, documentPart, sectPr)
					: writer.paragraph(block, documentPart, undefined, sectPr);
	});
	body += blankPage.repeat(input.trailingBlankPages ?? 0);
	if (input.numbering?.length) {
		zip.file('word/numbering.xml', numberingXml(input.numbering));
		overrides.push(['/word/numbering.xml', `${WML}.numbering+xml`]);
		documentPart.rels.push(
			`<Relationship Id="rId${documentPart.rels.length + 1}" Type="${REL}/numbering" Target="numbering.xml"/>`,
		);
	}
	const last = input.sections[input.sections.length - 1]!;
	zip.file(
		'word/document.xml',
		`${XML_DECLARATION}<w:document ${ROOT_NAMESPACES}><w:body>${body || '<w:p/>'}${sectionXml(last, references)}</w:body></w:document>`,
	);
	zip.file('word/styles.xml', stylesXml(input));
	// Word's version 14 justification keeps the measured line breaks in legacy Word PDFs
	// even when version 15's justification would squeeze an additional word onto a line.
	zip.file(
		'word/settings.xml',
		`${XML_DECLARATION}<w:settings ${ROOT_NAMESPACES}>${input.endnotes?.length ? `<w:endnotePr>${input.endnotePosition === 'sectEnd' ? '<w:pos w:val="sectEnd"/>' : ''}${el('w:numFmt', { 'w:val': input.endnoteFormat ?? 'decimal' })}<w:endnote w:id="-1"/><w:endnote w:id="0"/></w:endnotePr>` : ''}<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="14"/></w:compat></w:settings>`,
	);
	zip.file('docProps/core.xml', coreXml(input.properties));
	for (const item of writer.media) zip.file(`word/${item.name}`, item.data);
	zip.file('word/_rels/document.xml.rels', documentPart.xml());
	zip.file(
		'_rels/.rels',
		`${XML_DECLARATION}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`,
	);
	zip.file(
		'[Content_Types].xml',
		`${XML_DECLARATION}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/>${overrides.map(([part, type]) => `<Override PartName="${part}" ContentType="${type}"/>`).join('')}</Types>`,
	);
	return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
