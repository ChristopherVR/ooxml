import { declaredEntrySize, openZip } from '../../opc/zip-limits';
import { decodeXmlBytes, parseXml } from '../../xml/index';
import { isWordNavigableHref } from '../hyperlink';
import type { Block, LoadedDocument, Paragraph, PicturePlacement, TextRun } from '../model';
import { resolveDocxLimits, type DocxLoadLimits } from '../package-limits';
import type { HeaderFooterContent, HeaderFooterSlots, SectionProperties } from '../section-model';
import { ImportedDocument } from './import-document';
import { OdfAssets } from './odf-assets';
import { isOdfTextMime } from './odf-mimetype';
import { ODF, OdtStyles, attr, child, elements, lengthPx } from './odt-styles';
import { OdtStructures } from './odt-structures';
import { odtTextFrame } from './odt-frame';

const NOTICE =
	'This OpenDocument Text file was converted to DOCX. Some source formatting and objects may differ.';
const FIELD_NAMES = new Map([
	['page-number', 'PAGE'],
	['page-count', 'NUMPAGES'],
	['date', 'DATE'],
	['time', 'TIME'],
	['title', 'TITLE'],
	['author-name', 'AUTHOR'],
]);
/** Most spaces that `text:s` elements may ask for in one document. */
const MAX_SPACES = 1_000_000;
/** The longest link address that is kept. Each run of a link repeats it. */
const MAX_ADDRESS = 4096;
type InlineFormatting = Omit<TextRun, 'text'>;

export async function loadOdt(bytes: Uint8Array, limits?: DocxLoadLimits): Promise<LoadedDocument> {
	const { zip: zipLimits, maxDocumentPartBytes } = resolveDocxLimits(limits);
	// Keep the bytes validated below independent of a mutable caller buffer.
	if (bytes.byteLength > zipLimits.maxInputBytes)
		throw new Error('OpenDocument Text package exceeds the compressed input limit.');
	const source = new Uint8Array(bytes);
	const zip = await openZip(source, {
		...zipLimits,
		label: 'OpenDocument Text',
		caseSensitiveNames: true,
	});
	const mime = zip.file('mimetype');
	const type = mime && declaredEntrySize(mime) <= 64 ? await mime.async('string') : '';
	if (!isOdfTextMime(type)) throw new Error('Invalid OpenDocument Text mimetype.');
	async function xml(path: string, rootName: string): Promise<Element | undefined> {
		const part = zip.file(path);
		if (!part) return;
		if (declaredEntrySize(part) > maxDocumentPartBytes)
			throw new Error(`OpenDocument Text part ${path} exceeds the document size limit.`);
		return odfXml(await part.async('uint8array'), rootName, path);
	}
	const content = await xml('content.xml', 'document-content');
	if (!content) throw new Error('OpenDocument Text package is missing content.xml.');
	const styles = await xml('styles.xml', 'document-styles');
	const loaded = await loadOdf(
		content,
		styles ? [styles, content] : [content],
		new OdfAssets(zipLimits.maxEntryBytes, zip),
		zipLimits,
	);
	if (!zip.file('Basic/script-lc.xml')) return loaded;
	// Inspect only the catalog and local library names. A problem in
	// optional macro metadata must not prevent opening the text.
	try {
		const { listBasicLibraries } = await import('../../vba/basic-library');
		if ((await listBasicLibraries(zip, type)).length) {
			loaded.model.warnings.push(
				'Saving as DOCX omits the original Basic modules. Keep the OpenDocument file.',
			);
			loaded.requiresMacroCopy = true;
			loaded.basicSource = () => source.slice();
		}
	} catch {
		loaded.model.warnings.push(
			'Basic libraries could not be opened and will be omitted from the DOCX copy.',
		);
	}
	return loaded;
}

export async function loadFlatOdt(
	bytes: Uint8Array,
	limits?: DocxLoadLimits,
): Promise<LoadedDocument> {
	const { zip, maxDocumentPartBytes } = resolveDocxLimits(limits);
	if (
		bytes.length >
		Math.min(zip.maxInputBytes, maxDocumentPartBytes, zip.maxEntryBytes, zip.maxTotalBytes)
	)
		throw new Error('Flat OpenDocument Text exceeds the document size limit.');
	const root = odfXml(bytes, 'document', 'document');
	const mime = attr(root, ODF.office, 'mimetype');
	if (mime !== undefined && !isOdfTextMime(mime))
		throw new Error('Invalid OpenDocument Text mimetype.');
	return loadOdf(root, [root], new OdfAssets(zip.maxEntryBytes), zip);
}

function odfXml(bytes: Uint8Array, rootName: string, source: string): Element {
	const root = parseXml(decodeXmlBytes(bytes), {
		label: 'OpenDocument Text',
		limits: { maxNodes: 250_000 },
	}).documentElement;
	if (!root || root.namespaceURI !== ODF.office || root.localName !== rootName)
		throw new Error(`Invalid OpenDocument Text ${source}.`);
	return root;
}

async function loadOdf(
	content: Element,
	documents: Element[],
	assets: OdfAssets,
	limits: ReturnType<typeof resolveDocxLimits>['zip'],
): Promise<LoadedDocument> {
	const text = child(child(content, ODF.office, 'body'), ODF.office, 'text');
	if (!text) throw new Error('OpenDocument document has no text body.');
	const imported = new ImportedDocument(limits);
	const reader = new OdtReader(imported, new OdtStyles(imported.model, documents), assets);
	await assets.readFonts(documents, imported);
	await reader.readBody(text);
	return imported.open(NOTICE);
}

class OdtReader {
	private readonly structure: OdtStructures;
	private readonly pictures = new Map<string | Element, TextRun | undefined>();
	private readonly warnings = new Set<string>();
	private work = 0;
	private textLength = 0;
	private spaces = 0;
	private master: Element | undefined;
	private sections: SectionProperties[] = [];
	private readonly stories = new Map<Element, HeaderFooterContent>();
	private readonly annotationEnds = new Set<string>();
	private readonly annotations = new Map<string, string>();

	constructor(
		private readonly document: ImportedDocument,
		private readonly styles: OdtStyles,
		private readonly assets: OdfAssets,
	) {
		this.structure = new OdtStructures(
			document,
			styles,
			(nodes) => this.blocks(nodes),
			(amount) => this.charge(amount),
		);
	}

	private charge(amount = 1): void {
		this.work += amount;
		if (this.work > 250_000)
			throw new Error('OpenDocument Text contains too many converted elements.');
	}

	/** Counts text that goes into the document, each time that it does: a cell can repeat. */
	private keep(text: string): string {
		this.textLength += text.length;
		if (this.textLength > 25 * 1024 * 1024)
			throw new Error('OpenDocument Text expands to too much text.');
		return text;
	}

	/** Counts what a run repeats of its formatting: its link and fonts are written with each run. */
	private keepFormat(run: InlineFormatting): void {
		this.keep(run.link?.href ?? '');
		this.keep(run.fontFamily ?? '');
		this.keep(run.fontFamilyEastAsia ?? '');
		this.keep(run.fontFamilyComplexScript ?? '');
	}

	/** `textContent`, with its nodes and its length counted. */
	private textOf(node: Element | undefined): string {
		const read = (parent: Element): string => {
			let text = '';
			for (let item = parent.firstChild; item; item = item.nextSibling) {
				this.charge();
				if (item.nodeType === 3 || item.nodeType === 4) text += item.nodeValue ?? '';
				else if (item.nodeType === 1) text += read(item as Element);
			}
			return text;
		};
		return node ? this.keep(read(node)) : '';
	}

	async readBody(text: Element): Promise<void> {
		for (const end of Array.from(text.getElementsByTagNameNS(ODF.office, 'annotation-end'))) {
			const name = attr(end, ODF.office, 'name');
			if (name) this.annotationEnds.add(name);
		}
		this.master = this.styles.masters.values().next().value;
		this.document.model.blocks = await this.blocks(elements(text), true);
		await this.endSection(this.document.model.blocks.at(-1));
		if (this.sections.length) this.document.model.sections = this.sections;
		this.document.model.warnings.push(...this.warnings);
	}

	private async endSection(end: Block | undefined): Promise<void> {
		if (!end || !this.master) return;
		const page = this.styles.page(this.master);
		const section = this.document.section(end.id, page);
		for (const kind of ['header', 'footer'] as const) {
			const slots: HeaderFooterSlots = {};
			for (const [slot, suffix] of [
				['default', ''],
				['even', '-left'],
				['first', '-first'],
			] as const) {
				const node = child(this.master, ODF.style, `${kind}${suffix}`);
				if (!node) continue;
				let story = this.stories.get(node);
				if (!story) {
					story = this.document.story(kind, await this.blocks(elements(node)));
					this.stories.set(node, story);
				}
				slots[slot] = story;
				if (slot === 'even') this.document.model.evenAndOddHeaders = true;
				if (slot === 'first') section.titlePage = true;
			}
			section[kind === 'header' ? 'headers' : 'footers'] = slots;
		}
		this.sections.push(section);
		// The public page geometry mirrors the final section; master layouts inherit source defaults.
		this.document.model.page = page;
	}

	private async blocks(nodes: Element[], body = false, output: Block[] = []): Promise<Block[]> {
		for (const node of nodes) {
			this.charge();
			if (node.namespaceURI === ODF.text) {
				switch (node.localName) {
					case 'p':
					case 'h': {
						if (body) {
							const master = this.styles.masterOf(node);
							if (master && master !== this.master) {
								await this.endSection(output.at(-1));
								this.master = master;
							}
						}
						const paragraph = await this.paragraph(node, false, body ? output : undefined);
						output.push(paragraph);
						break;
					}
					case 'section':
						await this.blocks(elements(node), body, output);
						break;
					case 'list':
						for (const block of await this.structure.list(node)) output.push(block);
						break;
					case 'soft-page-break':
						break;
					default:
						this.warnings.add('Some OpenDocument Text blocks were skipped.');
				}
			} else if (node.namespaceURI === ODF.table && node.localName === 'table') {
				const table = await this.structure.table(node);
				if (table.rows.length) output.push(table);
			} else if (node.namespaceURI === ODF.draw && node.localName === 'frame') {
				if (!body || !(await this.textFrame(node, output)))
					output.push(await this.paragraph(node, true));
			}
		}
		return output;
	}

	private async textFrame(node: Element, output: Block[]): Promise<boolean> {
		const box = odtTextFrame(node, this.styles);
		if (!box) return false;
		for (const item of box.children) {
			this.charge();
			const paragraph = await this.paragraph(item);
			paragraph.frame = { ...box.frame };
			output.push(paragraph);
		}
		return true;
	}

	private async paragraph(node: Element, frame = false, floating?: Block[]): Promise<Paragraph> {
		const runs: TextRun[] = [];
		const style = this.styles.paragraphId(node);
		let pendingSpace: InlineFormatting | undefined;
		let leading = true;
		const emit = (text: string, format: InlineFormatting) => {
			if (!text) return;
			if (this.annotations.size) this.charge(this.annotations.size);
			this.keep(text);
			this.keepFormat(format);
			runs.push({
				...format,
				text,
				...(this.annotations.size && { commentIds: [...this.annotations.values()] }),
			});
			leading = text.endsWith('\n');
		};
		const flushSpace = () => {
			if (pendingSpace && !leading) emit(' ', pendingSpace);
			pendingSpace = undefined;
		};
		const walk = async (parent: Element, format: InlineFormatting): Promise<void> => {
			for (let item = parent.firstChild; item; item = item.nextSibling) {
				this.charge();
				if (item.nodeType === 3 || item.nodeType === 4) {
					const text = (item.nodeValue ?? '').replace(/[ \t\r\n]+/g, ' ');
					if (text.startsWith(' ')) pendingSpace ??= format;
					const trimmed = text.replace(/^ | $/g, '');
					if (trimmed) {
						flushSpace();
						emit(trimmed, format);
					}
					if (text.endsWith(' ')) pendingSpace ??= format;
					continue;
				}
				if (item.nodeType !== 1) continue;
				const el = item as Element;
				if (el.namespaceURI === ODF.office && el.localName === 'annotation') {
					flushSpace();
					const comments = (this.document.model.comments ??= []);
					const id = String(comments.length);
					const name = attr(el, ODF.office, 'name');
					const date = this.textOf(child(el, ODF.dc, 'date')).trim();
					const author = this.textOf(child(el, ODF.dc, 'creator')).trim() || 'Unknown';
					const text = elements(el)
						.filter((part) => part.namespaceURI === ODF.text)
						.map((part) => this.textOf(part))
						.join('\n');
					comments.push({
						id,
						author,
						text,
						...(date && Number.isFinite(Date.parse(date)) && { date }),
					});
					if (name && this.annotationEnds.has(name)) this.annotations.set(name, id);
					else runs.push({ text: '', commentIds: [id] });
					continue;
				}
				if (el.namespaceURI === ODF.office && el.localName === 'annotation-end') {
					flushSpace();
					this.annotations.delete(attr(el, ODF.office, 'name') ?? '');
					continue;
				}
				if (el.namespaceURI === ODF.draw && el.localName === 'frame') {
					if (floating && (await this.textFrame(el, floating))) continue;
					flushSpace();
					await this.frame(el, runs, walk, format);
					leading = false;
					continue;
				}
				if (el.namespaceURI !== ODF.text) continue;
				switch (el.localName) {
					case 'span':
						await walk(el, { ...format, ...this.styles.characterFormatting(el) });
						break;
					case 'a': {
						const href = attr(el, ODF.xlink, 'href');
						const long = !!href && href.length > MAX_ADDRESS;
						if (long) this.warnings.add('A link address that is too long was left out.');
						// The length first: reading a long address again in each repeated cell takes minutes.
						await walk(
							el,
							!long && isWordNavigableHref(href) ? { ...format, link: { href } } : format,
						);
						break;
					}
					case 's': {
						flushSpace();
						const count = Number(attr(el, ODF.text, 'c') ?? 1);
						if (!Number.isSafeInteger(count) || count < 1 || count > 65536)
							throw new Error('Invalid OpenDocument Text space count.');
						// One element of a few bytes asks for thousands of characters to lay out.
						this.spaces += count;
						if (this.spaces > MAX_SPACES)
							throw new Error('OpenDocument Text expands to too many spaces.');
						this.charge(count >> 4);
						emit(' '.repeat(count), format);
						break;
					}
					case 'tab':
						flushSpace();
						emit('\t', format);
						break;
					case 'line-break':
						pendingSpace = undefined;
						emit('\n', format);
						break;
					case 'note': {
						const body = child(el, ODF.text, 'note-body');
						if (body) {
							flushSpace();
							const kind = attr(el, ODF.text, 'note-class') === 'endnote' ? 'endnote' : 'footnote';
							runs.push(this.document.note(kind, await this.blocks(elements(body))));
							leading = false;
						}
						break;
					}
					case 'change':
					case 'soft-page-break':
						break;
					default: {
						const instr = FIELD_NAMES.get(el.localName);
						if (instr) {
							flushSpace();
							this.keepFormat(format);
							runs.push({
								...format,
								text: this.textOf(el),
								field: { instr, simple: true },
								fieldInstanceId: this.document.id(),
							});
							leading = false;
						} else await walk(el, format);
					}
				}
			}
		};
		if (frame) await this.frame(node, runs, walk, {});
		else await walk(node, {});
		return {
			type: 'paragraph',
			id: this.document.id(),
			runs: runs.length ? runs : [{ text: '' }],
			...(style && { style }),
		};
	}

	private async frame(
		frame: Element,
		runs: TextRun[],
		walk: (element: Element, format: InlineFormatting) => Promise<void>,
		format: InlineFormatting,
	): Promise<void> {
		const image = child(frame, ODF.draw, 'image');
		if (image) {
			const key = this.assets.key(image);
			if (!this.pictures.has(key)) {
				const picture = await this.assets.picture(image);
				this.pictures.set(
					key,
					picture && this.document.picture(picture.data, picture.extension, 96, 96),
				);
			}
			const run = this.pictures.get(key);
			if (run?.image) {
				const widthPx = Math.max(1, lengthPx(attr(frame, ODF.svg, 'width')) ?? 96);
				const heightPx = Math.max(1, lengthPx(attr(frame, ODF.svg, 'height')) ?? 96);
				const altText = this.textOf(child(frame, ODF.svg, 'desc'));
				const anchor = attr(frame, ODF.text, 'anchor-type');
				const graphics = this.styles.graphicProperties(frame);
				const wrap = attr(graphics, ODF.style, 'wrap');
				const placement: PicturePlacement = {
					wrap: wrap === 'run-through' ? 'none' : wrap === 'none' ? 'topAndBottom' : 'square',
					...(wrap === 'run-through' && {
						behindText: attr(graphics, ODF.style, 'run-through') === 'background',
					}),
					offsetXPx: lengthPx(attr(frame, ODF.svg, 'x')) ?? 0,
					offsetYPx: lengthPx(attr(frame, ODF.svg, 'y')) ?? 0,
					relativeFrom: anchor === 'page' ? 'page' : anchor === 'char' ? 'character' : 'column',
					relativeFromV: anchor === 'page' ? 'page' : anchor === 'char' ? 'line' : 'paragraph',
				};
				runs.push({
					...run,
					image: {
						...run.image,
						widthPx,
						heightPx,
						...(altText && { altText }),
						...((anchor === 'page' || anchor === 'paragraph' || anchor === 'char') && {
							anchored: true,
							placement,
						}),
					},
				});
				return;
			}
		}
		const box = child(frame, ODF.draw, 'text-box');
		if (box) {
			for (const node of elements(box)) {
				if (node.namespaceURI !== ODF.text || (node.localName !== 'p' && node.localName !== 'h'))
					continue;
				if (runs.length) runs.push({ text: '\n' });
				await walk(node, format);
			}
			this.warnings.add('OpenDocument Text frame text was imported inline.');
		} else this.warnings.add('An unsupported or external OpenDocument Text drawing was skipped.');
	}
}
