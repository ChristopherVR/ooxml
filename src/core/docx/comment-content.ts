// Reads the comments that hold more than plain paragraphs: what they show in the comments pane,
// and which of them can have their text edited around it. Loaded only for a file that has one.
import type JSZip from 'jszip';
import { relationshipsPartFor } from '../opc/index';
import type { CommentBlock, CommentItem, CommentPicture } from './comment-content-model';
import type { CommentObject } from './comment-drawings';
import { commentDisplayRuns, commentLink, commentRunFormat } from './comment-text-runs';
import { parseDrawing, type DrawingContext } from './drawing';
import type { CommentDisplayRun, DocumentModel } from './model';
import { storyRelationships } from './package-parts';
import { paragraphText } from './paragraph-text';
import { runContentText } from './special-characters';
import { children, getW, isElement, named, parseReadOnly, WORD_NS, type XmlElement } from './xml';

/** The most paragraphs, runs, objects and cells read for display from all comments of a file. */
const MAX_ITEMS = 20_000;
const MAX_TABLE_DEPTH = 8;

class TooMuch extends Error {}

const elementsOf = (parent: XmlElement): XmlElement[] =>
	Array.from(parent.childNodes).filter(isElement);
const isObject = (node: XmlElement): boolean =>
	named(node, 'drawing') || named(node, 'pict') || named(node, 'object');
/** Text that is not part of what `paragraphText` gives. */
const HIDDEN = ['pPr', 'rPr', 'p', 'del', 'moveFrom', 'delText'];

/** The object of an `mc:AlternateContent` as Word reads it: the first choice, else the fallback. */
function alternateObject(node: XmlElement): XmlElement | undefined {
	for (const branch of elementsOf(node)) {
		const found = elementsOf(branch).find(isObject);
		if (found) return found;
	}
	return undefined;
}

class ContentReader {
	private left = MAX_ITEMS;
	/** The charts, SmartArt and shapes among the objects. */
	readonly drawn: CommentObject[] = [];

	constructor(private readonly context: DrawingContext) {}

	private count(): void {
		if (--this.left < 0) throw new TooMuch();
	}

	blocks(container: XmlElement, depth = 0): CommentBlock[] {
		const found: CommentBlock[] = [];
		for (const child of elementsOf(container)) {
			if (named(child, 'p')) {
				this.count();
				found.push({ kind: 'paragraph', items: this.items(child) });
			} else if (named(child, 'tbl')) {
				if (depth >= MAX_TABLE_DEPTH) throw new TooMuch();
				const rows = children(child, 'tr').map((row) =>
					children(row, 'tc').map((cell) => {
						this.count();
						return this.blocks(cell, depth + 1);
					}),
				);
				found.push({ kind: 'table', rows });
			} else if (named(child, 'sdt'))
				for (const content of children(child, 'sdtContent'))
					for (const block of this.blocks(content, depth)) found.push(block);
		}
		return found;
	}

	private items(paragraph: XmlElement): CommentItem[] {
		const items: CommentItem[] = [];
		const visit = (parent: XmlElement, format: Omit<CommentDisplayRun, 'text'>): void => {
			for (const child of elementsOf(parent)) {
				if (HIDDEN.some((name) => named(child, name))) continue;
				const object = isObject(child)
					? child
					: child.localName === 'AlternateContent'
						? alternateObject(child)
						: undefined;
				const text = object ? undefined : runContentText(child);
				if (object) {
					this.count();
					items.push({ picture: this.picture(object) });
				} else if (text !== undefined) {
					this.count();
					if (text) items.push({ ...format, text });
				} else if (named(child, 'r')) {
					const { link } = format;
					visit(child, { ...commentRunFormat(child), ...(link && { link }) });
				} else {
					const link = named(child, 'hyperlink') && commentLink(child, this.context.rels);
					visit(child, link ? { link } : format);
				}
			}
		};
		visit(paragraph, {});
		return items;
	}

	private picture(node: XmlElement): CommentPicture {
		try {
			const image = parseDrawing(node, this.context);
			const { partName, contentType, widthPx, heightPx, altText } = image;
			const picture: CommentPicture = {
				...(partName && contentType && { partName, contentType }),
				widthPx,
				heightPx,
				...(altText && { altText }),
			};
			if (!partName && (image.chart || image.diagram || image.shape))
				this.drawn.push({ image, picture });
			return picture;
		} catch {
			return { widthPx: 96, heightPx: 96 };
		}
	}
}

/** Whether `container` holds only plain paragraphs, tables of them and objects without text. */
function textEditableAround(container: XmlElement): boolean {
	const plainRun = (run: XmlElement): boolean =>
		elementsOf(run).every(
			(node) =>
				named(node, 'rPr') ||
				named(node, 'annotationRef') ||
				isObject(node) ||
				(node.localName === 'AlternateContent' && alternateObject(node) !== undefined) ||
				(!named(node, 'delText') && runContentText(node) !== undefined),
		);
	const plain = (node: XmlElement): boolean => {
		if (named(node, 'p'))
			return elementsOf(node).every(
				(child) =>
					named(child, 'pPr') ||
					named(child, 'proofErr') ||
					(named(child, 'hyperlink') ? elementsOf(child) : [child]).every(
						(run) => named(run, 'r') && plainRun(run),
					),
			);
		if (!named(node, 'tbl')) return false;
		return elementsOf(node).every((row) =>
			named(row, 'tr')
				? elementsOf(row).every((cell) =>
						named(cell, 'tc')
							? elementsOf(cell).every((child) => named(child, 'tcPr') || plain(child))
							: named(cell, 'trPr') || named(cell, 'tblPrEx'),
					)
				: named(row, 'tblPr') || named(row, 'tblGrid'),
		);
	};
	return (
		!container.getElementsByTagNameNS(WORD_NS, 'txbxContent').length &&
		elementsOf(container).every(plain)
	);
}

/**
 * Reads what the comments with `textReadOnly` hold into `model.commentContent` and their pictures
 * into `media`. A comment whose text can change around it is no longer read only: its paragraphs
 * are fixed instead (`Comment.fixedParagraphs`).
 */
export async function readCommentContent(
	model: DocumentModel,
	part: { path: string; xml: string | undefined },
	zip: JSZip,
	drawings: DrawingContext,
	media: Map<string, Uint8Array>,
): Promise<void> {
	const rich = new Map(
		model.comments?.flatMap((own) => (own.textReadOnly ? [[own.id, own] as const] : [])),
	);
	if (!part.xml || !rich.size) return;
	const relationships = await zip.file(relationshipsPartFor(part.path))?.async('string');
	const drawing = { ...drawings, rels: storyRelationships(relationships, part.path) };
	const reader = new ContentReader(drawing);
	const contents: Record<string, CommentBlock[]> = {};
	const parts = new Set<string>();
	const root = parseReadOnly(part.xml).documentElement;
	for (const element of children(root, 'comment')) {
		const id = getW(element, 'id') ?? '0';
		const comment = rich.get(id);
		if (!comment) continue;
		if (textEditableAround(element)) {
			const lengths = Array.from(
				element.getElementsByTagNameNS(WORD_NS, 'p') as Iterable<XmlElement>,
				(paragraph) => paragraphText(paragraph).length,
			);
			if (lengths.length) {
				comment.fixedParagraphs = lengths;
				delete comment.textReadOnly;
				const runs = commentDisplayRuns(element, comment.text, drawing.rels);
				if (runs) comment.displayRuns = runs;
			}
		}
		try {
			contents[id] = reader.blocks(element);
		} catch (error) {
			if (!(error instanceof TooMuch)) throw error;
			model.warnings.push('Some comments hold more than the pane shows; their text is shown.');
			break;
		}
	}
	if (reader.drawn.length)
		await (await import('./comment-drawings')).drawCommentObjects(reader.drawn, model.theme, zip);
	const collect = (blocks: readonly CommentBlock[]): void => {
		for (const block of blocks)
			if (block.kind === 'table') for (const cell of block.rows.flat()) collect(cell);
			else
				for (const item of block.items)
					if ('picture' in item && item.picture.partName) parts.add(item.picture.partName);
	};
	for (const blocks of Object.values(contents)) collect(blocks);
	for (const partName of parts) {
		const bytes = media.has(partName) ? undefined : await zip.file(partName)?.async('uint8array');
		if (bytes) media.set(partName, bytes);
	}
	model.commentContent = contents;
}
