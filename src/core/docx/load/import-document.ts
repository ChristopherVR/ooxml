import { PACKAGE_IMAGE_CONTENT_TYPES } from '../../opc/package-image';
import {
	createDocument,
	type Block,
	type LoadedDocument,
	type Paragraph,
	type PendingMediaPart,
	type TableCell,
	type TextRun,
} from '../model';
import type { HeaderFooterContent, SectionProperties } from '../section-model';
import type { ResolvedDocxLimits } from '../package-limits';
import { loadDocx } from '../parse';
import { saveDocx } from '../save';
import { signedTwips, twips } from '../units';
import { ImportedFonts } from './import-fonts';

/** Shared output for import-only formats. The ordinary DOCX writer owns all packaging. */
export class ImportedDocument {
	readonly model = createDocument();
	readonly media = new Map<string, PendingMediaPart>();
	readonly fonts: ImportedFonts;
	/** The source's colour table and tracked changes, for the readers that have them. */
	palette: readonly (string | undefined)[] = [];
	revisions: import('./rtf-revisions').RtfRevisions | undefined;
	/** Called for each paragraph a story gets, where a reader of a part limits them. */
	onParagraph: (() => void) | undefined;
	private nextId = 0;

	constructor(fontLimits: ResolvedDocxLimits['zip']) {
		this.fonts = new ImportedFonts(fontLimits.maxEntryBytes, fontLimits.maxTotalBytes);
		this.model.blocks = [];
	}

	id(): string {
		return `import${++this.nextId}`;
	}

	/** Preserve the order of paragraphs and nested tables. Word requires a
	 * final paragraph even in a cell whose only content is another table. */
	tableCell(blocks: Block[]): TableCell {
		if (blocks.at(-1)?.type !== 'paragraph')
			blocks.push({ type: 'paragraph', id: this.id(), runs: [{ text: '' }] });
		const paragraphs = blocks.filter((block): block is Paragraph => block.type === 'paragraph');
		return paragraphs.length === blocks.length
			? { paragraphs }
			: { paragraphs, sourceBlocks: blocks };
	}

	note(kind: 'footnote' | 'endnote', blocks: Block[]): TextRun {
		const notes = (this.model[kind === 'endnote' ? 'endnotes' : 'footnotes'] ??= []);
		const id = String(notes.length + 1);
		const first = blocks[0];
		if (first?.type === 'paragraph') {
			if (!first.runs.some((run) => run.noteMark)) first.runs.unshift({ text: '', noteMark: kind });
		} else
			blocks.unshift({ type: 'paragraph', id: this.id(), runs: [{ text: '', noteMark: kind }] });
		notes.push({ id, blocks });
		return { text: '', noteReference: { kind, id } };
	}

	section(endsAtBlockId: string, page = this.model.page): SectionProperties {
		return {
			endsAtBlockId,
			type: 'nextPage',
			pageWidthTwips: twips(Math.round(page.width * 15)),
			pageHeightTwips: twips(Math.round(page.height * 15)),
			orientation: page.width > page.height ? 'landscape' : 'portrait',
			marginTopTwips: signedTwips(Math.round(page.marginTop * 15)),
			marginRightTwips: twips(Math.round(page.marginRight * 15)),
			marginBottomTwips: signedTwips(Math.round(page.marginBottom * 15)),
			marginLeftTwips: twips(Math.round(page.marginLeft * 15)),
			columns: { count: 1, equalWidth: true },
		};
	}

	story(kind: 'header' | 'footer', blocks: Block[]): HeaderFooterContent {
		return { partName: `word/${kind}-${this.id()}.xml`, blocks };
	}

	picture(
		bytes: Uint8Array,
		extension: string,
		widthPx: number,
		heightPx: number,
	): TextRun | undefined {
		if (!Object.hasOwn(PACKAGE_IMAGE_CONTENT_TYPES, extension) || !bytes.length) return;
		const contentType = PACKAGE_IMAGE_CONTENT_TYPES[extension]!;
		const partName = `word/media/${this.id()}.${extension}`;
		this.media.set(partName, { bytes, contentType });
		return { text: '', image: { partName, relId: '', contentType, widthPx, heightPx } };
	}

	async open(notice: string): Promise<LoadedDocument> {
		if (!this.model.blocks.length)
			this.model.blocks.push({ type: 'paragraph', id: this.id(), runs: [{ text: '' }] });
		const loaded = await loadDocx(await this.fonts.write(await saveDocx(this.model, this.media)));
		loaded.model.warnings.unshift(notice, ...new Set(this.model.warnings));
		return { ...loaded, saveDocx: loaded.save };
	}
}
