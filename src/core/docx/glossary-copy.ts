// What every inserted copy of a building block needs, whether it is taken from the entry as listed
// or with the parts its glossary keeps beside it (`glossary-entry-content.ts`): ids of its own, and
// nothing that names a list, bookmark, person or relationship of the place it comes from.
import { mapStoryBlocks } from './cell-blocks';
import { documentBlockLists } from './document-paragraphs';
import { positionText } from './inline-marker-positions';
import type { InlineImage } from './inline-model';
import { mapMergeTextBoxes } from './mail-merge/text-boxes';
import type { Block, DocumentModel, Paragraph, TextRun } from './model';
import { anchorsCurrent, paragraphAnchors, type TextAnchor } from './text-anchors';

export interface GlossaryCopyOptions {
	/** The bookmark names the document has, in lower case: the copy gets no second one. */
	usedBookmarks?: ReadonlySet<string> | undefined;
	/**
	 * The entry was made in this document, whose lists its paragraphs are in: `true` for all, or
	 * whether the document still has the list `numId`.
	 */
	keepLists?: boolean | ((numId: number) => boolean) | undefined;
	/** The entry goes in as text, so its paragraph is in no list. */
	asText?: boolean | undefined;
	/** The document's style for one of where the copy comes from; undefined when it has none. */
	style?: ((kind: 'paragraph' | 'character', id: string) => string | undefined) | undefined;
	/** Last look at a story in the copy that is not its body: a note or a text box. */
	checkStory?: ((blocks: Block[]) => Block[]) | undefined;
}

/** Copies a run, of the entry's body or of a note or text box; undefined leaves it out. */
export type CopyRun = (run: TextRun, inBody: boolean) => TextRun | undefined;

/** One copy of an entry: hands out its ids and copies paragraphs. */
export class GlossaryCopy {
	/** Something of the entry was left out. */
	partial = false;
	private next = 0;
	private readonly fields = new Map<string, string>();

	constructor(
		private readonly prefix: string,
		private readonly options: GlossaryCopyOptions,
		/** The document's list for one of the entry's; undefined where it cannot be brought along. */
		private readonly listOf: (numId: number) => number | undefined = () => undefined,
	) {}

	readonly id = (): string => `${this.prefix}${this.next++}`;

	blocks(list: Block[], copyRun: CopyRun, inBody = true): Block[] {
		return mapStoryBlocks(list, (paragraph) => this.paragraph(paragraph, copyRun, inBody), this.id);
	}

	/** {@link blocks} for a note or a text box. */
	story(list: Block[], copyRun: CopyRun): Block[] {
		const blocks = this.blocks(list, copyRun, false);
		return this.options.checkStory?.(blocks) ?? blocks;
	}

	/** `image` with a copy of the text box that `mapMergeTextBoxes` leaves alone. */
	private editableBox(image: InlineImage, copyRun: CopyRun): InlineImage {
		const content = image.textBoxContent;
		if (!image.textBoxEditable || !content?.blocks.length) return image;
		return {
			...image,
			textBoxContent: { ...content, blocks: this.story(content.blocks, copyRun) },
		};
	}

	private paragraph(source: Paragraph, copyRun: CopyRun, inBody: boolean): Paragraph {
		const {
			permissions: _people,
			bookmarks,
			bookmarkAnchors,
			numbering,
			numberingRevision,
			...rest
		} = source;
		const id = this.id();
		const runs: TextRun[] = [];
		/** Where each run of the source starts, there and in the copy. */
		const starts: [old: number, now: number][] = [[0, 0]];
		for (const run of source.runs) {
			const made = copyRun(run, inBody);
			if (made) {
				if (made.image) made.image = this.editableBox(made.image, copyRun);
				runs.push(this.styled('character', this.withOwnField(made, id)));
			}
			const [old, now] = starts.at(-1)!;
			starts.push([old + positionText(run).length, now + (made ? positionText(made).length : 0)]);
		}
		const copy = mapMergeTextBoxes(
			this.styled('paragraph', { ...rest, id, runs: runs.length ? runs : [{ text: '' }] }),
			(inner) => this.story(inner, copyRun),
		);
		const list = numbering && this.list(numbering);
		if (list) {
			copy.numbering = list;
			if (numberingRevision) copy.numberingRevision = numberingRevision;
		}
		const isNew = (name: string) => !this.options.usedBookmarks?.has(name.toLowerCase());
		const names = bookmarks?.filter(isNew);
		if (names?.length) copy.bookmarks = names;
		if (anchorsCurrent(source.runs, bookmarkAnchors)) {
			const anchors = bookmarkAnchors.anchors
				.filter(({ name }) => isNew(name))
				.map((anchor): TextAnchor => ({ ...anchor, offset: moved(starts, anchor.offset) }));
			if (anchors.length) copy.bookmarkAnchors = paragraphAnchors(copy.runs, anchors);
		}
		return copy;
	}

	private styled<T extends { style?: string }>(kind: 'paragraph' | 'character', part: T): T {
		if (!part.style || !this.options.style) return part;
		const { style, ...rest } = part;
		const own = this.options.style(kind, style);
		return (own ? { ...part, style: own } : rest) as T;
	}

	/** Two copies of a field are two fields, also when the entry gave its field no identity. */
	private withOwnField(run: TextRun, paragraph: string): TextRun {
		const known = run.fieldInstanceId;
		if (known === undefined && !run.field?.simple) return run;
		const key = known === undefined ? `${paragraph} ${run.field!.instr}` : `=${known}`;
		const own = this.fields.get(key) ?? `${this.prefix}f${this.fields.size}`;
		this.fields.set(key, own);
		return { ...run, fieldInstanceId: own };
	}

	private list(numbering: { numId: number; level: number }) {
		// Zero takes the paragraph out of its style's list.
		const { keepLists } = this.options;
		const kept = typeof keepLists === 'function' ? keepLists(numbering.numId) : keepLists;
		if (kept || numbering.numId === 0) return numbering;
		if (this.options.asText) return undefined;
		const numId = this.listOf(numbering.numId);
		if (numId !== undefined) return { ...numbering, numId };
		this.partial = true;
		return undefined;
	}
}

/** `offset` of the source in the copy, whose runs start at `starts`. */
function moved(starts: readonly (readonly [old: number, now: number])[], offset: number): number {
	const next = starts.findIndex(([old]) => old > offset);
	if (next < 0) return starts.at(-1)![1];
	const [old, now] = starts[next - 1]!;
	return Math.min(now + offset - old, starts[next]![1]);
}

/**
 * `blocks` as an inserted copy: every paragraph, table and field has a new id, so none repeats one
 * in use. Notes, comments and link targets in another part are left out: their ids name those of
 * the glossary's own parts, and the document's with that id is another one. So are editing
 * exceptions, bookmarks whose name is in use, and lists unless `keepLists`.
 */
export function copyGlossaryBlocks(
	blocks: readonly Block[],
	prefix: string,
	options: GlossaryCopyOptions = {},
): { blocks: Block[]; partial: boolean } {
	const copy = new GlossaryCopy(prefix, options);
	const copyRun = (run: TextRun): TextRun | undefined => {
		const { commentIds: _comments, noteReference, link, ...rest } = run;
		if (noteReference) return undefined;
		return withLink(rest, link);
	};
	const made = copy.blocks(structuredClone(blocks) as Block[], copyRun);
	return { blocks: made, partial: copy.partial };
}

/** {@link copyGlossaryBlocks} without word of what it left out. */
export const glossaryBlocksCopy = (
	blocks: readonly Block[],
	prefix: string,
	options?: GlossaryCopyOptions,
): Block[] => copyGlossaryBlocks(blocks, prefix, options).blocks;

/** `run` with `link`, less the relationship of the part the link was read from. */
export function withLink(run: TextRun, link: TextRun['link']): TextRun {
	if (!link) return run;
	const { relationshipId: _part, ...target } = link;
	return Object.keys(target).length ? { ...run, link: target } : run;
}

/** Every bookmark name in the model's stories, in lower case: Word compares them so. */
export function modelBookmarkNames(model: DocumentModel): Set<string> {
	const names = new Set((model.blockBookmarks ?? []).map(([name]) => name.toLowerCase()));
	const visit = (list: Block[]): Block[] =>
		mapStoryBlocks(list, (paragraph) => {
			for (const name of paragraph.bookmarks ?? []) names.add(name.toLowerCase());
			for (const { name } of paragraph.bookmarkAnchors?.anchors ?? [])
				names.add(name.toLowerCase());
			return paragraph.runs.some((run) => run.image)
				? mapMergeTextBoxes(paragraph, visit)
				: paragraph;
		});
	for (const list of documentBlockLists(model)) visit(list);
	return names;
}
