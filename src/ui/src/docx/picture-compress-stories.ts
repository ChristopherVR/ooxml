// The pictures Compress Pictures reaches outside the body's own text when it runs on the whole
// document: headers, footers, notes and text boxes. All of them are stored in the body document
// (its attributes, and the nodes of the boxes), so they change in the body's transaction and one
// Undo brings everything back. Comments keep their pictures: their source is not rewritten.
import type { Block, DocumentModel, InlineImage, TextBoxContent } from 'ooxml-core/docx';
import {
	mapStoryPictures,
	storyPictures,
	writableTextBox,
} from 'ooxml-core/docx/picture-look-edit';
import { findStories } from 'ooxml-core/docx/ui';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorState, Transaction } from 'prosemirror-state';
import { editableTargets, locatePicture, type PictureTarget } from './picture-image-edit';
import type { writeHeaderFooter, writeNotes } from './parts-story-writes';
import { pictureOf } from './picture-format-commands';
import { shapeSpecOf } from './print-float-locate';
import { textBoxStoryAttrs } from './text-box-story-open';

/** How a story is stored. The editor has these loaded, so it hands them in. */
export interface StoryWrites {
	headerFooter: typeof writeHeaderFooter;
	notes: typeof writeNotes;
}

export interface StoryPictures {
	/** The pictures that can change, each its own object. */
	images: InlineImage[];
	/** How many the user may not edit now. */
	refused: number;
	/** Writes the replacements into `tr`; undefined when the document has moved on. */
	write(tr: Transaction, state: EditorState, next: ReadonlyMap<InlineImage, InlineImage>): boolean;
}

interface Box extends PictureTarget {
	blocks: Block[];
}

/** The text box of `node` with what it holds; `pictureOf` reads the picture fields only. */
function textBoxOf(
	node: ProseMirrorNode,
): (InlineImage & { textBoxContent: TextBoxContent }) | undefined {
	const shape = shapeSpecOf(node);
	try {
		const textBoxContent = JSON.parse(node.attrs.textBoxContent) as TextBoxContent;
		return { ...pictureOf(node), ...(shape && { shape }), textBoxContent };
	} catch {
		return undefined;
	}
}

function textBoxes(doc: ProseMirrorNode): Box[] {
	const boxes: Box[] = [];
	doc.descendants((node, pos) => {
		if (node.type.name !== 'image') return true;
		if (typeof node.attrs.textBoxContent !== 'string') return false;
		const image = textBoxOf(node);
		const deleted = node.marks.some((mark) => mark.type.name === 'deletion');
		if (!deleted && image && writableTextBox(image))
			boxes.push({ node, pos, blocks: image.textBoxContent.blocks });
		return false;
	});
	return boxes;
}

type Story = Extract<ReturnType<typeof findStories>[number], { blocks: readonly Block[] }>;
const partStories = (model: DocumentModel): Story[] =>
	findStories(model).filter((story): story is Story => 'blocks' in story);

/** Every picture outside the body's own text in `doc` and `model`, editable or not. */
export function picturesOutsideText(doc: ProseMirrorNode, model: DocumentModel): InlineImage[] {
	return [
		...textBoxes(doc).flatMap(({ blocks }) => storyPictures(blocks)),
		...partStories(model).flatMap(({ blocks }) => storyPictures(blocks as Block[])),
	];
}

export function collectStoryPictures(
	state: EditorState,
	model: DocumentModel,
	canEditStories: boolean,
	writes: StoryWrites,
): StoryPictures {
	const all = textBoxes(state.doc).filter(({ blocks }) => storyPictures(blocks).length);
	const allowed = new Set(editableTargets(state, all).map(({ pos }) => pos));
	const boxes = all.filter(({ pos }) => allowed.has(pos));
	const stories = canEditStories ? partStories(model) : [];
	const images = [...boxes, ...stories].flatMap(({ blocks }) => storyPictures(blocks as Block[]));
	const { doc } = state;
	return {
		images,
		refused: picturesOutsideText(doc, model).length - images.length,
		write(tr, present, next) {
			const replaced = (blocks: readonly Block[]) =>
				mapStoryPictures(blocks as Block[], (image) => next.get(image) ?? image);
			// The stories are written whole: an edit in one of them meanwhile would be lost.
			if (
				present.doc.attrs.sectionParts !== doc.attrs.sectionParts ||
				present.doc.attrs.noteParts !== doc.attrs.noteParts
			)
				return false;
			const moved = boxes.map((box) => ({ ...box, at: locatePicture(box, doc, present.doc) }));
			if (moved.some(({ at, node }) => at === undefined || present.doc.nodeAt(at) !== node))
				return false;
			for (const { node, at, blocks } of moved) {
				const written = replaced(blocks);
				if (written !== blocks) tr.setNodeMarkup(at!, undefined, textBoxStoryAttrs(node, written));
			}
			let written = model;
			const notes = { footnote: new Map<string, Block[]>(), endnote: new Map<string, Block[]>() };
			for (const story of stories) {
				const blocks = replaced(story.blocks);
				if (blocks === story.blocks) continue;
				if ('id' in story) notes[story.kind].set(story.id, blocks);
				else
					written = writes.headerFooter(
						tr,
						written,
						story.kind === 'header' ? 'headers' : 'footers',
						story.slot,
						story.sectionIndex,
						blocks,
					);
			}
			for (const kind of ['footnote', 'endnote'] as const)
				if (notes[kind].size) written = writes.notes(tr, written, kind, notes[kind]);
			return true;
		},
	};
}
