// The bookmarks of the whole document for Insert > Bookmark and Go To: those of the body, of the
// headers, footers, footnotes and endnotes, and of the text boxes anchored in them. A name is used
// once in a document, so a bookmark added in one story leaves the others. Loaded with the dialog
// or the panel that lists them.
import {
	createDocument,
	withoutBookmarks,
	withoutFrameBookmarks,
	type Block,
	type GroupShapeChild,
} from 'ooxml-core/docx';
import {
	dispatchIsolatedCommand,
	expectDefined,
	findStories,
	findStoryKey,
	isSharedDocument,
	shapeOf,
	textBoxOf,
	type FindStory,
} from 'ooxml-core/docx/ui';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { NodeSelection, type Transaction } from 'prosemirror-state';
import {
	addBookmark,
	bookmarkNameProblem,
	bookmarkRanges,
	bookmarkSelection,
	deleteBookmark,
	goToBookmark,
	isHiddenBookmark,
	removeBookmark,
	sameBookmarkName,
	type BookmarkAdded,
	type BookmarkOrder,
	type BookmarkRange,
} from './bookmark-commands';
import type { EditorCore } from './editor-core';
import { modelToDoc } from './model-adapter';
import { writeHeaderFooter, writeNotes } from './parts-story-writes';
import { editorSearchStories } from './search-story-host';
import { storyDoc } from './search-stories';
import { showTextBox, textBoxDoc } from './text-box-story-open';

/** What the Bookmark dialog and Go To do with bookmarks, wherever they are. */
export interface BookmarkStories {
	list(options?: { order?: BookmarkOrder; hidden?: boolean }): string[];
	add(name: string): BookmarkAdded;
	remove(name: string): boolean;
	goTo(name: string): boolean;
}

type PartStory = Extract<FindStory, { blocks: unknown }>;

/** A bookmark and the story, and the text box in it, that hold it. */
interface PlacedBookmark extends BookmarkRange {
	/** `main`, a `findStoryKey`, or one of them with the place of a text box. */
	key: string;
	/** The header, footer or note; none for the body. */
	story?: PartStory;
	/** Where the text box is in the body, or in the header's, footer's or note's editor. */
	box?: number;
	/** Set when the bookmark sits inside a nested text box or a group shape. */
	nested?: true;
	/** Where the drawing that holds it is in the text box at `box`; not set in a group. */
	nestedPos?: number;
}

interface BoxBookmark extends BookmarkRange {
	nested?: true;
	nestedPos?: number;
}

const BODY = 'main';
const boxKey = (owner: string, pos: number) => `${owner}/box:${pos}`;

const boxes = new WeakMap<ProseMirrorNode, BoxBookmark[]>();
const blockDocs = new WeakMap<readonly Block[], ProseMirrorNode | null>();

function blocksDoc(blocks: readonly Block[]): ProseMirrorNode | undefined {
	let doc = blockDocs.get(blocks);
	if (doc === undefined) {
		doc = null;
		try {
			doc = modelToDoc({ ...createDocument(), blocks: [...blocks] });
		} catch {
			// Content a co-author's editor wrote in a form this one cannot show.
		}
		blockDocs.set(blocks, doc);
	}
	return doc ?? undefined;
}

/**
 * The bookmarks of a text box or group shape, at the positions of their own story docs,
 * walking nested text boxes and group children recursively.
 */
function boxBookmarks(node: ProseMirrorNode): BoxBookmark[] {
	const { textBoxContent, shape } = node.attrs;
	const hasBox = typeof textBoxContent === 'string' && textBoxContent.includes('"bookmark');
	const hasGroup = typeof shape === 'string' && shape.includes('"bookmark');
	if (!hasBox && !hasGroup) return [];
	const known = boxes.get(node);
	if (known) return known;
	const ranges: BoxBookmark[] = [];
	const collectDoc = (doc: ProseMirrorNode, nested: boolean) => {
		for (const range of bookmarkRanges(doc))
			ranges.push(nested ? { ...range, nested: true } : range);
		doc.descendants((child, childPos) => {
			if (child.type.name !== 'image') return true;
			// `nestedPos` is a place in the outermost text box: the drawing there that holds it.
			for (const { nestedPos: _inner, ...range } of boxBookmarks(child))
				ranges.push({ ...range, nested: true, ...(!nested && { nestedPos: childPos }) });
			return false;
		});
	};
	if (hasBox) {
		const doc = textBoxDoc(node);
		if (doc) collectDoc(doc, false);
	}
	if (hasGroup) {
		const visitGroup = (children: readonly GroupShapeChild[]) => {
			for (const child of children) {
				if (child.textBoxContent?.blocks.length) {
					const childDoc = blocksDoc(child.textBoxContent.blocks);
					if (childDoc) collectDoc(childDoc, true);
				}
				if (child.shape?.groupChildren) visitGroup(child.shape.groupChildren);
			}
		};
		const parsed = shapeOf(shape);
		if (parsed?.groupChildren) visitGroup(parsed.groupChildren);
	}
	boxes.set(node, ranges);
	return ranges;
}

/** The document's bookmarks, story by story; the first of a name counts. */
function documentBookmarks(core: EditorCore): PlacedBookmark[] {
	const body = core.view;
	if (!body) return [];
	const open = editorSearchStories(core).openStory();
	const found: PlacedBookmark[] = [];
	const read = (doc: ProseMirrorNode, key: string, story?: PartStory) => {
		const place = story ? { story } : {};
		for (const range of bookmarkRanges(doc)) found.push({ ...range, ...place, key });
		doc.descendants((node, pos) => {
			if (node.type.name !== 'image') return true;
			for (const range of boxBookmarks(node))
				found.push({
					...range,
					...place,
					key: range.nested ? `${boxKey(key, pos)}/nested` : boxKey(key, pos),
					box: pos,
				});
			return false;
		});
	};
	for (const story of findStories(core.model)) {
		if (story.kind === 'main') read(body.state.doc, BODY);
		else if ('blocks' in story) {
			const key = findStoryKey(story);
			read(open?.key === key ? open.view.state.doc : storyDoc(story), key, story);
		}
	}
	return found;
}

/** The key of the story the ribbon acts on: the open one, else the body. */
function activeKey(core: EditorCore): string {
	const { parts, view } = core;
	if (!parts.activeView()) return BODY;
	const key = parts.activeStoryKey();
	if (key) return key;
	// An open text box is the body's selected drawing.
	return boxKey(BODY, view?.state.selection.from ?? -1);
}

/** Takes `name` out of the stories of `placed`, in a transaction of the body. */
function takeOut(
	core: EditorCore,
	tr: Transaction,
	name: string,
	placed: readonly PlacedBookmark[],
): void {
	const matches = (other: string) => sameBookmarkName(other, name);
	const stories = new Set<string>();
	const inBody = new Set<number>();
	let main = false;
	for (const { story, box } of placed) {
		if (story) stories.add(findStoryKey(story));
		else if (box === undefined) main = true;
		else inBody.add(box);
	}
	if (main) removeBookmark(tr, name);
	for (const pos of inBody) {
		const node = tr.doc.nodeAt(pos);
		if (!node) continue;
		const textBoxContent = textBoxOf(node.attrs.textBoxContent);
		const shape = shapeOf(node.attrs.shape);
		const frame = { ...(textBoxContent && { textBoxContent }), ...(shape && { shape }) };
		const next = withoutFrameBookmarks(frame, matches);
		for (const name of ['textBoxContent', 'shape'] as const)
			if (next[name] !== frame[name]) tr.setNodeAttribute(pos, name, JSON.stringify(next[name]));
	}
	let { model } = core;
	const shared = isSharedDocument(expectDefined(core.view, 'the body').state);
	for (const key of stories) {
		// As the model has it now: an open story may have changed since it was listed.
		const story = findStories(model).find((item) => findStoryKey(item) === key);
		if (!story || !('blocks' in story)) continue;
		const blocks = withoutBookmarks([...story.blocks], matches);
		if ('id' in story) model = writeNotes(tr, model, story.kind, new Map([[story.id, blocks]]));
		else
			model = writeHeaderFooter(
				tr,
				model,
				story.kind === 'header' ? 'headers' : 'footers',
				story.slot,
				story.sectionIndex,
				blocks,
				shared,
			);
	}
}

/** Selects a text box of the body and, where it can be edited in place, the bookmark in it. */
function goToBox(core: EditorCore, pos: number, placed: PlacedBookmark): boolean {
	if (!core.view?.state.doc.nodeAt(pos)) return false;
	const inner = showTextBox(core, pos);
	if (!inner) return true;
	if (placed.nested) {
		if (
			placed.nestedPos !== undefined &&
			inner.state.doc.nodeAt(placed.nestedPos)?.type.name === 'image'
		)
			inner.dispatch(
				inner.state.tr
					.setSelection(NodeSelection.create(inner.state.doc, placed.nestedPos))
					.scrollIntoView(),
			);
		return true;
	}
	const selection = bookmarkSelection(inner.state.doc, placed);
	inner.dispatch(inner.state.tr.setSelection(selection).scrollIntoView());
	return true;
}

export function bookmarkStories(core: EditorCore): BookmarkStories {
	const stories = editorSearchStories(core);
	/** Whether the body, which stores every story, and the stories of `placed` can change. */
	const canChange = (placed: readonly PlacedBookmark[]) =>
		Boolean(core.view?.editable) &&
		(placed.every(({ story }) => !story) || stories.canEditStories());
	return {
		list({ order = 'location', hidden = false } = {}) {
			const names = [...new Set(documentBookmarks(core).map(({ name }) => name))].filter(
				(name) => hidden || !isHiddenBookmark(name),
			);
			return order === 'name' ? names.sort((a, b) => a.localeCompare(b)) : names;
		},
		add(name) {
			const problem = bookmarkNameProblem(name);
			if (problem) return problem;
			const view = core.targetView();
			if (!view) return 'unavailable';
			const active = activeKey(core);
			const others = documentBookmarks(core).filter(
				(placed) => placed.key !== active && sameBookmarkName(placed.name, name),
			);
			if (!others.length) return addBookmark(view, name);
			if (!canChange(others)) return 'unavailable';
			if (view === core.view) {
				const added = addBookmark(view, name, (tr) => takeOut(core, tr, name, others));
				return added === 'added' ? 'moved' : added;
			}
			const added = addBookmark(view, name);
			if (added !== 'added' && added !== 'moved') return added;
			removeOthers(core, name, others);
			return 'moved';
		},
		remove(name) {
			const active = activeKey(core);
			const placed = documentBookmarks(core).filter((item) => item.name === name);
			const others = placed.filter((item) => active === BODY || item.key !== active);
			if (!placed.length || !canChange(others)) return false;
			const view = core.targetView();
			if (others.length < placed.length && !(view && deleteBookmark(view, name))) return false;
			if (others.length) removeOthers(core, name, others);
			return true;
		},
		goTo(name) {
			const placed = documentBookmarks(core).find((item) => item.name === name);
			const view = core.targetView();
			if (!placed || !view) return false;
			const { key, story, box, from, to } = placed;
			if (key === activeKey(core)) return goToBookmark(view, name);
			if (story) {
				// The text box of a header or note has no editor of its own: it is selected there.
				if (box === undefined) {
					stories.showStory(story, from, to);
					if (placed.colFirst !== undefined && placed.colLast !== undefined) {
						const active = core.parts.activeView();
						if (active) goToBookmark(active, name);
					}
				} else stories.showStory(story, box, box + 1);
				return true;
			}
			if (box !== undefined) return goToBox(core, box, placed);
			stories.closeStory();
			return Boolean(core.view && goToBookmark(core.view, name));
		},
	};
}

function removeOthers(core: EditorCore, name: string, placed: readonly PlacedBookmark[]): void {
	const { view } = core;
	if (!view) return;
	const { tr } = view.state;
	takeOut(core, tr, name, placed);
	dispatchIsolatedCommand(view.state, (next) => view.dispatch(next), tr);
}
