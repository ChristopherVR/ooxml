// The stories Find searches beside the body (`findStories` gives the order), each turned into a
// ProseMirror document the same way its in-place editor builds one, so a match's positions are
// the positions in that editor. Text boxes are image nodes: those of the body are units of the
// Text Boxes story, those inside a header, footer or note follow that story's own text and are
// written back with it. A text box or a comment is a document of its lines, a paragraph each.
import { EditorState, type Transaction } from 'prosemirror-state';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import {
	createDocument,
	type Block,
	type DocumentModel,
	type ReplaceFormatPatch,
} from 'ooxml-core/docx';
import {
	findStories,
	findStoryGroup,
	findStoryKey,
	findStoryScope,
	type FindOptions,
	type FindScope,
	type FindStory,
} from 'ooxml-core/docx/ui';
import { docToModel, modelToDoc } from './model-adapter';
import { bookmarkAnchorsPlugin } from './bookmark-anchors';
import { withMark, withoutMark } from './note-editor';
import { findDocumentMatches, replaceTargets, type DocumentMatch } from './search-document';
import type { ReplacementTarget } from './search-document';
import { schema } from './schema';
import { textBoxDrawingAttrs } from './text-box-commands';

/** One searchable unit: a story, one text box, or one comment of the Comments story. */
export interface SearchUnit {
	readonly story: FindStory;
	/** The unit's identity: the story key, `textBox:<pos>` or `<story key>/textBox:<pos>`. */
	readonly key: string;
	/** The story range it belongs to (see `findStoryGroup`). */
	readonly group: string;
	/** The Find In choice that searches it. */
	readonly scope: Exclude<FindScope, 'all'>;
	readonly doc: ProseMirrorNode;
	/** A text box's position in the body, or in its header, footer or note's document. */
	readonly textBoxPos?: number;
	/** A text box inside a header, footer or note: that story's key and document. */
	readonly ownerKey?: string;
	readonly ownerDoc?: ProseMirrorNode;
	/**
	 * False for a text box Word wrote in a form this editor cannot rewrite, and for a comment whose
	 * source holds more than plain text; other units are always true.
	 */
	readonly replaceable: boolean;
}

export interface StoryMatch extends DocumentMatch {
	readonly unit: SearchUnit;
	/** The unit's index in search order. */
	readonly order: number;
}

/** An open in-place story editor, whose live document stands in for the model's copy. */
export interface OpenStory {
	readonly key: string;
	readonly doc: ProseMirrorNode;
}

/** A text box's matches, rewritten together. */
export interface TextBoxReplacement {
	readonly unit: SearchUnit;
	readonly targets: readonly ReplacementTarget[];
}

const docs = new WeakMap<readonly Block[], ProseMirrorNode>();

/** The editable blocks of a story: a note loses its automatic number mark, as its editor does. */
function editableBlocks(story: FindStory): Block[] {
	if (story.kind === 'footnote' || story.kind === 'endnote')
		return withoutMark([...story.blocks]).editable;
	return story.kind === 'header' || story.kind === 'footer' ? [...story.blocks] : [];
}

/** A header, footer or note as its in-place editor has it. */
export function storyDoc(story: FindStory & { blocks: readonly Block[] }): ProseMirrorNode {
	const cached = docs.get(story.blocks);
	if (cached) return cached;
	const doc = modelToDoc({ ...createDocument(), blocks: editableBlocks(story) });
	docs.set(story.blocks, doc);
	return doc;
}

function textBoxLines(value: unknown): string[] {
	if (typeof value !== 'string') return [];
	try {
		const parsed: unknown = JSON.parse(value);
		return Array.isArray(parsed) ? parsed.map(String) : [];
	} catch {
		return [];
	}
}

function linesDoc(lines: readonly string[]): ProseMirrorNode {
	const paragraph = schema.nodes.paragraph;
	return schema.node(
		'doc',
		null,
		(lines.length ? lines : ['']).map((line) =>
			paragraph.create(null, line ? schema.text(line) : null),
		),
	);
}

/** The text boxes of `doc`: the body's (`owner` omitted) or a header, footer or note's. */
function textBoxUnits(
	doc: ProseMirrorNode,
	owner?: { story: FindStory; key: string },
): SearchUnit[] {
	const story: FindStory = owner?.story ?? { kind: 'textBoxes' };
	const units: SearchUnit[] = [];
	doc.descendants((node, pos) => {
		if (node.type.name !== 'image' || typeof node.attrs.textBoxText !== 'string') return true;
		units.push({
			story,
			key: owner ? `${owner.key}/textBox:${pos}` : `textBox:${pos}`,
			group: findStoryGroup(story),
			scope: findStoryScope(story),
			doc: linesDoc(textBoxLines(node.attrs.textBoxText)),
			textBoxPos: pos,
			...(owner ? { ownerKey: owner.key, ownerDoc: doc } : {}),
			replaceable: Boolean(node.attrs.textBoxEditable),
		});
		return false;
	});
	return units;
}

/** The body only: Find without a story host. */
export function mainUnits(body: ProseMirrorNode): SearchUnit[] {
	const story: FindStory = { kind: 'main' };
	return [{ story, key: 'main', group: 'main', scope: 'main', doc: body, replaceable: true }];
}

/**
 * Every unit of the document in search order, or only those of the Find In choice `scope`. `open`
 * replaces its story's model copy.
 */
export function searchUnits(
	body: ProseMirrorNode,
	model: DocumentModel,
	open?: OpenStory,
	scope: FindScope = 'all',
): SearchUnit[] {
	const comments = new Map((model.comments ?? []).map((comment) => [comment.id, comment]));
	const units = findStories(model).flatMap((story): SearchUnit[] => {
		if (story.kind === 'main') return mainUnits(body);
		if (story.kind === 'textBoxes') return textBoxUnits(body);
		const key = findStoryKey(story);
		const group = findStoryGroup(story);
		const unitScope = findStoryScope(story);
		if (story.kind === 'comment') {
			const comment = comments.get(story.id);
			return [
				{
					story,
					key,
					group,
					scope: unitScope,
					doc: linesDoc(story.text.split('\n')),
					replaceable: !comment?.textReadOnly && !comment?.contentXml,
				},
			];
		}
		const doc = open?.key === key ? open.doc : storyDoc(story);
		return [
			{ story, key, group, scope: unitScope, doc, replaceable: true },
			...textBoxUnits(doc, { story, key }),
		];
	});
	return scope === 'all' ? units : units.filter((unit) => unit.scope === scope);
}

/** Every match in every unit, in search order. */
export function findUnitMatches(
	units: readonly SearchUnit[],
	query: string,
	options: FindOptions,
): StoryMatch[] {
	return units.flatMap((unit, order) =>
		findDocumentMatches(unit.doc, query, options).map((match) => ({ ...match, unit, order })),
	);
}

/** A text box's or comment's lines after the replacements; a paragraph mark starts a line. */
export function replacedLines(unit: SearchUnit, targets: readonly ReplacementTarget[]): string[] {
	const doc = replaceTargets(EditorState.create({ doc: unit.doc }), targets).doc;
	const lines: string[] = [];
	doc.forEach((paragraph) => lines.push(paragraph.textContent));
	return lines;
}

/**
 * Rewrites a text box of `tr`'s document, found at its search position mapped through `tr`'s
 * earlier steps; returns false when it is gone or cannot be rewritten.
 */
export function rewriteTextBox(tr: Transaction, box: TextBoxReplacement): boolean {
	const { unit } = box;
	if (unit.textBoxPos === undefined || !unit.replaceable) return false;
	const pos = tr.mapping.map(unit.textBoxPos, 1);
	const node = tr.doc.nodeAt(pos);
	if (node?.type.name !== 'image' || typeof node.attrs.textBoxText !== 'string') return false;
	const lines = replacedLines(unit, box.targets);
	tr.setNodeMarkup(pos, undefined, {
		...node.attrs,
		textBoxText: JSON.stringify(lines),
		...textBoxDrawingAttrs(lines, node.attrs.textBoxBorder !== false, node.attrs),
	});
	return true;
}

/**
 * A header, footer or note's blocks after the replacements in its text and its text boxes (in its
 * editor's positions), and how many matches changed.
 */
export function replacedStoryBlocks(
	unit: SearchUnit,
	targets: readonly ReplacementTarget[],
	boxes: readonly TextBoxReplacement[],
	replaceFormat?: ReplaceFormatPatch,
): { blocks: Block[]; count: number } {
	const { story } = unit;
	const original = editableBlocks(story);
	const state = EditorState.create({ doc: unit.doc, plugins: [bookmarkAnchorsPlugin()] });
	const tr = replaceTargets(state, targets, replaceFormat);
	let count = targets.length;
	for (const box of boxes) if (rewriteTextBox(tr, box)) count += box.targets.length;
	const { doc } = state.apply(tr);
	const blocks = docToModel(doc, { ...createDocument(), blocks: original }).blocks;
	if (story.kind !== 'footnote' && story.kind !== 'endnote') return { blocks, count };
	return { blocks: withMark(blocks, withoutMark([...story.blocks]).mark), count };
}
