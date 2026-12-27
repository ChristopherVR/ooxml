// The selected WordArt, whether this editor or Word made it, and changes of it. Loaded with the
// WordArt dialog and with the handles of a transform.
import { EditorState, NodeSelection } from 'prosemirror-state';
import { Fragment, Slice, type Node as ProseMirrorNode } from 'prosemirror-model';
import { createDocument, type TextBoxContent } from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
import { closeHistory } from 'prosemirror-history';
import type { WordArtText } from 'ooxml-core/drawingml';
import {
	editOfficeWordArt,
	officeWordArt,
	shapeOf,
	textBoxOf,
	trackChangesPluginKey,
	type WordArtDocument,
} from 'ooxml-core/docx/ui';
import { docToModel, modelToDoc } from './model-adapter';
import { selectedTextBox, updateTextBox } from './text-box-commands';

export interface SelectedWordArt extends WordArtText {
	pos: number;
	node: ProseMirrorNode;
	/** Writes `next` as one undo step. */
	apply(view: EditorView, next: WordArtText): boolean;
}

/** The position in `doc` of character `at` of its text, a paragraph's end counting as one. */
function textPosition(doc: ProseMirrorNode, at: number): number {
	let left = at;
	let found: number | undefined;
	doc.forEach((paragraph, offset) => {
		if (found !== undefined) return;
		let end = offset + 1;
		paragraph.forEach((node, inside) => {
			if (found !== undefined || node.marks.some((mark) => mark.type.name === 'deletion')) return;
			const start = offset + 1 + inside;
			if (left <= node.nodeSize && (left || !inside)) found = start + left;
			else left -= node.nodeSize;
			end = start + node.nodeSize;
		});
		if (found === undefined && !left) found = end;
		left--;
	});
	return found ?? doc.content.size - 1;
}

/**
 * `content` with `text`, when Track Changes is on: what differs is recorded in the box as typing it
 * there is, by the document's own plugin. Undefined when nothing is recorded.
 */
function recordedText(
	{ plugins }: EditorState,
	content: TextBoxContent,
	text: string,
): TextBoxContent | undefined {
	const plugin = plugins.find(({ spec }) => spec.key === trackChangesPluginKey);
	const doc = plugin && modelToDoc({ ...createDocument(), blocks: content.blocks });
	if (!doc) return undefined;
	const before = officeWordArt(content)?.text ?? '';
	let start = 0;
	while (start < Math.min(before.length, text.length) && before[start] === text[start]) start++;
	let end = 0;
	const most = Math.min(before.length, text.length) - start;
	while (end < most && before.at(-1 - end) === text.at(-1 - end)) end++;
	const state = EditorState.create({ doc, plugins: [plugin] });
	const from = textPosition(doc, start);
	const to = Math.max(from, textPosition(doc, before.length - end));
	const marks = doc
		.resolve(from)
		.marks()
		.filter(({ type }) => type.name !== 'deletion');
	const paragraph = doc.resolve(from).parent;
	const added = text
		.slice(start, text.length - end)
		.split('\n')
		.map((line) =>
			paragraph.type.create(paragraph.attrs, line ? doc.type.schema.text(line, marks) : null),
		);
	const tr = state.tr.replace(from, to, new Slice(Fragment.from(added), 1, 1));
	const { doc: next } = state.apply(tr);
	const { blocks } = docToModel(next, { ...createDocument(), blocks: content.blocks });
	const recorded = JSON.stringify(blocks).includes('"revision"');
	return recorded ? { ...content, blocks } : undefined;
}

export function selectedWordArt(
	state: EditorState,
	document?: WordArtDocument,
): SelectedWordArt | undefined {
	const { selection } = state;
	if (!(selection instanceof NodeSelection)) return undefined;
	const { node, from: pos } = selection;
	const box = selectedTextBox(state);
	const own = box?.settings.wordArt;
	if (box && own) {
		const text = box.settings.lines.join('\n');
		return {
			...{ text, style: own, pos, node },
			apply(view, next) {
				const same = next.text === text;
				const lines = same ? box.settings.lines : next.text.split('\n');
				return updateTextBox(view, pos, { ...box.settings, lines, wordArt: next.style }, same);
			},
		};
	}
	const { attrs } = node;
	const shape = shapeOf(attrs.shape);
	if (box || !shape || shape.legacyVml || shape.groupChildren || attrs.vmlFloat || attrs.vmlPicture)
		return undefined;
	const content = textBoxOf(attrs.textBoxContent);
	const look = officeWordArt(content, document);
	if (!content || !look) return undefined;
	return {
		...{ text: look.text, style: look.style, pos, node },
		apply(view, next) {
			if (!view.editable || view.state.doc.nodeAt(pos) !== node) return false;
			const recorded = next.text !== look.text && recordedText(view.state, content, next.text);
			const written = recorded
				? editOfficeWordArt(
						recorded,
						{ text: officeWordArt(recorded, document)?.text ?? next.text, style: next.style },
						document,
					)
				: editOfficeWordArt(content, next, document);
			const changed = JSON.stringify(written);
			if (changed === JSON.stringify(content)) return true;
			const tr = view.state.tr.setNodeMarkup(pos, undefined, {
				...attrs,
				textBoxContent: changed,
				...(attrs.textBoxText && { textBoxText: JSON.stringify(next.text.split('\n')) }),
			});
			// The text records its revisions itself; the box is not replaced by another one.
			tr.setMeta(trackChangesPluginKey, { tracked: true });
			view.dispatch(closeHistory(tr.setSelection(NodeSelection.create(tr.doc, pos))));
			return true;
		},
	};
}
