import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { forcesTrackChanges } from 'ooxml-core/docx/ui';
import { VbaHostError, wordVbaHost } from 'ooxml-core/vba/run';
import { DEFAULT_FILE_NAME } from './editor-attributes';
import type { EditorCore } from './editor-core';

function bodyStory(doc: ProseMirrorNode) {
	const paragraphs: {
		start: number;
		end: number;
		pos: number;
		editableOffsets: boolean;
		cellEnd: boolean;
	}[] = [];
	const chunks: string[] = [];
	let start = 0;
	doc.descendants((node, pos, parent, index) => {
		if (node.type.name !== 'paragraph') return true;
		const text = node.textBetween(0, node.content.size, '', (leaf) =>
			leaf.type.name === 'hardBreak' ? '\v' : '\uFFFC',
		);
		const end = start + text.length;
		const cellEnd = parent?.type.name === 'tableCell' && index === parent.childCount - 1;
		paragraphs.push({
			start,
			end,
			pos: pos + 1,
			editableOffsets: text.length === node.content.size,
			cellEnd,
		});
		const mark = cellEnd ? '\r\u0007' : '\r';
		chunks.push(text, mark);
		start = end + mark.length;
		return false;
	});
	return { text: chunks.join('') || '\r', paragraphs };
}

export function documentVbaHost(core: EditorCore) {
	let current: ProseMirrorNode | undefined;
	let snapshot: ReturnType<typeof bodyStory> | undefined;
	const story = (doc: ProseMirrorNode) => {
		if (!snapshot || current !== doc) {
			current = doc;
			snapshot = bodyStory(doc);
		}
		return snapshot;
	};
	return wordVbaHost({
		name: () => core.shell.chrome?.fileName ?? core.pendingFileName ?? DEFAULT_FILE_NAME,
		text: () => {
			const view = core.view;
			return view && !view.isDestroyed ? story(view.state.doc).text : '\r';
		},
		replaceText: ({ start, end }, value) => {
			const view = core.view;
			if (!view || view.isDestroyed || !view.editable || core.collab.active)
				throw new VbaHostError(70, 'The document is read-only.');
			if (core.model.trackChanges || forcesTrackChanges(core.model.protection))
				throw new VbaHostError(4605, 'Range.Text editing requires Track Changes to be off.');
			const { doc } = view.state;
			const { paragraphs, text } = story(doc);
			const paragraph = paragraphs.find((item) => item.start <= start && start <= item.end);
			const keepsFinalMark =
				paragraph && !paragraph.cellEnd && paragraph.end + 1 === end && end === text.length;
			const to = keepsFinalMark ? end - 1 : end;
			if (
				!paragraph?.editableOffsets ||
				to > paragraph.end ||
				/[\p{Cs}\u0000-\u001f\ufffe\uffff]/u.test(value)
			)
				throw new VbaHostError(4605, 'Range.Text can replace plain text within one paragraph.');
			const fromPos = paragraph.pos + start - paragraph.start;
			const toPos = paragraph.pos + to - paragraph.start;
			const selected = text.slice(start, to);
			if (/[\p{Cs}\uFFFC]/u.test(selected) || /[\uDC00-\uDFFF]/u.test(text.charAt(start)))
				throw new VbaHostError(
					4605,
					'The range contains part of a character or an embedded object.',
				);
			if (selected !== value) {
				view.dispatch(view.state.tr.insertText(value, fromPos, toPos));
				if (view.state.doc === doc) throw new VbaHostError(4605, 'The selected text is protected.');
			}
			return start + value.length + (keepsFinalMark ? 1 : 0);
		},
	});
}
