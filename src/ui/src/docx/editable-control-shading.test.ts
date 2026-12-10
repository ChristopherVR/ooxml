import { describe, expect, it } from 'vitest';
import { Schema } from 'prosemirror-model';
import { markSpecs, runToInlineNodes } from 'ooxml-core/docx/ui';
import type { EditorCore } from './editor-core';
import { editableControlShading } from './editable-control-shading';

const schema = new Schema({
	nodes: {
		doc: { content: 'paragraph+' },
		paragraph: { content: 'inline*' },
		text: { group: 'inline' },
	},
	marks: markSpecs,
});
// One open inline control, "Ref" at 1-4.
const doc = schema.node('doc', null, [
	schema.node(
		'paragraph',
		null,
		runToInlineNodes(
			{ text: 'Ref', contentControl: { id: '1', level: 'inline', kind: 'richText' } },
			schema,
		),
	),
]);
const shading = (edit?: string) =>
	editableControlShading({
		view: { state: { doc } },
		highlightEditableControls: true,
		canEditBody: () => true,
		model: { protection: edit && { enforced: true, edit } },
	} as unknown as EditorCore)();

describe('editableControlShading', () => {
	it('shades an open control the reader can type in', () => {
		expect(shading()).toEqual([{ from: 1, to: 4 }]);
		expect(shading('forms')).toEqual([{ from: 1, to: 4 }]);
	});

	it('shades nothing when Restrict Editing allows only reading or comments', () => {
		expect(shading('readOnly')).toEqual([]);
		expect(shading('comments')).toEqual([]);
	});
});
