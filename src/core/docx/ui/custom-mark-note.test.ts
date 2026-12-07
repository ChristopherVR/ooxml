import { Schema } from 'prosemirror-model';
import { expect, it } from 'vitest';

import { noteReferenceNodeSpec } from './break-note-schema';
import { inlineNodeRun, runToInlineNodes } from './run-adapter';

it('preserves a custom mark through the editor with no default superscript', () => {
	const schema = new Schema({
		nodes: {
			doc: { content: 'paragraph+' },
			paragraph: { content: 'inline*' },
			text: { group: 'inline' },
			noteReference: noteReferenceNodeSpec,
		},
	});
	const reference = { kind: 'footnote' as const, id: '2', customMark: '*' };
	const [node] = runToInlineNodes({ text: '', noteReference: reference }, schema);
	expect(inlineNodeRun(node!)).toEqual({ text: '', noteReference: reference });
	expect(node?.textContent).toBe('*');
	const tag = (current: typeof node) =>
		Array.isArray(noteReferenceNodeSpec.toDOM?.(current!)) &&
		(noteReferenceNodeSpec.toDOM!(current!) as readonly unknown[])[0];
	expect(tag(node)).toBe('span');
	const [raised] = runToInlineNodes(
		{ text: '', noteReference: reference, verticalAlign: 'superscript' },
		schema,
	);
	expect(tag(raised)).toBe('sup');
});
