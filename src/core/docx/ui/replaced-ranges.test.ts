import { expect, it } from 'vitest';
import { Schema } from 'prosemirror-model';
import { EditorState } from 'prosemirror-state';
import { replacedRanges } from './changed-ranges';

const schema = new Schema({ nodes: { doc: { content: 'text*' }, text: {} } });

it('pairs each changed range with what it replaced, over any order of steps', () => {
	let seed = 7;
	const random = (below: number) => (seed = (seed * 48271) % 2147483647) % below;
	for (let round = 0; round < 200; round++) {
		const doc = schema.node('doc', null, [schema.text('abcdefghijklmnopqrstuvwxyz'.repeat(3))]);
		const { tr } = EditorState.create({ doc });
		for (let step = 0; step < 12; step++) {
			const from = random(tr.doc.content.size + 1);
			const to = Math.min(tr.doc.content.size, from + random(5));
			const text = 'XYZ'.slice(0, random(4));
			if (text) tr.insertText(text, from, to);
			else tr.delete(from, to);
		}
		const before = doc.textContent;
		const after = tr.doc.textContent;
		// Putting back what each range replaced gives the old text, so nothing outside them changed.
		let rebuilt = '';
		let at = 0;
		for (const { from, to, old } of replacedRanges(tr.mapping.maps)) {
			expect(from).toBeGreaterThanOrEqual(at);
			rebuilt += after.slice(at, from) + before.slice(old.from, old.to);
			expect(rebuilt).toHaveLength(old.to);
			at = to;
		}
		expect(rebuilt + after.slice(at)).toBe(before);
	}
});
