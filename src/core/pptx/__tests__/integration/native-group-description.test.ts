import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { PptxHandler, type PptxData } from '../../index';

function groups(data: PptxData) {
	const outer = data.slides[0]?.elements.find((el) => el.name === 'Outer comparison');
	if (outer?.type !== 'group') throw new Error('Expected the native outer group');
	const inner = outer.children.find((el) => el.name === 'Inner comparison');
	if (inner?.type !== 'group') throw new Error('Expected the native inner group');
	return { outer, inner };
}

it('reads, edits and clears accessibility text on native nested groups', async () => {
	const fixture = new URL('../fixtures/native-group-description.pptx', import.meta.url);
	const file = await readFile(fixture);
	const handler = new PptxHandler();
	const reader = new PptxHandler();
	try {
		const data = await handler.load(new Uint8Array(file).buffer);
		const { outer, inner } = groups(data);
		expect(outer).toMatchObject({
			altText: 'Three grouped shapes',
			title: 'Outer original title',
		});
		expect(inner).toMatchObject({
			altText: 'Two inner shapes',
			title: 'Inner original title',
		});
		outer.altText = 'Grouped status indicators';
		outer.title = 'Outer edited title';
		inner.altText = '';
		const saved = await handler.save(data.slides);
		const updated = groups(await reader.load(saved));
		expect(updated.outer).toMatchObject({
			altText: 'Grouped status indicators',
			title: 'Outer edited title',
		});
		expect(updated.inner.altText).toBeUndefined();
		expect(updated.inner.title).toBe('Inner original title');
		expect(updated.inner.children.find((el) => el.name === 'Native shape 0')).toMatchObject({
			altText: 'Shape 0 alt',
		});
	} finally {
		handler.dispose();
		reader.dispose();
	}
});
