import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { PptxHandler, type PptxData } from '../../index';

function groups(data: PptxData) {
	const outer = data.slides[0]?.elements.find((el) => el.name === 'Outer comparison');
	if (outer?.type !== 'group') throw new Error('Expected the native outer group');
	const inner = outer.children.find((el) => el.name === 'Inner comparison');
	if (inner?.type !== 'group') throw new Error('Expected the native inner group');
	return { outer, inner };
}

it('saves independent visibility changes for a native group and a nested group', async () => {
	const fixture = new URL('../fixtures/native-group-description.pptx', import.meta.url);
	const handler = new PptxHandler();
	const reader = new PptxHandler();
	const reopened = new PptxHandler();
	try {
		const data = await handler.load(new Uint8Array(await readFile(fixture)).buffer);
		const { outer, inner } = groups(data);
		outer.hidden = true;
		inner.hidden = true;
		const hidden = await handler.save(data.slides);
		const loaded = await reader.load(hidden);
		const both = groups(loaded);
		expect(both.outer.hidden).toBe(true);
		expect(both.inner.hidden).toBe(true);

		both.outer.hidden = false;
		const visible = await reopened.load(await reader.save(loaded.slides));
		const nested = groups(visible);
		expect(nested.outer.hidden).toBeUndefined();
		expect(nested.inner.hidden).toBe(true);
		expect(nested.inner.altText).toBe('Two inner shapes');
		nested.inner.hidden = false;
		const zip = await JSZip.loadAsync(await reopened.save(visible.slides));
		const xml = await zip.file('ppt/slides/slide1.xml')?.async('string');
		expect(xml).toContain('Inner comparison');
		expect(xml).not.toMatch(/<p:cNvPr[^>]*\shidden=/u);
	} finally {
		handler.dispose();
		reader.dispose();
		reopened.dispose();
	}
});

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
