import { PptxHandler } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { BACKSTAGE_TEMPLATES, backstagePresentationBytes } from '../render/backstage';

async function open(templateId: string) {
	const bytes = await backstagePresentationBytes(templateId);
	const handler = new PptxHandler();
	try {
		const { buffer, byteOffset, byteLength } = bytes;
		return await handler.load(buffer.slice(byteOffset, byteOffset + byteLength) as ArrayBuffer);
	} finally {
		handler.dispose();
	}
}

describe('backstagePresentationBytes', () => {
	it.each(BACKSTAGE_TEMPLATES.map(({ id }) => id))('opens %s as one empty slide', async (id) => {
		const { slides } = await open(id);
		expect(slides).toHaveLength(1);
		expect(slides[0]?.elements).toEqual([]);
	});

	it('keeps the background of a template', async () => {
		const [linear, radial, plain] = await Promise.all([open('warm'), open('earth'), open('blank')]);
		expect(linear.slides[0]?.backgroundGradient?.toLowerCase()).toContain('#d94b20');
		expect(radial.slides[0]?.backgroundGradient).toMatch(/^radial-gradient/u);
		expect(plain.slides[0]?.backgroundGradient).toBeUndefined();
	});

	it('gives an unknown template a plain slide', async () => {
		expect((await open('nothing')).slides).toHaveLength(1);
	});
});
