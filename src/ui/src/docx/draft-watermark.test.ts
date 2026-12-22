import type { Block } from 'ooxml-core/docx';
import { expect, it } from 'vitest';
import { renderStoryPreview } from './story-render';

it('leaves watermarks out of the Draft view preview of a header', () => {
	const image = { relId: '', partName: '', contentType: '', widthPx: 10, heightPx: 10 };
	const watermark = { ...image, unsupported: 'Watermark' };
	const picture = { partName: 'word/media/a.png', contentType: 'image/png' };
	const blocks = [
		{
			id: 'p',
			type: 'paragraph',
			style: 'Normal',
			runs: [
				{ text: 'Header' },
				{ text: '', image: { ...watermark, watermark: { text: 'DRAFT' } } },
				{ text: '', image: { ...watermark, pictureWatermark: picture } },
			],
		},
	] as unknown as Block[];
	const host = document.createElement('div');
	host.append(renderStoryPreview(blocks, undefined));
	expect(host.textContent).toBe('Header');
	expect(host.querySelector('.dve-image-placeholder')).toBeNull();
});
