import type { ImagePptxElement, OlePptxElement } from 'pptx-viewer-core';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it, vi } from 'vitest';

import { imgSrc } from './ImageRenderer';
import { renderGroup } from './InkGroupRenderers';
import { OleRenderer } from './OleRenderer';

vi.mock(import('./ImageRenderer'), async (original) => {
	const module = await original();
	return { ...module, imgSrc: vi.fn(module.imgSrc) };
});

const png =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAACklEQVR4nGMAAQAABQABDQottAAAAABJRU5ErkJggg==';
const plainText = 'data:text/plain,diagram-notes';
const frame = { id: 'preview', x: 0, y: 0, width: 90, height: 60 };

describe('grouped picture and embedded object previews', () => {
	it('chooses one checked source for a grouped picture and keeps its raster fallback', () => {
		vi.mocked(imgSrc).mockClear();
		const picture: ImagePptxElement = {
			...frame,
			type: 'image',
			svgData: plainText,
			imageData: png,
		};
		const html = renderToStaticMarkup(renderGroup([picture]));

		expect(imgSrc).toHaveBeenCalledOnce();
		expect(html).toContain('<img');
		expect(html).toContain(`src="${png}"`);
		expect(html).not.toContain(plainText);
	});

	it('renders the OLE preview image without changing its display name', () => {
		const element: OlePptxElement = {
			...frame,
			type: 'ole',
			oleName: 'Quarterly Report',
			previewImageData: png,
		};
		const html = renderToStaticMarkup(<OleRenderer element={element} />);

		expect(html).toContain('<img');
		expect(html).toContain(`src="${png}"`);
		expect(html).toContain('Quarterly Report');
	});

	it('keeps the OLE placeholder when the preview is ordinary text, not an image', () => {
		const element: OlePptxElement = {
			...frame,
			type: 'ole',
			oleName: 'Quarterly Report',
			previewImageData: plainText,
		};
		const html = renderToStaticMarkup(<OleRenderer element={element} />);

		expect(html).not.toContain('<img');
		expect(html).not.toContain(plainText);
		expect(html).toContain('Quarterly Report');
	});
});
