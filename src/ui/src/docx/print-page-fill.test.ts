// @vitest-environment jsdom
import { describe, expect, it } from 'vitest';
import type { DocumentModel, PageFill } from 'ooxml-core/docx';
import { applyPrintPageFill } from './print-page-fill';

const model = (pageFill?: PageFill) =>
	({ blocks: [], ...(pageFill && { pageFill }) }) as unknown as DocumentModel;
const picture = (tile: boolean): PageFill => ({
	kind: 'picture',
	partName: 'word/media/image1.png',
	contentType: 'image/png',
	tile,
});
const property = (element: HTMLElement, name: string) => element.style.getPropertyValue(name);

describe('print page fill', () => {
	it('stretches a gradient over each page as an SVG picture', () => {
		const element = document.createElement('div');
		applyPrintPageFill(
			element,
			model({
				kind: 'gradient',
				gradient: {
					type: 'linear',
					angle: 90,
					stops: [
						{ color: '#FFCC00', position: 0 },
						{ color: '#0066FF', position: 100 },
					],
				},
			}),
		);
		const image = property(element, '--dve-page-image');
		expect(image).toMatch(/^url\("data:image\/svg\+xml,/);
		expect(decodeURIComponent(image)).toContain('<linearGradient id="dve-page-fill"');
		expect(property(element, '--dve-page-image-size')).toBe('100% 100%');
		expect(property(element, '--dve-page-image-repeat')).toBe('no-repeat');
	});

	it('repeats a texture at its own size and stretches a picture', () => {
		const element = document.createElement('div');
		const url = (partName: string, type: string) => `blob:${partName}#${type}`;
		applyPrintPageFill(element, model(picture(true)), url);
		expect(property(element, '--dve-page-image')).toBe(
			'url("blob:word/media/image1.png#image/png")',
		);
		expect(property(element, '--dve-page-image-size')).toBe('auto');
		expect(property(element, '--dve-page-image-repeat')).toBe('repeat');
		applyPrintPageFill(element, model(picture(false)), url);
		expect(property(element, '--dve-page-image-size')).toBe('100% 100%');
	});

	it('repeats a pattern tile in its two colours, a CSS pixel per bitmap pixel', () => {
		const element = document.createElement('div');
		applyPrintPageFill(
			element,
			model({
				kind: 'pattern',
				foreground: '#C00000',
				background: '#FFC000',
				width: 2,
				height: 2,
				mask: '1001',
			}),
		);
		const svg = decodeURIComponent(property(element, '--dve-page-image'));
		expect(svg).toContain('width="2" height="2"');
		expect(svg).toContain('fill="#FFC000"');
		expect(svg).toContain('<path d="M0 0h1v1h-1zM1 1h1v1h-1z" fill="#C00000"/>');
		expect(property(element, '--dve-page-image-size')).toBe('auto');
		expect(property(element, '--dve-page-image-repeat')).toBe('repeat');
	});

	it('clears the fill when the document has none or its picture has no address', () => {
		const element = document.createElement('div');
		applyPrintPageFill(element, model(picture(false)), () => 'blob:x');
		applyPrintPageFill(element, model(picture(false)), () => undefined);
		expect(property(element, '--dve-page-image')).toBe('');
		applyPrintPageFill(element, model(picture(true)), () => 'blob:x');
		applyPrintPageFill(element, model());
		expect(property(element, '--dve-page-image')).toBe('');
		expect(property(element, '--dve-page-image-repeat')).toBe('');
	});
});
