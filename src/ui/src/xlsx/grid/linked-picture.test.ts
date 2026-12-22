// @vitest-environment jsdom
import { afterEach, expect, it } from 'vitest';
import type { PictureFrameLook } from 'ooxml-core/xlsx';
import { provideCustomization, resolveExcelCustomization } from '../customization';
import { paintLinkedPicture } from './linked-picture';
import { createTestContext } from './test-context';

afterEach(() => document.body.replaceChildren());
const picture = { url: 'https://pictures.example/logo.png', description: 'Logo' };
const paint = (value: Parameters<typeof resolveExcelCustomization>[0], url = picture.url) => {
	const ctx = createTestContext();
	const resolved = resolveExcelCustomization(value);
	provideCustomization(ctx, () => resolved);
	const node = document.createElement('div');
	paintLinkedPicture(ctx, node, { ...picture, url }, { w: 80, h: 40 });
	return node;
};

it('requests nothing unless the host allows external content', () => {
	for (const value of [undefined, {}, { allowExternalContent: false }]) {
		const node = paint(value);
		expect(node.querySelector('img')).toBeNull();
		expect(node.textContent).toContain('not downloaded');
		expect(node.title).toContain(picture.url);
	}
});

it('draws the picture without a referrer when the host allows it', () => {
	const node = paint({ allowExternalContent: true });
	const img = node.querySelector('img')!;
	expect(img.src).toBe(picture.url);
	expect(img.getAttribute('referrerpolicy')).toBe('no-referrer');
	expect(img.alt).toBe('Logo');
	img.dispatchEvent(new Event('error'));
	expect(node.textContent).toContain('could not be loaded');
	expect(paint({ allowExternalContent: true }, 'javascript:0').querySelector('img')).toBeNull();
});

it('draws its outline and shadow around the picture', () => {
	const ctx = createTestContext();
	const resolved = resolveExcelCustomization({ allowExternalContent: true });
	provideCustomization(ctx, () => resolved);
	const node = document.createElement('div');
	const color = { kind: 'srgb', value: 'FF0000', transforms: [] } as const;
	const frame = {
		geometry: 'rect',
		line: { widthEmu: 38_100, fill: { kind: 'solid', color } },
	} as unknown as PictureFrameLook;
	paintLinkedPicture(ctx, node, { ...picture, frame }, { w: 80, h: 40 });
	expect(node.querySelectorAll('img')).toHaveLength(1);
	expect(node.querySelector('image')).toBeNull();
	expect(node.querySelector<HTMLElement>('span[aria-hidden]')?.style.boxShadow).toContain('inset');
});

it('neither requests nor shows an address with a password', () => {
	const node = paint({ allowExternalContent: true }, 'https://user:secret@pictures.example/a.png');
	expect(node.querySelector('img')).toBeNull();
	expect(node.title).toBe('');
	expect(node.outerHTML).not.toContain('secret');
});
