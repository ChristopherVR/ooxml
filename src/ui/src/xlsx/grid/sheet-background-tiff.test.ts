// @vitest-environment jsdom
// A sheet background that is a TIFF, which browsers do not draw, is shown from a PNG of it.
import { createWorkbook } from 'ooxml-core/xlsx';
import { afterEach, expect, it, vi } from 'vitest';
import { PNG_SIGNATURE, tiffTestPicture } from '../../tiff-picture.fixtures';
import { mountGrid } from './index';
import { createTestContext } from './test-context';

let dispose: (() => void) | undefined;
afterEach(() => {
	dispose?.();
	dispose = undefined;
	document.body.replaceChildren();
});

it('draws a TIFF sheet background from a PNG of it once that is ready', async () => {
	const workbook = createWorkbook();
	const tiff = tiffTestPicture();
	const parts = new Map([['xl/media/image1.tiff', tiff]]);
	(workbook as { source?: unknown }).source = { parts };
	workbook.sheets[0]!.backgroundPicture = {
		partName: 'xl/media/image1.tiff',
		contentType: 'image/tiff',
	};
	const ctx = createTestContext(workbook);
	const container = document.createElement('div');
	ctx.root.append(container);
	dispose = mountGrid(ctx, container);
	const view = () => ctx.root.querySelector<HTMLElement>('.xg-view')!;
	await vi.waitFor(() => expect(view().hasAttribute('data-sheet-background')).toBe(true));
	const background = view().style.getPropertyValue('--xg-background');
	const base64 = /^url\("data:image\/png;base64,([^"]+)"\)$/.exec(background)?.[1];
	expect(base64).toBeDefined();
	const png = Uint8Array.from(atob(base64!), (char) => char.charCodeAt(0));
	expect([...png.slice(0, 8)]).toEqual(PNG_SIGNATURE);
	// The file keeps its TIFF.
	expect(parts.get('xl/media/image1.tiff')).toBe(tiff);
});
