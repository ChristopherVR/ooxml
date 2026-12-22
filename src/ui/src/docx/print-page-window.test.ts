// @vitest-environment jsdom
import { describe, expect, it } from 'vitest';
import { PrintPageWindow } from './print-page-window';

function windowOf(count: number) {
	const root = document.createElement('div');
	const pages = new PrintPageWindow(root, true);
	const sheets = Array.from({ length: count }, () => document.createElement('div'));
	for (const sheet of sheets)
		pages.add(sheet, () => {
			sheet.append(document.createElement('p'));
			return () => undefined;
		});
	return { pages, sheets };
}
const mounted = (sheets: HTMLElement[]) =>
	sheets.flatMap((sheet, index) => (sheet.childElementCount ? [index] : []));

describe('PrintPageWindow', () => {
	it('mounts the window around the centre and drops pages that leave it', () => {
		const { pages, sheets } = windowOf(14);
		pages.show(0);
		expect(mounted(sheets)).toEqual([0, 1, 2]);
		pages.show(9);
		expect(mounted(sheets)).toEqual([7, 8, 9, 10, 11]);
	});

	it('leaves the preview of a picture out of a snapshot, and on the page', () => {
		const { pages, sheets } = windowOf(3);
		pages.show(0);
		const picture = document.createElement('img');
		picture.style.visibility = 'hidden';
		const preview = document.createElement('img');
		preview.className = 'dve-print-picture-preview';
		sheets[0]!.append(picture, preview);
		const images = pages.snapshot(0)!.querySelectorAll('img');
		expect(images).toHaveLength(1);
		expect(images[0]!.style.visibility).toBe('');
		expect(sheets[0]!.querySelectorAll('img')).toHaveLength(2);
		expect(picture.style.visibility).toBe('hidden');
	});

	it('keeps pinned pages mounted while the window moves away', () => {
		const { pages, sheets } = windowOf(14);
		pages.show(0, [0, undefined]);
		pages.show(9, [0]);
		expect(mounted(sheets)).toEqual([0, 7, 8, 9, 10, 11]);
		pages.show(9, 3);
		expect(mounted(sheets)).toEqual([3, 7, 8, 9, 10, 11]);
	});
});
