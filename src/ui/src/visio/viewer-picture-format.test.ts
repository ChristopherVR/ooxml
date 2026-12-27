// @vitest-environment jsdom
import { describe, expect, it, vi } from 'vitest';
import type { VisioImage } from 'ooxml-core/visio';
import type { ViewerController, ViewerState } from './controller';
import { ViewerPictureFormat } from './viewer-picture-format';

const MENUS = ['picture-brightness', 'picture-contrast', 'picture-crop', 'picture-compression'];

function setup(image: Partial<VisioImage>) {
	const root = document.createElement('div').attachShadow({ mode: 'open' });
	for (const name of MENUS) {
		const menu = document.createElement('button');
		menu.dataset.menu = name;
		menu.setAttribute('label', name);
		root.append(menu);
	}
	const selected = { id: '1', name: '1', pageId: 'p' };
	const state = {
		document: {
			format: 'vsdx',
			pages: [{ id: 'p', shapes: [{ id: '1', name: '1', children: [], image }] }],
		},
		pageIndex: 0,
		selectedShapes: [selected],
		selectedShape: selected,
		loading: false,
		edit: { busy: false, sourceAvailable: true },
	} as never as ViewerState;
	const edit = vi.fn();
	const format = new ViewerPictureFormat(root, { state } as never as ViewerController, edit);
	format.render(state);
	const menu = (name: string) => root.querySelector<HTMLButtonElement>(`[data-menu="${name}"]`)!;
	return { format, edit, menu };
}

describe('Picture Format commands', () => {
	it('says why a metafile takes neither brightness nor a crop', () => {
		const { format, edit, menu } = setup({
			mimeType: 'image/svg+xml',
			sourceMimeType: 'image/x-emf',
		});
		expect(MENUS.map((name) => menu(name).disabled)).toEqual([true, true, true, true]);
		for (const name of ['picture-brightness', 'picture-contrast'])
			expect(menu(name).title).toContain(
				'Brightness and contrast do not change a metafile picture.',
			);
		expect(menu('picture-crop').title).toContain('A metafile picture cannot be cropped here.');
		format.run({ type: 'picture-adjust', brightness: 0.7 });
		format.run({ type: 'picture-crop', crop: 'square' });
		expect(edit).not.toHaveBeenCalled();
	});

	it('offers all of them for a PNG', () => {
		const { format, edit, menu } = setup({ mimeType: 'image/png' });
		expect(MENUS.map((name) => menu(name).disabled)).toEqual([false, false, false, false]);
		format.run({ type: 'picture-adjust', brightness: 0.7 });
		format.run({ type: 'picture-crop', crop: 'square' });
		expect(edit).toHaveBeenCalledTimes(2);
	});
});
