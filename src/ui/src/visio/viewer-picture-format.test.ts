// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { VisioImage } from 'ooxml-core/visio';
import type { ViewerController, ViewerState } from './controller';
import { PICTURE_STRINGS } from './locales/picture';
import { registerViewerControls } from './office-ui';
import { ViewerPictureFormat } from './viewer-picture-format';

const MENUS = ['picture-brightness', 'picture-contrast', 'picture-crop', 'picture-compression'];
const settle = () => new Promise((resolve) => setTimeout(resolve));

function setup(image: Partial<VisioImage>) {
	const host = document.createElement('div');
	document.body.append(host);
	const root = host.attachShadow({ mode: 'open' });
	for (const name of MENUS) {
		const menu = document.createElement('button');
		menu.dataset.menu = name;
		menu.setAttribute('label', name);
		root.append(menu);
	}
	const more = document.createElement('button');
	more.setAttribute('command', 'picture-dialog');
	more.setAttribute('label', 'Format Picture...');
	root.append(more);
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
	const applyEdits = vi.fn();
	const format = new ViewerPictureFormat(
		root,
		{ state, applyEdits, documentGeneration: 1, destroyed: false } as never as ViewerController,
		edit,
	);
	format.render(state);
	const menu = (name: string) => root.querySelector<HTMLButtonElement>(`[data-menu="${name}"]`)!;
	const command = (name: string) => root.querySelector<HTMLButtonElement>(`[command="${name}"]`)!;
	return { root, state, format, edit, applyEdits, menu, command };
}
/** The dialog, its fields and its footer buttons. */
async function openDialog(view: ReturnType<typeof setup>) {
	view.format.run({ type: 'picture-dialog' });
	await vi.waitFor(() => expect(view.root.querySelector('.picture-dialog')).not.toBeNull());
	const field = (name: string) => view.root.querySelector<HTMLInputElement>(`[name="${name}"]`)!;
	const press = (name: string) =>
		view.root
			.querySelector(`[command="picture-dialog-${name}"]`)!
			.dispatchEvent(new CustomEvent('office-command'));
	return { field, press, alert: () => view.root.querySelector('[role="alert"]')!.textContent };
}

registerViewerControls();
afterEach(() => document.body.replaceChildren());

describe('Picture Format commands', () => {
	it('says why a metafile takes no adjustment, and crops it', async () => {
		const { format, edit, menu, command } = setup({
			mimeType: 'image/svg+xml',
			sourceMimeType: 'image/x-emf',
		});
		expect(MENUS.map((name) => menu(name).disabled)).toEqual([true, true, false, true]);
		for (const button of [
			menu('picture-brightness'),
			menu('picture-contrast'),
			command('picture-dialog'),
		])
			expect(button.title).toContain('Picture adjustments do not change a metafile picture.');
		format.run({ type: 'picture-adjust', brightness: 0.7 });
		format.run({ type: 'picture-dialog' });
		await settle();
		expect(edit).not.toHaveBeenCalled();
		format.run({ type: 'picture-crop', crop: 'square' });
		expect(edit).toHaveBeenCalledOnce();
	});

	it('offers all of them for a PNG', () => {
		const { format, edit, menu } = setup({ mimeType: 'image/png' });
		expect(MENUS.map((name) => menu(name).disabled)).toEqual([false, false, false, false]);
		format.run({ type: 'picture-adjust', brightness: 0.7 });
		format.run({ type: 'picture-crop', crop: 'square' });
		expect(edit).toHaveBeenCalledTimes(2);
	});

	it('sets only the adjustments that changed, in one edit', async () => {
		const view = setup({ mimeType: 'image/png', opacity: 0.71, blur: 0.29, gamma: 2 });
		const { field, press } = await openDialog(view);
		expect(
			['brightness', 'contrast', 'gamma', 'transparency', 'blur', 'sharpen', 'denoise'].map(
				(name) => field(name).value,
			),
		).toEqual(['50', '50', '2', '29', '29', '0', '0']);
		field('sharpen').value = '40';
		field('gamma').value = '1.5';
		press('ok');
		expect(view.edit).toHaveBeenCalledOnce();
		await view.edit.mock.calls[0]![0]();
		expect(view.applyEdits).toHaveBeenCalledWith([
			{ type: 'set-picture-adjust', pageId: 'p', shapeId: '1', gamma: 1.5, sharpen: 0.4 },
		]);
		expect(view.root.querySelector('.picture-dialog')).toBeNull();
	});

	it('resets every adjustment, and says which value it cannot take', async () => {
		const view = setup({ mimeType: 'image/png', opacity: 0.5, denoise: 1 });
		const { field, press, alert } = await openDialog(view);
		field('blur').value = '140';
		press('ok');
		expect(alert()).toBe('Blur (%): enter a number from 0 to 100.');
		expect(view.edit).not.toHaveBeenCalled();
		press('reset');
		press('ok');
		await view.edit.mock.calls[0]![0]();
		expect(view.applyEdits).toHaveBeenCalledWith([
			{ type: 'set-picture-adjust', pageId: 'p', shapeId: '1', transparency: 0, denoise: 0 },
		]);
	});

	it('closes when another shape is selected', async () => {
		const view = setup({ mimeType: 'image/png' });
		await openDialog(view);
		view.format.render(view.state);
		expect(view.root.querySelector('.picture-dialog')).not.toBeNull();
		view.format.render({ ...view.state, selectedShapes: [] });
		expect(view.root.querySelector('.picture-dialog')).toBeNull();
	});

	it('has every text of the dialog in every language', () => {
		const [first, ...others] = Object.values(PICTURE_STRINGS).map((texts) => Object.keys(texts));
		for (const keys of others) expect(keys).toEqual(first);
	});
});
