import { afterEach, expect, it, vi } from 'vitest';
import { ProductVba } from './product';

afterEach(() => document.body.replaceChildren());

const settled = () => new Promise((resolve) => setTimeout(resolve, 20));

it('follows `disable-macros` while its editor is connected, also after a reattach', async () => {
	const editor = document.createElement('div');
	const vba = new ProductVba(editor, () => null);
	document.body.append(editor);
	vba.mount();
	const dispose = vi.spyOn(vba, 'dispose');
	editor.toggleAttribute('disable-macros', true);
	await vi.waitFor(() => expect(dispose).toHaveBeenCalledTimes(1));

	editor.remove();
	vba.dispose();
	dispose.mockClear();
	editor.toggleAttribute('disable-macros', false);
	editor.toggleAttribute('disable-macros', true);
	await settled();
	expect(dispose).not.toHaveBeenCalled();

	editor.toggleAttribute('disable-macros', false);
	document.body.append(editor);
	vba.mount();
	expect(vba.enabled).toBe(true);
	editor.toggleAttribute('disable-macros', true);
	await vi.waitFor(() => expect(dispose).toHaveBeenCalledTimes(1));
	vba.destroy();
});

it('follows `disable-macros` when macros open in an editor that loaded before it was attached', async () => {
	const editor = document.createElement('div');
	const vba = new ProductVba(editor, () => null);
	vba.document();
	document.body.append(editor);
	await vba.open('macros');
	const dispose = vi.spyOn(vba, 'dispose');
	editor.toggleAttribute('disable-macros', true);
	await vi.waitFor(() => expect(dispose).toHaveBeenCalledTimes(1));
	vba.destroy();
	editor.remove();
});
