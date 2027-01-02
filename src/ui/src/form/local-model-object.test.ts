import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import { isSelfContainedGlb } from 'ooxml-core/drawingml';
import type { OfficeDialogFooterState } from '../dialog/dialog-footer';
import { pickLocalModelObject } from './local-model-object';

const LABELS = {
	heading: '3D Models',
	browse: 'Browse',
	close: 'Close',
	cancel: 'Cancel',
	insert: 'Insert',
	error: 'Cannot insert',
	tooLarge: 'Too large',
	hint: 'Pick the MTL too',
	partial: 'Some is left out',
};
const SQUARE = 'v 0 0 0\nv 1 0 0\nv 1 1 0\nv 0 1 0\nf 1 2 3 4\n';

beforeEach(() => {
	vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
		fillRect() {},
		strokeRect() {},
		fillText() {},
	} as never);
	vi.spyOn(HTMLCanvasElement.prototype, 'toDataURL').mockReturnValue('data:image/png;base64,AA==');
});

afterEach(() => {
	vi.restoreAllMocks();
	document.body.replaceChildren();
});

function open() {
	const host = document.createElement('div');
	document.body.append(host);
	const result = pickLocalModelObject(host, 'model3d', LABELS);
	const body = host.querySelector<HTMLElement>('.office-local-object-picker')!;
	const input = body.querySelector('input')!;
	const footer = host.querySelector<HTMLElement & { state: OfficeDialogFooterState }>(
		'office-ui-dialog-footer',
	)!;
	const insert = () => footer.state.actions.find(({ id }) => id === 'insert')!;
	return {
		result,
		input,
		insert,
		text: (role: string) =>
			Array.from(body.querySelectorAll(`[role=${role}]`), (node) => node.textContent).join('|'),
		hint: () => Array.from(body.querySelectorAll('p'), (node) => node.textContent),
		async pick(...files: [name: string, text: string][]) {
			Object.defineProperty(input, 'files', {
				configurable: true,
				value: files.map(([name, text]) => new File([text], name)),
			});
			input.dispatchEvent(new Event('change'));
			await vi.waitFor(() => expect(body.getAttribute('aria-busy')).toBe('false'));
		},
		press: () =>
			footer.dispatchEvent(
				new CustomEvent('office-dialog-footer-request', { detail: { id: 'insert' } }),
			),
	};
}

it('takes the model formats together with the files of an OBJ, and says what is not read', () => {
	const dialog = open();
	expect(dialog.input.multiple).toBe(true);
	expect(dialog.input.accept).toBe('.glb,.obj,.stl,.ply,.3mf,.mtl,.png,.jpg,.jpeg');
	expect(dialog.hint()).toEqual(['GLB, OBJ, STL, PLY, 3MF', 'Pick the MTL too']);
	expect(dialog.insert().disabled).toBe(true);
});

it('converts the picked model to a GLB and inserts it', async () => {
	const dialog = open();
	await dialog.pick(['a.obj', `mtllib a.mtl\nusemtl Red\n${SQUARE}`], ['a.mtl', 'newmtl Red']);
	expect(dialog.text('status')).toBe('a.obj, a.mtl');
	expect(dialog.insert().disabled).toBe(false);
	dialog.press();
	const item = await dialog.result;
	expect(item).toMatchObject({ kind: 'model3d', name: 'a.obj', metersPerModelUnit: 1 });
	expect(isSelfContainedGlb(new Uint8Array(item!.bytes))).toBe(true);
});

it('says before Insert that part of a model is left out, and refuses one it cannot read', async () => {
	const dialog = open();
	await dialog.pick(['a.obj', `mtllib a.mtl\n${SQUARE}`]);
	expect(dialog.text('status')).toBe('a.objSome is left out');
	expect(dialog.insert().disabled).toBe(false);
	await dialog.pick(['a.fbx', 'Kaydara']);
	expect(dialog.text('status')).toBe('a.fbx');
	expect(dialog.text('alert')).toBe('Cannot insert');
	expect(dialog.insert().disabled).toBe(true);
});

it('says that a model is too large rather than that it is no model', async () => {
	const dialog = open();
	const big = new File(['x'], 'a.glb');
	Object.defineProperty(big, 'size', { value: 32 * 1024 * 1024 + 1 });
	Object.defineProperty(dialog.input, 'files', { configurable: true, value: [big] });
	dialog.input.dispatchEvent(new Event('change'));
	await vi.waitFor(() => expect(dialog.text('alert')).toBe('Too large'));
});
