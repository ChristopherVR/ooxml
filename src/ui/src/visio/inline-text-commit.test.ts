import { afterEach, describe, expect, it, vi } from 'vitest';
import { editVsdx, parseVsdx, type VisioEdit } from 'ooxml-core/visio';
import { ViewerController } from './controller';
import { mountDiagramCanvas } from './building-blocks';
import { TYPED_TEXT_KEPT } from './kept-text';
import { createVsdxFixture } from './__fixtures__/fixture.mjs';

afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

async function surface(options: { gate?: Promise<void>; fail?: Error | undefined } = {}) {
	const second = { type: 'create-rectangle', pageId: '1', shapeId: '2' } as const;
	const { bytes } = await editVsdx(await createVsdxFixture('Movable'), [
		{ ...second, x: 5, y: 5, width: 1, height: 1 },
	]);
	const edits: VisioEdit[][] = [];
	const controller = new ViewerController(
		parseVsdx,
		vi.fn(),
		async (source, commands) => {
			edits.push([...commands]);
			await options.gate;
			if (options.fail) throw options.fail;
			const result = await editVsdx(source, commands);
			return { ...result, document: await parseVsdx(result.bytes) };
		},
		async () => 'unused',
	);
	controller.canEdit = true;
	await controller.load(bytes);
	vi.spyOn(Element.prototype, 'getBoundingClientRect').mockImplementation(function (this: Element) {
		const [width, height] = this.hasAttribute('part') ? [800, 600] : [100, 40];
		return { left: 0, top: 0, right: width, bottom: height, x: 0, y: 0, width, height } as DOMRect;
	});
	const host = document.createElement('div');
	document.body.append(host);
	const stop = mountDiagramCanvas(host, controller);
	const viewport = host.shadowRoot!.querySelector<HTMLElement>('[part="canvas"]')!;
	const group = viewport.querySelector<SVGGElement>('[data-shape-id="1"]')!;
	controller.selectShapes([{ id: '1', name: group.dataset.shapeName ?? '', pageId: '1' }]);
	const type = (text: string) => {
		viewport.dispatchEvent(new KeyboardEvent('keydown', { key: 'x', bubbles: true }));
		const input = viewport.querySelector<HTMLTextAreaElement>('textarea.inline-text')!;
		input.value = text;
		return input;
	};
	const said = () => host.shadowRoot!.querySelector('[role="status"]')!.textContent;
	return { controller, viewport, edits, stop, type, said };
}

it('reports no draft when nothing is being typed', async () => {
	const ui = await surface();
	const outcome = await ui.controller.commitTextEdit();
	expect(outcome).toMatchObject({ status: 'unchanged', reason: 'no-draft' });
	expect(outcome.sourceGeneration).toBe(ui.controller.sourceGeneration);
	expect(ui.edits).toEqual([]);
	ui.stop();
	ui.controller.destroy();
});

it('commits the visible draft as one edit with page, shape and generation', async () => {
	const ui = await surface();
	ui.type('Saved text');
	const generation = ui.controller.sourceGeneration;
	const outcome = await ui.controller.commitTextEdit();
	expect(outcome).toMatchObject({
		status: 'committed',
		text: 'Saved text',
		pageId: '1',
		shapeId: '1',
		sourceGeneration: generation,
	});
	expect(ui.edits).toHaveLength(1);
	expect(ui.edits[0]![0]).toMatchObject({ type: 'replace-plain-text', text: 'Saved text' });
	expect(
		ui.controller.state.document?.pages[0]?.shapes.find((s) => s.id === '1')?.text,
	).toBeTruthy();
	expect(await ui.controller.commitTextEdit()).toMatchObject({ status: 'unchanged' });
	ui.stop();
	ui.controller.destroy();
});

it('is unchanged when the draft equals the shape text', async () => {
	const ui = await surface();
	const input = ui.type('x');
	input.value = ui.controller.state.document!.pages[0]!.shapes.find(
		(s) => s.id === '1',
	)!.text.plainText;
	expect(await ui.controller.commitTextEdit()).toMatchObject({
		status: 'unchanged',
		reason: 'same-text',
		shapeId: '1',
	});
	expect(ui.edits).toEqual([]);
	ui.stop();
	ui.controller.destroy();
});

it('waits for a commit already in flight instead of repeating it', async () => {
	let release!: () => void;
	const gate = new Promise<void>((resolve) => (release = resolve));
	const ui = await surface({ gate });
	const input = ui.type('Slow');
	// Esc starts the commit; Save asks while it is still running.
	input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
	let settled = false;
	const pending = ui.controller.commitTextEdit().then((outcome) => {
		settled = true;
		return outcome;
	});
	await new Promise((resolve) => setTimeout(resolve, 20));
	expect(settled).toBe(false);
	release();
	expect(await pending).toMatchObject({ status: 'committed', text: 'Slow' });
	expect(ui.edits).toHaveLength(1);
	ui.stop();
	ui.controller.destroy();
});

it('returns the rejected text when the editor refuses the draft', async () => {
	const ui = await surface({ fail: new Error('Text is protected.') });
	ui.type('Nope');
	const outcome = await ui.controller.commitTextEdit();
	expect(outcome).toMatchObject({
		status: 'refused',
		reason: 'rejected',
		message: 'Text is protected.',
		text: 'Nope',
		shapeId: '1',
	});
	ui.stop();
	ui.controller.destroy();
});

describe('text of an edit that was too much for the drawing', () => {
	const fail = Object.assign(new Error('This change took too long.'), { code: 'LIMIT_RUNTIME' });
	/** A surface whose edits wait for `refuse()`, with text typed in shape 1 and saved by Esc. */
	async function waiting() {
		let refuse!: () => void;
		const options: Parameters<typeof surface>[0] = {
			gate: new Promise<void>((resolve) => (refuse = resolve)),
			fail,
		};
		const ui = await surface(options);
		const box = () => ui.viewport.querySelector<HTMLTextAreaElement>('textarea.inline-text');
		const save = () =>
			box()!.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
		ui.type('A long story');
		save();
		expect(box()).toBeNull();
		return { ...ui, options, refuse, box, save, end: () => (ui.stop(), ui.controller.destroy()) };
	}
	const settle = () => new Promise((resolve) => setTimeout(resolve, 20));

	it('goes back in its box, also when the canvas was clicked', async () => {
		const ui = await waiting();
		ui.controller.selectShapes([]);
		ui.refuse();
		await vi.waitFor(() => expect(ui.box()?.value).toBe('A long story'));
		expect(ui.edits).toHaveLength(1);
		expect(ui.controller.state.selectedShape?.id).toBe('1');
		expect(ui.controller.state.edit.canUndo).toBe(false);
		// Refused again, it is kept for the next time instead of opening over and over.
		expect(await ui.controller.commitTextEdit()).toMatchObject({
			status: 'refused',
			text: 'A long story',
		});
		expect(ui.edits).toHaveLength(2);
		expect(ui.box()).toBeNull();
		expect(ui.said()).toBe(`This change took too long. ${TYPED_TEXT_KEPT}`);
		ui.end();
	});

	it('takes no focus from a field used meanwhile, and comes back when it is asked for', async () => {
		const ui = await waiting();
		const find = document.createElement('input');
		document.body.append(find);
		find.focus();
		ui.refuse();
		await settle();
		expect(ui.box()).toBeNull();
		expect(document.activeElement).toBe(find);
		expect(ui.said()).toBe(`This change took too long. ${TYPED_TEXT_KEPT}`);
		ui.viewport.dispatchEvent(new KeyboardEvent('keydown', { key: 'F2', bubbles: true }));
		expect(ui.box()?.value).toBe('A long story');
		// Stored at last, it is not offered again.
		ui.options!.fail = undefined;
		ui.save();
		await vi.waitFor(() => expect(ui.controller.state.edit.canUndo).toBe(true));
		await ui.controller.undo();
		ui.viewport.dispatchEvent(new KeyboardEvent('keydown', { key: 'F2', bubbles: true }));
		expect(ui.box()?.value).toBe('Movable');
		ui.end();
	});

	it('leaves another shape selected', async () => {
		const ui = await waiting();
		ui.controller.selectShape({ id: '2', name: '' });
		ui.refuse();
		await settle();
		expect(ui.box()).toBeNull();
		expect(ui.controller.state.selectedShape?.id).toBe('2');
		ui.end();
	});
});

it('refuses with the draft when permission was withdrawn', async () => {
	const ui = await surface();
	ui.type('Late');
	ui.controller.canEdit = false;
	const outcome = await ui.controller.commitTextEdit();
	expect(outcome).toMatchObject({
		status: 'refused',
		reason: 'read-only',
		text: 'Late',
		pageId: '1',
		shapeId: '1',
	});
	expect(ui.edits).toEqual([]);
	// Reported once; the rejected text is not applied if editing comes back.
	expect(await ui.controller.commitTextEdit()).toMatchObject({ status: 'unchanged' });
	ui.stop();
	ui.controller.destroy();
});

it('never applies an old draft to another document', async () => {
	const ui = await surface();
	ui.type('Old draft');
	const before = ui.controller.sourceGeneration;
	await ui.controller.load(await createVsdxFixture('Other'));
	expect(ui.controller.sourceGeneration).not.toBe(before);
	const outcome = await ui.controller.commitTextEdit();
	// The dropped draft is reported once, with its old identity, and never applied.
	expect(outcome).toMatchObject({
		status: 'cancelled',
		reason: 'stale-document',
		text: 'Old draft',
		pageId: '1',
		shapeId: '1',
		sourceGeneration: before,
	});
	expect(await ui.controller.commitTextEdit()).toMatchObject({
		status: 'unchanged',
		reason: 'no-draft',
	});
	expect(ui.edits).toEqual([]);
	ui.stop();
	ui.controller.destroy();
});

it('drops the draft on unmount and after destroy', async () => {
	const ui = await surface();
	ui.type('Gone');
	ui.stop();
	expect(await ui.controller.commitTextEdit()).toMatchObject({ status: 'unchanged' });
	expect(ui.edits).toEqual([]);
	ui.controller.destroy();
	expect(await ui.controller.commitTextEdit()).toMatchObject({
		status: 'cancelled',
		reason: 'destroyed',
	});
});
