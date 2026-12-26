// @vitest-environment jsdom
import {
	createEditSession,
	createWorkbook,
	loadXlsx,
	pictureAnchorAt,
	saveXlsx,
	type KeptMacro,
} from 'ooxml-core/xlsx';
import { afterEach, expect, it } from 'vitest';
import { DrawingLayer } from './drawings';
import { GridView } from './grid-view';
import { createTestContext } from './test-context';

afterEach(() => document.body.replaceChildren());

/** A shape and a group of two shapes; the shape and one member name a macro of link 1. */
async function drawings() {
	const book = createWorkbook();
	const edit = createEditSession(book);
	for (const row of [1, 6, 11])
		edit.addShape(0, pictureAnchorAt({ row, col: 1 }, 120, 60), {
			kind: 'preset',
			preset: 'rect',
			name: 'Box',
		});
	edit.assignDrawingMacro(0, 0, 'Module1.Mark');
	edit.assignDrawingMacro(0, 1, 'Module1.Member');
	edit.groupDrawings(0, [1, 2], 'Group');
	const opened = await loadXlsx(await saveXlsx(book));
	const sheet = opened.sheets[0]!;
	sheet.drawings = sheet.drawings.map((drawing) =>
		drawing.kind === 'unsupported' && drawing.sourceXml
			? { ...drawing, sourceXml: drawing.sourceXml.replaceAll('[0]!Module1.', '[1]!') }
			: drawing,
	);
	return opened;
}

it('offers a macro of a linked workbook on a shape and on the member of a group', async () => {
	const ctx = createTestContext(await drawings());
	const started: string[] = [];
	let allowed = true;
	ctx.linkedMacrosAllowed = () => allowed;
	ctx.linkedMacro = (macro: KeptMacro) =>
		allowed ? () => void started.push(macro.name) : undefined;
	const container = document.createElement('div');
	ctx.root.append(container);
	const view = new GridView(ctx, container);
	const layer = new DrawingLayer(view);
	layer.render();
	const buttons = () => [...container.querySelectorAll<HTMLButtonElement>('.xg-drawing-action')];
	expect(buttons().map((each) => each.getAttribute('aria-label'))).toEqual([
		'Run macro Mark',
		'Run macro Member',
	]);
	expect(buttons()[0]!.title).toBe(
		'The macro Mark is in another workbook. You are asked before that workbook is opened.',
	);
	// A click made by a script is no request of the user.
	for (const each of buttons()) each.click();
	expect(started).toEqual([]);

	allowed = false;
	layer.render();
	expect(buttons()).toEqual([]);
	expect(container.querySelector<HTMLElement>('.xg-obj')!.title).toContain('does not run');
	layer.destroy();
	view.destroy();
});
