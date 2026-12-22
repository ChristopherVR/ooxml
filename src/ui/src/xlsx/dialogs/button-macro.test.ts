// @vitest-environment jsdom
import {
	createWorkbook,
	drawingMacro,
	pictureAnchorAt,
	type FormControlObject,
} from 'ooxml-core/xlsx';
import { afterEach, expect, it } from 'vitest';
import { createTestContext } from '../commands/test-support';
import { openButtonMacro } from './button-macro';

afterEach(() => document.body.replaceChildren());

it('offers to clear an assignment of another workbook, and keeps it by default', async () => {
	const workbook = createWorkbook();
	const button: FormControlObject = {
		kind: 'formControl',
		controlType: 'button',
		shapeId: 1025,
		anchor: pictureAnchorAt({ row: 1, col: 1 }, 80, 20),
		sourceXml: '',
		vmlOnly: true,
		assignedMacro: null,
		savedMacro: "'Tools.xlsm'!Run",
	};
	workbook.sheets[0]!.drawings.push(button);
	const ctx = createTestContext(workbook);
	const session = ctx.session()!;
	void openButtonMacro(ctx, session, 0, 0, button);
	await expect.poll(() => ctx.root.querySelector('select')).toBeTruthy();
	const list = ctx.root.querySelector('select')!;
	expect(ctx.root.textContent).toContain('is in another workbook');
	expect([...list.options].map((item) => item.text)).toEqual(["'Tools.xlsm'!Run", '(None)']);
	expect(list.selectedIndex).toBe(0);
	list.value = '';
	ctx.root.querySelector<HTMLButtonElement>('.xve-btn-primary')?.click();
	await expect.poll(() => drawingMacro(workbook.sheets[0]!.drawings[0]!)).toBe('');
});
