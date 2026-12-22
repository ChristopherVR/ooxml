import { expect, it } from 'vitest';
import {
	createEditSession,
	createWorkbook,
	drawingMacro,
	loadXlsx,
	pictureAnchorAt,
	saveXlsx,
	type FormControlObject,
} from '../index';
import { keptMacro, keptMacroOf } from './kept-macro';

it('tells a macro of another workbook from an expression and a local procedure', () => {
	expect(keptMacroOf('[1]!Module1.Run')).toEqual({
		name: 'Module1.Run',
		kind: 'workbook',
		link: 1,
	});
	expect(keptMacroOf("'Other book.xlsm'!Run")).toEqual({
		name: "'Other book.xlsm'!Run",
		kind: 'workbook',
	});
	expect(keptMacroOf('[0]!Run("a")')).toEqual({ name: '[0]!Run("a")', kind: 'expression' });
	expect(keptMacroOf('[1]!Run(2)')?.kind).toBe('expression');
	for (const local of ['', ' ', 'Run', '[0]!Module1.Run'])
		expect(keptMacroOf(local)).toBeUndefined();
});

it('describes and keeps an external assignment through edits and a save', async () => {
	const book = createWorkbook();
	const edit = createEditSession(book);
	edit.addShape(0, pictureAnchorAt({ row: 1, col: 1 }, 120, 60), {
		kind: 'preset',
		preset: 'rect',
		name: 'Box',
	});
	edit.assignDrawingMacro(0, 0, 'Module1.Run');
	const opened = await loadXlsx(await saveXlsx(book));
	const drawing = opened.sheets[0]!.drawings[0]!;
	expect(keptMacro(drawing)).toBeUndefined();
	if (drawing.kind !== 'unsupported' || !drawing.sourceXml) throw new Error('Missing shape');
	const external = {
		...drawing,
		sourceXml: drawing.sourceXml.replace('[0]!Module1.Run', '[2]!Module1.Run'),
	};
	opened.sheets[0]!.drawings[0] = external;
	expect(drawingMacro(external)).toBeUndefined();
	expect(keptMacro(external)).toEqual({ name: 'Module1.Run', kind: 'workbook', link: 2 });
	const next = createEditSession(opened);
	next.setCellValue(0, 0, 0, 'edited');
	expect(() => next.assignDrawingMacro(0, 0, 'Run')).toThrow('unavailable');
	expect(keptMacro(opened.sheets[0]!.drawings[0]!)?.name).toBe('Module1.Run');
});

it('reads a form button only when its assignment is not local', () => {
	const button = (over: Partial<FormControlObject>): FormControlObject => ({
		kind: 'formControl',
		anchor: pictureAnchorAt({ row: 0, col: 0 }, 80, 20),
		shapeId: 1025,
		controlType: 'button',
		sourceXml:
			'<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><mc:Choice Requires="a14"><xdr:twoCellAnchor><xdr:sp macro="[1]!Run"/></xdr:twoCellAnchor></mc:Choice></mc:AlternateContent>',
		...over,
	});
	expect(keptMacro(button({ assignedMacro: null }))).toEqual({
		name: 'Run',
		kind: 'workbook',
		link: 1,
	});
	expect(keptMacro(button({ assignedMacro: 'Run' }))).toBeUndefined();
	expect(keptMacro(button({ assignedMacro: null, sourceXml: '' }))).toBeUndefined();
});
