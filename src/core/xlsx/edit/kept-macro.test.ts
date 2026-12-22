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
import { legacyFormControls } from '../read/form-button';
import { movedControlsVml } from '../write/form-control-anchor';
import { groupKeptMacros } from './group-macros';
import { canReplaceMacro, keptMacro, keptMacroOf } from './kept-macro';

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
	const kept = await loadXlsx(await saveXlsx(opened));
	expect(keptMacro(kept.sheets[0]!.drawings[0]!)?.name).toBe('Module1.Run');
	expect(canReplaceMacro(opened.sheets[0]!.drawings[0]!)).toBe(true);
	next.assignDrawingMacro(0, 0, 'Run');
	expect(drawingMacro(opened.sheets[0]!.drawings[0]!)).toBe('Run');
	next.undo();
	next.assignDrawingMacro(0, 0, null);
	const cleared = await loadXlsx(await saveXlsx(opened));
	expect(drawingMacro(cleared.sheets[0]!.drawings[0]!)).toBe('');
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

it('describes the members of a group, which stay as they are', () => {
	const book = createWorkbook();
	const edit = createEditSession(book);
	for (const row of [1, 5])
		edit.addShape(0, pictureAnchorAt({ row, col: 1 }, 120, 60), {
			kind: 'preset',
			preset: 'rect',
			name: 'Shape ' + row,
		});
	edit.assignDrawingMacro(0, 0, 'Run');
	edit.groupDrawings(0, [0, 1], 'Group');
	const group = book.sheets[0]!.drawings[0]!;
	expect(groupKeptMacros(group).size).toBe(0);
	if (group.kind !== 'unsupported') throw new Error('Missing group');
	const swap = (text: string) => text.replaceAll('[0]!Run', '[1]!Run');
	const foreign = JSON.parse(swap(JSON.stringify(group))) as typeof group;
	const members = foreign.shape?.children ?? [];
	if (members[0]?.localMacro) members[0].localMacro = '[1]!Run';
	expect([...groupKeptMacros(foreign).values()]).toEqual([
		{ name: 'Run', kind: 'workbook', link: 1 },
	]);
	expect(canReplaceMacro(foreign)).toBe(false);
});

it('reads, replaces and clears the assignment of a button that only the VML shape has', () => {
	const vml = (macros: string) =>
		'<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">' +
		'<v:shape id="_x0000_s1025"><x:ClientData ObjectType="Button"><x:Anchor>1, 0, 1, 0, 2, 0, 2, 0</x:Anchor>' +
		`${macros}</x:ClientData></v:shape></xml>`;
	const external = vml('<x:FmlaMacro>[1]!Run</x:FmlaMacro>');
	const [read] = legacyFormControls(external).controls;
	expect(read).toMatchObject({ assignment: null, savedMacro: '[1]!Run' });
	const [two] = legacyFormControls(
		vml('<x:FmlaMacro>[1]!A</x:FmlaMacro><x:FmlaMacro>[1]!B</x:FmlaMacro>'),
	).controls;
	expect(two?.savedMacro).toBeUndefined();

	const book = createWorkbook();
	book.sheets[0]!.drawings.push({
		kind: 'formControl',
		controlType: 'button',
		shapeId: 1025,
		anchor: pictureAnchorAt({ row: 1, col: 1 }, 80, 20),
		sourceXml: '',
		vmlOnly: true,
		assignedMacro: null,
		savedMacro: '[1]!Run',
	});
	expect(keptMacro(book.sheets[0]!.drawings[0]!)?.link).toBe(1);
	const edit = createEditSession(book);
	edit.assignDrawingMacro(0, 0, 'Local');
	const local = book.sheets[0]!.drawings[0] as FormControlObject;
	expect(local.savedMacro).toBeUndefined();
	expect(legacyFormControls(movedControlsVml(external, [local])).controls[0]?.assignment).toBe(
		'Local',
	);
	edit.undo();
	edit.assignDrawingMacro(0, 0, null);
	const cleared = book.sheets[0]!.drawings[0] as FormControlObject;
	expect(movedControlsVml(external, [cleared])).not.toContain('FmlaMacro');
});
