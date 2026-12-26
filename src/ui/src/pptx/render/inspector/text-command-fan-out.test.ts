// @vitest-environment jsdom
import type { PptxElement } from 'ooxml-core/pptx';
import { afterEach, describe, expect, it } from 'vitest';

import { elementBulletKind, setElementBullets } from '../bullet-toggle';
import { toggleSelectionBullets } from '../bullet-toggle-selection';
import { textFontSizePatch, wholeTextStylePatch } from '../inspector-helpers';
import { indentStepUpdate } from '../paragraph-indent-step';
import { applyRibbonGalleryItem } from '../ribbon-galleries/gallery-registry';
import { hasBulletLibrary } from '../ribbon-galleries/list-library-apply';
import { BULLET_LIBRARY } from '../ribbon-galleries/list-library-catalog';
import {
	planGalleryFanOut,
	planTextCaseFanOut,
	planTextCommandFanOut,
	planTextPatchFanOut,
	tableCellsCommandPatch,
} from './text-command-fan-out';
import { textCasePatch } from './text-rewrite';
import { describeFontSizeStep, describeFontSizeStepPatch } from './text-step-change';

const PX = 96 / 72;

const box = (id: string, sizePt: number, over: Record<string, unknown> = {}): PptxElement =>
	({
		id,
		type: 'text',
		text: 'hi',
		textStyle: { fontSize: sizePt * PX },
		textSegments: [{ text: 'hi', style: { fontSize: sizePt * PX } }],
		...over,
	}) as unknown as PptxElement;

const table = (id: string, sizePt: number) =>
	({
		id,
		type: 'table',
		tableData: {
			columnWidths: [1],
			rows: [{ cells: [{ text: 'a', style: { fontSize: sizePt } }] }],
		},
	}) as unknown as Extract<PptxElement, { type: 'table' }>;

interface Written {
	textStyle: Record<string, unknown>;
	textSegments: { style: Record<string, unknown> }[];
	tableData: { rows: { cells: { style: Record<string, unknown> }[] }[] };
}
const written = (plan: readonly { patch: object }[]) =>
	plan.map(({ patch }) => patch as unknown as Written);
const cellStyle = (patch: Written) => patch.tableData.rows[0]!.cells[0]!.style;

afterEach(() => document.body.replaceChildren());

describe('planTextCommandFanOut', () => {
	it('gives a text command to the runs of every other unlocked box and to table cells', () => {
		const [a, b, t] = [box('a', 20), box('b', 30), table('t', 12)];
		const locked = box('l', 10, { locks: { noMove: true } });
		const plan = planTextCommandFanOut(a, { bold: true }, [a, b, locked, t]);
		expect(plan.map(({ id }) => id)).toEqual(['b', 't']);
		const [text, cells] = written(plan);
		expect(text!.textSegments[0]!.style).toEqual({ bold: true, fontSize: 40 });
		expect(cellStyle(cells!)).toMatchObject({ bold: true, fontSize: 12 });
	});

	it('gives the value the primary already has to the others', () => {
		const a = box('a', 20, { textStyle: { align: 'center' } });
		const [other] = written(planTextCommandFanOut(a, { align: 'center' }, [a, box('b', 20)]));
		expect(other!.textStyle.align).toBe('center');
	});

	it('steps each size from its own, in either unit', () => {
		const step = (pt: number) => pt + 2;
		const [a, b, t] = [box('a', 44), box('b', 18), table('t', 12)];
		const fromBox = describeFontSizeStep({ fontSize: 46 * PX }, step);
		const [text, cells] = written(planTextCommandFanOut(a, fromBox, [a, b, t]));
		expect(text!.textStyle.fontSize).toBeCloseTo(20 * PX);
		expect(cellStyle(cells!).fontSize).toBe(14);
		const fromTable = describeFontSizeStep({ fontSize: 14 }, step);
		const [first] = written(planTextCommandFanOut(t, fromTable, [t, a]));
		expect(first!.textSegments[0]!.style.fontSize).toBeCloseTo(46 * PX);
	});

	it('gives a size picked for table cells, in points, to a box in its own unit', () => {
		const t = table('t', 12);
		const [text] = written(planTextCommandFanOut(t, { fontSize: 24 }, [t, box('b', 18)]));
		expect(text!.textStyle.fontSize).toBe(32);
	});

	it('steps each indent from its own', () => {
		const a = box('a', 18, { textStyle: { paragraphMarginLeft: 96 } });
		const b = box('b', 18, { textStyle: { paragraphMarginLeft: 24 } });
		const [text] = written(planTextCommandFanOut(a, indentStepUpdate(96, 24), [a, b]));
		expect(text!.textStyle.paragraphMarginLeft).toBe(48);
	});

	it('makes a list of every other box, not of tables and lines, with the styles set with it', () => {
		const [a, b, t] = [box('a', 20), box('b', 30), table('t', 12)];
		const line = box('c', 10, { type: 'connector' });
		const plan = planTextCommandFanOut(a, { listType: 'numbered', bold: true }, [a, b, line, t]);
		expect(plan.map(({ id }) => id)).toEqual(['b']);
		const listed = { ...b, ...plan[0]!.patch } as PptxElement;
		expect(elementBulletKind(listed)).toBe('numbered');
		expect(written(plan)[0]!.textSegments.at(-1)!.style.bold).toBe(true);
		// Cells have no paragraph list, so a list command on a table is about nothing.
		expect(planTextCommandFanOut(t, { listType: 'bullet' }, [t, a])).toEqual([]);
	});

	it('turns the lists of the others off with the one of the primary', () => {
		const listed = (id: string) => {
			const plain = box(id, 20);
			return { ...plain, ...setElementBullets(plain, 'bullet') } as PptxElement;
		};
		const [a, b] = [listed('a'), listed('b')];
		const { patch } = toggleSelectionBullets(a, 'bullet', null);
		const [other] = planTextPatchFanOut(a, patch, [a, b]);
		expect(elementBulletKind({ ...b, ...other!.patch } as PptxElement)).toBe('none');
	});

	it('leaves the others alone for one element and while text is typed', () => {
		const [a, b] = [box('a', 20), box('b', 30)];
		expect(planTextCommandFanOut(a, { bold: true }, [a])).toEqual([]);
		expect(planTextCommandFanOut(null, { bold: true }, [a, b])).toEqual([]);
		const editor = document.createElement('div');
		editor.setAttribute('data-inline-editor', '');
		document.body.append(editor);
		expect(planTextCommandFanOut(a, { bold: true }, [a, b])).toEqual([]);
		expect(planTextCommandFanOut(a, { listType: 'bullet' }, [a, b])).toEqual([]);
		expect(planTextCaseFanOut(a, 'upper', [a, b])).toEqual([]);
	});
});

describe('planTextCaseFanOut', () => {
	it('changes the case of the text of each other box and table, not of a locked one', () => {
		const [a, b, t] = [box('a', 20), box('b', 30), table('t', 12)];
		const locked = box('l', 10, { locks: { noMove: true } });
		const plan = planTextCaseFanOut(a, 'upper', [a, b, locked, t]);
		expect(plan.map(({ id }) => id)).toEqual(['b', 't']);
		expect(plan[0]!.patch).toMatchObject({ text: 'HI', textSegments: [{ text: 'HI' }] });
		expect(plan[1]!.patch).toMatchObject({ tableData: { rows: [{ cells: [{ text: 'A' }] }] } });
		expect(planTextCaseFanOut(a, 'lower', [a, b])).toEqual([]);
	});

	it('keeps the letter of a numbered paragraph and the breaks between paragraphs', () => {
		const lettered = box('b', 20, {
			textSegments: [
				{
					text: 'a. ',
					style: {},
					bulletInfo: { autoNumType: 'alphaLcPeriod', paragraphIndex: 0 },
				},
				{ text: 'one', style: {} },
				{ text: '\n', style: {}, isParagraphBreak: true },
				{ text: 'two', style: {} },
			],
		});
		const patch = textCasePatch(lettered, 'upper') as { text: string; textSegments: object[] };
		expect(patch.text).toBe('ONE\nTWO');
		expect(patch.textSegments[0]).toMatchObject({ text: 'a. ' });
	});
});

describe('planGalleryFanOut', () => {
	it('gives the picked bullet to every selected box, and no other gallery its pick', () => {
		const [a, b] = [box('a', 20), box('b', 30)];
		const picked = applyRibbonGalleryItem('bullets', BULLET_LIBRARY[1]!.key, { element: a });
		const { patch } = picked as { patch: Partial<PptxElement> };
		const [other] = planGalleryFanOut(a, patch, [a, b]);
		const listed = { ...b, ...other!.patch } as PptxElement;
		expect(hasBulletLibrary(listed, BULLET_LIBRARY[1]!)).toBe(true);
		expect(planGalleryFanOut(a, { rotation: 20 }, [a, b])).toEqual([]);
	});
});

describe('planTextPatchFanOut', () => {
	it('follows the described patch of a box, a size step included', () => {
		const [a, b] = [box('a', 44), box('b', 18)];
		const color = planTextPatchFanOut(a, wholeTextStylePatch(a, { color: '#ff0000' }), [a, b]);
		expect(written(color)[0]!.textSegments[0]!.style.color).toBe('#ff0000');
		const grown = describeFontSizeStepPatch(textFontSizePatch(a, 46 * PX), (pt) => pt + 2);
		const size = planTextPatchFanOut(a, grown, [a, b]);
		expect(written(size)[0]!.textStyle.fontSize).toBeCloseTo(20 * PX);
	});

	it('follows the patch of table cells', () => {
		const t = table('t', 12);
		const patch = tableCellsCommandPatch(t, undefined, { fontSize: 24, bold: true });
		const [text] = written(planTextPatchFanOut(t, patch, [t, box('b', 18)]));
		expect(text!.textStyle).toMatchObject({ fontSize: 32, bold: true });
	});
});
