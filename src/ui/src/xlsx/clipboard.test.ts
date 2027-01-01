import { afterEach, describe, expect, it, vi } from 'vitest';
import { createEditSession, createWorkbook, getCell, parseRange } from 'ooxml-core/xlsx';
import { createGridClipboard } from './clipboard';
import { createTestContext } from './grid/test-context';
import { provideCustomization, resolveExcelCustomization } from './customization';

const range = (ref: string) => {
	const result = parseRange(ref);
	if (!result) throw new Error(ref);
	return result;
};
afterEach(() => document.body.replaceChildren());
const setup = () => {
	const ctx = createTestContext();
	const session = ctx.session()!;
	const marquees: unknown[] = [];
	const clipboard = createGridClipboard({
		ctx,
		sink: document.createElement('textarea'),
		isEditing: () => false,
		setMarquee: (next) => marquees.push(next),
		selectRange: (next) => ctx.selection.set({ ranges: [next] }),
	});
	return { ctx, session, marquees, clipboard, sheet: session.workbook.sheets[0]! };
};

describe('grid clipboard selection', () => {
	it('pastes a copied value across the selected rectangle', () => {
		const { ctx, session, clipboard, sheet } = setup();
		session.setCellValue(0, 0, 0, 'Monday');
		const payload = clipboard.copy(false)!;
		ctx.selection.set({ ranges: [range('C3:D4')] });
		expect(clipboard.paste({ text: payload.tsv })).toBe(true);
		expect(getCell(sheet, 3, 3)?.value).toBe('Monday');
		expect(ctx.selection.get().ranges).toEqual([range('C3:D4')]);
	});

	it('ends cut mode after the core consumes the move flag', () => {
		const { ctx, session, clipboard, sheet, marquees } = setup();
		session.setCellValue(0, 0, 0, 'move');
		const payload = clipboard.copy(true)!;
		ctx.selection.set({ ranges: [range('C3')] });
		expect(clipboard.paste({ text: payload.tsv })).toBe(true);
		expect(getCell(sheet, 0, 0)).toBeUndefined();
		expect(getCell(sheet, 2, 2)?.value).toBe('move');
		expect(marquees.at(-1)).toBeUndefined();
		expect(clipboard.clearMarquee()).toBe(false);
		expect(clipboard.internal()?.cut).toBe(false);
	});

	it('reports incompatible sizes and leaves the workbook unchanged', () => {
		const { ctx, session, clipboard, sheet } = setup();
		session.setCellValue(0, 0, 0, 1);
		ctx.selection.set({ ranges: [range('A1:B2')] });
		const payload = clipboard.copy(false)!;
		ctx.selection.set({ ranges: [range('C3:E5')] });
		expect(clipboard.paste({ text: payload.tsv })).toBe(false);
		expect(ctx.toasts).toContain('The copy and paste areas are not compatible sizes.');
		expect(getCell(sheet, 2, 2)).toBeUndefined();
	});
});

describe('grid clipboard with capabilities.copy off', () => {
	it('refuses the browser copy and cut', () => {
		const ctx = createTestContext();
		provideCustomization(ctx, () => resolveExcelCustomization({ capabilities: { copy: false } }));
		const sink = document.createElement('textarea');
		createGridClipboard({
			ctx,
			sink,
			isEditing: () => false,
			setMarquee: () => undefined,
			selectRange: () => undefined,
		});
		for (const type of ['copy', 'cut']) {
			const event = new Event(type, { cancelable: true });
			sink.dispatchEvent(event);
			expect(event.defaultPrevented).toBe(true);
		}
	});

	it('writes nothing to the system clipboard (Page Layout Ctrl+C)', async () => {
		const ctx = createTestContext();
		provideCustomization(ctx, () => resolveExcelCustomization({ capabilities: { copy: false } }));
		ctx.session()!.setCellValue(0, 0, 0, 'secret');
		const clipboard = createGridClipboard({
			ctx,
			sink: document.createElement('textarea'),
			isEditing: () => false,
			setMarquee: () => undefined,
			selectRange: () => undefined,
		});
		const writeText = vi.fn(async () => undefined);
		vi.stubGlobal('navigator', { clipboard: { writeText } });
		try {
			expect(await clipboard.writeSystem(false)).toBe(false);
			expect(await clipboard.writeSystem(true)).toBe(false);
			expect(writeText).not.toHaveBeenCalled();
			expect(clipboard.internal()).toBeUndefined();
		} finally {
			vi.unstubAllGlobals();
		}
	});

	it('Ctrl+C and Ctrl+X do nothing: no marquee, no internal paste, no cut', () => {
		const ctx = createTestContext();
		provideCustomization(ctx, () => resolveExcelCustomization({ capabilities: { copy: false } }));
		const session = ctx.session()!;
		session.setCellValue(0, 0, 0, 'secret');
		const marquee = vi.fn();
		const clipboard = createGridClipboard({
			ctx,
			sink: document.createElement('textarea'),
			isEditing: () => false,
			setMarquee: marquee,
			selectRange: () => undefined,
		});
		ctx.selection.set({ ranges: [range('A1')] });
		clipboard.prepareNativeCopy(false);
		expect(clipboard.copy(false)).toBeUndefined();
		expect(clipboard.copy(true)).toBeUndefined();
		expect(clipboard.internal()).toBeUndefined();
		expect(clipboard.marquee()).toBeUndefined();
		expect(marquee).not.toHaveBeenCalled();
		ctx.selection.set({ ranges: [range('B2')] });
		expect(clipboard.paste({ text: '' })).toBe(false);
		expect(getCell(ctx.workbook()!.sheets[0]!, 0, 0)?.value).toBe('secret');
		expect(getCell(ctx.workbook()!.sheets[0]!, 1, 1)).toBeUndefined();
	});
});

// A date copied in one workbook and pasted after a swap to a workbook with the
// other date system keeps its calendar date (1/15/2024 is 45306 in 1900 and 43844 in 1904).
describe.each([
	['1900 to 1904', false, 45306, 43844],
	['1904 to 1900', true, 43844, 45306],
])(
	'grid clipboard across a workbook swap, %s',
	(_name, sourceIs1904, sourceSerial, targetSerial) => {
		const swapSetup = () => {
			const sourceWb = createWorkbook();
			sourceWb.date1904 = sourceIs1904;
			const targetWb = createWorkbook();
			targetWb.date1904 = !sourceIs1904;
			const source = createEditSession(sourceWb, { recalc: false });
			const target = createEditSession(targetWb, { recalc: false });
			let current = source;
			const base = createTestContext(sourceWb);
			const ctx = Object.assign(Object.create(base) as typeof base, {
				session: () => current,
				workbook: () => current.workbook,
			});
			const clipboard = createGridClipboard({
				ctx,
				sink: document.createElement('textarea'),
				isEditing: () => false,
				setMarquee: () => undefined,
				selectRange: (next) => base.selection.set({ ranges: [next] }),
			});
			source.setCellValue(0, 0, 0, sourceSerial);
			source.setCellValue(0, 1, 0, 7);
			source.applyStyle(0, [range('A1')], { numFmt: 'm/d/yyyy' });
			return { base, clipboard, target, swap: () => (current = target), source };
		};

		it('internal paste moves the date and leaves a plain number', () => {
			const { base, clipboard, target, swap } = swapSetup();
			base.selection.set({ ranges: [range('A1:A2')] });
			clipboard.copy(false);
			swap();
			base.selection.set({ ranges: [range('C3')] });
			expect(clipboard.paste({ text: '' })).toBe(true);
			expect(getCell(target.workbook.sheets[0]!, 2, 2)?.value).toBe(targetSerial);
			expect(getCell(target.workbook.sheets[0]!, 3, 2)?.value).toBe(7);
		});

		it('the HTML route moves the date too', () => {
			const { base, clipboard, target, swap } = swapSetup();
			base.selection.set({ ranges: [range('A1')] });
			const payload = clipboard.copy(false)!;
			swap();
			base.selection.set({ ranges: [range('C3')] });
			// A different system text, so the internal copy is not used (as when another app wrote it).
			expect(clipboard.paste({ html: payload.html, text: 'not the same text' })).toBe(true);
			expect(getCell(target.workbook.sheets[0]!, 2, 2)?.value).toBe(targetSerial);
		});
	},
);

describe.each(['internal', 'HTML'] as const)('1900 zero-date grid paste by %s', (route) => {
	it('shows the same calendar date rather than changing epochs', () => {
		const source = createEditSession(createWorkbook(), { recalc: false });
		const targetBook = Object.assign(createWorkbook(), { date1904: true });
		const target = createEditSession(targetBook, { recalc: false });
		source.setCellValue(0, 0, 0, 0.5);
		source.applyStyle(0, [range('A1')], { numFmt: 'm/d/yyyy' });
		const fixture = createTestContext(source.workbook);
		let current = source;
		const ctx = Object.assign(Object.create(fixture) as typeof fixture, {
			session: () => current,
			workbook: () => current.workbook,
		});
		const clipboard = createGridClipboard({
			ctx,
			sink: document.createElement('textarea'),
			isEditing: () => false,
			setMarquee: () => undefined,
			selectRange: (next) => fixture.selection.set({ ranges: [next] }),
		});

		fixture.selection.set({ ranges: [range('A1')] });
		const payload = clipboard.copy(false)!;
		if (!('cells' in payload)) throw new Error('Expected a cell copy');
		expect(payload.cells.data[0]?.[0]?.text).toBe('1/0/1900');
		current = target;
		fixture.selection.set({ ranges: [range('C3')] });
		expect(
			clipboard.paste(
				route === 'HTML'
					? { html: payload.html, text: 'paste from a different tab' }
					: { text: '' },
			),
		).toBe(true);
		const cell = getCell(targetBook.sheets[0]!, 2, 2);
		expect(cell?.value).toBe('1/0/1900');
		expect(target.copy(0, range('C3')).cells.data[0]?.[0]?.text).toBe('1/0/1900');
	});
});
