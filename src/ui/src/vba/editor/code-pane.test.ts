import { afterEach, beforeAll, describe, expect, it } from 'vitest';
import {
	DIAGNOSTICS,
	MODULE1,
	demoHighlighter,
	demoProcedures,
	generateModule,
} from '../__fixtures__/vba-fixtures';
import { defineVbaCodePane, type OfficeUiVbaCodePane } from './code-pane';

beforeAll(() => defineVbaCodePane());
afterEach(() => document.body.replaceChildren());

const key = (el: Element, k: string, init: KeyboardEventInit = {}) =>
	el.dispatchEvent(
		new KeyboardEvent('keydown', {
			key: k,
			bubbles: true,
			composed: true,
			cancelable: true,
			...init,
		}),
	);

function mount(source = MODULE1) {
	const pane = document.createElement('office-ui-vba-code-pane') as OfficeUiVbaCodePane;
	pane.label = 'Module1';
	pane.value = source;
	pane.highlighter = demoHighlighter;
	pane.procedures = demoProcedures(source);
	document.body.append(pane);
	const root = pane.shadowRoot!;
	const area = root.querySelector('textarea')!;
	const changes: string[] = [];
	pane.addEventListener('office-vba-code-change', (event) =>
		changes.push((event as CustomEvent<{ source: string }>).detail.source),
	);
	/** Type `text` at the caret the way the browser does: keydown, new value, input. */
	const type = (text: string) => {
		key(area, text);
		const { selectionStart: from, selectionEnd: to, value } = area;
		area.value = value.slice(0, from) + text + value.slice(to);
		area.setSelectionRange(from + text.length, from + text.length);
		area.dispatchEvent(
			new InputEvent('input', { inputType: 'insertText', data: text, bubbles: true }),
		);
	};
	const lines = () => [...root.querySelectorAll('.line')].map((line) => line.textContent);
	return { pane, root, area, changes, type, lines };
}

describe('office-ui-vba-code-pane', () => {
	it('draws numbered, highlighted lines under a labelled textarea', () => {
		const { root, area, lines } = mount();
		expect(area.value).toBe(MODULE1.replace(/\r\n/g, '\n'));
		expect(area.getAttribute('aria-label')).toBe('Module1 (Code)');
		expect(root.getElementById(area.getAttribute('aria-describedby')!)?.textContent).toContain(
			'Escape',
		);
		expect(lines()[3]).toBe('Public Sub Hello()');
		expect(root.querySelectorAll('.number')[0]?.textContent).toBe('1');
		expect(root.querySelector('.line .t-keyword')?.textContent).toBe('Option');
		expect(root.querySelector('.line .t-header')?.textContent).toBe(
			'Attribute VB_Name = "Module1"',
		);
		expect(root.querySelector('.line .t-comment')).toBeNull();
	});

	it('keeps the line endings it was given and reports edits', () => {
		const { pane, area, changes, type } = mount();
		area.setSelectionRange(0, 0);
		type("'");
		expect(pane.value.startsWith("'Attribute")).toBe(true);
		expect(pane.value).toContain('\r\n');
		expect(changes.at(-1)).toBe(pane.value);
	});

	it('undoes a typing run in one step and redoes it', () => {
		const { pane, area, type } = mount('Sub A()\nEnd Sub');
		area.setSelectionRange(7, 7);
		type(' ');
		type("'");
		type('x');
		expect(pane.value).toBe("Sub A() 'x\nEnd Sub");
		key(area, 'z', { ctrlKey: true });
		expect(pane.value).toBe('Sub A()\nEnd Sub');
		expect(area.selectionStart).toBe(7);
		key(area, 'y', { ctrlKey: true });
		expect(pane.value).toBe("Sub A() 'x\nEnd Sub");
		area.dispatchEvent(
			new InputEvent('beforeinput', { inputType: 'historyUndo', cancelable: true, bubbles: true }),
		);
		expect(pane.value).toBe('Sub A()\nEnd Sub');
		expect(pane.canRedo).toBe(true);
	});

	it('indents with Tab, outdents with Shift+Tab and lets Escape then Tab leave', () => {
		const { pane, area } = mount('Sub A()\nx\nEnd Sub');
		area.setSelectionRange(8, 8);
		expect(key(area, 'Tab')).toBe(false);
		expect(pane.value).toBe('Sub A()\n    x\nEnd Sub');
		key(area, 'Tab', { shiftKey: true });
		expect(pane.value).toBe('Sub A()\nx\nEnd Sub');
		expect(key(area, 'Escape')).toBe(false);
		expect(key(area, 'Tab')).toBe(true);
		expect(pane.value).toBe('Sub A()\nx\nEnd Sub');
	});

	it('keeps the indentation on Enter', () => {
		const { pane, area } = mount('Sub A()\n    x = 1\nEnd Sub');
		area.setSelectionRange(17, 17);
		key(area, 'Enter');
		expect(pane.value).toBe('Sub A()\n    x = 1\n    \nEnd Sub');
		expect(area.selectionStart).toBe(22);
	});

	it('changes nothing when read-only', () => {
		const { pane, root, area } = mount('Sub A()\nEnd Sub');
		pane.readOnly = true;
		expect(area.readOnly).toBe(true);
		area.setSelectionRange(0, 0);
		expect(key(area, 'Tab')).toBe(true);
		pane.replace(0, 0, 'x');
		expect(pane.value).toBe('Sub A()\nEnd Sub');
		expect(root.querySelector('.read-only')?.textContent).toBe(
			'Read-only: the code cannot be changed.',
		);
	});

	it('draws squiggles under diagnostics', () => {
		const { pane, root } = mount();
		pane.diagnostics = DIAGNOSTICS;
		const error = root.querySelector('.sq-error');
		expect(error?.textContent).toBe('=');
		expect(root.querySelector('.sq-warning')?.textContent).toBe('x');
	});

	it('finds and replaces within the module, as one undo step', () => {
		const { pane, root, area } = mount('Dim total\ntotal = total + 1\nDebug.Print Total');
		key(area, 'h', { ctrlKey: true });
		const query = root.querySelector('.find-query') as HTMLInputElement;
		expect(root.activeElement).toBe(query);
		query.value = 'total';
		query.dispatchEvent(new Event('input', { bubbles: true }));
		expect(root.querySelector('#find-status')?.textContent).toBe('1 of 4');
		expect(root.querySelectorAll('.find-match')).toHaveLength(4);
		key(query, 'Enter');
		expect(root.querySelector('#find-status')?.textContent).toBe('2 of 4');
		expect(area.value.slice(area.selectionStart, area.selectionEnd)).toBe('total');
		const caseBox = root.querySelectorAll<HTMLInputElement>('.find input[type="checkbox"]')[0]!;
		caseBox.checked = true;
		caseBox.dispatchEvent(new Event('change', { bubbles: true }));
		expect(root.querySelector('#find-status')?.textContent).toMatch(/of 3$/);
		const replacement = root.querySelector('.find-replacement') as HTMLInputElement;
		replacement.value = 'sum';
		replacement.dispatchEvent(new Event('input', { bubbles: true }));
		(root.querySelector('[data-action="replace-all"]') as HTMLButtonElement).click();
		expect(pane.value).toBe('Dim sum\nsum = sum + 1\nDebug.Print Total');
		expect(root.querySelector('#find-status')?.textContent).toBe('3 replaced');
		pane.undo();
		expect(pane.value).toBe('Dim total\ntotal = total + 1\nDebug.Print Total');
		key(query, 'Escape');
		expect(root.querySelector('.find')).toBeNull();
	});

	it('jumps to a procedure and follows the caret in the drop-down', () => {
		const { pane, root, area } = mount();
		const select = root.querySelector('select.procedure') as HTMLSelectElement;
		expect([...select.options].map((o) => o.textContent)).toEqual([
			'(Declarations)',
			'Hello (Sub)',
			'CountTo (Sub)',
			'Broken (Sub)',
		]);
		select.value = '8';
		select.dispatchEvent(new Event('change', { bubbles: true }));
		expect(pane.caret).toEqual({ line: 8, column: 1 });
		expect(pane.currentProcedure?.name).toBe('CountTo');
		expect(root.activeElement).toBe(area);
		expect(root.querySelector('.position')?.textContent).toBe('Ln 8, Col 1');
		expect(select.selectedOptions[0]?.textContent).toBe('CountTo (Sub)');
	});

	it('draws only a window of a 5,000-line module and highlights only that window', () => {
		let longest = 0;
		const pane = document.createElement('office-ui-vba-code-pane') as OfficeUiVbaCodePane;
		pane.highlighter = (source) => {
			longest = Math.max(longest, source.split('\n').length);
			return demoHighlighter(source);
		};
		pane.value = generateModule(5000);
		document.body.append(pane);
		const root = pane.shadowRoot!;
		expect(root.querySelectorAll('.line').length).toBeLessThan(200);
		expect(longest).toBeLessThan(200);
		pane.reveal(4000);
		expect(root.querySelector('.number')?.textContent).not.toBe('1');
		expect([...root.querySelectorAll('.number')].some((n) => n.textContent === '4000')).toBe(true);
		const area = root.querySelector('textarea')!;
		const { selectionStart: at, value } = area;
		area.value = `${value.slice(0, at)}x${value.slice(at)}`;
		area.setSelectionRange(at + 1, at + 1);
		area.dispatchEvent(
			new InputEvent('input', { inputType: 'insertText', data: 'x', bubbles: true }),
		);
		expect(pane.metrics.highlightLines).toBeLessThan(200);
		expect(pane.metrics.inputMs).toBeGreaterThanOrEqual(0);
		expect(pane.value.split('\n')).toHaveLength(5000);
	});

	it('speaks the locale', () => {
		const { pane, root, area } = mount();
		pane.locale = 'ko';
		expect(area.getAttribute('aria-label')).toBe('Module1 (코드)');
		expect(root.querySelector('select.procedure')?.getAttribute('aria-label')).toBe('프로시저');
	});
	it('opens new text at the top and reports its source only when read', () => {
		const { pane, area } = mount();
		pane.reveal(10);
		pane.value = generateModule(400);
		expect(area.selectionStart).toBe(0);
		expect(area.scrollTop).toBe(0);
		expect(pane.caret).toEqual({ line: 1, column: 1 });
		let reads = 0;
		pane.addEventListener('office-vba-code-change', (event) => {
			const detail = (event as CustomEvent).detail as object;
			expect(Object.getOwnPropertyDescriptor(detail, 'source')?.get).toBeTypeOf('function');
			reads++;
		});
		pane.replace(0, 0, 'x');
		expect(reads).toBe(1);
	});

	it('replaces all matches past the 10,000 it highlights', () => {
		const { pane, root } = mount('a\n'.repeat(12_000));
		pane.openFind(true);
		const query = root.querySelector('.find-query') as HTMLInputElement;
		query.value = 'a';
		query.dispatchEvent(new Event('input', { bubbles: true }));
		const replacement = root.querySelector('.find-replacement') as HTMLInputElement;
		replacement.value = 'b';
		replacement.dispatchEvent(new Event('input', { bubbles: true }));
		(root.querySelector('[data-action="replace-all"]') as HTMLButtonElement).click();
		expect(root.querySelector('#find-status')?.textContent).toBe('12000 replaced');
		expect(pane.value.includes('a')).toBe(false);
	});

	it('draws a very long line plain and only around the visible columns', () => {
		const seen: number[] = [];
		const pane = document.createElement('office-ui-vba-code-pane') as OfficeUiVbaCodePane;
		pane.highlighter = (source) => {
			seen.push(source.length);
			return demoHighlighter(source);
		};
		pane.value = `Sub A()\n${'x = 1 + '.repeat(100_000)}\nEnd Sub`;
		document.body.append(pane);
		const lines = [...pane.shadowRoot!.querySelectorAll('.line')];
		expect(lines[1]!.textContent!.length).toBeLessThan(5000);
		expect(Math.max(...seen)).toBeLessThan(100);
	});

	it('draws a long line of wide characters whole: its columns are not known', () => {
		const wide = '漢'.repeat(2400);
		const { area, lines } = mount(`Sub A()\n${wide}\nEnd Sub`);
		area.scrollLeft = 34_000;
		area.dispatchEvent(new Event('scroll'));
		expect(area.scrollLeft).toBe(34_000);
		expect(lines()[1]).toBe(wide);
	});

	/** An input method's stages (each replacing the last) and its commit, as the browser sends them. */
	function composeText(area: HTMLTextAreaElement, stages: string[], endBeforeLastInput: boolean) {
		const { selectionStart: from, selectionEnd: to, value } = area;
		const send = (type: string) =>
			area.dispatchEvent(new CompositionEvent(type, { bubbles: true, data: stages.at(-1) ?? '' }));
		send('compositionstart');
		stages.forEach((stage, index) => {
			area.value = value.slice(0, from) + stage + value.slice(to);
			area.setSelectionRange(from + stage.length, from + stage.length);
			const last = index === stages.length - 1;
			if (last && endBeforeLastInput) send('compositionend');
			area.dispatchEvent(
				new InputEvent('input', {
					inputType: last ? 'insertFromComposition' : 'insertCompositionText',
					data: stage,
					bubbles: true,
				}),
			);
		});
		if (!endBeforeLastInput) send('compositionend');
	}

	for (const endBeforeLastInput of [false, true])
		it(`undoes a composition in one step (compositionend ${endBeforeLastInput ? 'before' : 'after'} its last input)`, () => {
			const { pane, area, type } = mount('Sub A()\nEnd Sub');
			area.setSelectionRange(7, 7);
			type(' ');
			composeText(area, ['k', 'か', 'かん', 'かんじ', '漢字'], endBeforeLastInput);
			expect(pane.value).toBe('Sub A() 漢字\nEnd Sub');
			key(area, 'z', { ctrlKey: true });
			expect(pane.value).toBe('Sub A() \nEnd Sub');
			expect(area.selectionStart).toBe(8);
			key(area, 'z', { ctrlKey: true });
			expect(pane.value).toBe('Sub A()\nEnd Sub');
			expect(pane.canUndo).toBe(false);
			key(area, 'y', { ctrlKey: true });
			key(area, 'y', { ctrlKey: true });
			expect(pane.value).toBe('Sub A() 漢字\nEnd Sub');
		});

	it('replaces the selection a composition starts from, and keeps a cancelled one out of history', () => {
		const { pane, area } = mount('Sub A()\nEnd Sub');
		area.setSelectionRange(4, 5);
		composeText(area, ['か', 'かん'], false);
		expect(pane.value).toBe('Sub かん()\nEnd Sub');
		key(area, 'z', { ctrlKey: true });
		expect(pane.value).toBe('Sub A()\nEnd Sub');
		expect([area.selectionStart, area.selectionEnd]).toEqual([4, 5]);
		area.setSelectionRange(4, 4);
		composeText(area, ['k', ''], false);
		expect(pane.value).toBe('Sub A()\nEnd Sub');
		expect(pane.canUndo).toBe(false);
	});

	it('keeps an emoji in the typing run', () => {
		const { pane, area, type } = mount('Sub A()\nEnd Sub');
		area.setSelectionRange(7, 7);
		type(' ');
		type('\u{1f600}');
		type('x');
		expect(pane.value).toBe('Sub A() \u{1f600}x\nEnd Sub');
		key(area, 'z', { ctrlKey: true });
		expect(pane.value).toBe('Sub A()\nEnd Sub');
	});

	it('measures its columns again until it has a width, as a pane created hidden must', () => {
		const { pane, root } = mount();
		const measure = (pane as unknown as { measure: { charWidth: number } }).measure;
		expect(measure.charWidth).toBe(0);
		const run = root.querySelector('.measure') as HTMLElement;
		run.getBoundingClientRect = () => ({ width: 64 * 7.5 }) as DOMRect;
		pane.requestUpdate();
		expect(measure.charWidth).toBe(7.5);
	});

	it('lists event objects in the Object box and their procedures in the Procedure box', () => {
		const { pane, root } = mount();
		pane.procedures = [
			{ name: 'Hello', line: 4, kind: 'Sub' },
			{ name: 'Workbook_Open', line: 8, kind: 'Sub', object: 'Workbook' },
		];
		const object = root.querySelector('select.object') as HTMLSelectElement;
		const procedure = () => root.querySelector('select.procedure') as HTMLSelectElement;
		expect(object.getAttribute('aria-label')).toBe('Object');
		expect([...object.options].map((o) => o.textContent)).toEqual(['(General)', 'Workbook']);
		object.value = 'Workbook';
		object.dispatchEvent(new Event('change', { bubbles: true }));
		expect(pane.caret.line).toBe(8);
		expect([...procedure().options].map((o) => o.textContent)).toEqual(['Open (Sub)']);
		expect(object.selectedOptions[0]?.textContent).toBe('Workbook');
		object.value = '';
		object.dispatchEvent(new Event('change', { bubbles: true }));
		expect(pane.caret.line).toBe(1);
		expect([...procedure().options].map((o) => o.textContent)).toEqual([
			'(Declarations)',
			'Hello (Sub)',
		]);
	});
});
