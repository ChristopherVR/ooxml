// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { checkVisioValidationRules, parseVsdx } from 'ooxml-core/visio';
import { cell, rectangle, shape } from '../../../core/visio/test-fixtures';
import { drawingWithValidation, filterRules } from '../../../core/visio/validation-test-fixtures';
import type { VisioValidation } from '../../../core/visio/validation';
import { setupFormattingViewer } from './__fixtures__/formatting-viewer';
import { localizeRibbon } from './ribbon-localize';
import { createContextMenus } from './viewer-context-menu';

afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
	vi.unstubAllGlobals();
});

/** Rule 1 finds both shapes, rule 2 cannot be checked, rule 3 finds nothing. */
const rules = (): VisioValidation => {
	const validation = filterRules(['TRUE', 'NONSENSE()', 'FALSE']);
	validation.ruleSets![0]!.name = 'My rules';
	const [first, second] = validation.ruleSets![0]!.rules;
	first!.description = 'Found everywhere';
	second!.description = 'Never known';
	return validation;
};
const cells = `${cell('PinX', 1)}${cell('PinY', 1)}${cell('Width', 1)}${cell('Height', 1)}${rectangle}`;
const pages = [{ id: '0', contents: `<Shapes>${shape('1', cells)}${shape('2', cells)}</Shapes>` }];

async function setup(validation = rules()) {
	const view = await setupFormattingViewer();
	view.root.append(...createContextMenus(document));
	await view.controller.load(await drawingWithValidation(validation, { pages }));
	view.commands.render(view.controller.state);
	const pane = view.root.querySelector<HTMLElement>('.issues-pane')!;
	const own = () => [...pane.querySelectorAll<HTMLButtonElement>('[data-issue-id^="stored:"]')];
	const button = (name: string) => pane.querySelector<HTMLButtonElement>(`.issues-${name}`)!;
	const summary = () => pane.querySelector('.issues-summary')!.textContent!;
	const checked = async () => {
		const before = view.feedback.length;
		view.commands.run({ type: 'review', command: 'check-diagram' });
		await vi.waitFor(() => expect(view.feedback.length).toBeGreaterThan(before));
	};
	const saved = async () =>
		(await parseVsdx(view.controller.exportVsdx().bytes)).validation!.issues ?? [];
	return { ...view, pane, own, ignore: button, summary, checked, saved };
}

it("runs the drawing's own rules, saves what they found and names what was not checked", async () => {
	const view = await setup();
	view.commands.run({ type: 'review', command: 'check-diagram' });
	expect(view.summary()).toBe("Checking the drawing's own rules…");
	await vi.waitFor(() =>
		expect(view.feedback.at(-1)).toMatch(
			/^Check Diagram found \d+ issues\. 1 rule was not checked\.$/,
		),
	);
	expect(view.own()).toHaveLength(2);
	expect(view.own()[0]!.textContent).toMatch(/Found everywhere.*· My rules$/);
	expect((await view.saved()).map((issue) => issue.target!.shapeId)).toEqual(['1', '2']);
	const unchecked = view.pane.querySelector<HTMLDetailsElement>('.issues-unchecked')!;
	await vi.waitFor(() => expect(unchecked.hidden).toBe(false));
	expect(unchecked.textContent).toMatch(/Never known · My rules.*cannot work out: NONSENSE/);
	// Another check finds the same and changes nothing.
	const { documentGeneration } = view.controller;
	await view.checked();
	expect(view.controller.documentGeneration).toBe(documentGeneration);
	await view.controller.undo();
	expect(view.own()).toHaveLength(0);
	view.dispose();
});

it('marks a saved issue whose rule was not checked', async () => {
	const validation = rules();
	validation.issues = [
		{
			id: '4',
			target: { pageId: '0', shapeId: '1' },
			rule: { ruleSetId: '1', ruleId: '2' },
		},
	];
	const view = await setup(validation);
	await view.checked();
	expect(view.own()[0]!.textContent).toMatch(/Never known.*Saved earlier, not checked now/);
	expect(view.own()[1]!.textContent).not.toMatch(/Saved earlier/);
	view.dispose();
});

it('ignores and stops ignoring an issue and a rule in the file, from the keyboard', async () => {
	const view = await setup();
	await view.checked();
	expect(view.ignore('ignore-issue').disabled).toBe(true);
	view.own()[0]!.focus();
	view.own()[0]!.click();
	// Choosing a row keeps the focus on it, though the list is drawn again.
	expect(view.root.activeElement).toBe(view.own()[0]);
	view.ignore('ignore-issue').focus();
	view.ignore('ignore-issue').click();
	await view.done();
	await vi.waitFor(() => expect(view.own()).toHaveLength(1));
	expect(view.pane.contains(view.root.activeElement)).toBe(true);
	expect((await view.saved()).map((issue) => issue.ignored)).toEqual([true, undefined]);
	expect(view.summary()).toMatch(/1 ignored/);
	view.pane.querySelector<HTMLInputElement>('.issues-ignored input')!.click();
	expect(view.own()[0]!.textContent).toMatch(/· Ignored$/);
	view.own()[0]!.click();
	expect(view.ignore('ignore-issue').textContent).toBe('Stop Ignoring Issue');
	view.ignore('ignore-issue').click();
	await view.done();
	expect((await view.saved()).map((issue) => issue.ignored)).toEqual([undefined, undefined]);

	view.ignore('ignore-rule').click();
	await view.done();
	expect(view.controller.state.document!.validation!.ruleSets![0]!.rules[0]!.ignored).toBe(true);
	expect(view.own().every((row) => /· Ignored$/.test(row.textContent!))).toBe(true);
	expect(view.ignore('ignore-issue').disabled).toBe(true);
	expect(view.ignore('ignore-rule').textContent).toBe('Stop Ignoring Rule');
	// Checking again leaves the ignored rule and its issues alone.
	await view.checked();
	expect(view.own()).toHaveLength(2);
	view.ignore('ignore-rule').click();
	await view.done();
	expect(view.own().some((row) => /Ignored/.test(row.textContent!))).toBe(false);
	view.dispose();
});

it("lists the drawing's own rule sets in Rules to Check and switches them off", async () => {
	const view = await setup();
	await view.checked();
	const item = () => view.button('own-rule-set-1');
	expect(item().getAttribute('label')).toBe('My rules');
	expect(item().getAttribute('checked')).toBe('true');
	item().shadowRoot!.querySelector<HTMLButtonElement>('button')!.click();
	await view.done();
	await vi.waitFor(() => expect(item().getAttribute('checked')).toBe('false'));
	expect(await checkVisioValidationRules(view.controller.exportVsdx().bytes)).toEqual([]);
	view.dispose();
});

it('imports the rule sets of another drawing, replacing those with the same name', async () => {
	const view = await setup();
	await view.checked();
	view.press('import-rules');
	const input = view.root.querySelector<HTMLInputElement>('[data-import-rules]')!;
	const choose = async (bytes: Uint8Array, name: string) => {
		const said = view.feedback.length;
		const file = new File([Uint8Array.from(bytes)], name);
		Object.defineProperty(input, 'files', { configurable: true, value: [file] });
		input.dispatchEvent(new Event('change'));
		await vi.waitFor(() => expect(view.feedback.length).toBeGreaterThan(said));
		await view.done();
	};
	const other = filterRules(['FALSE']);
	other.ruleSets![0]!.nameU = 'SET';
	other.ruleSets![0]!.name = 'House rules';
	await choose(await drawingWithValidation(other), 'house.vsdx');
	expect(view.feedback).toContain('Imported the rule sets of house.vsdx.');
	await vi.waitFor(() =>
		expect(view.button('own-rule-set-2')?.getAttribute('label')).toBe('House rules'),
	);
	expect(view.button('own-rule-set-1')).toBeNull();
	// The replaced set took its issues with it, and the copy was checked at once.
	await vi.waitFor(() => expect(view.summary()).not.toMatch(/Checking/));
	expect(view.own()).toHaveLength(0);
	const before = view.controller.documentGeneration;
	// An edit the core refuses is reported by the viewer's status bar.
	Object.defineProperty(input, 'files', {
		configurable: true,
		value: [new File([Uint8Array.from(view.bytes)], 'plain.vsdx')],
	});
	input.dispatchEvent(new Event('change'));
	await vi.waitFor(() =>
		expect(view.controller.state.edit.error?.message).toBe(
			'The drawing has no rule sets to import.',
		),
	);
	expect(view.controller.documentGeneration).toBe(before);
	view.dispose();
});

it('only lists what it finds in a read-only drawing', async () => {
	const view = await setup();
	view.controller.canEdit = false;
	await view.checked();
	expect(view.own()).toHaveLength(2);
	expect(view.controller.exportVsdx().dirty).toBe(false);
	view.own()[0]!.click();
	expect(view.ignore('ignore-rule').disabled).toBe(true);
	view.ignore('ignore-issue').click();
	expect(view.own()).toHaveLength(1);
	expect(view.controller.exportVsdx().dirty).toBe(false);
	expect(view.button('own-rule-set-1').disabled).toBe(true);
	view.dispose();
});

it('says so when the rules could not be run, and lists nothing as checked', async () => {
	const view = await setup();
	class FailingWorker {
		onmessage: ((event: { data: unknown }) => void) | undefined;
		postMessage() {
			this.onmessage!({ data: { type: 'error', message: 'Too large.' } });
		}
		terminate() {}
	}
	vi.stubGlobal('Worker', FailingWorker);
	await view.checked();
	expect(view.feedback.at(-1)).toBe("The drawing's own rules were not checked: Too large.");
	expect(view.own()).toHaveLength(0);
	expect(view.summary()).not.toMatch(/Checking/);
	// Every rule is listed as not checked, with the reason.
	const unchecked = view.pane.querySelector<HTMLDetailsElement>('.issues-unchecked')!;
	expect(unchecked.hidden).toBe(false);
	expect(unchecked.querySelector('summary')!.textContent).toBe('3 rules were not checked.');
	const listed = [...unchecked.querySelectorAll('li')].map((item) => item.textContent);
	expect(listed).toHaveLength(3);
	expect(listed[0]).toMatch(/Found everywhere · My rules.*The check failed: Too large\./);
	view.dispose();
});

it('stops ignoring an issue it had ignored while the drawing was read-only', async () => {
	const view = await setup();
	await view.checked();
	view.controller.canEdit = false;
	view.own()[0]!.click();
	view.ignore('ignore-issue').click();
	expect(view.own()).toHaveLength(1);
	view.controller.canEdit = true;
	view.commands.render(view.controller.state);
	await view.checked();
	// The file says that neither is ignored, and the file decides once it can be changed.
	expect(view.own()).toHaveLength(2);
	view.own()[0]!.click();
	view.ignore('ignore-issue').click();
	await view.done();
	expect(view.own()).toHaveLength(1);
	view.pane.querySelector<HTMLInputElement>('.issues-ignored input')!.click();
	view.own()[0]!.click();
	view.ignore('ignore-issue').click();
	await view.done();
	expect(view.own().some((row) => /Ignored/.test(row.textContent!))).toBe(false);
	expect((await view.saved()).some((issue) => issue.ignored)).toBe(false);
	view.dispose();
});

it('keeps an issue ignored for the session by its rule and shape, not by its number', async () => {
	const view = await setup();
	view.controller.canEdit = false;
	let found = [{ shapeId: '1' }, { shapeId: '2' }];
	class ListWorker {
		onmessage: ((event: { data: unknown }) => void) | undefined;
		postMessage() {
			const issues = found.map((issue) => ({ pageId: '0', ...issue }));
			const results = [{ ruleSetId: '1', ruleId: '1', status: 'checked', issues }];
			this.onmessage!({ data: { type: 'results', results } });
		}
		terminate() {}
	}
	vi.stubGlobal('Worker', ListWorker);
	await view.checked();
	view.own()[0]!.click();
	view.ignore('ignore-issue').click();
	expect(view.own()).toHaveLength(1);
	// The next check finds only the other shape, whose issue now has the first number.
	found = [{ shapeId: '2' }];
	await view.checked();
	expect(view.own()).toHaveLength(1);
	expect(view.own()[0]!.textContent).not.toMatch(/Ignored/);
	view.dispose();
});

it('deletes a flagged shape with its issues, and undo and redo follow', async () => {
	const view = await setup();
	await view.checked();
	view.own()[0]!.click();
	view.ignore('ignore-issue').click();
	await view.done();
	const targets = async () =>
		(await view.saved()).map(
			(issue) => `${issue.target!.shapeId}${issue.ignored ? ' ignored' : ''}`,
		);
	expect(await targets()).toEqual(['1 ignored', '2']);
	await view.controller.applyEdits([{ type: 'delete-shape', pageId: '0', shapeId: '1' }]);
	expect(await targets()).toEqual(['2']);
	expect(view.own()).toHaveLength(1);
	await view.controller.undo();
	expect(await targets()).toEqual(['1 ignored', '2']);
	await view.controller.redo();
	expect(await targets()).toEqual(['2']);
	view.dispose();
});

it('drops the answer for a drawing that changed or was replaced meanwhile', async () => {
	const view = await setup();
	const answers: (() => void)[] = [];
	class SlowWorker {
		onmessage: ((event: { data: unknown }) => void) | undefined;
		postMessage() {
			const issues = [{ pageId: '0', shapeId: '1' }];
			const results = [{ ruleSetId: '1', ruleId: '1', status: 'checked', issues }];
			answers.push(() => this.onmessage!({ data: { type: 'results', results } }));
		}
		terminate() {}
	}
	vi.stubGlobal('Worker', SlowWorker);
	view.commands.run({ type: 'review', command: 'check-diagram' });
	await vi.waitFor(() => expect(answers).toHaveLength(1));
	await view.controller.applyEdits([{ type: 'rename-page', pageId: '0', name: 'Renamed' }]);
	answers[0]!();
	await vi.waitFor(() => expect(view.feedback.at(-1)).toMatch(/changed during the check/));
	expect(view.own()).toHaveLength(0);
	view.commands.run({ type: 'review', command: 'check-diagram' });
	await vi.waitFor(() => expect(answers).toHaveLength(2));
	await view.controller.load(view.bytes);
	const said = view.feedback.length;
	answers[1]!();
	await new Promise((resolve) => setTimeout(resolve));
	expect(view.feedback).toHaveLength(said);
	expect(view.summary()).toBe('Run Check Diagram to find issues.');
	view.dispose();
});

it('follows the language of the ribbon', async () => {
	const view = await setup();
	localizeRibbon(view.root.querySelector<HTMLElement>('office-ui-ribbon')!, 'de');
	view.commands.run({ type: 'review', command: 'issues-window' });
	await vi.waitFor(() => expect(view.pane.getAttribute('aria-label')).toBe('Probleme'));
	expect(view.ignore('ignore-rule').textContent).toBe('Regel ignorieren');
	view.dispose();
});
