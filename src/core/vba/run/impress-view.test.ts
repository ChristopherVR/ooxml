import { afterEach, describe, expect, it } from 'vitest';
import { basicVbaModule, impressVbaHost, VbaHostObjects, VbaRunner } from './index';
import { channel } from './test-channel';

const runs: VbaRunner[] = [];
afterEach(() => {
	for (const r of runs.splice(0)) r.dispose();
});

const body = `Option VBASupport 1
Option Explicit
Dim held As Object
Function EditTitle() As String
Dim controller As Object, page As Object, sh As Object
Set controller = ThisComponent.CurrentController
Set page = ThisComponent.DrawPages.getByName("Summary")
controller.setCurrentPage page
Set sh = controller.CurrentPage.getByIndex(1)
If Not controller.select(sh) Then Exit Function
Set sh = ThisComponent.getCurrentSelection().getByIndex(0)
sh.String = controller.getCurrentPage().Name & " report"
EditTitle = controller.getSelection().getByIndex(0).String
End Function
Sub Keep()
Set held = ThisComponent.DrawPages.getByIndex(0)
End Sub
Sub ActivateHeld()
ThisComponent.getCurrentController().setCurrentPage held
End Sub
Sub Foreign()
ThisComponent.CurrentController.setCurrentPage ActivePresentation.Slides(1)
End Sub
Sub OffPage()
ThisComponent.CurrentController.select ThisComponent.DrawPages.getByIndex(1).getByIndex(0)
End Sub
Sub Inspect()
Debug.Print ThisComponent.CurrentSelection.Count
End Sub`;

async function setup(writable = true) {
	let current = 0;
	let selection: number[] = [];
	let text = 'Draft';
	let pages = [
		{ id: 41, name: 'Intro' },
		{ id: 42, name: 'Summary' },
	];
	const objects = new VbaHostObjects();
	const host = impressVbaHost({
		name: () => 'Slides.odp',
		writableText: writable,
		pages: () =>
			pages.map((page) => ({
				...page,
				shapes: [
					{ id: 1, name: 'Background' },
					{
						id: 2,
						name: 'Title',
						get text() {
							return text;
						},
						replaceText(value) {
							text = value;
						},
					},
				],
			})),
		currentPage: () => current,
		setCurrentPage: (i) => {
			current = i;
			selection = [];
		},
		selectedShapes: () => selection,
		selectShape: (i) => {
			selection = [i];
			return true;
		},
	})(objects);
	const runner = new VbaRunner({ start: channel, objects });
	runs.push(runner);
	const module = basicVbaModule('Tools', body);
	expect((await runner.load({ ...host, modules: [module] })).diagnostics).toEqual([]);
	return {
		runner,
		selection: () => selection,
		current: () => current,
		text: () => text,
		duplicate: () => {
			pages = [...pages, pages[0]!];
		},
		change: () => {
			pages = pages.slice(1);
		},
		setSelection: (next: number[]) => {
			selection = next;
		},
	};
}

describe('Impress controller and view selection', () => {
	it('switches pages via stable ids and edits the selected shape only', async () => {
		const h = await setup();
		expect(await h.runner.run('EditTitle')).toMatchObject({
			ok: true,
			value: { t: 'string', v: 'Summary report' },
		});
		expect(h.current()).toBe(1);
		expect(h.selection()).toEqual([1]);
		expect(h.text()).toBe('Summary report');
	});
	it('checks ownership and current page before selecting a shape or changing pages', async () => {
		const h = await setup();
		expect(await h.runner.run('Foreign')).toMatchObject({ error: { number: 13 } });
		expect(await h.runner.run('OffPage')).toMatchObject({ error: { number: 5825 } });
		expect((await h.runner.run('Keep')).ok).toBe(true);
		h.change();
		expect(await h.runner.run('ActivateHeld')).toMatchObject({ error: { number: 5825 } });
		expect(h.current()).toBe(0);
		expect(h.selection()).toEqual([]);
	});

	it('rejects ambiguous page identity', async () => {
		const h = await setup();
		expect((await h.runner.run('Keep')).ok).toBe(true);
		h.duplicate();
		expect(await h.runner.run('ActivateHeld')).toMatchObject({ error: { number: 5825 } });
	});

	it('checks selection indices and quotas and retains presentation edit protection', async () => {
		const h = await setup(false);
		h.setSelection([-1]);
		expect(await h.runner.run('Inspect')).toMatchObject({ error: { number: 9 } });
		h.setSelection(Array(4097).fill(0));
		expect(await h.runner.run('Inspect')).toMatchObject({ error: { number: 7 } });
		expect(await h.runner.run('EditTitle')).toMatchObject({ error: { number: 70 } });
		expect(h.text()).toBe('Draft');
	});
});
