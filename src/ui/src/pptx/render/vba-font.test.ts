// @vitest-environment jsdom
import { afterEach, expect, it } from 'vitest';
import { PptxHandler, type PptxSlide, getElementTextContent } from 'ooxml-core/pptx';
import { VbaHostObjects, VbaRunner, plainBasicModule } from 'ooxml-core/vba/run';
import { testVbaWorker } from '../../vba/__fixtures__/worker';
import { buildBasicPresentation } from '../../../../core/vba/test-support/basic-presentation';
import { presentationOfficeHost } from './vba-session';
import { prepareElementUpdateBatch, type ElementUpdate } from './element-update-batch';
import { createEditorHistoryController } from './controller/history-controller';
import { saveDeckWithPassword } from './deck-save-encryption';

const decks: PptxHandler[] = [];
afterEach(() => {
	for (const h of decks.splice(0)) h.dispose();
});

async function deck(source?: Uint8Array) {
	const handler = new PptxHandler();
	decks.push(handler);
	let slides = (
		await handler.load(new Uint8Array(source ?? (await buildBasicPresentation())).buffer)
	).slides;
	const history = createEditorHistoryController<PptxSlide[]>();
	const options = {
		name: () => (source ? 'Sample.pptx' : 'Sample.odp'),
		slides: () => slides,
		readOnly: () => false,
		editingText: () => false,
		async updateElements(updates: readonly ElementUpdate[], mayCommit: () => boolean) {
			if (!mayCommit()) throw new Error('Not editable');
			const next = prepareElementUpdateBatch(slides, updates);
			if (!next) return;
			history.record(slides, 'Format text');
			slides = next;
		},
	};
	const run = async (body: string, basic = false) => {
		const objects = new VbaHostObjects();
		const host = await presentationOfficeHost(options, undefined, basic);
		const lines: string[] = [];
		const runner = new VbaRunner({
			objects,
			start: testVbaWorker,
			debug: (line) => lines.push(line.trim()),
		});
		try {
			const setup = basic
				? 'Dim s As Object, c As Object\ns = ThisComponent.DrawPages.getByIndex(0).getByIndex(0)\nc = s.createTextCursor()'
				: 'Dim r As TextRange\nSet r = ActivePresentation.Slides(1).Shapes(1).TextFrame.TextRange';
			const source = 'Sub Main()\n' + setup + '\n' + body + '\nEnd Sub';
			const module = basic
				? plainBasicModule('Test', source)
				: { name: 'Test', kind: 'standard' as const, source };
			expect((await runner.load({ ...host(objects), modules: [module] })).diagnostics).toEqual([]);
			return { result: await runner.run('Test.Main'), lines };
		} finally {
			runner.dispose();
		}
	};
	return {
		run,
		options,
		history,
		undo() {
			slides = history.undo(slides)!.snapshot;
		},
		redo() {
			slides = history.redo(slides)!.snapshot;
		},
		title: () => getElementTextContent(slides[0]!.elements[0]!),
		copy: async () =>
			new Uint8Array(await saveDeckWithPassword(handler, slides, undefined, undefined)),
	};
}

it('undoes a character edit and saves mixed fonts without changing unaffected text', async () => {
	const d = await deck();
	expect(
		(
			await d.run(`r.Font.Name = "Georgia"
r.Font.Size = 18
r.Characters(2,3).Font.Bold = True`)
		).result,
	).toMatchObject({ ok: true });
	expect(d.history.getSnapshot().depth).toBe(3);
	d.undo();
	expect(await d.run('Debug.Print r.Font.Bold')).toMatchObject({ lines: ['0'] });
	d.redo();
	expect(
		await d.run(`Dim f As Font
Set f = r.Find("ell").Font
f.Name = "Tahoma"
f.Size = 24
f.Underline = True
f.Italic = True
Debug.Print r.Font.Bold`),
	).toMatchObject({ result: { ok: true }, lines: ['-2'] });
	const reopened = await deck(await d.copy());
	expect(reopened.title()).toBe('Hello');
	expect(
		await reopened.run(`Debug.Print r.Font.Bold
Debug.Print r.Font.Name = ""
Debug.Print r.Characters(1,1).Font.Name
Debug.Print r.Characters(1,1).Font.Size
Debug.Print r.Characters(2,3).Font.Name
Debug.Print r.Characters(2,3).Font.Size
Debug.Print r.Characters(2,3).Font.Italic
Debug.Print r.Characters(2,3).Font.Underline
Debug.Print r.Characters(5,1).Font.Bold`),
	).toMatchObject({
		result: { ok: true },
		lines: ['-2', 'True', 'Georgia', '18', 'Tahoma', '24', '-1', '-1', '0'],
	});
});

it('keeps uniform formatting when a macro removes the last mixed property after reopening', async () => {
	const initial = await deck();
	expect(
		(
			await initial.run(`r.Font.Bold = False
r.Characters(2,3).Font.Bold = True`)
		).result,
	).toMatchObject({ ok: true });
	const edited = await deck(await initial.copy());
	expect(
		await edited.run(`Debug.Print r.Font.Bold
r.Font.Bold = msoFalse
Debug.Print r.Font.Bold`),
	).toMatchObject({ result: { ok: true }, lines: ['-2', '0'] });
	const reopened = await deck(await edited.copy());
	expect(await reopened.run('Debug.Print r.Font.Bold')).toMatchObject({ lines: ['0'] });
});

it('honours Impress defaults and character overrides in the exported PowerPoint copy', async () => {
	const d = await deck();
	expect(
		await d.run(
			`s.CharFontName = "Georgia"
s.CharHeight = 18
c.goRight 2, True
c.CharWeight = com.sun.star.awt.FontWeight.BOLD
c.CharHeight = 21
c.CharPosture = com.sun.star.awt.FontSlant.ITALIC
c.CharUnderline = com.sun.star.awt.FontUnderline.SINGLE
s.CharHeight = 15
Debug.Print c.CharHeight
Debug.Print s.CharHeight`,
			true,
		),
	).toMatchObject({ result: { ok: true }, lines: ['21', '15'] });
	const reopened = await deck(await d.copy());
	expect(
		await reopened.run(`Debug.Print r.Font.Bold
Debug.Print r.Characters(1,2).Font.Underline
Debug.Print r.Characters(1,2).Font.Italic
Debug.Print r.Characters(1,2).Font.Size
Debug.Print r.Characters(3,3).Font.Size
Debug.Print r.Font.Name`),
	).toMatchObject({ result: { ok: true }, lines: ['-2', '-1', '-1', '21', '15', 'Georgia'] });
});

it('refuses read-only, ongoing inline edits, stale text cursors and unaccepted updates', async () => {
	const d = await deck();
	d.options.readOnly = () => true;
	expect((await d.run('r.Font.Bold = True')).result).toMatchObject({
		ok: false,
		error: { number: 70 },
	});
	d.options.readOnly = () => false;
	d.options.editingText = () => true;
	expect((await d.run('s.CharHeight = 20', true)).result).toMatchObject({
		ok: false,
		error: { number: 70 },
	});
	d.options.editingText = () => false;
	expect(d.history.getSnapshot().depth).toBe(0);
	expect(
		(await d.run('s.String = "Fresh"\nc.gotoEnd True\nc.CharHeight = 18', true)).result,
	).toMatchObject({ ok: false, error: { number: 5825 } });
	d.options.updateElements = async () => {};
	expect((await d.run('r.Font.Name = "Georgia"')).result).toMatchObject({
		ok: false,
		error: { number: 70 },
	});
	expect(d.title()).toBe('Fresh');
});
