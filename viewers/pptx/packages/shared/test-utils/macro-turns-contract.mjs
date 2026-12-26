/**
 * No binding writes the presentation from the middle of one of its own macros, whatever asks for the
 * file. How the waiting works is tested in `ooxml-ui`; this checks that every way out of a binding
 * takes part in it, and reads the slides after the wait.
 */
import {
	macroOf,
	useTestSandbox,
	withTwoSteps,
} from '../../../../../src/ui/src/vba/__fixtures__/half-way';

const TITLE = 'ActivePresentation.Slides(1).Shapes(1).TextFrame.TextRange.Text';

async function deck(Handler, title) {
	const { handler, data } = await Handler.create({ initialSlideCount: 1 });
	data.slides[0].elements = [
		{
			id: 'title',
			type: 'text',
			text: title,
			textSegments: [{ text: title, style: {} }],
			x: 60,
			y: 40,
			width: 400,
			height: 60,
		},
	];
	data.slides[0].isDirty = true;
	const bytes = await handler.save(data.slides);
	handler.dispose();
	return bytes;
}

export function describeMacroTurns({ mount, settle, Handler }) {
	let open;
	const until = async (check, what) => {
		const deadline = Date.now() + 20_000;
		while (!check()) {
			if (Date.now() > deadline) throw new Error(`gave up waiting for ${what}`);
			await settle();
		}
	};
	const pause = async (ms) => {
		const end = Date.now() + ms;
		while (Date.now() < end) await settle();
	};
	const titleOf = async (bytes) => {
		const handler = new Handler();
		const { slides } = await handler.load(bytes.slice().buffer);
		handler.dispose();
		return slides[0].elements.find(({ text }) => text)?.text;
	};
	const shown = () => open.api().getElements(0)[0]?.text;
	const save = () =>
		open.root.querySelector('pptx-ui-title-bar').dispatchEvent(new CustomEvent('save'));

	/** The macro of the open presentation has written `half` and waits in its message box. */
	async function halfWay(options) {
		useTestSandbox();
		const content = await withTwoSteps(
			'powerpoint',
			await deck(Handler, 'Title'),
			`${TITLE} = "half"`,
			`${TITLE} = "whole"`,
		);
		open = await mount({
			content,
			fileName: 'Deck.pptm',
			autosave: false,
			canEdit: true,
			// No request from the test environment.
			googleFonts: false,
			storage: { save: async () => undefined },
			...options,
		});
		await until(() => open.api()?.getSlideCount() === 1, 'the deck');
		await until(() => open.root.querySelector('office-ui-vba-trust-bar'), 'the trust bar');
		const macro = macroOf(
			open.root.querySelector('office-ui-vba-trust-bar').closest('[data-office-vba]'),
		);
		macro.trust();
		await until(macro.canRun, 'the macro list');
		macro.run();
		await until(macro.ok, 'the message box');
		await until(() => shown() === 'half', 'the first half');
		return macro;
	}

	describe('files written while a macro of the presentation runs', () => {
		afterEach(async () => {
			await open?.unmount();
			open = undefined;
			localStorage.clear();
			vi.restoreAllMocks();
		});

		it('gives a host the presentation after the macro, and cleans that state', async () => {
			const macro = await halfWay();
			const settled = vi.fn();
			const content = open.api().getContent();
			const snapshot = open.api().getSaveSnapshot();
			void content.then(settled, settled);
			void snapshot.then(settled, settled);
			await pause(100);
			expect(settled).not.toHaveBeenCalled();
			macro.ok().click();
			await until(() => settled.mock.calls.length === 2, 'both files');
			expect(await titleOf(await content)).toBe('whole');
			const { content: bytes, revision } = await snapshot;
			expect(await titleOf(bytes)).toBe('whole');
			expect(open.api().acknowledgeSave(revision).status).toBe('clean');
		}, 60_000);

		it('stores with File > Save what the whole macro wrote', async () => {
			const store = vi.fn(async (_bytes) => undefined);
			const macro = await halfWay({ storage: { save: store } });
			save();
			await pause(100);
			expect(store).not.toHaveBeenCalled();
			macro.ok().click();
			await until(() => store.mock.calls.length, 'the save');
			expect(await titleOf(store.mock.calls[0][0])).toBe('whole');
			await until(() => !open.api().isDirty(), 'the saved state');
		}, 60_000);

		it('keeps no recovery copy of a half', async () => {
			const writeRecovery = vi.fn(async (_entry) => undefined);
			const macro = await halfWay({
				autosave: true,
				autosaveIntervalMs: 50,
				filePath: 'host/Deck.pptm',
				storage: {
					save: async () => undefined,
					readRecovery: async () => undefined,
					clearRecovery: async () => undefined,
					writeRecovery,
				},
			});
			await pause(500);
			expect(writeRecovery).not.toHaveBeenCalled();
			macro.ok().click();
			await until(() => writeRecovery.mock.calls.length, 'the recovery copy');
			expect(await titleOf(writeRecovery.mock.calls[0][0].bytes)).toBe('whole');
		}, 60_000);

		it('stores nothing when another presentation is opened meanwhile', async () => {
			const store = vi.fn(async () => undefined);
			await halfWay({ storage: { save: store } });
			save();
			const result = open
				.api()
				.getContent()
				.then(titleOf, (error) => error);
			await pause(100);
			await open.update({ content: await deck(Handler, 'Other'), fileName: 'Other.pptx' });
			await until(() => shown() === 'Other', 'the other presentation');
			expect(await result).toBeInstanceOf(Error);
			await pause(100);
			expect(store).not.toHaveBeenCalled();
			expect(await titleOf(await open.api().getContent())).toBe('Other');
		}, 60_000);
	});
}
