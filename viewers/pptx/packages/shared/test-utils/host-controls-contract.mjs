/**
 * What the viewer handle gives a host that brings its own drawing toolbar or its own assistant: the
 * Draw tab's tool, colour and width with one change event, and the AI bridge without the `ai`
 * option. Values and refusals are unit-tested in `ooxml-ui` (`viewer-host-controls.test.ts`); this
 * checks that a binding connects them to the state its canvas and its Draw tab read.
 */
import { ribbonTabButtons } from '../../../../../src/ui/src/pptx/web-components/ribbon-tabs';

async function deck(Handler) {
	const { handler, data } = await Handler.create({ initialSlideCount: 2 });
	data.slides[0].elements = [
		{ id: 'title', type: 'text', text: 'Quarterly report', x: 60, y: 40, width: 400, height: 60 },
	];
	data.slides[0].isDirty = true;
	const bytes = await handler.save(data.slides);
	handler.dispose();
	return bytes;
}

export function describeHostControls({ mount, settle, Handler }) {
	let open;
	const onActiveToolChange = vi.fn();
	const until = async (check, what) => {
		const deadline = Date.now() + 20_000;
		while (!check()) {
			if (Date.now() > deadline) throw new Error(`gave up waiting for ${what}`);
			await settle();
		}
	};
	const act = async (run) => {
		run(open.api());
		await settle();
	};
	const start = async (canEdit) => {
		const content = await deck(Handler);
		open = await mount({ content, canEdit, onActiveToolChange });
		await until(() => (open.api()?.getSlideCount() ?? 0) > 0, 'the deck');
		await settle();
	};
	const drawTab = async () => {
		const tab = () =>
			ribbonTabButtons(open.root).find((button) =>
				/draw/iu.test(button.dataset.tab ?? button.textContent),
			);
		await until(tab, 'the ribbon tabs');
		tab().click();
		const section = () => open.root.querySelector('pptx-ui-ribbon-draw');
		await until(section, 'the Draw tab');
		return section();
	};
	const firstElement = () => open.api().getSlides()[0].elements[0];

	afterEach(() => {
		open?.unmount();
		open = undefined;
		onActiveToolChange.mockClear();
	});

	describe('host controls on the viewer handle', () => {
		it('draws from the toolbar of the host, with the Draw tab following', async () => {
			await start(true);
			expect(open.api().getActiveTool()).toBe('select');
			expect(onActiveToolChange).not.toHaveBeenCalled();

			await act((api) => {
				api.setActiveTool('highlighter');
				api.setDrawingColor('#FFCC00');
				api.setDrawingWidth(9);
			});

			expect(open.api().getActiveTool()).toBe('highlighter');
			expect(onActiveToolChange.mock.calls).toStrictEqual([['highlighter']]);
			const section = await drawTab();
			expect(section.state).toMatchObject({ tool: 'highlighter', color: '#ffcc00', width: 9 });

			// The user picks in the Draw tab: the host hears of it, and its next change still shows.
			section.dispatchEvent(
				new CustomEvent('draw-request', { detail: { kind: 'tool', value: 'eraser' } }),
			);
			await settle();
			expect(open.api().getActiveTool()).toBe('eraser');
			await act((api) => api.setActiveTool('select'));
			expect(onActiveToolChange.mock.calls.flat()).toStrictEqual([
				'highlighter',
				'eraser',
				'select',
			]);
			expect(section.state).toMatchObject({ tool: 'select', color: '#ffcc00', width: 9 });
		});

		it('gives the assistant of the host one bridge, each write one undo step', async () => {
			await start(true);
			const bridge = open.api().getAiBridge();
			expect(bridge.getDeckMeta()).toMatchObject({ slideCount: 2, activeSlideIndex: 0 });
			const { id, x } = firstElement();

			await act(() => bridge.updateElement(0, id, { x: 222 }));

			expect(firstElement().x).toBe(222);
			// The object the host kept reads the deck as it is now.
			expect(bridge.getSlides()[0].elements[0].x).toBe(222);
			expect(open.api().getAiBridge()).toBe(bridge);
			await act((api) => api.undo());
			expect(firstElement().x).toBe(x);
			expect(open.api().canUndo()).toBe(false);
		});

		it('leaves the title bar and the buttons above the tabs to the host', async () => {
			await start(true);
			const shown = (name) => {
				const region = open.root.querySelector(name);
				return Boolean(region) && !region.closest('[hidden]');
			};
			const primary = '[data-pptx-chrome="ribbon-primary"]';
			expect(shown(primary)).toBe(true);
			expect(shown('[data-pptx-title-bar]')).toBe(true);

			await act((api) => {
				api.setPanelVisible('titleBar', false);
				api.setPanelVisible('primaryToolbar', false);
			});

			// Vanilla rebuilds its chrome when it is idle.
			await until(() => !shown(primary), 'the buttons to go');
			expect(shown('[data-pptx-title-bar]')).toBe(false);
			// The tabs and their commands stay and work.
			await drawTab();

			await act((api) => api.setPanelVisible('primaryToolbar', true));
			await until(() => shown(primary), 'the buttons to come back');
			expect(shown('[data-pptx-title-bar]')).toBe(false);
		});

		it('refuses drawing and assistant edits in a viewer that may not edit', async () => {
			await start(false);
			const bridge = open.api().getAiBridge();
			const { id, x } = firstElement();

			await act((api) => {
				api.setActiveTool('pen');
				bridge.updateElement(0, id, { x: 222 });
				bridge.applySlidesUpdate((slides) => slides.slice(1), 'Delete the first slide');
				bridge.applyDeckData?.((data) => ({ ...data, slides: [] }), 'Delete every slide');
			});

			expect(open.api().getActiveTool()).toBe('select');
			expect(onActiveToolChange).not.toHaveBeenCalled();
			expect(open.api().getSlideCount()).toBe(2);
			expect(firstElement().x).toBe(x);
			expect(open.api().isDirty()).toBe(false);
			expect(open.api().getMode()).toBe('preview');
		});
	});
}
