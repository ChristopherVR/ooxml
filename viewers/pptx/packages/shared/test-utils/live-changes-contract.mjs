/**
 * What every binding does with a file that others can change while it is open: their changes arrive
 * in the deck on screen without a reload, the edits made here are stored by themselves, and undo
 * only ever takes back the own ones. How versions are compared is tested in `ooxml-core` and
 * `ooxml-ui`; this checks that a binding hands its whole deck over and takes it back.
 */
import { sharedFile } from '../../../../../src/ui/src/files/__fixtures__/shared-file';

const PICTURE =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

const shape = (id, text, y) => ({
	id,
	type: 'text',
	text,
	textSegments: [{ text, style: {} }],
	x: 60,
	y,
	width: 400,
	height: 60,
});

async function deck(Handler) {
	const { handler, data } = await Handler.create({ initialSlideCount: 3 });
	data.slides.forEach((slide, index) => {
		slide.elements = [
			shape(`title-${index}`, `Title ${index + 1}`, 40),
			shape(`body-${index}`, `Body ${index + 1}`, 200),
		];
		slide.isDirty = true;
	});
	const bytes = await handler.save(data.slides);
	handler.dispose();
	return bytes;
}

/** Somebody else opens the stored file, changes it and saves it. */
async function changedBy(Handler, bytes, change) {
	const handler = new Handler();
	const { slides } = await handler.load(bytes.slice().buffer);
	const next = await handler.save(change(slides).map((slide) => ({ ...slide, isDirty: true })));
	handler.dispose();
	return next;
}

const texts = (slides) =>
	slides.map(({ elements }) => elements.filter(({ text }) => text).map(({ text }) => text));

async function storedTexts(Handler, bytes) {
	const handler = new Handler();
	const { slides } = await handler.load(bytes.slice().buffer);
	handler.dispose();
	return texts(slides);
}

const write = (slideAt, elementAt, text) => (slides) =>
	slides.map((slide, index) =>
		index === slideAt
			? {
					...slide,
					elements: slide.elements.map((element, at) =>
						at === elementAt ? { ...element, text, textSegments: [{ text, style: {} }] } : element,
					),
				}
			: slide,
	);

function titleBar(root) {
	const bar = root.querySelector('pptx-ui-title-bar');
	return { text: bar?.shadowRoot?.textContent ?? '', bar };
}

export function describeLiveChanges({ mount, settle, Handler }) {
	let open;
	let last;
	const until = async (check, what) => {
		const deadline = Date.now() + 20_000;
		while (!check()) {
			if (Date.now() > deadline)
				throw new Error(`gave up waiting for ${what}: ${JSON.stringify(last)}`);
			await settle();
		}
	};
	const act = async (run) => {
		await run(open.api());
		await settle();
	};
	async function start({ isLive = true, canEdit = true } = {}) {
		const bytes = await deck(Handler);
		const file = sharedFile('Deck.pptx', 'pptx', bytes, { isLive });
		const statuses = [];
		last = undefined;
		open = await mount({
			content: bytes,
			fileName: 'Deck.pptx',
			// The host keeps no recovery copies; live changes do not depend on them.
			autosave: false,
			canEdit,
			storage: file.opened.storage,
			onLiveStatus: (status) => statuses.push((last = status)),
		});
		await until(() => open.api()?.getSlideCount() === 3, 'the deck');
		if (isLive) await until(() => statuses.at(-1)?.state === 'live', 'the live changes');
		return { file, statuses, received: () => statuses.at(-1)?.received ?? 0 };
	}
	/** Runs where React wants its updates announced. */
	const remotely = async (file, change) => {
		file.changeRemotely(await changedBy(Handler, file.stored(), change));
		await settle();
	};

	describe('live changes of the open file', () => {
		afterEach(async () => {
			await open?.unmount();
			open = undefined;
			// The switch is remembered, as a preference of the user.
			localStorage.clear();
		});

		it('shows what others store, and keeps the slide, the selection and the undo history', async () => {
			const { file, received } = await start();
			await act((api) => api.setActiveSlideIndex(1));
			const own = open.api().getElements(1)[0].id;
			await act((api) => api.updateElement(own, { x: 111 }));
			await act((api) => api.undo());
			await act((api) => api.selectElements([own]));
			await remotely(file, (slides) => write(2, 1, 'Theirs')([slides[2], slides[0], slides[1]]));
			await until(() => received() === 1, 'their version');
			expect(texts(open.api().getSlides())).toEqual([
				['Title 3', 'Body 3'],
				['Title 1', 'Body 1'],
				['Title 2', 'Theirs'],
			]);
			expect(open.api().getActiveSlideIndex()).toBe(2);
			expect(open.api().getSelectedElementIds()).toEqual([own]);
			expect(open.api().canRedo()).toBe(true);
			await act((api) => api.redo());
			expect(open.api().getElements(2)[0].x).toBe(111);
			expect(texts(open.api().getSlides())[2]).toEqual(['Title 2', 'Theirs']);
		});

		it('stores the own edits by itself, together with those of others', async () => {
			const { file, received } = await start();
			const own = open.api().getElements(0)[0].id;
			await act((api) =>
				api.updateElement(own, { text: 'Mine', textSegments: [{ text: 'Mine', style: {} }] }),
			);
			await remotely(file, (slides) => {
				const next = write(1, 0, 'Theirs')(slides);
				next[1].elements.push({
					id: 'their-picture',
					type: 'image',
					x: 500,
					y: 100,
					width: 80,
					height: 80,
					imageData: PICTURE,
				});
				return next;
			});
			await until(() => received() === 1, 'their version');
			await until(() => !open.api().isDirty(), 'the save');
			expect(await storedTexts(Handler, file.stored())).toEqual([
				['Mine', 'Body 1'],
				['Theirs', 'Body 2'],
				['Title 3', 'Body 3'],
			]);
			expect(open.api().getElements(1)[2]).toMatchObject({ type: 'picture' });

			await act((api) => api.undo());
			expect(texts(open.api().getSlides())).toEqual([
				['Title 1', 'Body 1'],
				['Theirs', 'Body 2'],
				['Title 3', 'Body 3'],
			]);
			await until(() => !open.api().isDirty(), 'the save after Undo');
			expect((await storedTexts(Handler, file.stored()))[0]).toEqual(['Title 1', 'Body 1']);
			// The picture that only their package had is in the file written here.
			const handler = new Handler();
			const { slides } = await handler.load(file.stored().slice().buffer);
			const picture = slides[1].elements.find(({ type }) => type === 'picture');
			expect(await handler.getImageData(picture.imagePath)).toBeTruthy();
			handler.dispose();
		}, 40_000);

		it('reaches a deck that may not be edited', async () => {
			const { file, received } = await start({ canEdit: false });
			await remotely(file, write(0, 0, 'Theirs'));
			await until(() => received() === 1, 'their version');
			expect(texts(open.api().getSlides())[0]).toEqual(['Theirs', 'Body 1']);
			expect(open.api().isDirty()).toBe(false);
			expect(file.saves()).toBe(0);
		});

		it('is switched off and on by the host and by the AutoSave switch', async () => {
			const { file, statuses, received } = await start();
			await act((api) => api.setLiveEnabled(false));
			await until(() => statuses.at(-1).state === 'off', 'the switch');
			await remotely(file, write(0, 0, 'Theirs'));
			await settle();
			expect(texts(open.api().getSlides())[0][0]).toBe('Title 1');
			titleBar(open.root).bar.dispatchEvent(new CustomEvent('toggle-autosave'));
			await until(() => received() === 1, 'their version');
			expect(texts(open.api().getSlides())[0][0]).toBe('Theirs');
			titleBar(open.root).bar.dispatchEvent(new CustomEvent('toggle-autosave'));
			await until(() => statuses.at(-1).state === 'off', 'the switch in the title bar');
		});

		it('stops with the viewer, and never starts for a storage without live changes', async () => {
			const { file } = await start();
			await until(() => file.followers() === 1, 'the start');
			await open.unmount();
			open = undefined;
			expect(file.followers()).toBe(0);

			const plain = await start({ isLive: false });
			await act((api) => api.setLiveEnabled(true));
			for (let round = 0; round < 10; round += 1) await settle();
			expect(plain.statuses).toEqual([]);
			expect(plain.file.followers()).toBe(0);
			await act((api) => api.updateElement(api.getElements(0)[0].id, { x: 5 }));
			expect(open.api().isDirty()).toBe(true);
		});
	});
}
