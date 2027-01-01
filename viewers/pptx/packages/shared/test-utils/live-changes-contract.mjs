/**
 * What every binding does with a file that others can change while it is open: their changes arrive
 * in the deck on screen without a reload, the edits made here are stored by themselves, and undo
 * only ever takes back the own ones. How versions are compared is tested in `ooxml-core` and
 * `ooxml-ui`; this checks that a binding hands its whole deck over and takes it back.
 */
import { translationsEn } from 'ooxml-ui/pptx/i18n';

import { sharedFile } from '../../../../../src/ui/src/files/__fixtures__/shared-file';
import { ribbonTabButtons } from '../../../../../src/ui/src/pptx/web-components/ribbon-tabs';
import { describeProgressiveRecovery } from './progressive-session-contract.mjs';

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

async function deck(Handler, slideCount = 3, title = 'Title') {
	const { handler, data } = await Handler.create({ initialSlideCount: slideCount });
	data.slides.forEach((slide, index) => {
		slide.elements = [
			shape(`title-${index}`, `${title} ${index + 1}`, 40),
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

/** The first control whose text is, or for a template has, that of `key`; a key shows as itself. */
function control(root, selector, key) {
	const found = [...root.querySelectorAll(selector)].find((element) =>
		[translationsEn[key], key].some(
			(text) => element.textContent.includes(text) || element.getAttribute('aria-label') === text,
		),
	);
	if (!found) throw new Error(`No control for ${key}`);
	return found;
}

/** The next file picker gives `bytes`. */
function pickNext(bytes) {
	const click = vi.spyOn(HTMLInputElement.prototype, 'click').mockImplementation(function () {
		click.mockRestore();
		Object.defineProperty(this, 'files', { value: [new File([bytes], 'Picked.pptx')] });
		this.dispatchEvent(new Event('change'));
	});
}

export function describeLiveChanges({ mount, settle, Handler, JSZip, createModifyVerifier }) {
	describeProgressiveRecovery({ mount, settle, Handler });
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
	async function start({ isLive = true, canEdit = true, change = (bytes) => bytes, slow } = {}) {
		const bytes = await change(await deck(Handler));
		const file = sharedFile('Deck.pptx', 'pptx', bytes, { isLive });
		const statuses = [];
		last = undefined;
		open = await mount({
			content: bytes,
			fileName: 'Deck.pptx',
			// The host keeps no recovery copies; live changes do not depend on them.
			autosave: false,
			canEdit,
			storage: slow
				? {
						...file.opened.storage,
						async save(...args) {
							const result = await file.opened.storage.save(...args);
							await slow;
							return result;
						},
					}
				: file.opened.storage,
			onLiveStatus: (status) => statuses.push((last = status)),
		});
		await until(() => open.api()?.getSlideCount() === 3, 'the deck');
		if (isLive) await until(() => statuses.at(-1)?.state === 'live', 'the live changes');
		return { file, statuses, received: () => statuses.at(-1)?.received ?? 0 };
	}
	/** File > Open > this device. */
	const openDevice = async (bytes) => {
		pickNext(bytes);
		ribbonTabButtons(open.root)[0].click();
		await settle();
		control(open.root, '[data-pptx-backstage-nav-item]', 'pptx.backstage.nav.open').click();
		await settle();
		control(open.root, 'button', 'pptx.backstage.browseDevice').click();
	};
	/** Whether Save As offers a macro-enabled presentation. */
	const offersMacros = async () => {
		ribbonTabButtons(open.root)[0].click();
		await settle();
		control(open.root, '[data-pptx-backstage-nav-item]', 'pptx.backstage.nav.saveAs').click();
		await settle();
		const isOffered = /pptm/iu.test(open.root.textContent);
		control(open.root, 'button', 'pptx.backstage.back').click();
		await settle();
		return isOffered;
	};
	const createNew = async () => {
		ribbonTabButtons(open.root)[0].click();
		await settle();
		control(open.root, 'button', 'pptx.backstage.template.blank.name').click();
	};
	const save = () => titleBar(open.root).bar.dispatchEvent(new CustomEvent('save'));
	/** Longer than live changes wait before they save. */
	const pause = async () => {
		const end = Date.now() + 3_000;
		while (Date.now() < end) await settle();
	};
	const move = (x) => act((api) => api.updateElement(api.getElements(0)[0].id, { x }));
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

		it('leaves the stored file alone while a file of this device is open, until File > Save', async () => {
			const { file, received } = await start();
			const stored = file.stored();
			await openDevice(await deck(Handler, 2, 'Picked'));
			await until(() => open.api().getSlideCount() === 2, 'the picked file');
			await settle();
			expect(file.followers()).toBe(0);
			await move(111);
			await pause();
			expect(open.api().isDirty()).toBe(true);
			expect(file.stored()).toBe(stored);
			expect(titleBar(open.root).bar.state.autosave).toMatchObject({
				enabled: false,
				toggleAvailable: false,
			});

			save();
			await until(() => file.saves() === 1, 'File > Save');
			await until(() => file.followers() === 1, 'the live changes of the stored file');
			await move(222);
			await until(() => file.saves() === 2, 'the save of the next edit');
			await remotely(file, write(1, 0, 'Theirs'));
			await until(() => received() > 0, 'their version');
			expect(texts(open.api().getSlides())).toEqual([
				['Picked 1', 'Body 1'],
				['Theirs', 'Body 2'],
			]);
		}, 40_000);

		it('says nothing of a slow save to the file that was picked since', async () => {
			let finish;
			const { file } = await start({ slow: new Promise((resolve) => (finish = resolve)) });
			await move(50);
			save();
			await until(() => file.saves() === 1, 'File > Save');
			const stored = file.stored();
			await openDevice(await deck(Handler, 2, 'Picked'));
			await until(() => document.querySelector('office-ui-message-dialog'), 'the question');
			document
				.querySelector('office-ui-message-dialog')
				.shadowRoot.querySelector('.actions button:not(.cancel)')
				.click();
			await until(() => open.api().getSlideCount() === 2, 'the picked file');
			finish();
			await settle();
			await move(111);
			await pause();
			expect(open.api().isDirty()).toBe(true);
			expect(file.stored()).toBe(stored);
			expect(file.followers()).toBe(0);
		}, 40_000);

		it('never stores the open file in the next one, set before its content', async () => {
			const { file } = await start();
			const bytes = await deck(Handler, 2, 'Next');
			const next = sharedFile('Next.pptx', 'pptx', bytes, { isLive: true });
			await act(() => open.update({ storage: next.opened.storage, fileName: 'Next.pptx' }));
			await move(111);
			await pause();
			expect(open.api().isDirty()).toBe(true);
			expect([file.saves(), next.saves()]).toEqual([0, 0]);
			expect([file.followers(), next.followers()]).toEqual([0, 0]);

			await act(() => open.update({ content: bytes }));
			await until(() => open.api().getSlideCount() === 2, 'the next file');
			await until(() => next.followers() === 1, 'the live changes of the next file');
			await move(222);
			await until(() => next.saves() === 1, 'the save of the next file');
			expect(await storedTexts(Handler, next.stored())).toEqual([
				['Next 1', 'Body 1'],
				['Next 2', 'Body 2'],
			]);
			expect(file.saves()).toBe(0);
		}, 40_000);

		it('takes over the macros and the write protection of their version', async () => {
			const protect = async (bytes, password) => {
				const handler = new Handler();
				const { slides } = await handler.load(bytes.slice().buffer);
				const modifyVerifier = await createModifyVerifier(password, { spinCount: 10 });
				const next = await handler.save(slides, { modifyVerifier });
				handler.dispose();
				return next;
			};
			const { file, received } = await start({ change: (bytes) => protect(bytes, 'old') });
			expect(await offersMacros()).toBe(false);
			const zip = await JSZip.loadAsync(await protect(file.stored(), 'new'));
			const rels = 'ppt/_rels/presentation.xml.rels';
			const macros =
				'<Relationship Id="rIdMacros" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>';
			const relationships = await zip.file(rels).async('string');
			zip.file(rels, relationships.replace('</Relationships>', `${macros}</Relationships>`));
			const types = await zip.file('[Content_Types].xml').async('string');
			zip.file(
				'[Content_Types].xml',
				types
					.replace(
						'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml',
						'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml',
					)
					.replace(
						'</Types>',
						'<Override PartName="/ppt/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>',
					),
			);
			zip.file('ppt/vbaProject.bin', new Uint8Array([1, 2, 3]));
			file.changeRemotely(await zip.generateAsync({ type: 'uint8array' }));
			await until(() => received() === 1, 'their version');
			expect(await offersMacros()).toBe(true);
			const banner = () => open.root.querySelector('pptx-ui-read-only-banner');
			const ask = (detail) =>
				banner().dispatchEvent(new CustomEvent('read-only-request', { detail }));
			ask({ id: 'editAnyway' });
			await settle();
			ask({ id: 'submitPassword', password: 'old' });
			await pause();
			expect(banner()?.hidden).toBe(false);
			ask({ id: 'submitPassword', password: 'new' });
			await until(() => !banner() || banner().hidden, 'the new password');
		}, 40_000);

		it('waits while a picture is cropped', async () => {
			const { file, received } = await start({
				change: (bytes) =>
					changedBy(Handler, bytes, (slides) => {
						slides[0].elements.push({
							id: 'picture',
							type: 'image',
							x: 500,
							y: 100,
							width: 80,
							height: 80,
							imageData: PICTURE,
						});
						return slides;
					}),
			});
			const tab = () =>
				ribbonTabButtons(open.root).find((button) =>
					button.matches('[data-ribbon-contextual-tab="pictureFormat"]'),
				);
			const crop = () => open.root.querySelector('[data-pptx-ribbon-control="crop"]');
			await act((api) => api.selectElements([api.getElements(0)[2].id]));
			await until(tab, 'the tab');
			tab().click();
			await until(crop, 'the command');
			crop().click();
			const overlay = () => open.root.querySelector('[data-pptx-crop-overlay="true"]');
			await until(overlay, 'the crop');
			await remotely(file, write(1, 0, 'Theirs'));
			await pause();
			expect(received()).toBe(0);
			expect(overlay()).not.toBeNull();
			overlay().dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
			await until(() => received() === 1, 'their version');
			expect(texts(open.api().getSlides())[1][0]).toBe('Theirs');
		}, 40_000);

		it('leaves the stored file alone while a new presentation is open, until File > Save', async () => {
			const { file } = await start();
			const stored = file.stored();
			await createNew();
			await until(() => file.followers() === 0, 'the new presentation');
			await act((api) => api.addSlide());
			await pause();
			expect(file.stored()).toBe(stored);

			save();
			await until(() => file.copies.length === 1, 'File > Save');
			await until(() => file.followers() === 1, 'the live changes of the stored file');
			expect(file.saves()).toBe(0);
			await act((api) => api.addSlide());
			await until(() => file.saves() === 1, 'the save of the next edit');
			expect(await storedTexts(Handler, file.stored())).toHaveLength(open.api().getSlideCount());
		}, 40_000);

		it('stops with the viewer, and never starts for a storage without live changes', async () => {
			const { file } = await start();
			await until(() => file.followers() === 1, 'the start');
			await open.unmount();
			open = undefined;
			expect(file.followers()).toBe(0);

			const plain = await start({ isLive: false });
			const autosave = () => titleBar(open.root).bar.state.autosave;
			const shown = autosave();
			expect(shown).toMatchObject({ enabled: false, toggleAvailable: false });
			await act((api) => api.setLiveEnabled(true));
			titleBar(open.root).bar.dispatchEvent(new CustomEvent('toggle-autosave'));
			for (let round = 0; round < 10; round += 1) await settle();
			expect(plain.statuses).toEqual([]);
			expect(plain.file.followers()).toBe(0);
			// The switch of a host that allows no recovery copies stays as it is without live changes.
			expect(autosave()).toEqual(shown);
			await act((api) => api.updateElement(api.getElements(0)[0].id, { x: 5 }));
			expect(open.api().isDirty()).toBe(true);
		});
	});
}
