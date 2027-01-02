/**
 * The ink of a show in every binding's building blocks: the show toolbar and the pen are there,
 * a stroke draws, and the end of the show asks about the ink. Escape on that question keeps it.
 * A read-only deck cannot keep ink: there the pen draws too, and the show ends with no question.
 */
import { buildingBlocksContractDeck } from './building-blocks-contract.mjs';

const OVERLAY = '[data-pptx-annotation-overlay]';
// Vanilla marks the drawing itself, the others what is around it.
const DRAWING = `svg${OVERLAY},${OVERLAY} svg`;
const QUESTION = '[role="dialog"][aria-modal="true"],[role="alertdialog"][aria-modal="true"]';

async function until(harness, check, label) {
	const deadline = Date.now() + 15000;
	for (;;) {
		await harness.settle();
		const value = check();
		if (value) {
			return value;
		}
		if (Date.now() > deadline) {
			throw new Error(`${harness.name}: timed out waiting for ${label}`);
		}
		await new Promise((resolve) => {
			setTimeout(resolve, 10);
		});
	}
}

/** The first `selector` a user can see: Vanilla makes the toolbar and the dialogs hidden, for later. */
const shown = (selector) =>
	[...document.querySelectorAll(selector)].find((found) => {
		for (let part = found; part; part = part.parentElement) {
			if (getComputedStyle(part).display === 'none') {
				return false;
			}
		}
		return true;
	}) ?? null;

const showToolbar = () => shown('pptx-ui-present-toolbar');

const press = (target, key, init = {}) =>
	target.dispatchEvent(
		new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...init }),
	);

/** A browser with full screen: the test page has none. Returns what takes it away again. */
function withFullScreen() {
	let shownFull = null;
	const change = (element) => {
		shownFull = element;
		document.dispatchEvent(new Event('fullscreenchange', { bubbles: true }));
	};
	const added = [
		[document, 'fullscreenElement', { get: () => shownFull }],
		[document, 'fullscreenEnabled', { value: true }],
		[document, 'exitFullscreen', { value: async () => change(null) }],
		[
			HTMLElement.prototype,
			'requestFullscreen',
			{
				async value() {
					change(this);
				},
			},
		],
	].map(([target, name, descriptor]) => {
		const own = Object.getOwnPropertyDescriptor(target, name);
		Object.defineProperty(target, name, { configurable: true, ...descriptor });
		return () =>
			own ? Object.defineProperty(target, name, own) : Reflect.deleteProperty(target, name);
	});
	return () => {
		for (const remove of added) {
			remove();
		}
	};
}

/** Run the contract against `harness`; `expect` is the caller's Vitest. */
export async function runShowInkContract({
	harness,
	expect,
	Handler,
	canEdit = true,
	fullScreen = false,
}) {
	const content = await buildingBlocksContractDeck(Handler);
	const host = document.createElement('div');
	document.body.append(host);
	const ink = () => harness.slides()[0].elements.filter((element) => element.type === 'ink').length;
	const question = () => shown(QUESTION);
	// The element that has the focus in a running show, as the keys of a user reach it.
	const focused = () =>
		document.activeElement && document.activeElement !== document.body
			? document.activeElement
			: host.querySelector('[data-pptx-viewport]');
	const removeFullScreen = fullScreen ? withFullScreen() : undefined;
	try {
		await harness.mount(host, {
			content,
			canEdit,
			googleFonts: false,
			onRequest: () => undefined,
			onDirtyChange: () => undefined,
		});
		await until(harness, () => harness.state().slideCount === 2, 'the deck');
		expect(showToolbar()).toBeNull();

		await harness.startShow(host);
		await until(harness, showToolbar, 'the show toolbar');
		expect(Boolean(document.fullscreenElement)).toBe(fullScreen);
		press(focused(), 'p', { ctrlKey: true });
		const svg = await until(harness, () => document.querySelector(DRAWING), 'the drawing layer');
		// The test page has no layout; the slide is where the pointer is.
		const rect = () => ({ left: 0, top: 0, right: 640, bottom: 360, width: 640, height: 360 });
		for (const surface of [svg, svg.closest(OVERLAY)]) {
			surface.getBoundingClientRect = rect;
			surface.setPointerCapture ??= () => undefined;
		}
		for (const [type, clientX, clientY] of [
			['pointerdown', 40, 40],
			['pointermove', 90, 60],
			['pointermove', 150, 50],
			['pointerup', 150, 50],
		]) {
			svg.dispatchEvent(
				new PointerEvent(type, {
					clientX,
					clientY,
					button: 0,
					buttons: type === 'pointerup' ? 0 : 1,
					pointerId: 1,
					pointerType: 'mouse',
					bubbles: true,
					cancelable: true,
				}),
			);
			await harness.settle();
		}
		await until(harness, () => document.querySelector(`${OVERLAY} path`), 'the stroke');

		press(focused(), 'Escape');
		if (!canEdit) {
			await until(harness, () => question() || !showToolbar(), 'the end of the show');
			expect(question()).toBeNull();
			expect(ink()).toBe(0);
			return;
		}
		const dialog = await until(harness, question, 'the question about the ink');
		expect(ink()).toBe(0);
		press(dialog, 'Escape');
		await until(harness, () => !question(), 'the question to go');
		expect(ink()).toBe(1);
		expect(showToolbar()).toBeNull();
	} finally {
		harness.destroy();
		host.remove();
		removeFullScreen?.();
	}
}
