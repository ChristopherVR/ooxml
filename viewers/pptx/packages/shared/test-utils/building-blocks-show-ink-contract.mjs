/**
 * The ink of a show in every binding's building blocks: the show toolbar and the pen are there,
 * a stroke draws, and the end of the show asks about the ink. Escape on that question keeps it.
 * A read-only deck cannot keep ink: there the pen draws too, and the show ends with no question.
 */
import { buildingBlocksContractDeck } from './building-blocks-contract.mjs';

const OVERLAY = '[data-pptx-annotation-overlay]';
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

const press = (target, key, init = {}) =>
	target.dispatchEvent(
		new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...init }),
	);

/** Run the contract against `harness`; `expect` is the caller's Vitest. */
export async function runShowInkContract({ harness, expect, Handler, canEdit = true }) {
	const content = await buildingBlocksContractDeck(Handler);
	const host = document.createElement('div');
	document.body.append(host);
	const ink = () => harness.slides()[0].elements.filter((element) => element.type === 'ink').length;
	const question = () => document.querySelector(QUESTION);
	// The element that has the focus in a running show, as the keys of a user reach it.
	const focused = () =>
		document.activeElement && document.activeElement !== document.body
			? document.activeElement
			: host.querySelector('[data-pptx-viewport]');
	try {
		await harness.mount(host, {
			content,
			canEdit,
			googleFonts: false,
			onRequest: () => undefined,
			onDirtyChange: () => undefined,
		});
		await until(harness, () => harness.state().slideCount === 2, 'the deck');
		expect(document.querySelector('pptx-ui-present-toolbar')).toBeNull();

		await harness.startShow(host);
		await until(
			harness,
			() => document.querySelector('pptx-ui-present-toolbar'),
			'the show toolbar',
		);
		press(focused(), 'p', { ctrlKey: true });
		const svg = await until(
			harness,
			() => document.querySelector(`${OVERLAY} svg`),
			'the drawing layer',
		);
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
			await until(
				harness,
				() => question() || !document.querySelector('pptx-ui-present-toolbar'),
				'the end of the show',
			);
			expect(question()).toBeNull();
			expect(ink()).toBe(0);
			return;
		}
		const dialog = await until(harness, question, 'the question about the ink');
		expect(ink()).toBe(0);
		press(dialog, 'Escape');
		await until(harness, () => !question(), 'the question to go');
		expect(ink()).toBe(1);
		expect(document.querySelector('pptx-ui-present-toolbar')).toBeNull();
	} finally {
		harness.destroy();
		host.remove();
	}
}
