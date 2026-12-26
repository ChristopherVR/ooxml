// @vitest-environment jsdom
/** What counts as being in the middle of something. */
import { afterEach, beforeEach, expect, it } from 'vitest';

import { followEditor, type EditorActivity } from './editor-busy';

let root: HTMLElement;
let activity: EditorActivity;
beforeEach(() => {
	root = document.body.appendChild(document.createElement('div'));
	activity = followEditor(() => root);
});
afterEach(() => {
	activity.stop();
	root.remove();
});

const pointer = (type: string, target: Element, init: PointerEventInit = {}) =>
	target.dispatchEvent(
		new PointerEvent(type, {
			bubbles: true,
			composed: true,
			pointerId: 1,
			isPrimary: true,
			...init,
		}),
	);

it.each(['pointerup', 'pointercancel'])('is busy from a press in the viewer to %s', (end) => {
	expect(activity.isBusy()).toBe(false);
	pointer('pointerdown', root, { buttons: 1 });
	pointer('pointermove', document.body, { buttons: 1 });
	expect(activity.isBusy()).toBe(true);
	pointer(end, document.body);
	expect(activity.isBusy()).toBe(false);
});

it('does not wait for a release that the page was not told of', () => {
	pointer('pointerdown', root, { buttons: 1 });
	pointer('pointerdown', root, { buttons: 1, pointerId: 2, isPrimary: false });
	pointer('pointermove', document.body, { buttons: 0 });
	expect(activity.isBusy()).toBe(true);
	pointer('pointermove', document.body, { buttons: 0, pointerId: 2 });
	expect(activity.isBusy()).toBe(false);
});

it('leaves a press outside the viewer alone', () => {
	pointer('pointerdown', document.body, { buttons: 1 });
	expect(activity.isBusy()).toBe(false);
});

it('waits for text that is stored when its field is left, also beside the viewer', () => {
	const notes = document.body.appendChild(document.createElement('textarea'));
	expect(activity.isBusy()).toBe(false);
	notes.setAttribute('data-pptx-held-text', 'true');
	expect(activity.isBusy()).toBe(true);
	notes.remove();
	expect(activity.isBusy()).toBe(false);
});
