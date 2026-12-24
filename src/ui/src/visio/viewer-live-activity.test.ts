// @vitest-environment jsdom
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import { deepActiveElement } from '../composed';
import { watchActivity } from './viewer-live-activity';

let root: ShadowRoot;
let activity: ReturnType<typeof watchActivity>;
const add = (html: string, to: ParentNode & Node = root): HTMLElement => {
	const box = document.createElement('div');
	box.innerHTML = html;
	return to.appendChild(box.firstElementChild as HTMLElement);
};
const send = (target: EventTarget, name: string, init: object = {}) =>
	target.dispatchEvent(
		Object.assign(new Event(name, { bubbles: true, composed: true }), { pointerId: 1 }, init),
	);

beforeEach(() => {
	const host = document.body.appendChild(document.createElement('div'));
	root = host.attachShadow({ mode: 'open' });
	activity = watchActivity(root, () => deepActiveElement(root));
});
afterEach(() => {
	activity.stop();
	document.body.replaceChildren();
	vi.useRealTimers();
});

it('sees a held pointer until it is let go, wherever that is', () => {
	const canvas = add('<div></div>');
	expect(activity.isActive()).toBe(false);
	send(canvas, 'pointerdown');
	expect(activity.isActive()).toBe(true);
	send(window, 'pointerup');
	expect(activity.isActive()).toBe(false);
	// Let go outside of the window: the next movement tells.
	send(canvas, 'pointerdown');
	send(document.body, 'pointermove', { buttons: 1 });
	expect(activity.isActive()).toBe(true);
	send(document.body, 'pointermove', { buttons: 0 });
	expect(activity.isActive()).toBe(false);
});

it('waits for typed text to be entered, but not in a search or for ever', () => {
	vi.useFakeTimers({ toFake: ['Date'] });
	const field = add('<input>');
	send(field, 'input');
	expect(activity.isActive()).toBe(true);
	send(field, 'change');
	expect(activity.isActive()).toBe(false);
	send(field, 'input');
	vi.setSystemTime(Date.now() + 31_000);
	expect(activity.isActive()).toBe(false);
	send(add('<office-ui-find-bar><input></office-ui-find-bar>').firstElementChild!, 'input');
	expect(activity.isActive()).toBe(false);
	send(field, 'compositionstart');
	expect(activity.isActive()).toBe(true);
	send(field, 'compositionend');
	expect(activity.isActive()).toBe(false);
});

it('sees open dialogs and menus, but not the File view', () => {
	const pane = add('<x-pane></x-pane>').attachShadow({ mode: 'open' });
	const dialog = add('<office-ui-dialog open></office-ui-dialog>', pane);
	expect(activity.isActive()).toBe(true);
	dialog.remove();
	expect(activity.isActive()).toBe(false);
	const item = add('<div role="menu"><button></button></div>').firstElementChild as HTMLElement;
	item.focus();
	expect(activity.isActive()).toBe(true);
	item.blur();
	expect(activity.isActive()).toBe(false);
	const view = add('<x-view></x-view>');
	const file = document.createElement('office-ui-backstage');
	view.append(file);
	const shadow = file.shadowRoot ?? file.attachShadow({ mode: 'open' });
	add('<div role="dialog"><button></button></div>', shadow).querySelector('button')!.focus();
	expect(activity.isActive()).toBe(false);
});

it('hears nothing any more when it is stopped', () => {
	const canvas = add('<div></div>');
	activity.stop();
	send(canvas, 'pointerdown');
	expect(activity.isActive()).toBe(false);
});
