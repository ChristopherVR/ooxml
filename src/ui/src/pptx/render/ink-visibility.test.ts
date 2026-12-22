// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { EDITOR_INK_VISIBILITY_CSS } from './editor-chrome/ink-visibility-css';
import {
	HIDE_INK_ATTRIBUTE,
	INK_CAPTURE_ATTRIBUTE,
	setInkHidden,
	withInkShown,
} from './ink-visibility';

let root: HTMLElement;
let stage: HTMLElement;
beforeEach(() => {
	document.body.innerHTML =
		'<div data-pptx-editor-chrome><div data-pptx-viewport><p></p></div></div><section></section>';
	root = document.querySelector<HTMLElement>('[data-pptx-editor-chrome]')!;
	stage = document.querySelector('p')!;
	setInkHidden(stage, true);
});
afterEach(() => document.body.replaceChildren());

const capturing = () => root.getAttribute(INK_CAPTURE_ATTRIBUTE);

describe('withInkShown', () => {
	it('lifts the rule for one capture and leaves the setting as it is', () => {
		expect(EDITOR_INK_VISIBILITY_CSS).toContain(
			`[${HIDE_INK_ATTRIBUTE}]:not([${INK_CAPTURE_ATTRIBUTE}]) `,
		);
		expect(withInkShown(stage, capturing)).toBe('1');
		expect(capturing()).toBeNull();
		expect(root.hasAttribute(HIDE_INK_ATTRIBUTE)).toBe(true);
	});

	it('holds until the last of two overlapping captures ends', async () => {
		const ends: (() => void)[] = [];
		const capture = () => withInkShown(stage, () => new Promise<void>((end) => ends.push(end)));
		const captures = [capture(), capture()];
		expect(capturing()).toBe('2');
		ends[1]!();
		await captures[1];
		expect(capturing()).toBe('1');
		ends[0]!();
		await captures[0];
		expect(capturing()).toBeNull();
	});

	it('waits for a promise that is not one of the global Promise, as in Angular', async () => {
		let end!: (value: string) => void;
		const inner = new Promise<string>((done) => (end = done));
		const foreign: PromiseLike<string> = { then: (done, fail) => inner.then(done, fail) };
		const capture = withInkShown(stage, () => foreign);
		expect(capturing()).toBe('1');
		end('image');
		expect(await capture).toBe('image');
		expect(capturing()).toBeNull();
	});

	it('ends after an error, thrown or rejected', async () => {
		const fail = () => {
			throw new Error('no');
		};
		expect(() => withInkShown(stage, fail)).toThrow('no');
		expect(capturing()).toBeNull();
		await expect(withInkShown(stage, async () => fail())).rejects.toThrow('no');
		expect(capturing()).toBeNull();
	});

	it('only runs the capture of a stage outside an editor', () => {
		expect(withInkShown(document.querySelector('section')!, capturing)).toBeNull();
	});
});
