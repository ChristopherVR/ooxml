// @vitest-environment jsdom
import type { PptxElement } from 'ooxml-core/pptx';
import { afterEach, describe, expect, it } from 'vitest';

import { homeToggleValue, withMixedHomeState } from './ribbon-home-mixed';
import { fontHomeControls, paragraphHomeControls } from './ribbon-home-state';
import { fontPickerHomeControls } from './ribbon-home-state-extras';

const box = (id: string, textStyle: object, runs?: object[]) =>
	({
		id,
		type: 'text',
		x: 0,
		y: 0,
		width: 1,
		height: 1,
		text: id,
		textStyle,
		...(runs ? { textSegments: runs.map((style) => ({ text: id, style })) } : {}),
	}) as unknown as PptxElement;

const label = 'Mixed';
const flags = { bold: true, italic: false, underline: false, strikethrough: false, shadow: false };
const strip = () => fontHomeControls({ enabled: true, ...flags, fontColor: { value: '#ff0000' } });
const paragraph = () => paragraphHomeControls({ enabled: true, list: 'none', align: 'left' });

afterEach(() => document.body.replaceChildren());

describe('withMixedHomeState', () => {
	it('half presses only the toggles the selection disagrees on', () => {
		const selection = [box('a', { bold: true }), box('b', {}, [{ bold: false }])];
		const controls = withMixedHomeState(strip(), { selection, label });
		expect(controls['home.font.bold']).toMatchObject({ pressed: 'mixed', description: label });
		expect(controls['home.font.italic']).toEqual(strip()['home.font.italic']);
	});

	it('leaves one element, and text that is being typed, alone', () => {
		const selection = [box('a', { bold: true }), box('b', {})];
		const controls = strip();
		expect(withMixedHomeState(controls, { selection: selection.slice(0, 1), label })).toBe(
			controls,
		);
		const editor = document.createElement('div');
		editor.dataset.inlineEditor = '';
		document.body.append(editor);
		expect(withMixedHomeState(controls, { selection, label })).toBe(controls);
	});

	it('empties the font and size boxes, and compares the size that is inherited too', () => {
		const controls = fontPickerHomeControls(
			{ enabled: true, fontFamily: 'Arial', fontSize: 18 } as never,
			(key: string) => key,
		);
		const agree = [
			box('a', { fontFamily: 'Arial', fontSize: 24 }),
			box('b', { fontFamily: 'Arial' }),
		];
		const same = withMixedHomeState(controls, { selection: agree, label });
		expect(same['home.font.fontSize']?.value).toBe(controls['home.font.fontSize']?.value);
		const selection = [agree[0]!, box('c', { fontFamily: 'Georgia', fontSize: 32 })];
		const mixed = withMixedHomeState(controls, { selection, label });
		expect(mixed['home.font.fontSize']).toMatchObject({ value: '', description: label });
		expect(mixed['home.font.fontFamily']).toMatchObject({ value: '', description: label });
	});

	it('does not count a locked box, which no click would change', () => {
		const locked = { ...box('l', {}), locks: { noMove: true } } as unknown as PptxElement;
		const bold = [box('a', { bold: true }), box('b', { bold: true })];
		const agree = withMixedHomeState(strip(), { selection: [...bold, locked], label });
		expect(agree['home.font.bold']).toEqual(strip()['home.font.bold']);
		const selection = [bold[0]!, box('c', {}), locked];
		const differ = withMixedHomeState(strip(), { selection, label });
		expect(differ['home.font.bold']?.pressed).toBe('mixed');
	});

	it('crosses out a colour and presses no alignment', () => {
		const selection = [
			box('a', { color: '#ff0000', align: 'left' }),
			box('b', { color: '#00ff00', align: 'right' }),
		];
		const colour = withMixedHomeState(strip(), { selection, label })['home.font.fontColor'];
		expect(colour).toMatchObject({ value: '', description: label });
		const controls = withMixedHomeState(paragraph(), { selection, label });
		expect(controls['home.paragraph.alignLeft']?.pressed).toBe(false);
		expect(controls['home.paragraph.bullets']?.pressed).not.toBe('mixed');
	});

	it('half presses a list that only some of the boxes have', () => {
		const bullet = {
			...box('a', {}),
			textSegments: [{ text: 'a', style: {}, bulletInfo: { char: '•' } }],
		} as unknown as PptxElement;
		const controls = withMixedHomeState(paragraph(), { selection: [box('b', {}), bullet], label });
		expect(controls['home.paragraph.bullets']?.pressed).toBe('mixed');
		expect(controls['home.paragraph.numbering']?.pressed).not.toBe('mixed');
	});
});

it('switches a half pressed toggle on, whatever the primary has', () => {
	const id = 'home.font.bold';
	expect(homeToggleValue({ id, mixed: true }, true)).toBe(true);
	expect(homeToggleValue({ id }, true)).toBe(false);
	expect(homeToggleValue({ id }, false)).toBe(true);
});
