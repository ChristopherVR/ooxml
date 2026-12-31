import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { followAccessibility, giveFeedback } from './accessibility-host';
import {
	ACCESSIBILITY_DEFAULTS,
	ACCESSIBILITY_STORAGE_KEY,
	accessibilityPreferences,
	applyAccessibilityOptions,
	mergeAccessibility,
	onAccessibilityPreferences,
	type AccessibilityPreferences,
} from './accessibility-preferences';
import { AccessibilityWatch } from './accessibility-watch';
import { scrollMotion } from './motion';
import { followScreenTips, styleScreenTip } from './screen-tips';

const choose = (patch: Partial<AccessibilityPreferences>) =>
	applyAccessibilityOptions({ ...patch }, Object.keys(patch));

afterEach(() => {
	vi.unstubAllGlobals();
	choose(ACCESSIBILITY_DEFAULTS);
	localStorage.removeItem(ACCESSIBILITY_STORAGE_KEY);
	document.body.replaceChildren();
	vi.useRealTimers();
});

describe('the accessibility preferences', () => {
	it('keeps what fits and ignores the rest of a saved record', () => {
		expect(
			mergeAccessibility(ACCESSIBILITY_DEFAULTS, {
				reduceMotion: true,
				soundScheme: 'loud',
				screenTipStyle: 'off',
				strongFocus: 'yes',
				other: 1,
			}),
		).toEqual({ ...ACCESSIBILITY_DEFAULTS, reduceMotion: true, screenTipStyle: 'off' });
		expect(mergeAccessibility(ACCESSIBILITY_DEFAULTS, null)).toEqual(ACCESSIBILITY_DEFAULTS);
	});

	it('stores an edit, tells every editor, and leaves other options alone', () => {
		const heard = vi.fn();
		const stop = onAccessibilityPreferences(heard);
		expect(applyAccessibilityOptions({ locale: 'fr' }, ['locale'])).toBe(false);
		expect(choose({ strongFocus: true })).toBe(true);
		stop();
		choose({ focusCell: true });
		expect(heard).toHaveBeenCalledTimes(1);
		expect(heard.mock.calls[0]?.[0]).toMatchObject({ strongFocus: true });
		expect(JSON.parse(localStorage.getItem(ACCESSIBILITY_STORAGE_KEY)!)).toMatchObject({
			strongFocus: true,
			focusCell: true,
		});
	});

	it('keeps an edit for the page when the device cannot store it', () => {
		vi.stubGlobal('localStorage', {
			getItem: () => null,
			setItem: () => {
				throw new Error('blocked');
			},
		});
		onAccessibilityPreferences(() => {})();
		choose({ reduceMotion: true });
		const stop = onAccessibilityPreferences(() => {});
		expect(accessibilityPreferences().reduceMotion).toBe(true);
		stop();
	});

	it('follows a change made in another tab', () => {
		const heard = vi.fn();
		const stop = onAccessibilityPreferences(heard);
		localStorage.setItem(ACCESSIBILITY_STORAGE_KEY, JSON.stringify({ reduceMotion: true }));
		globalThis.dispatchEvent(new StorageEvent('storage', { key: ACCESSIBILITY_STORAGE_KEY }));
		stop();
		expect(heard).toHaveBeenCalledWith({ ...ACCESSIBILITY_DEFAULTS, reduceMotion: true });
		expect(accessibilityPreferences().reduceMotion).toBe(true);
		expect(scrollMotion()).toBe('auto');
	});
});

describe('ScreenTips', () => {
	const tip = 'Bold (Ctrl+B)\nMake your text bold.';
	const style = (screenTipStyle: 'descriptions' | 'plain' | 'off', screenTipShortcuts = true) =>
		styleScreenTip(tip, { screenTipStyle, screenTipShortcuts });

	it('shows as much of a tip as the settings ask for', () => {
		expect(style('descriptions')).toBe(tip);
		expect(style('descriptions', false)).toBe('Bold\nMake your text bold.');
		expect(style('plain')).toBe('Bold (Ctrl+B)');
		expect(style('plain', false)).toBe('Bold');
		expect(style('off')).toBe('');
	});

	it('takes only a shortcut out of the brackets', () => {
		const bare = (text: string) =>
			styleScreenTip(text, { screenTipStyle: 'descriptions', screenTipShortcuts: false });
		expect(bare('Zoom in (Ctrl++)')).toBe('Zoom in');
		expect(bare('Spelling (F7)')).toBe('Spelling');
		expect(bare('Orientation (portrait)')).toBe('Orientation (portrait)');
		expect(bare('Combo (Column + Line)')).toBe('Combo (Column + Line)');
	});

	function toolbar() {
		const root = document.createElement('div');
		const bold = document.createElement('button');
		bold.title = tip;
		const paste = document.createElement('button');
		paste.title = 'Paste: the clipboard is empty';
		paste.disabled = true;
		root.append(bold, paste);
		document.body.append(root);
		const over = (target: Element) =>
			target.dispatchEvent(new Event('pointerover', { bubbles: true, composed: true }));
		return { root, bold, paste, over };
	}

	it('restyles a tip under the pointer and puts it back, keeping the name of an icon button', () => {
		const { root, bold, paste, over } = toolbar();
		const stop = followScreenTips(root);
		over(bold);
		expect(bold.title).toBe(tip);
		choose({ screenTipStyle: 'off' });
		over(bold);
		expect(bold.title).toBe('');
		expect(bold.getAttribute('aria-label')).toBe('Bold (Ctrl+B)');
		over(paste);
		expect(bold.title).toBe(tip);
		expect(bold.hasAttribute('aria-label')).toBe(false);
		expect(paste.title).toBe('Paste: the clipboard is empty');
		over(bold);
		stop();
		expect(bold.title).toBe(tip);
	});

	it('follows the pointer from one control to the next inside a component', () => {
		const { root } = toolbar();
		const part = document.createElement('div');
		const [first, second] = ['Bold (Ctrl+B)', 'Italic (Ctrl+I)'].map((title) => {
			const button = document.createElement('button');
			button.title = title;
			return button;
		}) as [HTMLButtonElement, HTMLButtonElement];
		part.attachShadow({ mode: 'open' }).append(first, second);
		root.append(part);
		const stop = followScreenTips(root);
		choose({ screenTipShortcuts: false });
		// The browser keeps `pointerover` inside the shadow root here; `pointermove` gets out.
		const move = (target: Element) =>
			target.dispatchEvent(new Event('pointermove', { bubbles: true, composed: true }));
		move(first);
		expect([first.title, second.title]).toEqual(['Bold', 'Italic (Ctrl+I)']);
		move(second);
		expect([first.title, second.title]).toEqual(['Bold (Ctrl+B)', 'Italic']);
		stop();
	});

	it('keeps a tip its control rewrote meanwhile', () => {
		const { root, bold, over } = toolbar();
		const stop = followScreenTips(root);
		choose({ screenTipStyle: 'plain' });
		over(bold);
		bold.title = 'Fett';
		root.dispatchEvent(new Event('pointerleave'));
		expect(bold.title).toBe('Fett');
		stop();
	});
});

describe('checking while the user works', () => {
	beforeEach(() => vi.useFakeTimers());

	function watched(found = 0) {
		const document = { revision: 1 as number | undefined, found };
		const check = vi.fn(() => document.found);
		const show = vi.fn();
		const watch = new AccessibilityWatch({ revision: () => document.revision, check, show });
		return { document, check, show, watch };
	}

	it('does nothing until it is on, then checks once per pause after an edit', async () => {
		const { document, check, show, watch } = watched(2);
		watch.touch();
		await vi.advanceTimersByTimeAsync(60_000);
		expect(check).not.toHaveBeenCalled();
		watch.enabled = true;
		await vi.advanceTimersByTimeAsync(1000);
		expect(show).toHaveBeenLastCalledWith('investigate');
		watch.touch();
		await vi.advanceTimersByTimeAsync(60_000);
		expect(check).toHaveBeenCalledTimes(1);
		document.found = 0;
		for (let edit = 2; edit < 6; edit++) {
			document.revision = edit;
			watch.touch();
			await vi.advanceTimersByTimeAsync(300);
		}
		expect(check).toHaveBeenCalledTimes(1);
		await vi.advanceTimersByTimeAsync(1000);
		expect(check).toHaveBeenCalledTimes(2);
		expect(show).toHaveBeenLastCalledWith('good');
	});

	it('clears the result when it is turned off, the file closes or the check fails', async () => {
		const { document, check, show, watch } = watched();
		watch.enabled = true;
		await vi.advanceTimersByTimeAsync(1000);
		watch.enabled = false;
		expect(show).toHaveBeenLastCalledWith(undefined);
		watch.enabled = true;
		await vi.advanceTimersByTimeAsync(1000);
		expect(show).toHaveBeenLastCalledWith('good');
		document.revision = undefined;
		watch.touch();
		expect(show).toHaveBeenLastCalledWith(undefined);
		check.mockImplementation(() => {
			throw new Error('too large');
		});
		document.revision = 9;
		watch.touch();
		await vi.advanceTimersByTimeAsync(60_000);
		expect(show).toHaveBeenLastCalledWith(undefined);
	});
});

describe('an editor that follows the settings', () => {
	it('marks its element until it is detached and redraws after a change', () => {
		const element = document.createElement('div');
		const changed = vi.fn();
		const follower = followAccessibility({ element, chrome: [], changed });
		expect(element.getAttributeNames()).toEqual([]);
		choose({ reduceMotion: true, strongFocus: true });
		expect(element.hasAttribute('data-office-reduce-motion')).toBe(true);
		expect(element.hasAttribute('data-office-strong-focus')).toBe(true);
		expect(changed).toHaveBeenCalledTimes(2);
		follower.detach();
		choose({ reduceMotion: false });
		expect(changed).toHaveBeenCalledTimes(2);
	});

	it('plays a tone only while sounds are on', () => {
		const start = vi.fn();
		const node = {
			frequency: { value: 0 },
			gain: { setValueAtTime() {}, exponentialRampToValueAtTime() {} },
			connect: () => node,
			start,
			stop() {},
		};
		vi.stubGlobal(
			'AudioContext',
			class {
				currentTime = 0;
				createOscillator = () => node;
				createGain = () => node;
			},
		);
		const element = document.createElement('div');
		const follower = followAccessibility({ element, chrome: [], problemEvent: 'broke' });
		giveFeedback('done');
		element.dispatchEvent(new Event('broke'));
		expect(start).not.toHaveBeenCalled();
		choose({ soundFeedback: true });
		giveFeedback('done');
		expect(node.frequency.value).toBe(880);
		element.dispatchEvent(new Event('broke'));
		expect(node.frequency.value).toBe(330);
		expect(start).toHaveBeenCalledTimes(2);
		follower.detach();
	});
});
