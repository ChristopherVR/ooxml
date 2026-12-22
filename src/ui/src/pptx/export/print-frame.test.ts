// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import { printHtmlDocument, printNeedsWindow } from './print-frame';
import {
	finishPrintWindow,
	printLoadWaitMs,
	printWhenLoaded,
	withoutScriptPolicy,
} from './print-window';

const IPAD = 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 Safari/605.1.15';
const DESKTOP = 'Mozilla/5.0 (Windows NT 10.0) AppleWebKit/537.36 Chrome/140.0 Safari/537.36';

/** A print window stand-in recording listeners and calls. */
function fakeWindow(readyState: DocumentReadyState) {
	const listeners = new Map<string, () => void>();
	const win = {
		document: { readyState, open: vi.fn(), write: vi.fn(), close: vi.fn() },
		addEventListener: vi.fn((type: string, listener: () => void) => listeners.set(type, listener)),
		removeEventListener: vi.fn(),
		focus: vi.fn(),
		print: vi.fn(),
		close: vi.fn(),
	};
	return { win, fire: (type: string) => listeners.get(type)?.() };
}

afterEach(() => {
	vi.useRealTimers();
	vi.restoreAllMocks();
	document.body.innerHTML = '';
});

describe('printWhenLoaded', () => {
	it('prints on load, once, and closes the window after printing', () => {
		vi.useFakeTimers();
		const { win, fire } = fakeWindow('loading');
		printWhenLoaded(win as unknown as Window);
		expect(win.print).not.toHaveBeenCalled();
		fire('load');
		vi.runAllTimers();
		expect(win.print).toHaveBeenCalledOnce();
		fire('afterprint');
		expect(win.close).toHaveBeenCalledOnce();
	});
	it('waits for the fonts of the document when they are still loading', async () => {
		vi.useFakeTimers();
		const { win, fire } = fakeWindow('loading');
		let loaded: () => void = () => undefined;
		const ready = new Promise<void>((resolve) => {
			loaded = resolve;
		});
		Object.assign(win.document, { fonts: { status: 'loading', ready } });
		printWhenLoaded(win as unknown as Window);
		fire('load');
		expect(win.print).not.toHaveBeenCalled();
		loaded();
		await vi.advanceTimersByTimeAsync(0);
		expect(win.print).toHaveBeenCalledOnce();
		vi.runAllTimers();
		expect(win.print).toHaveBeenCalledOnce();
	});
	it('prints a document that already finished loading, and falls back when load never fires', () => {
		vi.useFakeTimers();
		const complete = fakeWindow('complete');
		printWhenLoaded(complete.win as unknown as Window);
		vi.runAllTimers();
		expect(complete.win.print).toHaveBeenCalledOnce();
		const stuck = fakeWindow('interactive');
		printWhenLoaded(stuck.win as unknown as Window);
		vi.runAllTimers();
		expect(stuck.win.print).toHaveBeenCalledOnce();
	});
});

it('waits longer for the load of a large document', () => {
	expect(printLoadWaitMs(1000)).toBeLessThan(2100);
	expect(printLoadWaitMs(1e9)).toBe(30_000);
	vi.useFakeTimers();
	const { win } = fakeWindow('interactive');
	finishPrintWindow(win as unknown as Window, 'x'.repeat(4_000_000));
	vi.advanceTimersByTime(3500);
	expect(win.print).not.toHaveBeenCalled();
	vi.runAllTimers();
	expect(win.print).toHaveBeenCalledOnce();
});

describe('printHtmlDocument', () => {
	it('opens a window on iOS and iPadOS, where an iframe prints the parent page', () => {
		expect(printNeedsWindow({ userAgent: IPAD, maxTouchPoints: 5 })).toBe(true);
		expect(printNeedsWindow({ userAgent: DESKTOP })).toBe(false);
		const { win } = fakeWindow('complete');
		const open = vi.spyOn(window, 'open').mockReturnValue(win as unknown as Window);
		expect(printHtmlDocument('<p>notes</p>', { env: { userAgent: IPAD, maxTouchPoints: 5 } })).toBe(
			true,
		);
		expect(open).toHaveBeenCalledOnce();
		expect(win.document.write).toHaveBeenCalledWith(withoutScriptPolicy('<p>notes</p>'));
		expect(document.querySelector('iframe')).toBeNull();
	});
	it('reports a blocked popup on iOS', () => {
		vi.spyOn(window, 'open').mockReturnValue(null);
		expect(printHtmlDocument('<p>x</p>', { env: { userAgent: IPAD, maxTouchPoints: 5 } })).toBe(
			false,
		);
	});
	it('prints a hidden, script-free iframe elsewhere', () => {
		const open = vi.spyOn(window, 'open');
		expect(printHtmlDocument('<p>notes</p>', { env: { userAgent: DESKTOP } })).toBe(true);
		const frame = document.querySelector('iframe')!;
		expect(frame.getAttribute('sandbox')).toBe('allow-same-origin allow-modals');
		expect(frame.srcdoc).toBe('<p>notes</p>');
		expect(open).not.toHaveBeenCalled();
	});
});

describe('withoutScriptPolicy', () => {
	const policy = (html: string) => /<meta http-equiv="Content-Security-Policy"[^>]*>/u.exec(html);

	it('goes after the head of a full document, keeping the doctype first', () => {
		const html = withoutScriptPolicy(
			'<!DOCTYPE html><html><head><title>t</title></head><body>x</body></html>',
		);
		expect(html.startsWith('<!DOCTYPE html><html><head><meta ')).toBe(true);
		expect(policy(html)?.[0]).toContain("script-src 'none'");
		expect(html.endsWith('<title>t</title></head><body>x</body></html>')).toBe(true);
	});

	it('goes after the html element, then the doctype, when there is no head', () => {
		expect(withoutScriptPolicy('<html lang="en"><body>x</body></html>')).toMatch(
			/^<html lang="en"><meta [^>]*><body>/u,
		);
		expect(withoutScriptPolicy('<!doctype html><p>x</p>')).toMatch(
			/^<!doctype html><meta [^>]*><p>/u,
		);
	});

	it('skips tags that only start with head or html, and ignores case', () => {
		expect(withoutScriptPolicy('<header>h</header><HTML\tlang="en">x')).toMatch(
			/^<header>h<\/header><HTML\tlang="en"><meta [^>]*>x$/u,
		);
		expect(withoutScriptPolicy('<head\tid="a"')).toMatch(/^<meta [^>]*><head\tid="a"$/u);
	});

	it('takes linear time on many unclosed head and html tags', () => {
		// The anchor regular expressions rescanned the rest of this from every `<head`.
		const html = '<head\t'.repeat(50_000) + '<html\t'.repeat(50_000);
		const started = performance.now();
		expect(withoutScriptPolicy(html).startsWith('<meta ')).toBe(true);
		expect(performance.now() - started).toBeLessThan(500);
	});

	it('goes first on a fragment, and is written to a print window', () => {
		expect(withoutScriptPolicy('<p>n</p>')).toMatch(/^<meta [^>]*><p>n<\/p>$/u);
		expect(policy(withoutScriptPolicy('<p>n</p>'))?.[0]).not.toContain('img-src');
	});
});
