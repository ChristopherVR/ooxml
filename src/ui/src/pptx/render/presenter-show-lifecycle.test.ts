import { describe, expect, it, vi } from 'vitest';

import {
	AUDIENCE_FULLSCREEN_BOUNCE_MS,
	audienceBounceSettled,
	createPresenterShowGuard,
} from './presenter-show-lifecycle';

describe('createPresenterShowGuard', () => {
	it('ends the show for a fullscreen exit nobody asked for', () => {
		const guard = createPresenterShowGuard();
		expect(guard.classifyFullscreenExit(1_000)).toBe('end-show');
	});

	it('restores the show for the bounce the audience popup causes', () => {
		const guard = createPresenterShowGuard();
		guard.expectAudienceBounce(1_000);
		expect(guard.isExpectingBounce(1_000)).toBeTruthy();
		expect(guard.classifyFullscreenExit(1_010)).toBe('restore-show');
	});

	it('is one-shot: a second exit is the presenter, not the popup', () => {
		const guard = createPresenterShowGuard();
		guard.expectAudienceBounce(1_000);
		expect(guard.classifyFullscreenExit(1_005)).toBe('restore-show');
		expect(guard.classifyFullscreenExit(1_006)).toBe('end-show');
	});

	it('expires so a later Escape is never swallowed', () => {
		const guard = createPresenterShowGuard();
		guard.expectAudienceBounce(1_000);
		const late = 1_000 + AUDIENCE_FULLSCREEN_BOUNCE_MS + 1;
		expect(guard.isExpectingBounce(late)).toBeFalsy();
		expect(guard.classifyFullscreenExit(late)).toBe('end-show');
	});

	it('honours a custom grace window', () => {
		const guard = createPresenterShowGuard({ graceMs: 5 });
		guard.expectAudienceBounce(0);
		expect(guard.classifyFullscreenExit(20)).toBe('end-show');
	});

	it('disarms without consuming, so ending the show still ends it', () => {
		const guard = createPresenterShowGuard();
		guard.expectAudienceBounce(1_000);
		guard.disarm();
		expect(guard.isExpectingBounce(1_001)).toBeFalsy();
		expect(guard.classifyFullscreenExit(1_001)).toBe('end-show');
	});

	it('re-arms for a second audience display open', () => {
		const guard = createPresenterShowGuard();
		guard.expectAudienceBounce(1_000);
		expect(guard.classifyFullscreenExit(1_001)).toBe('restore-show');
		guard.expectAudienceBounce(9_000);
		expect(guard.classifyFullscreenExit(9_001)).toBe('restore-show');
	});
});

describe('audienceBounceSettled', () => {
	const page = (isFullscreen: boolean) =>
		Object.assign(new EventTarget(), {
			fullscreenElement: isFullscreen ? {} : null,
		}) as unknown as Document;

	it('waits for the exit, or not at all without fullscreen', async () => {
		await audienceBounceSettled(page(false));
		await audienceBounceSettled(undefined);
		const full = page(true);
		const settled = vi.fn();
		const wait = audienceBounceSettled(full).then(settled);
		await Promise.resolve();
		expect(settled).not.toHaveBeenCalled();
		full.dispatchEvent(new Event('fullscreenchange'));
		await wait;
		expect(settled).toHaveBeenCalledOnce();
	});

	it('goes on when the browser keeps fullscreen', async () => {
		vi.useFakeTimers();
		try {
			const wait = audienceBounceSettled(page(true));
			await vi.advanceTimersByTimeAsync(AUDIENCE_FULLSCREEN_BOUNCE_MS / 2);
			await wait;
		} finally {
			vi.useRealTimers();
		}
	});
});
