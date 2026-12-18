import { describe, expect, it, vi } from 'vitest';

import type { PresentationSnapshot } from './presentation-session-types';
import { createPresenterInkPointerHandlers } from './presenter-ink-pointer';
import type { PresenterInkPointerEvent } from './presenter-ink-pointer';

function snapshotWith(tool: 'pen' | 'laser'): PresentationSnapshot {
	return {
		slideIndex: 0,
		blackout: 'none',
		pointer: { tool, x: 0.5, y: 0.5, color: '#ef4444' },
	} as PresentationSnapshot;
}

function box() {
	return {
		getBoundingClientRect: () => ({ left: 100, top: 50, width: 400, height: 200 }),
		setPointerCapture: vi.fn(),
	};
}

function at(target: unknown, x: number, y: number, buttons = 1): PresenterInkPointerEvent {
	return { clientX: x, clientY: y, buttons, pointerId: 7, currentTarget: target as EventTarget };
}

describe('createPresenterInkPointerHandlers', () => {
	it('draws a stroke measured against the bound box and captures the pointer', () => {
		let snapshot = snapshotWith('pen');
		const update = vi.fn((patch: Partial<PresentationSnapshot>) => {
			snapshot = { ...snapshot, ...patch };
		});
		const handlers = createPresenterInkPointerHandlers({ getSnapshot: () => snapshot, update });
		const target = box();
		handlers.onPointerDown(at(target, 200, 100));
		handlers.onPointerMove(at(target, 300, 150));
		handlers.onPointerUp();
		expect(target.setPointerCapture).toHaveBeenCalledWith(7);
		expect(snapshot.inkStrokes?.[0]?.points).toStrictEqual([
			{ x: 0.25, y: 0.25 },
			{ x: 0.5, y: 0.5 },
		]);
	});

	it('moves the laser without capturing, and ignores an event with no box', () => {
		let snapshot = snapshotWith('laser');
		const update = vi.fn((patch: Partial<PresentationSnapshot>) => {
			snapshot = { ...snapshot, ...patch };
		});
		const handlers = createPresenterInkPointerHandlers({ getSnapshot: () => snapshot, update });
		const target = box();
		handlers.onPointerDown(at(target, 500, 250));
		expect(target.setPointerCapture).not.toHaveBeenCalled();
		expect(snapshot.pointer).toMatchObject({ tool: 'laser', x: 1, y: 1 });
		update.mockClear();
		handlers.onPointerMove(at(null, 0, 0));
		expect(update).not.toHaveBeenCalled();
		handlers.onPointerCancel();
	});
});
