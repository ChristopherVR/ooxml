import { expect, it, vi } from 'vitest';
import { parsePageMessage, parseWorkerMessage } from './validate';
import { VbaProtocolError } from './wire';
import { VbaRunner, type VbaWorkerChannel } from './runner';
import { channel } from './test-channel';

const run = { type: 'run', id: 42, procedure: 'Main.Work', args: [] };
const point = { module: 'Main', line: 2 };
const location = { ...point, procedure: 'Work', column: 1 };
const cell = { name: 'text', vt: 8, value: 'abc', tailByte: 7 };
const frame = { ...location, locals: [cell] };
const snapshot = { reason: 'entry', stack: [frame] };
const message = (pause: unknown) => ({ type: 'ui', kind: 'debugger', call: 1, pause });

it('validates pause, breakpoint and deferred location data in both directions', () => {
	const start = { ...run, debug: { breakOnEntry: true, breakpoints: [point] } };
	expect(parsePageMessage(start)).toEqual(start);
	const request = { type: 'break', id: 42 };
	expect(parsePageMessage(request)).toEqual(request);
	const result = message({ ...snapshot, deferredFrom: location, stackTruncated: true });
	expect(parseWorkerMessage(result)).toEqual(result);
	for (const debug of [
		null,
		{ breakOnEntry: 1 },
		{ breakpoints: [{ ...point, line: 0 }] },
		{ breakpoints: [{ ...point, module: 'invalid.module' }] },
		{ breakpoints: Array(1025).fill(point) },
	]) {
		expect(() => parsePageMessage({ ...run, debug })).toThrow(VbaProtocolError);
	}
	expect(() => parsePageMessage({ type: 'break', id: -1 })).toThrow(VbaProtocolError);
});

it('rejects unsupported, malformed and oversized debug data before the application sees it', () => {
	for (const pause of [
		{ ...snapshot, reason: 'error' },
		{ ...snapshot, synchronous: true },
		{ ...snapshot, deferredFrom: { ...location, column: -1 } },
		{ ...snapshot, stack: [] },
		{ ...snapshot, stack: Array(33).fill(frame) },
		{ ...snapshot, stack: [{ ...frame, locals: Array(33).fill(cell) }] },
		{ ...snapshot, stack: [{ ...frame, localsTruncated: 'yes' }] },
		{ ...snapshot, stack: [{ ...frame, procedure: 'X'.repeat(129) }] },
	])
		expect(() => parseWorkerMessage(message(pause))).toThrow(VbaProtocolError);
	for (const item of [
		{ ...cell, tailByte: 256 },
		{ ...cell, truncated: true },
		{ ...cell, value: 'x'.repeat(257) },
		{ ...cell, value: {} },
		{ ...cell, name: 'w'.repeat(129) },
		{ name: 'n', vt: 5, value: NaN },
		{ name: 'object', vt: 9, value: null },
		{ name: 'exact', vt: 14, value: '1+1' },
		{ name: 'date', vt: 7, value: 'Today' },
		{ name: 'flag', vt: 11, value: 1 },
	])
		expect(() =>
			parseWorkerMessage(message({ ...snapshot, stack: [{ ...frame, locals: [item] }] })),
		).toThrow(VbaProtocolError);
});

it('never forwards an unsolicited debugger pause to the page', async () => {
	const receive = vi.fn(() => 'continue' as const);
	const start = (): VbaWorkerChannel => {
		const actual = channel();
		let editor!: (data: unknown) => void;
		return {
			...actual,
			postMessage(m) {
				if (m.type === 'run') editor(message(snapshot));
				else actual.postMessage(m);
			},
			onMessage(listener) {
				editor = listener;
				return actual.onMessage(listener);
			},
		};
	};
	const runner = new VbaRunner({ start, onPause: receive });
	try {
		await runner.load({
			modules: [{ name: 'Main', kind: 'standard', source: 'Sub Work()\nEnd Sub' }],
		});
		expect((await runner.run('Work')).status).toBe('stopped');
		expect(receive).not.toHaveBeenCalled();
	} finally {
		runner.dispose();
	}
});
