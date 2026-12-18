import { describe, expect, it, vi } from 'vitest';
import { handlersWithin, type CallWithin } from './element-state';

describe('handlersWithin', () => {
	it('runs every handler option inside the wrapper, with its arguments and result', () => {
		const log: string[] = [];
		const within: CallWithin = (call) => {
			log.push('in');
			const result = call();
			log.push('out');
			return result;
		};
		const onSave = vi.fn((name: string) => {
			log.push(name);
			return false;
		});
		const onlineVideoSearch = () => 'plain';
		const options = handlersWithin(within)({ onSave, onlineVideoSearch, onLoad: undefined });
		expect(options.onSave('Plan')).toBe(false);
		expect(log).toEqual(['in', 'Plan', 'out']);
		// Not an event handler, though its name starts with "on".
		expect(options.onlineVideoSearch).toBe(onlineVideoSearch);
		expect(options.onLoad).toBeUndefined();
	});

	it('gives one callback one wrapper, and takes other names when asked', () => {
		const wrapped = handlersWithin((call) => call());
		const onSave = () => undefined;
		expect(wrapped({ onSave }).onSave).toBe(wrapped({ onSave }).onSave);
		expect(wrapped({ 'zoom-change': onSave })['zoom-change']).toBe(onSave);
		expect(wrapped({ 'zoom-change': onSave }, () => true)['zoom-change']).not.toBe(onSave);
	});
});
