import { describe, expect, it } from 'vitest';
import { resolveCommentReadState } from './comment-read-state';

describe('resolveCommentReadState', () => {
	it('is on unless the host turns it off, or turns comments off', () => {
		expect(resolveCommentReadState(undefined)).toEqual({ enabled: true });
		expect(resolveCommentReadState({})).toEqual({ enabled: true });
		expect(resolveCommentReadState({ enabled: false })).toEqual({ enabled: false });
		expect(resolveCommentReadState({ enabled: true }, false)).toEqual({ enabled: false });
	});

	it('keeps the provider of the host', () => {
		const provider = { read: async () => [], markRead: async () => {} };
		expect(resolveCommentReadState({ provider }).provider).toBe(provider);
	});
});
