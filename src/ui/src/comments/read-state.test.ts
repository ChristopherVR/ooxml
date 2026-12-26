// @vitest-environment node
import { describe, expect, it } from 'vitest';

import { canBeUnread, COMMENT_READ_DAYS, isOwnComment } from './read-state';
import { commentReadKey } from './read-state-key';

const now = Date.parse('2026-12-26T12:00:00Z');
const day = 86_400_000;
const comment = (author: string | undefined, age = 1) => ({
	author,
	createdAt: new Date(now - age * day).toISOString(),
});

describe('commentReadKey', () => {
	it('is the same for the same author and time, whatever else changed', () => {
		const written = { author: 'Ada', createdAt: '2026-12-01T10:00:00.123' };
		const key = commentReadKey(written);
		expect(key).toMatch(/^[0-9a-f]{32}$/u);
		expect(commentReadKey({ ...written, text: 'edited', id: 'other' } as never)).toBe(key);
	});

	it('tells authors and times apart, and never contains the name', () => {
		const at = '2026-12-01T10:00:00.123';
		const keys = [
			commentReadKey({ author: 'Ada', createdAt: at }),
			commentReadKey({ author: 'Bob', createdAt: at }),
			commentReadKey({ author: 'Ada', createdAt: '2026-12-01T10:00:01.123' }),
			commentReadKey({ createdAt: at }),
		];
		expect(new Set(keys).size).toBe(4);
		expect(keys.join()).not.toMatch(/ada|bob/iu);
	});

	it('has none for a comment without a time', () => {
		expect(commentReadKey({ author: 'Ada' })).toBeUndefined();
		expect(commentReadKey({ author: 'Ada', createdAt: ' ' })).toBeUndefined();
	});
});

describe('what can be unread', () => {
	it('is recent and by someone else', () => {
		expect(canBeUnread(comment('Bob'), 'Ada', now)).toBe(true);
		expect(canBeUnread(comment(' ada '), 'Ada', now)).toBe(false);
		expect(canBeUnread(comment('Bob', COMMENT_READ_DAYS + 1), 'Ada', now)).toBe(false);
		expect(canBeUnread(comment(undefined), 'Ada', now)).toBe(true);
	});

	it('is never a comment without a usable time', () => {
		expect(canBeUnread({ author: 'Bob' }, 'Ada', now)).toBe(false);
		expect(canBeUnread({ author: 'Bob', createdAt: 'soon' }, 'Ada', now)).toBe(false);
	});

	it('treats nobody as the person at the screen until they set a name', () => {
		expect(isOwnComment({ author: 'You' }, undefined)).toBe(false);
		expect(isOwnComment({ author: '' }, ' ')).toBe(false);
	});
});
