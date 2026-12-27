import { describe, expect, it } from 'vitest';

import { KnownWords } from './known-words';
import type { Unit, YId } from './text-units';

const id = (client: number, clock: number): YId => ({ client, clock });
const unit = (
	client: number,
	clock: number,
	origin: YId | null,
	rightOrigin: YId | null,
): Unit => ({
	client,
	clock,
	origin,
	rightOrigin,
	char: 'a',
	alive: true,
	isNew: false,
	isGone: false,
	isSymbol: false,
});

describe('KnownWords', () => {
	const known = new KnownWords([
		unit(1, 5, null, null),
		unit(1, 9, id(1, 5), null),
		unit(2, 3, id(1, 5), null),
		unit(2, 7, null, id(1, 9)),
		// Later, but only next to an older letter.
		unit(2, 8, id(1, 5), id(2, 7)),
	]);

	it.each([
		['next to it', 3, 5, true],
		['next to one before it', 3, 9, false],
		['before that', 2, 5, false],
		['next to it on the other side', 7, 9, true],
		['after that', 8, 9, true],
		['a letter nobody wrote next to', 8, 10, false],
	])('knows what somebody had seen who wrote %s', (_name, clock, other, expected) => {
		expect(known.has(id(2, clock), id(1, other))).toBe(expected);
	});

	it('knows nothing of people who never met', () => {
		expect(known.has(id(1, 9), id(2, 3))).toBe(false);
	});
});
