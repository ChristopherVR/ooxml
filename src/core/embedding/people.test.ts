import { describe, expect, it } from 'vitest';
import { normalizePersonRecords } from './people';

describe('normalizePersonRecords', () => {
	it('removes controls, bidi overrides and line breaks from names and accounts', () => {
		const [person] = normalizePersonRecords([
			{ id: 'a', displayName: 'A\u0007d\u202Ea\nL', userId: 'u\u0000', providerId: 'AD\u0085' },
		]);
		expect(person).toEqual({ id: 'a', displayName: 'AdaL', userId: 'u', providerId: 'AD' });
	});

	it('keeps usable records, drops unsafe avatars and duplicates, and bounds the list', () => {
		const out = normalizePersonRecords([
			{
				id: 'a',
				displayName: '  Ada\n Lovelace ',
				avatarUrl: 'javascript:alert(1)',
				email: 'a@x.test',
			},
			{ id: 'a', displayName: 'Duplicate' },
			{
				id: 'b',
				displayName: 'Bo',
				avatarUrl: 'https://x.test/b.png',
				userId: 'u',
				providerId: 'AD',
			},
			{ id: '', displayName: 'No id' },
			{ id: 'c', displayName: 42 },
			null,
			'text',
		]);
		expect(out).toEqual([
			{ id: 'a', displayName: 'Ada Lovelace', email: 'a@x.test' },
			{
				id: 'b',
				displayName: 'Bo',
				userId: 'u',
				providerId: 'AD',
				avatarUrl: 'https://x.test/b.png',
			},
		]);
		const many = Array.from({ length: 50 }, (_, i) => ({ id: String(i), displayName: `P${i}` }));
		expect(normalizePersonRecords(many, 3)).toHaveLength(3);
		expect(normalizePersonRecords('nope')).toEqual([]);
	});
});
