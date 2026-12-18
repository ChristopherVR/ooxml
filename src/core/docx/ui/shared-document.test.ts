import { expect, it } from 'vitest';
import { sharedNoteId } from './shared-document';

const every = Array.from({ length: 32766 }, (_, index) => String(index + 2));

it('draws an id that Word accepts and nothing has', () => {
	for (let round = 0; round < 50; round++) {
		const id = Number(sharedNoteId([]));
		expect(id).toBeGreaterThanOrEqual(2);
		expect(id).toBeLessThanOrEqual(32767);
	}
	expect(sharedNoteId(every.filter((id) => id !== '17'))).toBe('17');
	expect(() => sharedNoteId(every)).toThrow('32767');
});
