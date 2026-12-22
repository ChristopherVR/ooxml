import { describe, expect, it } from 'vitest';

import { SessionIds } from '../object-model/runtime/session-ids';

describe('the ids a custom xml part had', () => {
	it('tries the copies of every batch, also of one that failed', () => {
		const ids = new SessionIds();
		ids.renameCustomXml('slide-1', 'original', 'x');
		ids.renameCustomXml('slide-1', 'original', 'y');
		ids.renameCustomXml('slide-1', 'x', 'x2');
		expect([...ids.customXmlIds('slide-1', 'original')]).toEqual(['original', 'x', 'y', 'x2']);
		expect([...ids.customXmlIds('slide-2', 'original')]).toEqual(['original']);
	});
});
