import { describe, expect, it } from 'vitest';
import { insertPartsModule, signedDocumentModule } from './refresh-modules';

describe('refresh modules', () => {
	it('import each module once and hand every refresh the same promise', async () => {
		const parts = insertPartsModule();
		expect(insertPartsModule()).toBe(parts);
		expect(typeof (await parts).syncInsertParts).toBe('function');
		const signed = signedDocumentModule();
		expect(signedDocumentModule()).toBe(signed);
		expect(typeof (await signed).syncSignedDocumentBar).toBe('function');
	});
});
