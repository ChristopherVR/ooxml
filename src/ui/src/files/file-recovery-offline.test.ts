// @vitest-environment jsdom
import { expect, it, vi } from 'vitest';
import type { DocumentStorage } from 'ooxml-core/embedding';
import { FileRecovery } from './file-recovery';

vi.mock('./recover-dialog', () => {
	throw new Error('the module could not be loaded');
});

it('says so and keeps the copy when the recovery dialog does not load', async () => {
	const element = document.createElement('div');
	element.attachShadow({ mode: 'open' });
	document.body.append(element);
	const clearRecovery = vi.fn(async () => {});
	const storage: DocumentStorage = {
		save: async () => {},
		readRecovery: async (id) => ({ id, savedAt: 1, bytes: new Uint8Array([2]) }),
		writeRecovery: async () => {},
		clearRecovery,
	};
	const report = vi.fn();
	const recovery = new FileRecovery('docx', {
		element,
		storage: () => storage,
		canRecover: () => true,
		dirty: () => false,
		snapshot: async () => undefined,
		report,
		locale: () => 'en',
		t: (text) => text,
	});
	recovery.connect();
	recovery.opened({ name: 'a.docx', original: new Uint8Array([1]), restore: async () => {} });
	await vi.waitFor(() =>
		expect(report).toHaveBeenCalledWith('Reopen the file to restore the recovery copy.', true),
	);
	expect(clearRecovery).not.toHaveBeenCalled();
	recovery.disconnect();
	element.remove();
});
