import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { describe, expect, it } from 'vitest';
import {
	VBA_SANDBOX_POLICY,
	VBA_SANDBOX_SCRIPT,
	VBA_SANDBOX_SCRIPT_HASH,
	vbaSandboxDocument,
} from './bootstrap';

const ROOT = resolve(import.meta.dirname, '../../../../..');

describe('the VBA sandbox frame', () => {
	it('allows its script by the hash it publishes', () => {
		const hash = createHash('sha256').update(VBA_SANDBOX_SCRIPT, 'utf8').digest('base64');
		expect(VBA_SANDBOX_SCRIPT_HASH).toBe(`'sha256-${hash}'`);
	});

	it('refuses every request from the frame and its Worker', () => {
		expect(VBA_SANDBOX_POLICY).toContain("default-src 'none'");
		expect(VBA_SANDBOX_POLICY).toContain("connect-src 'none'");
		expect(VBA_SANDBOX_POLICY).toContain('worker-src blob:');
		expect(vbaSandboxDocument()).toContain(`<script>${VBA_SANDBOX_SCRIPT}</script>`);
	});

	it('is allowed by the site and desktop policies', () => {
		const site = readFileSync(resolve(ROOT, 'scripts/checks/csp.mjs'), 'utf8');
		const desktop = readFileSync(resolve(ROOT, 'desktop/src-tauri/tauri.conf.json'), 'utf8');
		expect(site).toContain(`"${VBA_SANDBOX_SCRIPT_HASH}"`);
		expect(desktop).toContain(`script-src 'self' ${VBA_SANDBOX_SCRIPT_HASH};`);
	});
});
