import { signal } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import { BrowserTestingModule, platformBrowserTesting } from '@angular/platform-browser/testing';
import type { InlineProofingOptions } from 'ooxml-ui/pptx';
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';

import { setupViewerInlineProofing } from './viewer-inline-proofing';

const detach = vi.hoisted(() => vi.fn());
const attach = vi.hoisted(() => vi.fn(() => detach));
vi.mock('ooxml-ui/pptx', async (load) => ({
	...(await load<typeof import('ooxml-ui/pptx')>()),
	attachInlineProofing: attach,
}));

beforeAll(() => TestBed.initTestEnvironment(BrowserTestingModule, platformBrowserTesting()));
afterEach(() => vi.clearAllMocks());

describe('Angular inline proofing wiring', () => {
	it('follows the viewer root and lets go of it with the viewer', () => {
		const options = {} as InlineProofingOptions;
		const root = signal<HTMLElement | undefined>(undefined);
		TestBed.runInInjectionContext(() => setupViewerInlineProofing(root, options));
		TestBed.tick();
		expect(attach).not.toHaveBeenCalled();
		const element = document.createElement('div');
		root.set(element);
		TestBed.tick();
		expect(attach).toHaveBeenCalledExactlyOnceWith(element, options);
		TestBed.resetTestingModule();
		expect(detach).toHaveBeenCalledOnce();
	});
});
