import { afterEach, describe, expect, it, vi } from 'vitest';

import { resolveCustomization } from './customization-resolve';
import { openDialogDraft, submitDialogDraft } from './dialog-hooks';
import type { ViewerDialogHooks, ViewerHyperlinkDraft } from './dialog-hooks';

const link: ViewerHyperlinkDraft = { kind: 'url', url: 'https://example.com', tooltip: '' };
const t = (key: string): string => key;
const withHooks = (hyperlink: ViewerDialogHooks<ViewerHyperlinkDraft>) =>
	resolveCustomization({ dialogHooks: { hyperlink } });

afterEach(() => vi.restoreAllMocks());

describe('dialog hooks', () => {
	it('leaves a dialog without hooks alone', () => {
		const resolved = resolveCustomization(undefined);
		expect(openDialogDraft(resolved, 'hyperlink', link)).toBe(link);
		expect(openDialogDraft(undefined, 'hyperlink', link)).toBe(link);
		expect(submitDialogDraft(resolved, 'hyperlink', link, t)).toEqual({
			status: 'apply',
			draft: link,
		});
	});

	it('merges the fields a draft or apply hook returns', () => {
		const resolved = withHooks({
			draft: () => ({ tooltip: 'Start' }),
			apply: ({ url }) => ({ url: `${url}/?from=deck` }),
		});
		expect(openDialogDraft(resolved, 'hyperlink', link)).toEqual({ ...link, tooltip: 'Start' });
		expect(submitDialogDraft(resolved, 'hyperlink', link, t)).toEqual({
			status: 'apply',
			draft: { ...link, url: 'https://example.com/?from=deck' },
		});
	});

	it('does not apply what validate refuses', () => {
		const apply = vi.fn();
		const resolved = withHooks({ validate: () => 'Only company links', apply });
		expect(submitDialogDraft(resolved, 'hyperlink', link, t)).toEqual({
			status: 'invalid',
			message: 'Only company links',
		});
		expect(apply).not.toHaveBeenCalled();
	});

	it('lets the host take over', () => {
		const resolved = withHooks({ apply: () => false });
		expect(submitDialogDraft(resolved, 'hyperlink', link, t)).toEqual({ status: 'handled' });
	});

	it.each([
		[
			'throws',
			() => {
				throw new Error('broken');
			},
		],
		['answers later', async () => 'too late'],
	])('refuses when validate %s', (_name, validate) => {
		vi.spyOn(console, 'error').mockImplementation(() => undefined);
		const resolved = withHooks({ validate: validate as () => string });
		expect(submitDialogDraft(resolved, 'hyperlink', link, t).status).toBe('invalid');
	});

	it('opens as usual when draft throws, and keeps the original out of its reach', () => {
		vi.spyOn(console, 'error').mockImplementation(() => undefined);
		const resolved = withHooks({
			draft: (draft) => {
				(draft as ViewerHyperlinkDraft).url = 'changed';
				throw new Error('broken');
			},
		});
		expect(openDialogDraft(resolved, 'hyperlink', link)).toEqual({
			kind: 'url',
			url: 'https://example.com',
			tooltip: '',
		});
	});
});
