import { afterEach, describe, expect, it, vi } from 'vitest';

import { readLocalUrl } from './collaboration-media-entry';

const id = '12345678-1234-4321-9876-0123456789ab';
const origin = 'https://slides.test:8443';

describe('reading room media', () => {
	afterEach(() => vi.unstubAllGlobals());

	it('resolves live object URLs locally and refuses revoked or decorated ones', async () => {
		const fetch = vi.fn();
		vi.stubGlobal('fetch', fetch);
		const url = URL.createObjectURL(new Blob(['hi'], { type: 'image/png' }));
		try {
			await expect(readLocalUrl(url)).resolves.toEqual({
				bytes: new Uint8Array([104, 105]),
				type: 'image/png',
			});
			await expect(readLocalUrl(url + '?x')).rejects.toThrow();
			await expect(readLocalUrl(url + '#x')).rejects.toThrow();
		} finally {
			URL.revokeObjectURL(url);
		}
		await expect(readLocalUrl(url)).rejects.toThrow();
		expect(fetch).not.toHaveBeenCalled();
	});

	it('reads a data URL with a space before its encoding', async () => {
		await expect(readLocalUrl('data:image/png; base64,aGk=')).resolves.toEqual({
			bytes: new Uint8Array([104, 105]),
			type: 'image/png',
		});
	});

	it.each([origin, 'null'])('reads a browser object URL of origin %s', async (site) => {
		vi.stubGlobal('origin', site);
		const fetch = vi
			.fn()
			.mockResolvedValue(
				new Response(new Uint8Array([3, 4]), { headers: { 'Content-Type': 'video/mp4' } }),
			);
		vi.stubGlobal('fetch', fetch);
		const url = `blob:${site}/${id}`;
		expect(await readLocalUrl(url)).toEqual({ bytes: new Uint8Array([3, 4]), type: 'video/mp4' });
		expect(fetch).toHaveBeenCalledExactlyOnceWith(url, { redirect: 'error', credentials: 'omit' });
	});

	it('refuses other origins, extra components and non-object URLs before any request', async () => {
		vi.stubGlobal('origin', origin);
		const fetch = vi.fn();
		vi.stubGlobal('fetch', fetch);
		for (const url of [
			`${origin}/${id}`,
			`blob:https://slides.test/${id}`,
			`blob:https://other.test:8443/${id}`,
			`blob:null/${id}`,
			`blob:${origin}/extra/${id}`,
			`blob:${origin}/${id}?file=1`,
			`blob:${origin}/${id}#${id}`,
			`blob:${origin}/${'x'.repeat(36)}`,
		])
			await expect(readLocalUrl(url)).rejects.toThrow();
		expect(fetch).not.toHaveBeenCalled();
	});

	it('does not share an error response as media', async () => {
		vi.stubGlobal('origin', origin);
		vi.stubGlobal('fetch', vi.fn().mockResolvedValue(new Response('missing', { status: 404 })));
		await expect(readLocalUrl(`blob:${origin}/${id}`)).rejects.toThrow();
	});
});
