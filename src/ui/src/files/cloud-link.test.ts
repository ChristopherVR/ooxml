// @vitest-environment jsdom
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';
import { defineCloudLink, type OfficeCloudLinkOpener, type OfficeUiCloudLink } from './cloud-link';

const LINK = 'https://1drv.ms/w/s!report';

beforeAll(() => defineCloudLink());
afterEach(() => document.body.replaceChildren());

function show(properties: Partial<OfficeUiCloudLink> = {}) {
	const element = Object.assign(
		document.createElement('office-ui-cloud-link') as OfficeUiCloudLink,
		properties,
	);
	const closed = vi.fn();
	element.addEventListener('office-cloud-link-closed', closed);
	document.body.append(element);
	const find = <T extends HTMLElement>(selector: string) =>
		element.shadowRoot!.querySelector<T>(selector)!;
	const submit = () => find('form').dispatchEvent(new Event('submit', { cancelable: true }));
	const type = (text: string) => {
		find<HTMLInputElement>('#onedrive-link').value = text;
		find('#onedrive-link').dispatchEvent(new Event('input'));
	};
	return { element, closed, find, submit, type };
}
const settled = () => new Promise((resolve) => setTimeout(resolve));

describe('office-ui-cloud-link', () => {
	it('names the storage, fills the link in and starts in its field', () => {
		const { element, find } = show({ provider: 'Company Files', link: LINK });
		expect(find('office-ui-cloud-dialog').getAttribute('heading')).toBe('Open from Company Files');
		expect(find('label').textContent).toBe('Company Files sharing link');
		expect(find<HTMLInputElement>('#onedrive-link').value).toBe(LINK);
		expect(element.shadowRoot!.activeElement).toBe(find('#onedrive-link'));
	});

	it('checks the link beside the field before it asks the host', () => {
		const opener = vi.fn<OfficeCloudLinkOpener>();
		const { find, submit, type } = show({ opener });
		submit();
		expect(find('[role=alert]').textContent).toBe('Paste a link to the file first.');
		expect(find('#onedrive-link').getAttribute('aria-invalid')).toBe('true');
		type('report.docx');
		expect(find('[role=alert]').textContent).toBe('');
		submit();
		expect(find('[role=alert]').textContent).toContain('This is not a link.');
		type('http://1drv.ms/x');
		submit();
		expect(opener).not.toHaveBeenCalled();
	});

	it('takes any reference when the storage does', async () => {
		const opener = vi.fn<OfficeCloudLinkOpener>(async () => {});
		const { find, submit, type, closed } = show({ reference: true, opener });
		expect(find('label').textContent).toBe('File link or reference');
		type(' company:report ');
		submit();
		await settled();
		expect(opener.mock.calls[0]![0]).toBe('company:report');
		expect(closed).toHaveBeenCalledOnce();
	});

	it('shows progress, then keeps the link and the reason when it fails', async () => {
		let fail!: (reason: Error) => void;
		const { find, submit, closed } = show({
			link: LINK,
			opener: (_link, { onProgress }) => {
				onProgress(1, 4);
				return new Promise((_resolve, reject) => (fail = reject));
			},
		});
		submit();
		expect(find('[role=status]').textContent).toContain('Opening from OneDrive (25%)');
		expect(find<HTMLButtonElement>('#onedrive-open-submit').disabled).toBe(true);
		fail(new Error(''));
		await settled();
		expect(find('[role=alert]').textContent).toBe(
			'OneDrive could not open this file. Check sign-in, the link and your access.',
		);
		expect(find<HTMLInputElement>('#onedrive-link').value).toBe(LINK);
		expect(find<HTMLButtonElement>('#onedrive-open-submit').disabled).toBe(false);
		expect(closed).not.toHaveBeenCalled();
	});

	it('stays quiet when the sign-in was closed', async () => {
		const { find, submit, closed } = show({
			link: LINK,
			opener: () => Promise.reject(new DOMException('closed', 'AbortError')),
		});
		submit();
		await settled();
		expect(find('[role=alert]').textContent).toBe('');
		expect(closed).not.toHaveBeenCalled();
	});

	it('aborts the download when it is closed', () => {
		let signal!: AbortSignal;
		const { element, submit, closed } = show({
			link: LINK,
			opener: (_link, options) => {
				signal = options.signal;
				return new Promise(() => {});
			},
		});
		submit();
		element.close();
		expect(signal.aborted).toBe(true);
		expect(closed).toHaveBeenCalledOnce();
	});

	it('offers this device when the storage is not connected', () => {
		const { element, find, closed } = show({ disconnected: true });
		const device = vi.fn();
		element.addEventListener('office-cloud-link-device', device);
		expect(find('#onedrive-link')).toBeNull();
		expect(find('h3').textContent).toBe('OneDrive is not connected');
		find('button').click();
		expect(closed).toHaveBeenCalledOnce();
		expect(device).toHaveBeenCalledOnce();
	});
});
