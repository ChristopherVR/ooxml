import type { Page, Route } from '@playwright/test';
import { expect } from '@playwright/test';
import {
	createWorkbook,
	createEditSession,
	loadXlsx,
	saveXlsx,
	type EditSession,
} from 'ooxml-core/xlsx';
import { editor } from '../helpers';

/**
 * A test-only Microsoft Graph double (Playwright routing) for File > Open > OneDrive. It
 * serves a small drive, a second drive the signed-in user cannot write, downloads and upload
 * sessions, and can be told to fail uploads.
 */
export const OWN = 'drive-own';
const OTHER = 'drive-other';

interface Item {
	drive: string;
	id: string;
	name: string;
	parent: string;
	bytes?: Uint8Array;
	eTag: string;
}

async function workbookBytes(sheet: string): Promise<Uint8Array> {
	const book = createWorkbook({ sheets: [sheet] });
	createEditSession(book).setCellInput(0, 0, 0, 'Hello');
	return saveXlsx(book);
}

export async function graphDouble(page: Page) {
	const items: Item[] = [
		{
			drive: OWN,
			id: 'item-plan',
			name: 'Plan.xlsx',
			parent: 'root-own',
			bytes: await workbookBytes('Cloud plan'),
			eTag: '"e1"',
		},
		{ drive: OWN, id: 'item-reports', name: 'Reports', parent: 'root-own', eTag: '"f1"' },
		{
			drive: OWN,
			id: 'item-budget',
			name: 'Budget.xlsx',
			parent: 'item-reports',
			bytes: await workbookBytes('Budget'),
			eTag: '"b1"',
		},
		{
			drive: OTHER,
			id: 'item-shared',
			name: 'Shared.xlsx',
			parent: 'root-other',
			bytes: await workbookBytes('Shared sheet'),
			eTag: '"s1"',
		},
	];
	let remoteChanges = 0;
	const state = {
		items,
		failUploads: false,
		/** Another program has the file open: storing it answers 423. */
		isLocked: false,
		uploads: [] as Array<{ drive: string; id: string; bytes: Uint8Array }>,
		requests: [] as string[],
		/** Somebody else opens the stored file, edits it and stores it. */
		async changeRemotely(id: string, edit: (session: EditSession) => void) {
			const item = items.find((candidate) => candidate.id === id)!;
			const book = await loadXlsx(item.bytes!);
			edit(createEditSession(book));
			item.bytes = await saveXlsx(book);
			item.eTag = `"r${++remoteChanges}"`;
		},
	};
	const cors = {
		'access-control-allow-origin': '*',
		'access-control-allow-headers': '*',
		'access-control-allow-methods': '*',
	};
	const json = (route: Route, body: unknown, status = 200) =>
		route.fulfill({
			status,
			headers: { ...cors, 'content-type': 'application/json' },
			body: JSON.stringify(body),
		});
	const metadata = (item: Item, withDownload = false) => ({
		id: item.id,
		name: item.name,
		eTag: item.eTag,
		size: item.bytes?.length,
		webUrl: `https://onedrive.test/${item.id}`,
		parentReference: { driveId: item.drive, id: item.parent, path: '/drive/root:' },
		lastModifiedDateTime: '2026-10-01T10:00:00Z',
		...(item.bytes
			? { file: { mimeType: 'application/octet-stream' } }
			: { folder: { childCount: 1 } }),
		...(withDownload
			? { '@microsoft.graph.downloadUrl': `https://download.test/${item.drive}/${item.id}` }
			: {}),
	});
	const find = (drive: string, id: string) =>
		items.find((item) => item.drive === drive && item.id === id);

	await page.route('https://graph.microsoft.com/**', async (route) => {
		const request = route.request();
		if (request.method() === 'OPTIONS') return route.fulfill({ status: 204, headers: cors });
		const url = new URL(request.url());
		const path = decodeURIComponent(url.pathname.replace('/v1.0', ''));
		state.requests.push(`${request.method()} ${path}${url.search}`);
		if (path === '/me/drive') return json(route, { id: OWN });
		if (path === '/me/drive/root/children')
			return json(route, {
				value: items.filter((item) => item.parent === 'root-own').map((item) => metadata(item)),
			});
		if (path === '/me/drive/recent')
			return json(route, {
				value: items.filter((item) => item.drive === OTHER).map((item) => metadata(item)),
			});
		const children = /^\/drives\/([^/]+)\/items\/([^/]+)\/children$/u.exec(path);
		if (children)
			return json(route, {
				value: items.filter((item) => item.parent === children[2]).map((item) => metadata(item)),
			});
		const session = /^\/drives\/([^/]+)\/items\/([^/]+)\/createUploadSession$/u.exec(path);
		if (session) {
			const target = find(session[1]!, session[2]!);
			const match = request.headers()['if-match'];
			if (!target) return json(route, {}, 404);
			if (state.isLocked) return json(route, { error: { code: 'resourceLocked' } }, 423);
			if (match && match !== target.eTag) return json(route, {}, 412);
			return json(route, { uploadUrl: `https://upload.test/${target.drive}/${target.id}` });
		}
		const item = /^\/drives\/([^/]+)\/items\/([^/]+)$/u.exec(path);
		const target = item && find(item[1]!, item[2]!);
		if (target) return json(route, metadata(target, true));
		return json(route, { error: { code: 'itemNotFound' } }, 404);
	});
	await page.route('https://download.test/**', async (route) => {
		if (route.request().method() === 'OPTIONS')
			return route.fulfill({ status: 204, headers: cors });
		const [, drive, id] = new URL(route.request().url()).pathname.split('/');
		const target = find(drive!, id!);
		return route.fulfill({
			status: 200,
			headers: { ...cors, 'content-type': 'application/octet-stream' },
			body: Buffer.from(target!.bytes!),
		});
	});
	await page.route('https://upload.test/**', async (route) => {
		if (route.request().method() === 'OPTIONS')
			return route.fulfill({ status: 204, headers: cors });
		const [, drive, id] = new URL(route.request().url()).pathname.split('/');
		if (state.failUploads) return json(route, { error: { code: 'generalException' } }, 500);
		const target = find(drive!, id!)!;
		const bytes = new Uint8Array(route.request().postDataBuffer()!);
		target.bytes = bytes;
		target.eTag = `"e${state.uploads.length + 2}"`;
		state.uploads.push({ drive: drive!, id: id!, bytes });
		return json(route, metadata(target));
	});
	return state;
}

export async function openCloudPlace(page: Page) {
	await editor(page).getByRole('button', { name: 'File', exact: true }).click();
	await editor(page).locator('[data-backstage-item="open"]').click();
	await editor(page)
		.locator('office-ui-open-places')
		.getByRole('tab', { name: 'OneDrive' })
		.click();
}

export async function signIn(page: Page) {
	await editor(page).getByRole('button', { name: 'Sign in', exact: true }).first().click();
	await page.getByText('Quick personal test').click();
	await page.getByLabel('Access token').fill('test-token');
	await page.getByRole('button', { name: 'Continue' }).click();
	await expect(editor(page).locator('office-ui-cloud-files [data-entry]').first()).toBeVisible();
}
