/**
 * A disk for the specs. The browser's file pickers cannot be driven from a test, so they return
 * files of the origin's private file system, which are real file handles: they can be stored,
 * compared, read and written like those of a picked file. Only the permission is played.
 */
import type { Page } from '@playwright/test';
import type { FixtureFile } from './fixtures';

interface DiskWindow {
	diskPick: string[];
	diskPermission: PermissionState;
	diskAnswer: PermissionState;
	diskAsked: number;
}

/** Puts the pickers in place on every page of the context that loads from here on. */
export async function withDisk(page: Page, permission: PermissionState = 'granted') {
	await page.context().addInitScript((granted) => {
		const disk = globalThis as unknown as DiskWindow & Record<string, unknown>;
		Object.assign(disk, {
			diskPick: [],
			diskPermission: granted,
			diskAnswer: 'granted',
			diskAsked: 0,
		});
		const root = () => navigator.storage.getDirectory();
		disk.showOpenFilePicker = async () => {
			if (!disk.diskPick.length) throw new DOMException('Closed', 'AbortError');
			return Promise.all(disk.diskPick.map(async (name) => (await root()).getFileHandle(name)));
		};
		disk.showSaveFilePicker = async () => {
			const [name] = disk.diskPick;
			if (!name) throw new DOMException('Closed', 'AbortError');
			return (await root()).getFileHandle(name, { create: true });
		};
		Object.assign(FileSystemFileHandle.prototype, {
			queryPermission: async () => disk.diskPermission,
			requestPermission: async () => {
				disk.diskAsked++;
				if (!navigator.userActivation.isActive)
					throw new DOMException('User activation is required', 'SecurityError');
				return (disk.diskPermission = disk.diskAnswer);
			},
		});
	}, permission);
}

/** Writes a file as another app would. */
export async function putOnDisk(page: Page, file: Pick<FixtureFile, 'name' | 'buffer'>) {
	await page.evaluate(
		async ({ name, bytes }) => {
			const root = await navigator.storage.getDirectory();
			const writer = await (await root.getFileHandle(name, { create: true })).createWritable();
			await writer.write(Uint8Array.from(bytes));
			await writer.close();
		},
		{ name: file.name, bytes: Array.from(file.buffer) },
	);
}
export async function readFromDisk(page: Page, name: string): Promise<Buffer> {
	const bytes = await page.evaluate(async (path) => {
		const root = await navigator.storage.getDirectory();
		const file = await (await root.getFileHandle(path)).getFile();
		return Array.from(new Uint8Array(await file.arrayBuffer()));
	}, name);
	return Buffer.from(bytes);
}
/** The next picker returns these files; with none, the user closes it. */
export const pickNext = (page: Page, ...names: string[]) =>
	page.evaluate((list) => {
		(globalThis as unknown as DiskWindow).diskPick = list;
	}, names);
export const setPermission = (page: Page, state: PermissionState, answer: PermissionState) =>
	page.evaluate(
		([diskPermission, diskAnswer]) => Object.assign(globalThis, { diskPermission, diskAnswer }),
		[state, answer],
	);
export const timesAsked = (page: Page) =>
	page.evaluate(() => (globalThis as unknown as DiskWindow).diskAsked);
